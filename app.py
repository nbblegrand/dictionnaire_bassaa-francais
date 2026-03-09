"""
Bassa Bible Translator — Application Flask
==========================================
Interface de traduction collaborative Bassa → Français.

Logique :
- Chaque traducteur reçoit UN chapitre entier (jamais partagé avec un autre)
- Les versets sont servis dans l'ordre, un par un
- Un verset traduit n'est PLUS proposé à personne d'autre
- Le texte bassa est scraped en direct depuis wol.jw.org
- Toutes les traductions validées sont écrites immédiatement dans corpus.xlsx

Lancement :
    pip install flask requests beautifulsoup4 openpyxl
    python app.py
"""

from flask import Flask, render_template, request, session, redirect, url_for, jsonify, send_file
import requests
from bs4 import BeautifulSoup
import os, re, threading
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

app = Flask(__name__)
app.secret_key = "bassa_nlp_2026_secret_key"

# simple admin identifier (prénom utilisé pour l'accès spécial)
ADMIN_NAME = "admin"

# inject useful template variables globally
@app.context_processor
def inject_globals():
    # nom du traducteur courant (peut être None) et nom de l'administrateur
    return {"nom": session.get("nom"), "admin_name": ADMIN_NAME}

DB_FILE      = "data.db"                # SQLite database
CORPUS_FILE  = "corpus.xlsx"
excel_lock   = threading.Lock()
cache_lock   = threading.Lock()
data_lock    = threading.Lock()  # lightweight lock for consistency

# helper to open database connection
import sqlite3

def get_db():
    conn = sqlite3.connect(DB_FILE, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    if not os.path.exists(DB_FILE):
        conn = get_db()
        c = conn.cursor()
        c.execute("""
        CREATE TABLE traducteurs (
            nom TEXT PRIMARY KEY,
            livre INTEGER,
            chapitre INTEGER,
            verset_actuel INTEGER,
            nb_traduits INTEGER,
            date_debut TEXT
        )
        """)
        c.execute("""
        CREATE TABLE chapitres_assignes (
            livre INTEGER,
            chapitre INTEGER,
            UNIQUE(livre,chapitre)
        )
        """)
        c.execute("""
        CREATE TABLE traductions (
            cle TEXT PRIMARY KEY,
            traducteur TEXT,
            texte_bassa TEXT,
            traduction TEXT,
            date TEXT
        )
        """)
        c.execute("""
        CREATE TABLE cache (
            livre INTEGER,
            chapitre INTEGER,
            verset INTEGER,
            texte TEXT,
            PRIMARY KEY (livre, chapitre, verset)
        )
        """)
        conn.commit()
        conn.close()

# use DB instead of JSON

BASE_URL    = "https://wol.jw.org"
LANG_BASSA  = "/bas/wol/b/r181/lp-bs/nwt"

LIVRES = {
    1:"Genèse",2:"Exode",3:"Lévitique",4:"Nombres",5:"Deutéronome",
    6:"Josué",7:"Juges",8:"Ruth",9:"1 Samuel",10:"2 Samuel",
    11:"1 Rois",12:"2 Rois",13:"1 Chroniques",14:"2 Chroniques",15:"Esdras",
    16:"Néhémie",17:"Esther",18:"Job",19:"Psaumes",20:"Proverbes",
    21:"Ecclésiaste",22:"Cantique",23:"Ésaïe",24:"Jérémie",25:"Lamentations",
    26:"Ézéchiel",27:"Daniel",28:"Osée",29:"Joël",30:"Amos",
    31:"Abdias",32:"Jonas",33:"Michée",34:"Nahum",35:"Habacuc",36:"Sophonie",
    37:"Aggée",38:"Zacharie",39:"Malachie",40:"Matthieu",41:"Marc",
    42:"Luc",43:"Jean",44:"Actes",45:"Romains",46:"1 Corinthiens",
    47:"2 Corinthiens",48:"Galates",49:"Éphésiens",50:"Philippiens",51:"Colossiens",
    52:"1 Thessaloniciens",53:"2 Thessaloniciens",54:"1 Timothée",55:"2 Timothée",
    56:"Tite",57:"Philémon",58:"Hébreux",59:"Jacques",60:"1 Pierre",
    61:"2 Pierre",62:"1 Jean",63:"2 Jean",64:"3 Jean",65:"Jude",66:"Apocalypse"
}

NB_CHAPITRES = {
    1:50,2:40,3:27,4:36,5:34,6:24,7:21,8:4,9:31,10:24,
    11:22,12:25,13:29,14:36,15:10,16:13,17:10,18:42,19:150,20:31,
    21:12,22:8,23:66,24:52,25:5,26:48,27:12,28:14,29:3,30:9,
    31:1,32:4,33:7,34:3,35:3,36:3,37:2,38:14,39:4,40:28,
    41:16,42:24,43:21,44:28,45:16,46:16,47:13,48:6,49:6,50:4,
    51:4,52:5,53:3,54:6,55:4,56:3,57:1,58:13,59:5,60:5,
    61:3,62:5,63:1,64:1,65:1,66:22
}

# ─── DATABASE HELPERS ─────────────────────────────────────────────────────

# helper functions for operations previously stored in JSON

def db_get_traducteur(nom):
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT * FROM traducteurs WHERE nom = ?", (nom,))
    row = c.fetchone()
    conn.close()
    return dict(row) if row else None

def db_add_traducteur(nom, livre, chapitre):
    conn = get_db()
    c = conn.cursor()
    c.execute(
        "INSERT OR IGNORE INTO traducteurs (nom, livre, chapitre, verset_actuel, nb_traduits, date_debut) VALUES (?,?,?,?,?,?)",
        (nom, livre, chapitre, 1, 0, datetime.now().isoformat())
    )
    conn.commit()
    conn.close()

def db_update_traducteur_progress(nom, verset_actuel, nb_traduits):
    conn = get_db()
    c = conn.cursor()
    c.execute(
        "UPDATE traducteurs SET verset_actuel=?, nb_traduits=? WHERE nom=?",
        (verset_actuel, nb_traduits, nom)
    )
    conn.commit()
    conn.close()

def db_assigned_chapters():
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT livre, chapitre FROM chapitres_assignes")
    rows = c.fetchall()
    conn.close()
    return [(r[0], r[1]) for r in rows]

def db_mark_chapter_assigned(livre, chapitre):
    conn = get_db()
    c = conn.cursor()
    c.execute("INSERT OR IGNORE INTO chapitres_assignes (livre, chapitre) VALUES (?,?)", (livre, chapitre))
    conn.commit()
    conn.close()

def db_insert_traduction(cle, traducteur, texte_bassa, traduction):
    conn = get_db()
    c = conn.cursor()
    c.execute(
        "INSERT OR IGNORE INTO traductions (cle, traducteur, texte_bassa, traduction, date) VALUES (?,?,?,?,?)",
        (cle, traducteur, texte_bassa, traduction, datetime.now().isoformat())
    )
    conn.commit()
    conn.close()

def db_translation_exists(cle):
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT 1 FROM traductions WHERE cle=?", (cle,))
    exists = c.fetchone() is not None
    conn.close()
    return exists

# cache helpers using DB

def get_cached_verse(livre, chapitre, verset):
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT texte FROM cache WHERE livre=? AND chapitre=? AND verset=?", (livre, chapitre, verset))
    row = c.fetchone()
    conn.close()
    return row[0] if row else None

def cache_verse(livre, chapitre, verset, texte):
    conn = get_db()
    c = conn.cursor()
    c.execute("INSERT OR REPLACE INTO cache (livre, chapitre, verset, texte) VALUES (?,?,?,?)",
              (livre, chapitre, verset, texte))
    conn.commit()
    conn.close()



# ─── SCRAPING ────────────────────────────────────────────────────────────────

def scrape_verset(livre, chapitre, verset_num):
    # Try cache first
    cached = get_cached_verse(livre, chapitre, verset_num)
    if cached:
        url = f"{BASE_URL}{LANG_BASSA}/{livre}/{chapitre}"
        return cached, url

    url = f"{BASE_URL}{LANG_BASSA}/{livre}/{chapitre}"
    headers = {"User-Agent": "Mozilla/5.0 (compatible; BassaNLP/1.0)"}
    try:
        resp = requests.get(url, headers=headers, timeout=15)
        if resp.status_code != 200:
            return None, url
        soup = BeautifulSoup(resp.text, "html.parser")
        article = soup.find("article")
        if not article:
            return None, url

        # parse all verses in chapter and populate cache
        chapter_key = f"{livre}-{chapitre}"
        chapter_cache = {}
        pattern_all = re.compile(rf"^v{livre}-{chapitre}-(\d+)-1$")
        for span in article.find_all("span", id=pattern_all):
            vid = span.get('id', '')
            m = re.match(rf"v{livre}-{chapitre}-(\d+)-1", vid)
            if not m:
                continue
            vnum = m.group(1)
            span_copy = BeautifulSoup(str(span), "html.parser").find("span")
            for tag in span_copy.find_all(class_=["vl","b","fn","vx","cl","pageNum","altsize"]):
                tag.decompose()
            for tag in span_copy.find_all(["a","strong"]):
                tag.decompose()
            texte = span_copy.get_text(separator=" ", strip=True)
            texte = re.sub(r"\s+", " ", texte).strip()
            texte = re.sub(r"^\d+\s+", "", texte).strip()
            if texte:
                chapter_cache[vnum] = texte

        if chapter_cache:
            with cache_lock:
                # insert into sqlite cache table
                for v, text in chapter_cache.items():
                    cache_verse(livre, chapitre, int(v), text)
        # return requested verse if available
        return chapter_cache.get(str(verset_num)), url

    except Exception:
        # fallback to cache if network failure
        cached2 = get_cached_verse(livre, chapitre, verset_num)
        return cached2, url

# ─── EXCEL ───────────────────────────────────────────────────────────────────

def init_excel():
    if not os.path.exists(CORPUS_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "Corpus Bassa-Français"
        en_tetes = ["N°","Livre","Chapitre","Verset","Référence",
                    "Texte Bassa","Traduction Française","Traducteur","Date","URL"]
        hfill = PatternFill("solid", start_color="1B4332")
        hfont = Font(bold=True, color="FFFFFF", name="Arial", size=10)
        for col, t in enumerate(en_tetes, 1):
            c = ws.cell(row=1, column=col, value=t)
            c.fill = hfill; c.font = hfont
            c.alignment = Alignment(horizontal="center", vertical="center")
        for i, w in enumerate([5,15,10,8,18,52,52,15,18,42], 1):
            ws.column_dimensions[ws.cell(1,i).column_letter].width = w
        ws.row_dimensions[1].height = 24
        ws.freeze_panes = "A2"
        wb.save(CORPUS_FILE)

# offload Excel writes to a background queue for better throughput
from queue import Queue
excel_queue = Queue()

def _write_corpus(livre_num, chapitre, verset_num, texte_bassa, traduction, traducteur):
    with excel_lock:
        wb = load_workbook(CORPUS_FILE)
        ws = wb.active
        row = ws.max_row + 1
        num = row - 1
        livre_nom = LIVRES.get(livre_num, f"Livre {livre_num}")
        ref = f"{livre_nom} {chapitre}:{verset_num}"
        url = f"{BASE_URL}{LANG_BASSA}/{livre_num}/{chapitre}"
        now = datetime.now().strftime("%Y-%m-%d %H:%M")
        vals = [num, livre_nom, chapitre, verset_num, ref,
                texte_bassa, traduction, traducteur, now, url]
        fill = PatternFill("solid", start_color=("EDF7F0" if num%2==0 else "FFFFFF"))
        for col, val in enumerate(vals, 1):
            c = ws.cell(row=row, column=col, value=val)
            c.fill = fill
            c.font = Font(name="Arial", size=10)
            c.alignment = Alignment(vertical="center", wrap_text=(col in [6,7]))
        ws.row_dimensions[row].height = 32
        wb.save(CORPUS_FILE)

def ajouter_corpus(livre_num, chapitre, verset_num, texte_bassa, traduction, traducteur):
    # queue the write; caller returns immediately
    excel_queue.put((livre_num, chapitre, verset_num, texte_bassa, traduction, traducteur))

# worker thread

def _excel_worker():
    while True:
        item = excel_queue.get()
        if item is None:
            break
        _write_corpus(*item)
        excel_queue.task_done()

threading.Thread(target=_excel_worker, daemon=True).start()

# ─── ROUTES ──────────────────────────────────────────────────────────────────

@app.route("/", methods=["GET","POST"])
def accueil():
    erreur = None
    if request.method == "POST":
        nom = request.form.get("nom","").strip()
        if len(nom) < 2:
            erreur = "Veuillez entrer votre prénom."
        else:
            session["nom"] = nom
            with data_lock:
                # assign chapter only if new translator
                if not db_get_traducteur(nom):
                    # find next free chapter
                    assignes = set(db_assigned_chapters())
                    chap = None
                    for livre in range(1, 67):
                        for cnum in range(1, NB_CHAPITRES.get(livre, 1)+1):
                            if (livre, cnum) not in assignes:
                                chap = [livre, cnum]
                                break
                        if chap:
                            break
                    if not chap:
                        return render_template("fin.html")
                    db_mark_chapter_assigned(chap[0], chap[1])
                    db_add_traducteur(nom, chap[0], chap[1])
            return redirect(url_for("traduire"))
    return render_template("accueil.html", erreur=erreur)

@app.route("/traduire")
def traduire():
    if "nom" not in session:
        return redirect(url_for("accueil"))
    nom = session["nom"]
    with data_lock:
        t = db_get_traducteur(nom)
        if not t:
            return redirect(url_for("accueil"))
        livre, chap = t["livre"], t["chapitre"]
        # find next untranslated verse
        vnum = t["verset_actuel"]
        # skip verses already in traductions
        while db_translation_exists(f"{livre}-{chap}-{vnum}"):
            vnum += 1
        nb_traduits = t["nb_traduits"]
        # update verset_actuel in DB
        db_update_traducteur_progress(nom, vnum, nb_traduits)

    if vnum is None:
        return render_template("chapitre_termine.html",
            nom=nom, livre=LIVRES.get(livre,livre), chapitre=chap)

    texte_bassa, url_src = scrape_verset(livre, chap, vnum)
    return render_template("traduire.html",
        nom=nom, livre_num=livre, livre_nom=LIVRES.get(livre,livre),
        chapitre=chap, verset_num=vnum, texte_bassa=texte_bassa,
        url_source=url_src, nb_traduits=nb_traduits,
        ref=f"{LIVRES.get(livre,livre)} {chap}:{vnum}"
    )

@app.route("/soumettre", methods=["POST"])
def soumettre():
    if "nom" not in session:
        return redirect(url_for("accueil"))
    nom        = session["nom"]
    traduction = request.form.get("traduction","").strip()
    livre_num  = int(request.form.get("livre_num",1))
    chapitre   = int(request.form.get("chapitre",1))
    verset_num = int(request.form.get("verset_num",1))
    texte_bassa= request.form.get("texte_bassa","")

    if not traduction:
        return redirect(url_for("traduire"))

    cle = f"{livre_num}-{chapitre}-{verset_num}"
    with data_lock:
        if not db_translation_exists(cle):
            db_insert_traduction(cle, nom, texte_bassa, traduction)
            # update traducteur counters
            t = db_get_traducteur(nom)
            if t:
                db_update_traducteur_progress(nom, verset_num+1, t["nb_traduits"] + 1)

    ajouter_corpus(livre_num, chapitre, verset_num, texte_bassa, traduction, nom)
    return redirect(url_for("traduire"))

@app.route("/stats")
def stats():
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM traductions")
    total = c.fetchone()[0]

    c.execute("SELECT nom, livre, chapitre, nb_traduits FROM traducteurs")
    trads = c.fetchall()
    conn.close()

    traducteurs = []
    for row in trads:
        traducteurs.append({
            "nom": row[0],
            "ref": f"{LIVRES.get(row[1],'?')} chap.{row[2]}",
            "nb": row[3]
        })
    traducteurs.sort(key=lambda x: -x["nb"])
    return render_template("stats.html", total=total, traducteurs=traducteurs)

@app.route("/telecharger")
def telecharger():
    # seuls les administrateurs peuvent télécharger le corpus
    if session.get("nom") != ADMIN_NAME:
        return "Accès refusé.", 403
    if os.path.exists(CORPUS_FILE):
        return send_file(CORPUS_FILE, as_attachment=True,
                         download_name="corpus_bassa_francais.xlsx")
    return "Fichier non disponible.", 404

@app.route("/deconnexion")
def deconnexion():
    session.clear()
    return redirect(url_for("accueil"))

if __name__ == "__main__":
    init_db()
    init_excel()
    print("\n🌿 Bassa Bible Translator → http://localhost:5000\n")
    app.run(debug=False, host="0.0.0.0", port=5000)
