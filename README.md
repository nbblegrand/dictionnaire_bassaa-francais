# 🌿 Bassa Bible Translator

Application web de traduction collaborative **Bassa → Français**,
conçue pour être utilisable même par des non-lettrés.

---

## Structure des fichiers

```
bassa_app/
├── app.py                  ← Application Flask principale
├── requirements.txt        ← Dépendances Python
├── data.json               ← Créé automatiquement (état de l'appli)
├── corpus.xlsx             ← Créé automatiquement (votre corpus NLP)
└── templates/
    ├── accueil.html        ← Page de connexion
    ├── traduire.html       ← Page principale (interface Google Translate)
    ├── stats.html          ← Tableau de bord
    ├── chapitre_termine.html
    └── fin.html
```

---

## Installation locale (5 minutes)

### 1. Installer Python
Python 3.8+ requis : https://www.python.org

### 2. Installer les dépendances
```bash
cd bassa_app
pip install -r requirements.txt
```

### 3. Lancer l'application
```bash
python app.py
```

Ouvrir dans le navigateur : **http://localhost:5000**

---

## Hébergement gratuit sur le web

### Option A : PythonAnywhere (recommandé, gratuit)

1. Créer un compte sur https://www.pythonanywhere.com
2. Onglet **Files** → uploader tous les fichiers du dossier `bassa_app/`
3. Onglet **Web** → **Add a new web app** → Flask → Python 3.10
4. Modifier le **WSGI file** :
   ```python
   import sys
   sys.path.insert(0, '/home/VOTRE_NOM/bassa_app')
   from app import app as application
   ```
5. Onglet **Consoles → Bash** :
   ```bash
   pip3 install --user flask requests beautifulsoup4 openpyxl
   ```
6. Cliquer **Reload** → votre app est en ligne sur `VOTRE_NOM.pythonanywhere.com`

### Option B : Render.com (gratuit, HTTPS automatique)

Ajouter un fichier `Procfile` :
```
web: python app.py
```
Puis pousser sur GitHub et connecter à Render.

### Option C : VPS (Ubuntu)

```bash
# Installer
sudo apt install python3-pip
pip3 install -r requirements.txt

# Lancer en arrière-plan
nohup python3 app.py &

# Avec Nginx en proxy (port 80)
# Voir : https://flask.palletsprojects.com/deploying/nginx/
```

---

## Logique de distribution des chapitres

| Règle | Détail |
|-------|--------|
| **1 traducteur = 1 chapitre** | Jamais deux traducteurs sur le même chapitre |
| **Ordre canonique** | Genèse 1, Genèse 2, … Apocalypse 22 |
| **Reprise** | Un traducteur revient avec son prénom → reprend là où il s'était arrêté |
| **Verset déjà traduit** | Sauté automatiquement (impossible de traduire deux fois le même) |
| **Chapitre terminé** | Nouveau chapitre assigné au prochain retour |

---

## Corpus Excel (corpus.xlsx)

Colonnes du fichier généré :

| Colonne | Description |
|---------|-------------|
| N° | Numéro séquentiel |
| Livre | Nom du livre biblique |
| Chapitre | Numéro du chapitre |
| Verset | Numéro du verset |
| Référence | Ex : "Genèse 1:1" |
| **Texte Bassa** | Texte original scraped depuis JW.org |
| **Traduction Française** | Traduction du contributeur |
| Traducteur | Prénom du traducteur |
| Date | Horodatage de la traduction |
| URL | Lien vers la source JW.org |

Le fichier est mis à jour **en temps réel** à chaque validation.
Téléchargeable depuis l'interface via le bouton ⬇ ou `/telecharger`.

---

## Source du texte Bassa

Le texte Bassa est scraped en direct depuis :
`https://wol.jw.org/bas/wol/b/r181/lp-bs/nwt/{livre}/{chapitre}`

Traduction du Monde Nouveau en Bassa'a — publiée le 1er octobre 2022.

---

## Personnalisation

Pour modifier la **clé secrète** Flask (avant hébergement public) :
```python
# Dans app.py, ligne ~15
app.secret_key = "CHANGEZ_CETTE_CLÉ_MAINTENANT"
```

Pour **démarrer à un autre livre** que la Genèse :
```python
# Dans get_prochain_chapitre_libre(), modifier la boucle for
for livre in range(40, 67):  # Commencer par le Nouveau Testament
```
