# Bourse Scraper & Viewer

Projet Python pour scraper les données de `idbourse.com` et visualiser les fichiers Excel générés via une petite interface Flask.

## Structure

- `scraper/scraper.py` : script d'extraction (Playwright, pandas)
- `scraper/output/` : fichiers `.xlsx` générés (un par ticker) + `masi.xlsx`
- `scraper/app.py` : mini appli Flask pour parcourir et visualiser
- `scraper/templates/` : templates HTML (Bootstrap)

## Installation locale

```bash
cd scraper
python -m pip install -r requirements.txt
python -m playwright install chromium
```

## Exécution

- Lancer le scraper:

```bash
python scraper.py
```

- Lancer l'app Flask:

```bash
python app.py
```

Puis ouvrir `http://127.0.0.1:5000`.

## Déploiement (Render)

- Ajouter `gunicorn` à `scraper/requirements.txt`
- Start command: `gunicorn app:app --chdir scraper --bind 0.0.0.0:$PORT`

## Licence

MIT
