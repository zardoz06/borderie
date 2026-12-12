# Outils de génération du site

Le site (une seule page HTML continue) est généré à partir du PowerPoint
« La broderie perlée dans le Lunévillois et le Saintois » (Marc Gabriel, 2015).

## Contenu

- `build_site.py` — le générateur : lit le PPTX et produit `site/index.html` + `site/images/`
- `extract_texts.py` — extrait les paragraphes longs (>100 caractères) à réécrire (`to_rewrite.json`)
- `to_rewrite.json` — les paragraphes originaux, dans l'ordre exact du générateur
- `simplified_A/B/C/D.json` — les textes simplifiés pour les jeunes lecteurs (475 paragraphes)

## Utilisation en local

Prérequis : Python 3.9+, puis :

```
pip install python-pptx pillow
```

Générer le site (mettre le chemin vers votre fichier PPTX) :

```
python3 outils/build_site.py "chemin/vers/livret.pptx" site
```

Le site est écrit dans `site/` : ouvrez `site/index.html` dans un navigateur, rien d'autre à installer.

## Options utiles (dans `build_site.py`)

- `USE_SIMPLIFIED = True/False` — activer ou non les textes simplifiés (les 4 fichiers `simplified_*.json` doivent être dans le même dossier que le script)
- `EXCLUDE_PAGES = {1, 2, 3, 4, 6}` — pages du PowerPoint non affichées (blanches, page de titre, copyright, remerciements)
- `HOOKS` — les accroches affichées sous chaque titre de chapitre dans le sommaire

## Mettre à jour le site en ligne

GitHub Pages publie la branche `main` : après toute modification, il suffit de pousser.

```
git add -A
git commit -m "Description des changements"
git push origin main
```

Le site se reconstruit automatiquement : https://zardoz06.github.io/borderie/

## Regénérer les textes à réécrire

```
python3 outils/extract_texts.py "chemin/vers/livret.pptx"
```

(utile si vous modifiez le PowerPoint d'origine : `to_rewrite.json` est alors mis à jour)
