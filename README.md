# 📘 Image To Book

Application de bureau en Python qui transforme un dossier d'images en livre numérique aux formats **PDF** et **ODT**.

## ✨ Fonctionnalités

- Interface graphique simple (Tkinter)
- Tri naturel des pages (`page_2` avant `page_10`)
- Prévisualisation des images
- Pages A4, orientation portrait ou paysage automatique
- Images en pleine page
- Barre de progression
- Export PDF et ODT, avec un nom daté (les anciens livres sont conservés)

**Formats acceptés :** JPG, JPEG, PNG, BMP, TIF, TIFF, WEBP

## 📋 Prérequis

- Python 3.9 ou plus récent, avec Tkinter
- [LibreOffice](https://www.libreoffice.org/download/)

## 🚀 Installation

```bash
git clone https://github.com/VOTRE-NOM/image-to-book.git
cd image-to-book
pip install pillow python-docx
```

## ▶️ Utilisation

```bash
python image_to_book.py
```

1. Cliquez sur **Parcourir...** et choisissez le dossier des images.
2. Vérifiez l'ordre des pages et l'aperçu.
3. Cliquez sur **CRÉER MON LIVRE ODT + PDF**.
4. Récupérez les fichiers dans le dossier `Output/`.

Nommez vos images avec des numéros (`page_01.png`, `page_02.png`, …) pour obtenir le bon ordre.

## ⚙️ Configuration

Au début de `image_to_book.py` :

| Valeur de `MODE_PAGE` | Résultat |
|---|---|
| `"etirer"` (défaut) | Page entière, rien n'est coupé, légère déformation possible |
| `"rogner"` | Page entière, sans déformation, les bords qui dépassent sont coupés |

Pour un résultat optimal, utilisez des images au format A4 (par exemple 2480 × 3508 pixels).

## 🤝 Contribution

Les suggestions et les *pull requests* sont les bienvenues.
