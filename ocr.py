import cv2
import pytesseract
from docx import Document
import os

# Spécifier le chemin vers Tesseract
pytesseract.pytesseract.tesseract_cmd = r"C:\\Users\\sergino\\AppData\\Local\\Programs\\Tesseract-OCR\\tesseract.exe"

# Charger l'image
img = cv2.imread("gasy.jpg")

# Convertir en niveaux de gris (meilleure précision OCR)
gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)

# Extraire le texte
text = pytesseract.image_to_string(gray, lang="eng")  # ou "fra" pour français

print("Texte extrait :")
print(text)

# Créer un nouveau document Word
doc = Document()

# Ajouter le titre "Texte extrait :"
doc.add_heading('Texte extrait :', level=1)

# Diviser le texte en paragraphes et les ajouter
paragraphs = text.split('\n\n')  # Séparer par double saut de ligne
for paragraph in paragraphs:
    if paragraph.strip():  # Ignorer les paragraphes vides
        doc.add_paragraph(paragraph.strip())

# Sauvegarder le document
output_filename = "resultat.docx"
doc.save(output_filename)

print(f"\nDocument Word créé : {output_filename}")
print(f"Chemin complet : {os.path.abspath(output_filename)}")