import cv2
import pytesseract
from docx import Document
import os
from docx.shared import Inches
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

# Ajouter un titre
doc.add_heading('Résultat OCR', 0)

# Ajouter l'image source (optionnel)
doc.add_heading('Image source :', level=1)
doc.add_picture("gasy.jpg", width=Inches(4))

# Ajouter le texte extrait
doc.add_heading('Texte extrait :', level=1)

# Diviser le texte en paragraphes et les ajouter
paragraphs = text.split('\n\n')  # Séparer par double saut de ligne
for paragraph in paragraphs:
    if paragraph.strip():  # Ignorer les paragraphes vides
        doc.add_paragraph(paragraph.strip())

# Sauvegarder le document
output_filename = "resultat_ocr.docx"
doc.save(output_filename)

print(f"\nDocument Word créé : {output_filename}")
print(f"Chemin complet : {os.path.abspath(output_filename)}")

# Alternative : Ajouter des options de formatage
def create_formatted_word_doc(image_path, output_path="resultat_ocr_formaté.docx"):
    """Version avec plus d'options de formatage"""
    
    # OCR
    img = cv2.imread(image_path)
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    text = pytesseract.image_to_string(gray, lang="eng")
    
    # Créer le document
    doc = Document()
    
    # Style du titre principal
    title = doc.add_heading('Extraction OCR - Document Numérisé', 0)
    
    # Informations sur le fichier
    doc.add_heading('Informations', level=1)
    info_table = doc.add_table(rows=2, cols=2)
    info_table.style = 'Table Grid'
    
    # Remplir le tableau d'informations
    info_table.cell(0, 0).text = 'Fichier source'
    info_table.cell(0, 1).text = os.path.basename(image_path)
    info_table.cell(1, 0).text = 'Date d\'extraction'
    info_table.cell(1, 1).text = pytesseract.get_tesseract_version()
    
    # Ajouter l'image
    doc.add_heading('Image originale', level=1)
    doc.add_picture(image_path, width=Inches(5))
    
    # Ajouter le texte avec formatage
    doc.add_heading('Contenu extrait', level=1)
    
    # Nettoyer et formater le texte
    lines = text.split('\n')
    current_paragraph = ""
    
    for line in lines:
        line = line.strip()
        if line:
            if current_paragraph:
                current_paragraph += " " + line
            else:
                current_paragraph = line
        else:
            if current_paragraph:
                doc.add_paragraph(current_paragraph)
                current_paragraph = ""
    
    # Ajouter le dernier paragraphe s'il existe
    if current_paragraph:
        doc.add_paragraph(current_paragraph)
    
    # Ajouter une note de bas de page
    doc.add_page_break()
    doc.add_heading('Notes', level=1)
    note = doc.add_paragraph()
    note.add_run('Ce document a été généré automatiquement par OCR. ').italic = True
    note.add_run('Veuillez vérifier l\'exactitude du contenu extrait.').italic = True
    
    # Sauvegarder
    doc.save(output_path)
    print(f"Document formaté créé : {output_path}")
    
    return text, output_path

# Utiliser la fonction formatée
if __name__ == "__main__":
    # Version simple
    print("=== Version simple ===")
    
    # Version formatée
    print("\n=== Version formatée ===")
    extracted_text, doc_path = create_formatted_word_doc("gasy.jpg")