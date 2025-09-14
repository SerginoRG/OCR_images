import cv2
import pytesseract
from docx import Document
import os
import glob

# Spécifier le chemin vers Tesseract
pytesseract.pytesseract.tesseract_cmd = r"C:\\Users\\sergino\\AppData\\Local\\Programs\\Tesseract-OCR\\tesseract.exe"

def process_single_image(image_path):
    """Traite une seule image et retourne le texte extrait"""
    print(f"Traitement de : {image_path}")
    
    # Charger l'image
    img = cv2.imread(image_path)
    if img is None:
        print(f"Erreur : Impossible de charger l'image {image_path}")
        return ""
    
    # Convertir en niveaux de gris
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    
    # Extraire le texte
    text = pytesseract.image_to_string(gray, lang="eng")  # ou "fra" pour français
    
    return text

def process_multiple_images(image_paths):
    """Traite plusieurs images dans l'ordre et crée un document Word"""
    
    # Créer un nouveau document Word
    doc = Document()
    
    # Ajouter le titre principal
    doc.add_heading('Texte extrait de plusieurs images', level=0)
    
    all_text = ""  # Pour stocker tout le texte
    
    # Traiter chaque image dans l'ordre
    for i, image_path in enumerate(image_paths, 1):
        print(f"\n=== Image {i}/{len(image_paths)} ===")
        
        # Extraire le texte de l'image
        text = process_single_image(image_path)
        
        if text.strip():  # Si du texte a été trouvé
            print("Texte extrait :")
            print(text)
            
            # Ajouter une section pour cette image dans le document
            doc.add_heading(f'Image {i} : {os.path.basename(image_path)}', level=1)
            
            # Diviser le texte en paragraphes et les ajouter
            paragraphs = text.split('\n\n')  # Séparer par double saut de ligne
            for paragraph in paragraphs:
                if paragraph.strip():  # Ignorer les paragraphes vides
                    doc.add_paragraph(paragraph.strip())
            
            # Ajouter une ligne de séparation entre les images (sauf pour la dernière)
            if i < len(image_paths):
                doc.add_paragraph("─" * 50)
            
            # Ajouter au texte total
            all_text += f"\n=== Image {i} : {os.path.basename(image_path)} ===\n"
            all_text += text + "\n"
        else:
            print("Aucun texte détecté dans cette image")
            doc.add_heading(f'Image {i} : {os.path.basename(image_path)}', level=1)
            doc.add_paragraph("Aucun texte détecté dans cette image")
    
    return doc, all_text

# MÉTHODE 1 : Liste manuelle d'images
print("=== MÉTHODE 1 : Liste d'images spécifiques ===")
image_list = [
    "gasy.jpg",
    "image2.jpg", 
    "image3.png",
    # Ajoutez vos images ici
]

# Filtrer les images qui existent réellement
existing_images = [img for img in image_list if os.path.exists(img)]

if existing_images:
    doc, combined_text = process_multiple_images(existing_images)
    
    # Sauvegarder le document
    output_filename = "resultat_multiple_images.docx"
    doc.save(output_filename)
    
    print(f"\nDocument Word créé : {output_filename}")
    print(f"Chemin complet : {os.path.abspath(output_filename)}")
    print(f"Nombre d'images traitées : {len(existing_images)}")
else:
    print("Aucune image trouvée dans la liste spécifiée")

print("\n" + "="*60)

# MÉTHODE 2 : Traitement automatique de toutes les images d'un dossier
print("=== MÉTHODE 2 : Toutes les images du dossier courant ===")

# Extensions d'images supportées
image_extensions = ['*.jpg', '*.jpeg', '*.png', '*.bmp', '*.tiff', '*.tif']

# Trouver toutes les images dans le dossier courant
all_images = []
for extension in image_extensions:
    all_images.extend(glob.glob(extension))
    all_images.extend(glob.glob(extension.upper()))  # Versions majuscules

# Trier les images par nom pour un ordre cohérent
all_images = sorted(list(set(all_images)))

if all_images:
    print(f"Images trouvées : {all_images}")
    
    doc2, combined_text2 = process_multiple_images(all_images)
    
    # Sauvegarder le document
    output_filename2 = "resultat_toutes_images.docx"
    doc2.save(output_filename2)
    
    print(f"\nDocument Word créé : {output_filename2}")
    print(f"Chemin complet : {os.path.abspath(output_filename2)}")
    print(f"Nombre d'images traitées : {len(all_images)}")
else:
    print("Aucune image trouvée dans le dossier courant")

print("\n" + "="*60)

# MÉTHODE 3 : Dossier spécifique
print("=== MÉTHODE 3 : Images d'un dossier spécifique ===")

def process_folder_images(folder_path):
    """Traite toutes les images d'un dossier spécifique"""
    if not os.path.exists(folder_path):
        print(f"Le dossier {folder_path} n'existe pas")
        return
    
    # Trouver toutes les images dans le dossier
    folder_images = []
    for extension in image_extensions:
        folder_images.extend(glob.glob(os.path.join(folder_path, extension)))
        folder_images.extend(glob.glob(os.path.join(folder_path, extension.upper())))
    
    # Trier par nom
    folder_images = sorted(list(set(folder_images)))
    
    if folder_images:
        print(f"Images trouvées dans {folder_path} : {[os.path.basename(img) for img in folder_images]}")
        
        doc3, combined_text3 = process_multiple_images(folder_images)
        
        # Nom de fichier basé sur le dossier
        folder_name = os.path.basename(folder_path) or "racine"
        output_filename3 = f"resultat_dossier_{folder_name}.docx"
        doc3.save(output_filename3)
        
        print(f"\nDocument Word créé : {output_filename3}")
        print(f"Chemin complet : {os.path.abspath(output_filename3)}")
        print(f"Nombre d'images traitées : {len(folder_images)}")
    else:
        print(f"Aucune image trouvée dans le dossier {folder_path}")

# Exemple : traiter les images du dossier "images" (décommentez si nécessaire)
# process_folder_images("images")

# MÉTHODE 4 : Version simplifiée pour usage rapide
def quick_process_images(*image_names):
    """Version rapide : passez simplement les noms d'images en paramètres"""
    existing = [img for img in image_names if os.path.exists(img)]
    if existing:
        doc, text = process_multiple_images(existing)
        output = f"ocr_resultat_{len(existing)}_images.docx"
        doc.save(output)
        print(f"\nFichier créé : {output}")
        return output
    else:
        print("Aucune des images spécifiées n'existe")
        return None

# Exemple d'utilisation rapide (décommentez et modifiez selon vos besoins) :
# quick_process_images("gasy.jpg", "page1.png", "page2.jpg")