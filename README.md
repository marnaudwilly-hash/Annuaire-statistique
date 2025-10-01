from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

# Créer le document Word
doc = Document()

# Définir les styles de base
style = doc.styles['Normal']
font = style.font
font.name = 'Times New Roman'
font.size = Pt(12)

# Ajouter les informations institutionnelles en haut de page
header = doc.add_paragraph()
header.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
header.add_run("République [nom du pays]\n").bold = True
header.add_run("Ministère du Commerce\n").bold = True
header.add_run("Direction Générale des Études et de la Planification")

# Ajouter un espace
doc.add_paragraph("\n\n\n")

# Ajouter le titre principal centré
title = doc.add_paragraph()
title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
run = title.add_run("ANNUAIRE STATISTIQUE\n")
run.bold = True
run.font.size = Pt(26)

subtitle = title.add_run("DU MINISTÈRE DU COMMERCE")
subtitle.bold = True
subtitle.font.size = Pt(22)

# Ajouter un espace
doc.add_paragraph("\n\n")

# Ajouter les informations de publication
info = doc.add_paragraph()
info.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
info.add_run("Édition : 2025\n")
info.add_run("Lieu : [Ville]")

# Ajouter un espace
doc.add_paragraph("\n\n\n\n\n\n")

# Ajouter le pied de page
footer = doc.add_paragraph()
footer.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
footer.add_run("Ministère du Commerce\n")
footer.add_run("[Adresse ou site web]")

# Sauvegarder le document
doc.save("Page_de_garde_Annuaire_Statistique.docx")
