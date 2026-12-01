# Prix moyen du gazole en Moselle pour un mois, dans un CSV.
# Script écrit pour l'exercice 14.1 : à relire avant usage.
import csv
from pathlib import Path
from openpyxl import load_workbook

MOIS = "2025-06"
dossier = Path("donnees") / "exercices" / "moselle"
fichier = dossier / "prix_moselle_2025-01.xlsx"
classeur = load_workbook(fichier)
prix_gazole = []
for ligne in classeur["Moselle"].iter_rows(min_row=2,
                                            values_only=True):
    if ligne[4] == "Gazole":
        prix_gazole.append(ligne[5])
moyenne = round(sum(prix_gazole) / len(prix_gazole), 3)
Path("sorties").mkdir(exist_ok=True)
sortie = Path("sorties") / f"gazole_moselle_{MOIS}.csv"
with open(sortie, "w", encoding="utf-8", newline="") as f:
    ecrivain = csv.writer(f, delimiter=";")
    ecrivain.writerow(["Mois", "Relevés", "Prix moyen"])
    ecrivain.writerow([MOIS, len(prix_gazole), moyenne])
print(MOIS, len(prix_gazole), "relevés, moyenne", moyenne)
