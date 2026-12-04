"""Rapport mensuel des prix des carburants (chapitre 15).

Dans le terminal, depuis le dossier python-au-bureau :
    python rapport_mensuel.py 2025-04
Sans mois, le script prend le mois précédent.
"""
import csv
import os
import shutil
import sys
from datetime import date, datetime, timedelta
from email import policy
from email.message import EmailMessage
from pathlib import Path

import matplotlib
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Cm
from fpdf import FPDF
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

# Réglages : ce que l'on change pour sa propre tâche
departements = ["Bas-Rhin", "Haut-Rhin", "Rhône", "Lozère"]
carburants = ["Gazole", "E10", "SP95", "SP98", "E85", "GPLc"]
bornes = {"Gazole": (1.20, 2.50), "E10": (1.20, 2.50),
          "SP95": (1.20, 2.50), "SP98": (1.20, 2.50),
          "E85": (0.50, 1.20), "GPLc": (0.50, 1.50)}
EXPEDITEUR = "service.administratif@example.com"
DESTINATAIRE = "direction@example.com"
SOURCE = ("Source : ministères économiques et financiers, "
          "prix-carburants.gouv.fr, archive annuelle 2025, "
          "Licence Ouverte (Etalab), dernière mise à jour le "
          "05/01/2026. Moyennes de tous les relevés du mois.")

colonnes = ["Date et heure", "Station", "Code postal", "Ville",
            "Carburant", "Prix (€/L)"]
entetes = colonnes + ["Département", "Mois"]
en_lettres = ["janvier", "février", "mars", "avril", "mai",
              "juin", "juillet", "août", "septembre",
              "octobre", "novembre", "décembre"]
noms_courts = ["janv.", "févr.", "mars", "avr.", "mai", "juin",
               "juil.", "août", "sept.", "oct.", "nov.", "déc."]
noms_des_jours = ["lundi", "mardi", "mercredi", "jeudi",
                  "vendredi", "samedi", "dimanche"]
le_departement = {"Bas-Rhin": "le Bas-Rhin",
                  "Haut-Rhin": "le Haut-Rhin",
                  "Rhône": "le Rhône", "Lozère": "la Lozère"}
le_carburant = {"Gazole": "le gazole", "E10": "l’E10"}
couleurs = ["#1F4468", "#B87A14", "#A3392B", "#5E9BC9"]


# Le journal d'exécution
def noter(message):
    """Affiche le message et l'ajoute au journal, avec l'heure."""
    print(message)
    heure = f"{datetime.now():%Y-%m-%d %H:%M:%S}"
    with open("sorties/journal_rapport.txt", "a",
              encoding="utf-8") as journal:
        journal.write(f"{heure} {message}\n")


def nom_du_mois(mois):
    """« avril 2025 » pour "2025-04"."""
    return en_lettres[int(mois[5:]) - 1] + " " + mois[:4]


# Étape 1 : lire et contrôler (chapitres 7 et 8)
def lire_releves(mois):
    """Lit les relevés de janvier au mois demandé."""
    mois_annee = []
    for numero in range(1, int(mois[5:]) + 1):
        mois_annee.append(f"{mois[:4]}-{numero:02d}")
    releves = []
    for un_mois in mois_annee:
        nom = f"prix_{un_mois}.xlsx"
        chemin = Path("donnees") / "releves" / nom
        classeur = load_workbook(chemin, read_only=True)
        for departement in classeur.sheetnames:
            feuille = classeur[departement]
            lignes = feuille.iter_rows(min_row=2,
                                       values_only=True)
            for ligne in lignes:
                releve = list(ligne) + [departement, un_mois]
                releves.append(releve)
        classeur.close()
    noter(f"Lire : de {mois_annee[0]} à {mois}, "
          f"{len(releves)} relevés")
    return releves, mois_annee


def compter_doublons(lignes):
    """Nombre de lignes dont la clé a déjà été vue."""
    vues = set()
    doublons = 0
    for ligne in lignes:
        cle = (ligne[1], ligne[0], ligne[4])
        if cle in vues:
            doublons = doublons + 1
        else:
            vues.add(cle)
    return doublons


def controler(releves, mois):
    """Arrête le script si les relevés posent problème."""
    du_mois = 0
    vides = 0
    illisibles = 0
    hors_bornes = []
    for releve in releves:
        if releve[7] == mois:
            du_mois = du_mois + 1
        for position in range(6):
            if releve[position] is None or releve[position] == "":
                vides = vides + 1
        prix = releve[5]
        if prix is None or prix == "":
            continue
        if type(prix) not in (int, float):
            illisibles = illisibles + 1
        elif releve[7] == mois and releve[4] in bornes:
            bas, haut = bornes[releve[4]]
            if prix < bas or prix > haut:
                hors_bornes.append(releve)
    doublons = compter_doublons(releves)
    noter(f"Contrôler : {du_mois} relevés du mois")
    noter(f"  vides : {vides}, illisibles : {illisibles}, "
          f"doublons : {doublons}, "
          f"hors bornes : {len(hors_bornes)}")
    if du_mois == 0 or vides + illisibles + doublons > 0:
        noter("Arrêt : relevés à regarder avant la note")
        sys.exit(1)
    return hors_bornes


# Étape 2 : ranger (chapitre 6)
def ranger(mois):
    """Prépare un dossier vide pour le mois, garde l'ancien."""
    dossier = Path("sorties") / f"rapport_{mois}"
    ancien = Path("sorties") / f"rapport_{mois}_precedent"
    if ancien.is_relative_to("sorties") and ancien.exists():
        shutil.rmtree(ancien)
    if dossier.exists():
        dossier.rename(ancien)
    dossier.mkdir(parents=True)
    noter(f"Ranger : dossier {dossier.as_posix()} prêt")
    return dossier


# Étape 3 : consolider (chapitres 7 et 11)
def consolider(releves, mois_annee, dossier):
    """Écrit le classeur de l'année et calcule les moyennes."""
    recap = Workbook(write_only=True)
    feuille_recap = recap.create_sheet("Relevés")
    feuille_recap.append(entetes)
    sommes = {}
    nombres = {}
    for releve in releves:
        feuille_recap.append(releve)
        cle = (releve[7], releve[6], releve[4])
        sommes[cle] = sommes.get(cle, 0) + releve[5]
        nombres[cle] = nombres.get(cle, 0) + 1
    nom = f"releves_{mois_annee[0][:4]}_cumul.xlsx"
    recap.save(dossier / nom)
    moyennes = {}
    for un_mois in mois_annee:
        moyennes[un_mois] = {}
    for cle in sommes:
        un_mois, departement, carburant = cle
        moyenne = sommes[cle] / nombres[cle]
        moyennes[un_mois][(departement, carburant)] = moyenne
    noter(f"Consolider : {len(releves)} relevés écrits")
    return moyennes


# Étape 4 : synthèse (chapitre 11)
def mettre_en_forme(feuille, colonnes_euros):
    police = Font(bold=True, color="FFFFFF")
    fond = PatternFill("solid", fgColor="1F4468")
    for cellule in feuille[1]:
        cellule.font = police
        cellule.fill = fond
        cellule.alignment = Alignment(horizontal="center")
        lettre = cellule.column_letter
        feuille.column_dimensions[lettre].width = 16
    for ligne in feuille.iter_rows(min_row=2):
        for cellule in ligne:
            if cellule.column_letter in colonnes_euros:
                cellule.number_format = '0.000 "€"'
            elif type(cellule.value) == datetime:
                cellule.number_format = "dd/mm/yyyy hh:mm"
    feuille.freeze_panes = "A2"


def synthese(mois, moyennes, hors_bornes, dossier):
    """Prix moyens du mois et anomalies, mis en forme."""
    classeur = Workbook()
    feuille = classeur.active
    feuille.title = "Synthèse"
    feuille.append(["Département"] + carburants)
    for departement in departements:
        ligne = [departement]
        for carburant in carburants:
            cle = (departement, carburant)
            ligne.append(moyennes[mois].get(cle))
        feuille.append(ligne)
    mettre_en_forme(feuille, ["B", "C", "D", "E", "F", "G"])
    anomalies = classeur.create_sheet("Anomalies")
    anomalies.append(entetes)
    for releve in hors_bornes:
        anomalies.append(releve)
    mettre_en_forme(anomalies, ["F"])
    chemin = dossier / f"synthese_{mois}.xlsx"
    classeur.save(chemin)
    noter(f"Synthèse : {chemin.name}")


# Étape 5 : graphiques (chapitres 12 et 13)
def avec_virgule(valeur, position):
    return f"{valeur:.3f}".replace(".", ",")


def tracer_graphiques(mois, moyennes, mois_annee, dossier):
    numero = mois_annee.index(mois)
    plt.style.use("style/livre.mplstyle")
    figure, cadre = plt.subplots()
    for departement in departements:
        valeurs = []
        for un_mois in mois_annee[:numero + 1]:
            cle = (departement, "Gazole")
            valeurs.append(moyennes[un_mois][cle])
        cadre.plot(noms_courts[:numero + 1], valeurs,
                   label=departement)
    cadre.set_title(f"Gazole : prix moyen par mois en {mois[:4]}")
    cadre.set_ylabel("Prix moyen (€/L)")
    cadre.yaxis.set_major_formatter(avec_virgule)
    cadre.legend(loc="lower left", ncols=2)
    courbe = dossier / f"gazole_courbe_{mois}.png"
    figure.savefig(courbe, dpi=300, facecolor="white")
    plt.close(figure)
    valeurs = []
    for departement in departements:
        valeurs.append(moyennes[mois][(departement, "Gazole")])
    figure, cadre = plt.subplots()
    cadre.bar(departements, valeurs, color=couleurs)
    cadre.set_title(f"Gazole : prix moyen en {nom_du_mois(mois)}")
    cadre.set_ylabel("Prix moyen (€/L)")
    cadre.yaxis.set_major_formatter(avec_virgule)
    barres = dossier / f"gazole_departements_{mois}.png"
    figure.savefig(barres, dpi=300, facecolor="white")
    plt.close(figure)
    noter("Graphiques : 2 images")
    return [courbe, barres]


# Étape 6 : la note en Word et en PDF (chapitre 13)
def euros(valeur, decimales=3):
    texte = f"{valeur:.{decimales}f}".replace(".", ",")
    return texte + " €"


def ecart_en_centimes(avant, apres, decimales=1):
    return round((apres - avant) * 100, decimales)


def evolution(avant, apres):
    ecart = ecart_en_centimes(avant, apres)
    if ecart == 0:
        return "n’a pas changé"
    texte = f"{abs(ecart):.1f}".replace(".", ",")
    sens = "augmenté"
    if ecart < 0:
        sens = "baissé"
    unite = "centimes"
    if abs(ecart) < 2:
        unite = "centime"
    return f"a {sens} de {texte} {unite}"


def phrases_du_mois(mois, moyennes, mois_annee):
    prix = moyennes[mois]
    numero = mois_annee.index(mois)
    gazole = {}
    for departement in departements:
        gazole[departement] = prix[(departement, "Gazole")]
    bas = min(gazole, key=gazole.get)
    haut = max(gazole, key=gazole.get)
    phrases = [
        f"En {nom_du_mois(mois)}, le gazole coûtait en "
        f"moyenne {euros(gazole['Bas-Rhin'])} le litre dans le "
        f"Bas-Rhin et {euros(gazole['Haut-Rhin'])} dans le "
        "Haut-Rhin.",
        "Un plein de 50 litres revenait à "
        f"{euros(gazole['Bas-Rhin'] * 50, 2)} dans le Bas-Rhin.",
        "Des quatre départements, le moins cher était "
        f"{le_departement[bas]}, le plus cher "
        f"{le_departement[haut]}, à {euros(gazole[haut])}.",
    ]
    if numero > 0:
        avant = moyennes[mois_annee[numero - 1]]
        for carburant in ["Gazole", "E10"]:
            cle = ("Bas-Rhin", carburant)
            mot = evolution(avant[cle], prix[cle])
            phrases.append(
                f"Dans le Bas-Rhin, {le_carburant[carburant]} "
                f"{mot} depuis {en_lettres[numero - 1]}, "
                f"à {euros(prix[cle])}.")
    return phrases


def tableau_du_mois(mois, moyennes):
    lignes = [["Département", "Gazole", "E10", "SP98"]]
    for departement in departements:
        ligne = [departement]
        for carburant in ["Gazole", "E10", "SP98"]:
            prix = moyennes[mois][(departement, carburant)]
            ligne.append(euros(prix))
        lignes.append(ligne)
    return lignes


def note_word(mois, phrases, tableau, images, dossier):
    document = Document()
    section = document.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    titre = f"Prix des carburants : {nom_du_mois(mois)}"
    document.add_heading(titre, level=0)
    for phrase in phrases:
        document.add_paragraph(phrase, style="List Bullet")
    for image in images:
        document.add_picture(str(image), width=Cm(14))
    grille = document.add_table(rows=0, cols=4)
    grille.style = "Table Grid"
    for ligne in tableau:
        cellules = grille.add_row().cells
        for colonne in range(4):
            cellules[colonne].text = ligne[colonne]
    document.add_paragraph(SOURCE, style="Caption")
    chemin = dossier / f"note_carburants_{mois}.docx"
    document.save(chemin)
    return chemin


def note_pdf(mois, phrases, tableau, images, dossier):
    pdf = FPDF()
    pdf.add_font("Jost", "", "polices/Jost-400.ttf")
    pdf.add_font("Jost", "B", "polices/Jost-600.ttf")
    pdf.add_page()
    pdf.set_font("Jost", "B", size=18)
    titre = f"Prix des carburants : {nom_du_mois(mois)}"
    pdf.cell(text=titre, new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Jost", size=11)
    for phrase in phrases:
        pdf.multi_cell(0, 6, "• " + phrase,
                       new_x="LMARGIN", new_y="NEXT")
    for image in images:
        pdf.image(image, x="C", w=140)
    with pdf.table() as grille:
        for ligne in tableau:
            rangee = grille.row()
            for texte in ligne:
                rangee.cell(texte)
    pdf.set_font("Jost", size=8)
    pdf.multi_cell(0, 4, SOURCE)
    chemin = dossier / f"note_carburants_{mois}.pdf"
    pdf.output(chemin)
    return chemin


# Le jour d'envoi (chapitre 10)
def lire_feries(nom_fichier):
    feries = {}
    chemin = Path("donnees") / nom_fichier
    with open(chemin, encoding="utf-8-sig",
              newline="") as fichier:
        for ligne in csv.DictReader(fichier):
            jour = date.fromisoformat(ligne["date"])
            feries[jour] = ligne["nom_jour_ferie"]
    return feries


def est_ouvre(jour, feries):
    return jour.weekday() < 5 and jour not in feries


def premier_jour_ouvre(annee, mois, feries):
    premier = date(annee, mois, 1)
    for decalage in range(10):
        jour = premier + timedelta(days=decalage)
        if est_ouvre(jour, feries):
            return jour


def jour_d_envoi(mois):
    """Premier jour ouvré du mois suivant, au siège alsacien."""
    annee, numero = int(mois[:4]), int(mois[5:])
    if numero == 12:
        annee, numero = annee + 1, 0
    feries = lire_feries("jours_feries_alsace-moselle.csv")
    jour = premier_jour_ouvre(annee, numero + 1, feries)
    return f"{noms_des_jours[jour.weekday()]} {jour:%d/%m/%Y}"


# Étape 7 : l'e-mail préparé, jamais envoyé
# exemple : mois vaut "2025-04", et phrases, les 5 d'avril
def preparer_email(mois, phrases, pdf, dossier):
    message = EmailMessage(policy=policy.SMTP)
    message["From"] = EXPEDITEUR  # "service.administratif@…"
    message["To"] = DESTINATAIRE  # "direction@example.com"
    # "Note carburants : avril 2025"
    message["Subject"] = f"Note carburants : {nom_du_mois(mois)}"
    # Outlook ouvre alors le fichier comme un brouillon à envoyer
    message["X-Unsent"] = "1"
    texte = "Bonjour,\n\nVoici les chiffres du mois :\n\n"
    for phrase in phrases:  # 1er tour : "En avril 2025, …"
        # texte finit alors par "- En avril 2025, …\n"
        texte = texte + "- " + phrase + "\n"
    texte = texte + "\nLa note complète est en pièce jointe.\n"
    message.set_content(texte, cte="base64")
    message.add_attachment(pdf.read_bytes(),
                           maintype="application",
                           subtype="pdf", filename=pdf.name)
    chemin = dossier / f"note_carburants_{mois}.eml"
    chemin.write_bytes(message.as_bytes())
    return chemin


# La chaîne complète
def rapport(mois):
    """Produit tous les fichiers du rapport d'un mois."""
    # exemple : mois vaut "2025-04"
    Path("sorties").mkdir(exist_ok=True)
    noter(f"Rapport du mois : {nom_du_mois(mois)}")
    # 105895 relevés, et ["2025-01", …, "2025-04"]
    releves, mois_annee = lire_releves(mois)
    hors_bornes = controler(releves, mois)  # 1 relevé, Huningue
    dossier = ranger(mois)  # le dossier rapport_2025-04, vide
    moyennes = consolider(releves, mois_annee, dossier)  # 4 mois
    synthese(mois, moyennes, hors_bornes, dossier)
    images = tracer_graphiques(mois, moyennes, mois_annee,
                               dossier)  # 2 images PNG
    phrases = phrases_du_mois(mois, moyennes, mois_annee)  # 5
    tableau = tableau_du_mois(mois, moyennes)  # 5 lignes
    note_word(mois, phrases, tableau, images, dossier)  # .docx
    pdf = note_pdf(mois, phrases, tableau, images, dossier)
    noter("Note : Word et PDF")
    preparer_email(mois, phrases, pdf, dossier)  # .eml
    noter(f"E-mail : prêt, à envoyer le {jour_d_envoi(mois)}")
    produits = sorted(dossier.glob("*"), key=str)  # 7 fichiers
    noter(f"Terminé : {len(produits)} fichiers dans "
          f"{dossier.as_posix()}")
    for fichier in produits:  # 1er : gazole_courbe_2025-04.png
        noter(f"  {fichier.name}")


# exemple : on a tapé python rapport_mensuel.py 2025-04
def mois_demande(arguments):  # ["rapport_mensuel.py", "2025-04"]
    """Le mois tapé après le nom du script, sinon le précédent."""
    if len(arguments) > 1:  # 2 > 1 : vrai, notre cas
        return arguments[1]  # "2025-04"
    # pas notre cas ; sans mois, lancé le 2 mai 2025 :
    premier = date.today().replace(day=1)  # 2025-05-01
    return f"{premier - timedelta(days=1):%Y-%m}"  # "2025-04"


def main():
    matplotlib.use("Agg")  # aucun graphique à l'écran
    os.chdir(Path(__file__).parent)  # le dossier du script
    Path("sorties").mkdir(exist_ok=True)
    mois = mois_demande(sys.argv)  # "2025-04"
    chemin = Path("donnees") / "releves" / f"prix_{mois}.xlsx"
    if not chemin.exists():  # le classeur existe : pas notre cas
        noter(f"Pas de classeur pour « {mois} » "
              "dans donnees/releves.")
        noter("Format attendu : AAAA-MM, par exemple 2025-04.")
        sys.exit(1)
    try:
        rapport(mois)  # "2025-04" : les sept étapes
    except Exception as erreur:  # aucune erreur : pas notre cas
        noter(f"Arrêt sur une erreur : {erreur}")
        raise


if __name__ == "__main__":
    main()
