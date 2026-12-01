"""Fonctions du livre pour résumer les relevés de prix."""
from openpyxl import load_workbook


def ecart_en_centimes(avant, apres, decimales=1):
    """Renvoie l'écart entre deux prix, en centimes."""
    return round((apres - avant) * 100, decimales)


def resumer_classeur(chemin):
    """Renvoie le prix moyen par (département, carburant)."""
    classeur = load_workbook(chemin)
    sommes = {}
    nombres = {}
    for departement in classeur.sheetnames:
        feuille = classeur[departement]
        lignes = feuille.iter_rows(min_row=2, values_only=True)
        for ligne in lignes:
            carburant = ligne[4]
            prix = ligne[5]
            cle = (departement, carburant)
            sommes[cle] = sommes.get(cle, 0) + prix
            nombres[cle] = nombres.get(cle, 0) + 1
    moyennes = {}
    for cle in nombres:
        moyennes[cle] = sommes[cle] / nombres[cle]
    return moyennes
