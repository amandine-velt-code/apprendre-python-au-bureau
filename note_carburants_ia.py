# =====================================================================
#  Note mensuelle sur les prix des carburants
# ---------------------------------------------------------------------
#  Pour chaque département (onglet du classeur) et chaque carburant :
#    - nombre de relevés
#    - nombre de stations différentes
#    - prix moyen, prix le plus bas, prix le plus haut
#    - date du dernier relevé
#
#  Entrée  : donnees/releves/prix_AAAA-MM.xlsx  (lu seulement, jamais modifié)
#  Sortie  : sorties/note_carburants_AAAA-MM.csv (prêt pour Excel en français)
# =====================================================================

# ---------------------------------------------------------------------
# 1. LE SEUL RÉGLAGE À CHANGER : le mois à traiter, au format "AAAA-MM"
# ---------------------------------------------------------------------
MOIS = "2025-03"


# ---------------------------------------------------------------------
# 2. Les modules utilisés
# ---------------------------------------------------------------------
import csv                        # pour écrire le fichier CSV
from datetime import datetime     # pour reconnaître les dates lues par openpyxl
from pathlib import Path          # pour manipuler les chemins de fichiers

from openpyxl import load_workbook


# ---------------------------------------------------------------------
# 3. Paramètres fixes
# ---------------------------------------------------------------------
DOSSIER_RELEVES = Path("donnees") / "releves"
DOSSIER_SORTIES = Path("sorties")

# Ordre d'affichage des carburants dans la note.
# Un carburant inattendu ne sera pas perdu : il sera ajouté à la fin.
ORDRE_CARBURANTS = ["Gazole", "E10", "SP98", "SP95", "E85", "GPLc"]


# ---------------------------------------------------------------------
# 4. Petites fonctions de mise en forme pour Excel en français
# ---------------------------------------------------------------------
def prix_fr(valeur):
    """Transforme 1.8594 en "1,859" (3 décimales, virgule décimale)."""
    return f"{valeur:.3f}".replace(".", ",")


def date_fr(moment):
    """Transforme un datetime en "JJ/MM/AAAA"."""
    return moment.strftime("%d/%m/%Y")


# ---------------------------------------------------------------------
# 5. Vérifications avant de commencer
# ---------------------------------------------------------------------
# On vérifie que MOIS a bien la forme "AAAA-MM" (par exemple "2025-03").
try:
    annee_mois = datetime.strptime(MOIS, "%Y-%m")
except ValueError:
    raise ValueError(f'MOIS doit être au format "AAAA-MM", par exemple "2025-03" (reçu : "{MOIS}")')

fichier_entree = DOSSIER_RELEVES / f"prix_{MOIS}.xlsx"
if not fichier_entree.exists():
    raise FileNotFoundError(
        f"Classeur introuvable : {fichier_entree.resolve()}\n"
        "Vérifiez MOIS et que JupyterLab est bien ouvert dans le dossier "
        "qui contient donnees/ et sorties/."
    )

DOSSIER_SORTIES.mkdir(exist_ok=True)   # crée sorties/ s'il n'existe pas encore
fichier_sortie = DOSSIER_SORTIES / f"note_carburants_{MOIS}.csv"


# ---------------------------------------------------------------------
# 6. Lecture du classeur et accumulation des chiffres
# ---------------------------------------------------------------------
# On range les chiffres dans un dictionnaire :
#   stats[(departement, carburant)] = {"prix": [...], "stations": {...}, "dernier": datetime}
#   - "prix"     : liste de tous les prix relevés (pour moyenne, min, max)
#   - "stations" : ensemble (set) des identifiants : un set ne garde
#                  chaque valeur qu'une fois, donc len() = nb de stations
#   - "dernier"  : le relevé le plus récent vu jusqu'ici
stats = {}

# Compteurs des lignes écartées, pour les signaler à la fin.
lignes_vides = 0
lignes_ecartees = []        # (onglet, numéro de ligne, raison)

# read_only=True : ouverture en lecture seule, plus rapide et sans risque
#                  pour le fichier (on ne l'enregistre jamais de toute façon).
# data_only=True : on récupère les valeurs, pas les formules éventuelles.
classeur = load_workbook(fichier_entree, read_only=True, data_only=True)
departements = classeur.sheetnames       # un onglet = un département

try:
    for departement in departements:
        onglet = classeur[departement]

        # min_row=2 : on saute la ligne 1 (les en-têtes).
        # values_only=True : on obtient directement les valeurs des cellules.
        # enumerate(..., start=2) : numéro de ligne Excel, utile pour les messages.
        for num_ligne, ligne in enumerate(
            onglet.iter_rows(min_row=2, max_col=6, values_only=True), start=2
        ):
            # Une ligne peut être plus courte que 6 colonnes : on complète avec None.
            ligne = list(ligne) + [None] * (6 - len(ligne))
            date_heure, station, code_postal, ville, carburant, prix = ligne[:6]

            # Ligne entièrement vide (fréquent en fin d'onglet) : on l'ignore.
            if all(valeur is None for valeur in ligne[:6]):
                lignes_vides += 1
                continue

            # --- Contrôles de cohérence : on écarte les lignes inutilisables ---
            if not isinstance(date_heure, datetime):
                lignes_ecartees.append((departement, num_ligne, "date absente ou illisible"))
                continue
            if (date_heure.year, date_heure.month) != (annee_mois.year, annee_mois.month):
                lignes_ecartees.append((departement, num_ligne, f"relevé hors du mois {MOIS}"))
                continue
            if station is None:
                lignes_ecartees.append((departement, num_ligne, "station absente"))
                continue
            if not isinstance(carburant, str) or not carburant.strip():
                lignes_ecartees.append((departement, num_ligne, "carburant absent"))
                continue
            # Le prix doit être un nombre (float, ou int pour un prix rond comme 2).
            # isinstance(True, int) vaut True en Python, d'où l'exclusion de bool.
            if isinstance(prix, bool) or not isinstance(prix, (int, float)) or prix <= 0:
                lignes_ecartees.append((departement, num_ligne, "prix absent ou non numérique"))
                continue

            carburant = carburant.strip()     # enlève d'éventuels espaces parasites
            cle = (departement, carburant)

            # Première fois qu'on voit ce couple : on crée sa "fiche".
            if cle not in stats:
                stats[cle] = {"prix": [], "stations": set(), "dernier": date_heure}

            fiche = stats[cle]
            fiche["prix"].append(float(prix))     # float() : 2 devient 2.0
            fiche["stations"].add(station)
            if date_heure > fiche["dernier"]:
                fiche["dernier"] = date_heure
finally:
    # finally : le classeur est refermé même si une erreur survient au-dessus
    # (en lecture seule, openpyxl garde le fichier ouvert tant qu'on ne le ferme pas).
    classeur.close()


# ---------------------------------------------------------------------
# 7. Écriture du CSV
# ---------------------------------------------------------------------
# Choix pour Excel en français :
#   - delimiter=";" : Excel FR attend le point-virgule (la virgule sert aux décimales)
#   - encoding="utf-8-sig" : ajoute une marque invisible (BOM) qui dit à Excel
#     que le fichier est en UTF-8 -> les accents (Rhône, Lozère) restent lisibles
#   - newline="" : recommandé par le module csv, évite des lignes vides sous Windows
def rang_carburant(carburant):
    """Position du carburant dans ORDRE_CARBURANTS ; les inconnus passent à la fin."""
    if carburant in ORDRE_CARBURANTS:
        return ORDRE_CARBURANTS.index(carburant)
    return len(ORDRE_CARBURANTS)


en_tetes = [
    "Département", "Carburant", "Nombre de relevés", "Nombre de stations",
    "Prix moyen (€/L)", "Prix minimum (€/L)", "Prix maximum (€/L)", "Dernier relevé",
]

nb_lignes_ecrites = 0
with open(fichier_sortie, "w", encoding="utf-8-sig", newline="") as f:
    ecrivain = csv.writer(f, delimiter=";")
    ecrivain.writerow(en_tetes)

    # On suit l'ordre des onglets du classeur, puis l'ordre des carburants.
    for departement in departements:
        carburants = [c for (d, c) in stats if d == departement]
        carburants.sort(key=lambda c: (rang_carburant(c), c))

        for carburant in carburants:
            fiche = stats[(departement, carburant)]
            liste_prix = fiche["prix"]
            ecrivain.writerow([
                departement,
                carburant,
                len(liste_prix),                           # nombre de relevés
                len(fiche["stations"]),                    # nombre de stations
                prix_fr(sum(liste_prix) / len(liste_prix)),  # moyenne
                prix_fr(min(liste_prix)),
                prix_fr(max(liste_prix)),
                date_fr(fiche["dernier"]),
            ])
            nb_lignes_ecrites += 1


# ---------------------------------------------------------------------
# 8. Compte rendu
# ---------------------------------------------------------------------
print(f"Classeur lu     : {fichier_entree}")
print(f"Onglets         : {', '.join(departements)}")
print(f"Note écrite     : {fichier_sortie}  ({nb_lignes_ecrites} lignes)")
if lignes_vides:
    print(f"Lignes vides ignorées : {lignes_vides}")
if lignes_ecartees:
    print(f"\nAttention : {len(lignes_ecartees)} ligne(s) écartée(s) :")
    for departement, num_ligne, raison in lignes_ecartees[:20]:
        print(f"  - {departement}, ligne {num_ligne} : {raison}")
    if len(lignes_ecartees) > 20:
        print(f"  ... et {len(lignes_ecartees) - 20} autre(s)")
