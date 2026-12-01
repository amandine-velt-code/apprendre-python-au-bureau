"""Prépare les fichiers de données du livre à partir de sources ouvertes.

Ce script est exécuté une seule fois, par l'auteur, avant l'écriture du
code du livre. Le code du livre, lui, ne fait aucun appel au réseau.

Sources (seules données téléchargées) :
  S1  archive annuelle 2025 des prix des carburants, publiée par les
      ministères économiques et financiers (prix-carburants.gouv.fr) :
      https://donnees.roulez-eco.fr/opendata/annee/2025
  S3  jours fériés en France, publiés par Etalab (data.gouv.fr) :
      https://etalab.github.io/jours-feries-france-data/csv/

Utilisation, depuis le dossier livre-code/ ou ailleurs :
  python preparation/preparer_donnees.py
  python preparation/preparer_donnees.py --archive chemin/archive.zip

Même archive en entrée, mêmes fichiers en sortie : aucun hasard, tri
fixe, dates de fabrication des fichiers figées.
"""
import argparse
import csv
import datetime as dt
import io
import json
import pathlib
import shutil
import urllib.request
import xml.etree.ElementTree as ET
import zipfile

import openpyxl
from fpdf import FPDF

ICI = pathlib.Path(__file__).resolve().parent
CODE = ICI.parent
DONNEES = CODE / "donnees"
BRUT = CODE / "brut"          # ignoré par git : archive de 32 Mo

ANNEE = 2025
URL_ARCHIVE = f"https://donnees.roulez-eco.fr/opendata/annee/{ANNEE}"
URL_FERIES = "https://etalab.github.io/jours-feries-france-data/csv/"
FERIES = ["jours_feries_metropole.csv", "jours_feries_alsace-moselle.csv"]

# Départements du fil rouge : code -> nom de l'onglet (ordre des onglets)
FIL_ROUGE = {"67": "Bas-Rhin", "68": "Haut-Rhin",
             "69": "Rhône", "48": "Lozère"}
EXERCICES = {"57": "Moselle"}
TOUS = {**FIL_ROUGE, **EXERCICES}

ENTETE = ["Date et heure", "Station", "Code postal", "Ville",
          "Carburant", "Prix (€/L)"]
# Date fixe pour les propriétés des classeurs et des PDF (reproductible)
DATE_FIXE = dt.datetime(2026, 1, 5, 12, 0, 0)


# --- Téléchargement ------------------------------------------------------

def telecharger(url, destination):
    """Télécharge url ; renvoie l'en-tête last-modified du serveur."""
    requete = urllib.request.Request(
        url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(requete, timeout=120) as reponse:
        modifie = reponse.headers.get("last-modified", "inconnu")
        destination.write_bytes(reponse.read())
    return modifie


def obtenir_sources(archive):
    """Renvoie (chemin de l'archive, informations de provenance)."""
    BRUT.mkdir(exist_ok=True)
    fiche = BRUT / "telechargement.json"
    if archive:
        infos = json.loads(fiche.read_text()) if fiche.exists() else {}
        return pathlib.Path(archive), infos
    chemin = BRUT / f"PrixCarburants_annuel_{ANNEE}.zip"
    infos = {"url": URL_ARCHIVE,
             "telecharge_le": dt.date.today().isoformat()}
    infos["last_modified"] = telecharger(URL_ARCHIVE, chemin)
    for nom in FERIES:
        infos[nom] = telecharger(URL_FERIES + nom, DONNEES / nom)
    fiche.write_text(json.dumps(infos, indent=2, ensure_ascii=False))
    print("Téléchargement :", json.dumps(infos, ensure_ascii=False))
    return chemin, infos


# --- Lecture du XML ------------------------------------------------------

def coordonnee(texte):
    """Latitude ou longitude en degrés (la source les donne en 1e-5
    degré) ; None si absente ou hors de la France métropolitaine."""
    try:
        degres = float(texte) / 100000
    except (TypeError, ValueError):
        return None
    return degres if -6 <= degres <= 52 else None


def lire_archive(chemin):
    """Lit le XML (un seul fichier dans le zip) station par station.

    Renvoie (stations, releves) pour les départements retenus :
      stations : {id: dict(adresse, ville, cp, ...)}
      releves  : liste de (date, id, cp, ville, carburant, prix)
    Le département est tiré des deux premiers chiffres du code postal.
    """
    stations, releves = {}, []
    with zipfile.ZipFile(chemin) as zf:
        nom = zf.namelist()[0]
        with zf.open(nom) as flux:
            for _, el in ET.iterparse(flux):
                if el.tag != "pdv":
                    continue
                cp = el.get("cp", "")
                if cp[:2] in TOUS:
                    ville = (el.findtext("ville") or "").strip()
                    ident = int(el.get("id"))
                    stations[ident] = {
                        "departement": cp[:2],
                        "adresse": (el.findtext("adresse") or "").strip(),
                        "ville": ville,
                        "cp": cp,
                        "type": ("autoroute" if el.get("pop") == "A"
                                 else "route"),
                        "latitude": coordonnee(el.get("latitude")),
                        "longitude": coordonnee(el.get("longitude")),
                        "services": " | ".join(
                            s.text.strip() for s in
                            el.findall("services/service") if s.text),
                    }
                    for p in el.findall("prix"):
                        if p.get("maj") is None:    # balises <prix/> vides
                            continue
                        releves.append((
                            dt.datetime.fromisoformat(p.get("maj")),
                            ident, cp, ville, p.get("nom"),
                            float(p.get("valeur"))))
                el.clear()
    return stations, releves


# --- Écriture des fichiers -----------------------------------------------

def enregistrer(classeur, chemin):
    """Enregistre un classeur avec des dates de fabrication figées."""
    classeur.properties.created = DATE_FIXE
    classeur.properties.modified = DATE_FIXE
    classeur.properties.creator = "Préparation des données du livre"
    tampon = io.BytesIO()
    classeur.save(tampon)
    chemin.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(tampon) as src, \
            zipfile.ZipFile(chemin, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            neuf = zipfile.ZipInfo(info.filename, DATE_FIXE.timetuple()[:6])
            neuf.compress_type = zipfile.ZIP_DEFLATED
            dst.writestr(neuf, src.read(info.filename))


def classeur_mensuel(lignes, onglets):
    """Un onglet par département ; lignes triées par date puis station."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for code, nom in onglets.items():
        ws = wb.create_sheet(nom)
        ws.append(ENTETE)
        for r in sorted((r for r in lignes if r[2][:2] == code),
                        key=lambda r: (r[0], r[1], r[4])):
            ws.append([r[0], r[1], r[2], r[3], r[4], r[5]])
        ws.column_dimensions["A"].width = 18
        ws.column_dimensions["D"].width = 28
        for cellule in ws["A"][1:]:
            cellule.number_format = "dd/mm/yyyy hh:mm"
    return wb


def ecrire_releves(releves):
    stats = {}
    for mois in range(1, 13):
        lignes = [r for r in releves
                  if r[0].year == ANNEE and r[0].month == mois]
        wb = classeur_mensuel(lignes, FIL_ROUGE)
        enregistrer(wb, DONNEES / "releves" / f"prix_{ANNEE}-{mois:02d}.xlsx")
        wb = classeur_mensuel(lignes, EXERCICES)
        enregistrer(wb, DONNEES / "exercices" / "moselle" /
                    f"prix_moselle_{ANNEE}-{mois:02d}.xlsx")
        stats[mois] = {c: sum(1 for r in lignes if r[2][:2] == c)
                       for c in TOUS}
    return stats


NOMS_MOIS = ["janvier", "février", "mars", "avril", "mai", "juin",
             "juillet", "août", "septembre", "octobre", "novembre",
             "décembre"]


def nom_desordonne(mois):
    """Noms fabriqués, du genre de ceux qu'on trouve sur un partage."""
    modeles = [
        "releve_{m}_{a}.xlsx",
        "Prix carburants {M} {a}.xlsx",
        "PRIX_{a}{n:02d}_v2.xlsx",
        "carburants {n:02d}-{a}.xlsx",
        "relevé {m} (final).xlsx",
        "{a}_{n:02d}_prix.xlsx",
        "Copie de prix {m}.xlsx",
        "prix-{m4}-{a}.xlsx",
        "Relevé {M} {a}.xlsx",
        "prix_{n:02d}_{a}_ok.xlsx",
        "relevé nov {a} FINAL.xlsx",
        "dec{a}.xlsx",
    ]
    nom = NOMS_MOIS[mois - 1]
    return modeles[mois - 1].format(
        m=nom, m4=nom[:4], M=nom.capitalize(), a=ANNEE, n=mois)


def ecrire_recus():
    """Copies désordonnées pour le chapitre 6 : noms, doublons, un PDF."""
    dossier = DONNEES / "recus"
    if dossier.exists():
        shutil.rmtree(dossier)
    dossier.mkdir(parents=True)
    for mois in range(1, 13):
        source = DONNEES / "releves" / f"prix_{ANNEE}-{mois:02d}.xlsx"
        shutil.copyfile(source, dossier / nom_desordonne(mois))
    # Deux doublons (copies identiques sous un autre nom)
    for mois, nom in [(3, "relevé mars - Copie.xlsx"),
                      (9, "Prix carburants Septembre 2025 (1).xlsx")]:
        source = DONNEES / "releves" / f"prix_{ANNEE}-{mois:02d}.xlsx"
        shutil.copyfile(source, dossier / nom)
    # Un PDF égaré : une courte note, sans rapport avec les relevés
    pdf = FPDF()
    pdf.set_creation_date(DATE_FIXE)
    pdf.add_page()
    pdf.set_font("Helvetica", size=12)
    pdf.multi_cell(0, 8, "Note de service - réservation des véhicules\n\n"
                   "Les véhicules se réservent au secrétariat, "
                   "au moins deux jours à l'avance.\n"
                   "(Document fictif, fabriqué pour le livre.)")
    pdf.output(str(dossier / "scan_note_service.pdf"))


def virgule(nombre):
    if nombre is None:
        return ""
    return f"{nombre:.5f}".replace(".", ",")


def ecrire_stations(stations):
    """CSV « à la française » : ; comme séparateur, virgule décimale,
    Windows-1252. Ni nom ni marque de station (absents de la source)."""
    chemin = DONNEES / "stations_2025.csv"
    colonnes = ["Station", "Département", "Adresse", "Code postal",
                "Ville", "Type de route", "Latitude", "Longitude",
                "Services"]
    with open(chemin, "w", encoding="cp1252", newline="",
              errors="replace") as f:
        w = csv.writer(f, delimiter=";", lineterminator="\r\n")
        w.writerow(colonnes)
        for ident in sorted(stations):
            s = stations[ident]
            w.writerow([ident, s["departement"], s["adresse"], s["cp"],
                        s["ville"], s["type"],
                        virgule(s["latitude"]), virgule(s["longitude"]),
                        s["services"]])


def main():
    parseur = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    parseur.add_argument("--archive", help="archive zip déjà téléchargée")
    args = parseur.parse_args()
    DONNEES.mkdir(exist_ok=True)
    archive, infos = obtenir_sources(args.archive)
    stations, releves = lire_archive(archive)
    hors = sum(1 for r in releves if r[0].year != ANNEE)
    print(f"{len(stations)} stations, {len(releves)} relevés lus "
          f"({hors} hors {ANNEE}, écartés)")
    stats = ecrire_releves(releves)
    ecrire_recus()
    ecrire_stations(stations)
    print("Relevés par mois et département :")
    for mois, par in stats.items():
        print(f"  {mois:02d}", par)
    par_dep = {c: sum(1 for s in stations.values()
                      if s["departement"] == c) for c in TOUS}
    print("Stations par département :", par_dep)


if __name__ == "__main__":
    main()
