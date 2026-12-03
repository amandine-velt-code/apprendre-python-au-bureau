# Licences et provenance des données

Dernière préparation : 30/11/2026. Script : `preparation/preparer_donnees.py`
(télécharge les sources, produit tous les fichiers ci-dessous ; mêmes sources
en entrée, mêmes fichiers en sortie).

Dates : « mise à jour » = en-tête `last-modified` renvoyé par le serveur ;
« téléchargé » = date du téléchargement par le script.

| Fichier ou groupe | Source | Licence | Ce qu'elle permet | Mise à jour / téléchargé | Ce qui est fabriqué |
|---|---|---|---|---|---|
| `releves/prix_2025-01.xlsx` à `prix_2025-12.xlsx` | Ministères économiques et financiers, prix-carburants.gouv.fr, archive annuelle 2025 : https://donnees.roulez-eco.fr/opendata/annee/2025 | Licence Ouverte (Etalab) (la page de la source dit « Licence ouverte » ; son pied de page mentionne etalab-2.0 ; version non précisée par la page) | Réutilisation, redistribution et usage commercial, à condition de citer la source et la date de dernière mise à jour | mise à jour : 05/01/2026 (lundi 05 janvier 2026, 09:58:05 GMT) ; téléchargé : 30/11/2026 | Prix réels, non modifiés. Écartés par le script : 0 relevé daté hors 2025 sur 394 251 lus pour les cinq départements, et les 4 658 balises `<prix/>` vides de l'archive entière (sans date ni valeur, ce ne sont pas des relevés) ; aucun relevé réduit ni regroupé. Fabriqués : le découpage par mois, un onglet par département (Bas-Rhin 67, Haut-Rhin 68, Rhône 69, Lozère 48), le choix des colonnes. Le département est tiré des deux premiers chiffres du code postal ; non recoupé avec le flux instantané v2 (non téléchargé) |
| `exercices/moselle/prix_moselle_2025-01.xlsx` à `-12.xlsx` | idem | idem | idem | idem | Même préparation, département Moselle (57), un seul onglet |
| `recus/` (14 classeurs, dont deux paires identiques, et 1 PDF) | idem (copies des classeurs de `releves/`) | idem | idem | idem | **Fabriqué** : mêmes contenus que `releves/` sous des noms désordonnés ; deux paires de copies identiques : les deux fichiers de mars (`PRIX_202503_v2.xlsx`, `relevé mars - Copie.xlsx`) et les deux de septembre (`Prix carburants Septembre 2025 (1).xlsx`, `Relevé Septembre 2025.xlsx`), dont aucun n'est « le » doublon de l'autre ; `scan_note_service.pdf`, une note de service fictive sans rapport avec les relevés (le « PDF égaré ») |
| `stations_2025.csv` | idem (adresse, ville, code postal, type de route, coordonnées, services des stations des 5 départements) | idem | idem | idem | **Fabriqué** : format « à la française » (séparateur `;`, virgule décimale, Windows-1252, fins de ligne Windows), services regroupés dans une colonne séparés par « \| », département ajouté. Ni nom ni marque de station (absents de la source). Latitude vide pour 8 stations et longitude vide pour 7 d'entre elles (la station 69003006 a une longitude, mais pas de latitude) |
| `jours_feries_metropole.csv`, `jours_feries_alsace-moselle.csv` | Etalab, data.gouv.fr, « Jours fériés en France » : https://www.data.gouv.fr/datasets/jours-feries-en-france (fichiers de https://etalab.github.io/jours-feries-france-data/csv/) | Licence Ouverte 2.0 (Etalab) | Réutilisation, redistribution et usage commercial, avec mention de la source et de la date de dernière mise à jour | mise à jour : 13/10/2026 (20:12:58 GMT) ; téléchargé : 30/11/2026 | Rien : copies non modifiées |
| `formule_excel.xlsx` | L'autrice : classeur créé dans Microsoft Excel (en français) le 03/12/2026, onglet `Feuil1` : 1,899 en A1, 50 en B1, formule `=A1*B1` en C1, enregistré par Excel (résultat 94,95 enregistré avec la formule) | Licence MIT, comme le code du compagnon (`LICENSE`) | Réutilisation, modification et redistribution, usage commercial compris, en gardant la mention de licence | créé : 03/12/2026 | **Fabriqué** : trois cellules tapées à la main ; seul changement après Excel : le chemin du dossier d'enregistrement, retiré des propriétés du classeur ; le prix 1,899 € est celui du gazole à Reichstett, le 1er janvier 2025 (`releves/prix_2025-01.xlsx`) |

## Mention de la source à reprendre

- « Source : ministères économiques et financiers, prix-carburants.gouv.fr,
  archive annuelle 2025, Licence Ouverte (Etalab), dernière mise à jour le
  05/01/2026. »
- « Source : Etalab, data.gouv.fr, jours fériés en France, Licence Ouverte 2.0,
  dernière mise à jour le 13/10/2026. »

## Liste des fichiers couverts

Chaque fichier de `donnees/` figure ici, avec le groupe du tableau ci-dessus dont il relève.

- `exercices/moselle/` (archive des carburants 2025, Moselle) : `exercices/moselle/prix_moselle_2025-01.xlsx`, `exercices/moselle/prix_moselle_2025-02.xlsx`, `exercices/moselle/prix_moselle_2025-03.xlsx`, `exercices/moselle/prix_moselle_2025-04.xlsx`, `exercices/moselle/prix_moselle_2025-05.xlsx`, `exercices/moselle/prix_moselle_2025-06.xlsx`, `exercices/moselle/prix_moselle_2025-07.xlsx`, `exercices/moselle/prix_moselle_2025-08.xlsx`, `exercices/moselle/prix_moselle_2025-09.xlsx`, `exercices/moselle/prix_moselle_2025-10.xlsx`, `exercices/moselle/prix_moselle_2025-11.xlsx`, `exercices/moselle/prix_moselle_2025-12.xlsx`
- Classeur de l'autrice (licence MIT) : `formule_excel.xlsx`
- Etalab, jours fériés (Licence Ouverte 2.0) : `jours_feries_alsace-moselle.csv`
- Etalab, jours fériés (Licence Ouverte 2.0) : `jours_feries_metropole.csv`
- `recus/` (copies fabriquées des relevés, plus le PDF fictif) : `recus/2025_06_prix.xlsx`, `recus/Copie de prix juillet.xlsx`, `recus/PRIX_202503_v2.xlsx`, `recus/Prix carburants Février 2025.xlsx`, `recus/Prix carburants Septembre 2025 (1).xlsx`, `recus/Relevé Septembre 2025.xlsx`, `recus/carburants 04-2025.xlsx`, `recus/dec2025.xlsx`, `recus/prix-août-2025.xlsx`, `recus/prix_10_2025_ok.xlsx`, `recus/releve_janvier_2025.xlsx`, `recus/relevé mai (final).xlsx`, `recus/relevé mars - Copie.xlsx`, `recus/relevé nov 2025 FINAL.xlsx`, `recus/scan_note_service.pdf`
- `releves/` (archive des carburants 2025) : `releves/prix_2025-01.xlsx`, `releves/prix_2025-02.xlsx`, `releves/prix_2025-03.xlsx`, `releves/prix_2025-04.xlsx`, `releves/prix_2025-05.xlsx`, `releves/prix_2025-06.xlsx`, `releves/prix_2025-07.xlsx`, `releves/prix_2025-08.xlsx`, `releves/prix_2025-09.xlsx`, `releves/prix_2025-10.xlsx`, `releves/prix_2025-11.xlsx`, `releves/prix_2025-12.xlsx`
- stations_2025.csv (archive des carburants 2025) : `stations_2025.csv`

## Police du chapitre 13 (`polices/`, hors de `donnees/`)

Le dossier `polices/` contient la police utilisée pour les PDF du chapitre 13 (le symbole de l'euro demande un fichier de police Unicode).

| Fichier | Source | Licence | Ce qu'elle permet | Ce qui est fabriqué |
|---|---|---|---|---|
| `polices/Jost-400.ttf`, `polices/Jost-600.ttf` | Jost, The Jost Project Authors (https://github.com/indestructible-type), version 3.710 ; copies des fichiers de la police (instances statiques de la police variable publiée dans google/fonts) | SIL Open Font License 1.1 (`polices/OFL-Jost.txt`) | Utiliser, copier, intégrer dans un document, redistribuer avec un logiciel, à condition de joindre la mention de copyright et la licence ; la police ne se vend pas seule ; les documents créés avec la police ne sont pas soumis à la licence | Rien : copie identique |
| `polices/OFL-Jost.txt` | texte de la licence de la police | texte de la licence | à joindre à toute copie de la police | Rien : copie identique |
