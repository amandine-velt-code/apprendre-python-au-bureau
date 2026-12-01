# Apprendre Python au bureau — fichiers compagnons

Ces notebooks reprennent le code du livre « Apprendre Python au bureau » d'Amandine Velt, chapitre par
chapitre, édition 1. Les résultats imprimés dans le livre ont été obtenus avec les versions
listées dans `versions.txt`.

## Installer

Il faut Python 3.14 (le code du livre a été exécuté avec cette version) ; une version 3.12 ou plus récente
fonctionne aussi. L'installation de Python est détaillée au chapitre 1 du livre.

1. Décompressez le fichier téléchargé. Vous obtenez un dossier nommé `apprendre-python-au-bureau-main` :
   renommez-le `python-au-bureau`. Il doit contenir directement le dossier `donnees` et le fichier
   `requirements.txt`.
2. Placez ce dossier dans votre dossier personnel : `C:\Users\votre nom` sous Windows, le dossier qui porte
   votre nom sous macOS. Évitez le Bureau et Documents, qui sont souvent synchronisés avec OneDrive (Windows) ou
   iCloud (macOS) : le dossier contient des milliers de fichiers, inutiles à synchroniser.
3. Préparez la « boîte à outils » du livre, comme au chapitre 1 : un simple dossier nommé `.venv`, rangé dans le
   dossier du livre, qui contient les bibliothèques dans les versions du livre. Elle ne touche ni à vos documents
   ni aux autres programmes. Tapez les commandes une par une, Entrée après chacune : la première vous place dans
   le dossier du livre (`cd`, « changer de dossier »), la deuxième fabrique la boîte, la troisième l'ouvre (on dit
   « l'activer »), la quatrième y range les bibliothèques, la dernière lance JupyterLab.

Vérifiez la première ligne avant de taper la deuxième : sous Windows, l'invite (le texte à gauche de l'endroit où
vous tapez) doit alors se terminer par `python-au-bureau>` ; sous macOS, `cd` ne répond rien quand il trouve le
dossier. Après la troisième ligne, l'invite commence par `(.venv)` : la boîte est ouverte. L'installation a réussi
quand la dernière ligne affichée par pip commence par « Successfully installed ».

Sous Windows, dans l'Invite de commandes (PowerShell refuse souvent d'ouvrir la boîte) :

```
cd %USERPROFILE%\python-au-bureau
py -3.14 -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt -r requirements-jupyterlab.txt
jupyter lab
```

Sous macOS, dans le Terminal :

```
cd ~/python-au-bureau
python3.14 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt -r requirements-jupyterlab.txt
jupyter lab
```

Sous Linux, mêmes commandes qu'avec macOS, avec `python3` au lieu de `python3.14` (version 3.12 ou plus récente ;
sous Debian, installez d'abord le paquet `python3-venv`).

Aux séances suivantes, la boîte est prête : tapez seulement la ligne `cd …`, la ligne qui ouvre la boîte (la
troisième), puis `jupyter lab`.

Si ça ne marche pas :

- `cd` ne trouve pas le dossier, ou pip répond « ERROR: Could not open requirements file » : vous n'étiez pas dans
  le dossier du livre. Vérifiez le nom et la place du dossier `python-au-bureau`, retapez la ligne `cd …` en entier
  et vérifiez l'invite, puis reprenez à la ligne qui fabrique la boîte et tapez la suite. La boîte fabriquée
  ailleurs ne touche à rien : ignorez-la.
- « pip » ou « jupyter » n'est pas reconnu : la boîte n'est pas ouverte. Retapez la ligne `cd …` en entier, puis
  celle qui ouvre la boîte.
- `python --version` affiche moins de 3.12, ou pip ne trouve pas une version : videz et refaites la boîte avec
  `py -3.14 -m venv --clear .venv` (Windows) ou `python3.14 -m venv --clear .venv` (macOS) ; `--clear` (« vider »)
  ne vide que le dossier `.venv`. Ouvrez-la ensuite et relancez `pip install`.

## Ordinateur plus ancien : Google Colab

Si l'ordinateur ne peut pas faire tourner Python 3.12 ou plus récent, il reste Google Colab : un service gratuit de
Google, qui s'ouvre dans le navigateur avec un compte Google. Ouvrez l'adresse `colab.research.google.com/github`,
cherchez `amandine-velt-code` et ouvrez le notebook du chapitre. Déposez le ZIP du compagnon dans le panneau
Fichiers, à gauche, et lancez d'abord une cellule de trois lignes : `!unzip -q apprendre*.zip`, puis
`%cd apprendre-python-au-bureau-main`, puis `%pip install -r requirements.txt`.

Attention, ce que vous y déposez part chez Google : les fichiers du livre, oui ; vos fichiers de travail, jamais.
Une partie du chapitre 5 et les chapitres 6 et 15, qui travaillent sur les dossiers de l'ordinateur et dans un
terminal, ne s'y font pas.

## Contenu du dossier

Les notebooks sont un par chapitre ; lancez les cellules dans l'ordre : chaque cellule s'appuie sur les
précédentes. Les données sont dans `donnees/` ; leurs licences sont dans `donnees/LICENCES.md`.

`preparation/preparer_donnees.py` : script qui a produit les données ; inutile de le relancer, il télécharge
l'archive de 32 Mo. `style/` contient le style Matplotlib du livre.

`polices/` contient la police Jost (licence SIL Open Font License 1.1, jointe), utilisée au chapitre 13 pour les PDF ; son chemin part de ce dossier.

`releves.py` : module du chapitre 5, à ne pas confondre avec votre propre `mes_releves.py`. `rapport_mensuel.py` : le
script du chapitre 15, à lancer depuis le dossier du livre (`python rapport_mensuel.py 2025-04`, comme dans le chapitre) ;
ouvrez-le dans l'éditeur de JupyterLab pour le lire, et ne le modifiez pas. `note_carburants_ia.py` : le script proposé par l'assistant d'IA au chapitre 14, tel quel.
`exercices/` : les scripts fournis pour les exercices (chapitre 14).

## Licences

Le code et les notebooks sont sous licence MIT (fichier `LICENSE`) : vous pouvez les réutiliser, les modifier et
les partager, en gardant la mention de licence. Les données gardent leur propre licence (Licence Ouverte /
Open Licence d'Etalab), détaillée fichier par fichier dans `donnees/LICENCES.md`. La police de `polices/` est sous
licence SIL Open Font License 1.1 (fichier `polices/OFL-Jost.txt`).
