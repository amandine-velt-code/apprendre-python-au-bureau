# Mettez Python au travail — fichiers compagnons

Ces notebooks reprennent le code du livre « Mettez Python au travail » d'Amandine Velt, chapitre par
chapitre, édition 1. Les résultats imprimés dans le livre ont été obtenus avec les versions
listées dans `versions.txt`.

## Installer

Il faut Python 3.14 (le code du livre a été exécuté avec cette version) ; une version 3.12 ou plus récente
fonctionne aussi. L'installation de Python est détaillée au chapitre 1 du livre, pour Windows, macOS et Linux.

1. Sur cette page, cliquez sur le bouton « Code », puis sur « Download ZIP » (télécharger le ZIP).
2. Décompressez le fichier : sous Windows, clic droit, « Extraire tout », puis validez ; sous macOS, double-cliquez
   sur le fichier `.zip` (Safari l'a peut-être déjà décompressé tout seul). Gardez le dossier qui contient
   directement le dossier `donnees` et le fichier `requirements.txt` : sous Windows, c'est en général le second de
   deux dossiers `apprendre-python-au-bureau-main` rangés l'un dans l'autre.
3. Renommez ce dossier `python-au-bureau`, le nom qu'emploie tout le livre.
4. Placez-le dans votre dossier personnel : tapez `%USERPROFILE%` dans la barre d'adresse de l'Explorateur de
   fichiers (Windows), ou Maj+Cmd+H dans le Finder (macOS) ; sous Linux, c'est le dossier `~`. Évitez le Bureau et
   Documents, souvent synchronisés avec OneDrive (Windows) ou iCloud Drive (macOS) : le dossier contiendra des
   milliers de fichiers, inutiles à synchroniser.
5. Préparez l'environnement du livre, comme au chapitre 1 : un environnement virtuel, c'est-à-dire un simple dossier
   nommé `.venv`, rangé dans le dossier du livre, qui contient un Python et les bibliothèques dans les versions du
   livre. Il ne touche ni à vos documents ni aux autres programmes. Tapez les commandes une par une, Entrée après
   chacune : la première vous place dans le dossier du livre (`cd`, « changer de dossier »), la deuxième crée
   l'environnement, la troisième l'active, la quatrième y installe les bibliothèques, la dernière lance JupyterLab.

Vérifiez la première ligne avant de taper la deuxième : sous Windows, l'invite (le texte à gauche de l'endroit où
vous tapez) doit alors se terminer par `python-au-bureau>` ; sous macOS et Linux, `cd` ne répond rien quand il
trouve le dossier, et `pwd` affiche un chemin qui finit par `python-au-bureau`. Après la troisième ligne, l'invite
commence par `(.venv)` : l'environnement est activé. L'installation a réussi quand une ligne affichée par pip
commence par « Successfully installed ».

Sous Windows, dans l'Invite de commandes (et non PowerShell) :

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

Quand vous revenez travailler, par exemple après avoir éteint l'ordinateur, l'environnement est déjà prêt : tapez
seulement la ligne `cd …`, la ligne d'activation (la troisième), puis `jupyter lab`. En fin de séance, enregistrez
le notebook (Ctrl+S, Cmd+S sur Mac), puis appuyez deux fois sur Ctrl+C dans le terminal pour arrêter JupyterLab
(sur Mac aussi, c'est bien la touche Ctrl).

Si ça ne marche pas :

- `cd` ne trouve pas le dossier, ou pip répond « ERROR: Could not open requirements file » : vous n'étiez pas dans
  le dossier du livre. Vérifiez le nom et la place du dossier `python-au-bureau`, retapez la ligne `cd …` en entier
  et vérifiez l'invite, puis reprenez à la ligne qui crée l'environnement et tapez la suite. Un environnement créé
  ailleurs ne touche à rien : ignorez-le.
- « pip » ou « jupyter » n'est pas reconnu : l'environnement n'est pas activé. Retapez la ligne `cd …` en entier,
  puis la ligne d'activation, et vérifiez que l'invite commence par `(.venv)`.
- `python --version` affiche moins de 3.12, ou pip ne trouve pas une version : videz et refaites l'environnement
  avec `py -3.14 -m venv --clear .venv` (Windows) ou `python3.14 -m venv --clear .venv` (macOS) ; `--clear`
  (« vider ») ne vide que le dossier `.venv`. Activez-le ensuite et relancez `pip install`.

## Sans rien installer : Google Colab

Si Python ne peut pas s'installer sur votre ordinateur, il reste Google Colab : un service gratuit de Google, qui
s'ouvre dans le navigateur avec un compte Google. La marche à suivre complète est au chapitre 1 du livre
(sous-partie « Sans rien installer : Google Colab »). En bref : téléchargez le ZIP (étape 1 ci-dessus, sans le
décompresser ; sur Mac, si Safari l'a décompressé, désactivez l'option « Ouvrir automatiquement les fichiers
“fiables” » (Safari > Réglages, ou Préférences sur un Mac plus ancien, puis Général), puis téléchargez de nouveau
le ZIP). Ouvrez l'adresse `https://colab.research.google.com/github/`, tapez `amandine-velt-code`
dans la barre de recherche, sélectionnez le dépôt `amandine-velt-code/apprendre-python-au-bureau`, puis cliquez sur
le notebook du chapitre. Enregistrez-en une copie dans votre Drive (« Fichier », puis « Enregistrer une copie dans
Drive ») et travaillez toujours dans cette copie : le notebook du dépôt, lui, ne change jamais. Déposez le ZIP dans le
panneau Fichiers (icône en forme de dossier, à gauche), cliquez sur la cellule de titre du notebook, puis sur
« + Code », et exécutez avec Maj+Entrée une cellule de trois lignes : `!unzip -o -q apprendre*.zip`, puis
`%cd apprendre-python-au-bureau-main`, puis `%pip install -r requirements.txt`. Les lignes « ERROR: pip's dependency
resolver… » qui précèdent « Successfully installed » sont attendues : l'installation a réussi. Quand Colab demande de
redémarrer la session après l'installation (à chaque séance), acceptez, puis exécutez de nouveau cette cellule. Les fichiers déposés disparaissent à
la fin de la séance : à chaque séance, déposez de nouveau le ZIP et commencez par cette cellule.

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
Open Licence d'Etalab, sauf `formule_excel.xlsx`, sous licence MIT), détaillée fichier par fichier dans `donnees/LICENCES.md`. La police de `polices/` est sous
licence SIL Open Font License 1.1 (fichier `polices/OFL-Jost.txt`).
