# Guide technique

Installation, réglages et fonctionnement interne du registre. Présentation générale : [README](../README.md).

La base, ses sauvegardes et les données patients restent hors de Git (`data/`, OneDrive).

## Pages Carte du code et Archivage

**Carte du code** (page « Carte du code », `carte.py`) : graphe des données sources,
du code MATLAB, des sorties du pipeline, du registre, des domaines et des facteurs, relu
sur le disque à chaque ouverture (plan `PLAN_FACTEURS.md` de Shoulder_Dev, phase 0).

**Archivage** (page « Archivage » du site, `archives.py`) : les sources restent sur
OneDrive, un seul calcul MATLAB (`Projets_epaule\COHORTE`) sert tous les projets, et
chaque projet s'archive dans le dossier de son article
(`<dossier de l'article>\Archives\<CODE>_<date>` : fichiers de sortie, Valeurs,
recette du calcul, cohorte, courbes, méthode (`METHODES.txt`, `methodes.py`),
dictionnaire des variables, empreintes des C3D, Session.xlsx et .mat des bornes des
cycles, cycles.mat anonymes ; .mat complets anonymes et copie de l'archive sur le SSD ;
aucun nom de patient). La clôture d'un projet demande une
archive à recette complète ou attestée et pose l'étiquette git de la recette dans
Shoulder_Dev.

## Installer sur un PC

1. Python 3.12 avec `openpyxl` (`python -m pip install openpyxl`).
2. Cloner le dépôt, puis dans son dossier :

   ```powershell
   powershell -ExecutionPolicy Bypass -File .\installer.ps1
   ```

   Le script vérifie Python et openpyxl, vérifie les chemins de `config.json` et crée
   le raccourci « Registre épaule » sur le bureau.
3. Double-cliquer le raccourci. À la première mise à jour, la base est **restaurée
   depuis la dernière sauvegarde OneDrive** (dossier `sauvegardes` de `config.json`) :
   la cohorte, les épaules ajoutées et le journal suivent d'un PC à l'autre.

Utiliser le site sur un seul PC à la fois : chaque PC a sa propre base, et la
sauvegarde la plus récente est celle de la dernière mise à jour.

## Chemins propres à un PC

`config.json` utilise `~` (= `C:/Users/<nom>`), valable si OneDrive, le dépôt
Shoulder_Dev et `Bureau\Projets_epaule` sont aux mêmes endroits relatifs : c'est le
cas sur les deux PC (MATLAB écrit le calcul COHORTE dans `~/Desktop/Projets_epaule/COHORTE`
sur le PC qui calcule). Sinon, créer `config.local.json` (non versionné), qui remplace
seulement les valeurs données, par exemple :

```json
{
  "sources": {
    "disponibilite": "D:/Projets_epaule/COHORTE/Valeurs/DataAvailability_Summary.xlsx",
    "cor_quality": "D:/Projets_epaule/COHORTE/Valeurs/CoRQuality_Summary.xlsx"
  }
}
```

## Lancer à la main

```powershell
python build_db.py   # mise à jour depuis les sources (quelques secondes)
python serve.py      # interface sur http://127.0.0.1:8765
```

Le raccourci lance `serve.py` en arrière-plan (sans fenêtre, journal dans
`data/serve.log`) ; `Arrêter le registre.vbs` l'arrête. Le bouton « Mettre à jour »
du site relance `build_db.py`, et le site vérifie chaque minute la date des sources.

## Sauvegardes

Avant chaque remplacement de la base, `build_db.py` en copie l'état précédent dans
`data/sauvegardes/` et dans le dossier OneDrive `sauvegardes` (30 dernières gardées
dans chacun). Si la base est absente, la mise à jour repart de la plus récente.

## Création de la base

Il n'y a pas de réinitialisation : la cohorte (numéros, séances, épaules ajoutées)
et le journal ne sont jamais écrasés. Si la base est absente, la mise à jour repart
de la dernière sauvegarde ; s'il n'y en a aucune, elle s'arrête (pas de reconstruction
de zéro). L'ancien `Patient_classification.xlsx` a été supprimé le 26.11.2026 : son
instantané (Validity, PREOP, POSTOP, ASYMPTO) reste dans la base.

## Lien avec MATLAB

- **Cohorte** : `userCommands_Multi.m` lit les épaules sur
  `GET /api/matlab/patient_selection` et les épaules asymptomatiques sur
  `GET /api/matlab/asymptomatic_selection` (liste tenue sur la page Exports pour le
  pipeline). Si le site ne répond pas, les listes écrites dans le fichier sont gardées.
- **Résultats** : la section « Registre » de `MAIN_MULTI.m` appelle
  `Registre/ExportRegistre.m`, qui écrit `resultats.csv`, `courbes.csv`, `controles.csv`
  et `run.json` dans `COHORTE/Valeurs/Registre/`, puis prévient le site
  (`POST /api/matlab/run`). C'est le seul chemin : le registre ne lit plus aucun Excel du
  pipeline, et génère lui-même les Excels de résultats (page Export).

## Fichiers

| Fichier | Rôle |
|---|---|
| `build_db.py` | Mise à jour de la base depuis les sources, sauvegardes, contrôles |
| `fiches.py` | Fiches PREOP, POSTOP, ASYMPTO (règles par colonne) |
| `serve.py` | Serveur local et API |
| `index.html` | Interface |
| `schema.sql` | Schéma de la base |
| `config.json`, `config_registre.py` | Chemins des sources (portables) |
| `installer.ps1`, `Ouvrir le registre.vbs`, `Arrêter le registre.vbs` | Installation et lancement |
