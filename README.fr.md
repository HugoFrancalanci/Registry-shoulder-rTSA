<p align="center">
  <img src="docs/banniere.png" alt="B-Lab, Biomechanics and Translational Research In Surgery, et PLANET" width="720">
</p>

<h1 align="center">Registre biomécanique de l'épaule</h1>

<p align="center">
  Une interface locale pour visualiser ensemble les données biomécaniques et cliniques de l'épaule,<br>
  avant et après une prothèse totale inversée.
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.12-b3124f" alt="Python 3.12">
  <img src="https://img.shields.io/badge/Base-SQLite-b3124f" alt="Base SQLite">
  <img src="https://img.shields.io/badge/Calculs-MATLAB-b3124f" alt="Calculs MATLAB">
  <img src="https://img.shields.io/badge/Données_patients-non_incluses-2b1459" alt="Données patients non incluses">
</p>

<p align="center"><a href="README.md">English</a> | <b>Français</b></p>

![Page Répondeurs : gain d'amplitude et variation de la douleur, une épaule par point](docs/repondeurs.png)

<p align="center"><sub>Toutes les captures montrent des données fictives.</sub></p>

## Comment ça marche

```mermaid
flowchart LR
    A[Données cliniques<br>REDCap, recrutement] --> R[(Registre)]
    B[Analyse du mouvement<br>séances pré et post] --> M[Calculs MATLAB]
    M --> R
    R --> V[Visualiser]
    R --> P[Construire un projet]
    P --> E[Exporter et archiver]
```

| Étape | Ce que fait le registre |
|---|---|
| **1. Rassembler** | Relie les données cliniques, les séances de mouvement et les résultats MATLAB de chaque épaule |
| **2. Contrôler** | Signale les données manquantes et les incohérences entre les sources |
| **3. Visualiser** | Montre les courbes, les amplitudes, la douleur et la posture, par épaule ou par cohorte |
| **4. Sélectionner** | Construit la cohorte d'une étude à partir de critères et garde la trace des exclusions |
| **5. Exporter** | Produit les tableaux Excel de l'étude et archive la version utilisée pour l'article |

## Aperçu

| Cohorte | Synthèse patients |
|---|---|
| ![Page Cohorte : amplitudes par articulation et courbes moyennes](docs/cohorte.png) | ![Page Synthèse patients : caractéristiques de la cohorte](docs/synthese.png) |
| Amplitudes et courbes moyennes, pré, post et asymptomatiques | Caractéristiques des patients, pour la cohorte ou pour un projet |

## Cinq facteurs

Les données sont rangées selon les facteurs étudiés :

1. Paramètres chirurgicaux
2. Évaluation pré-opératoire
3. Caractéristiques du patient
4. Évaluation post-opératoire
5. Évaluation du SHR

## Démarrer

Sous Windows, avec Python 3.12 :

```powershell
powershell -ExecutionPolicy Bypass -File .\installer.ps1
```

Le script vérifie l'installation et crée le raccourci **Registre épaule** sur le bureau. L'interface s'ouvre sur `http://127.0.0.1:8765`.

Le dépôt contient seulement le code. Sans accès aux sources du laboratoire, le registre n'a pas de base à afficher.

Réglages, sauvegardes, lien avec MATLAB et rôle de chaque fichier : [guide technique](docs/GUIDE_TECHNIQUE.md).

## Confidentialité

- La base des patients, les exports et les réglages locaux sont ignorés par Git.
- Le site répond uniquement sur l'ordinateur où il est lancé.
- Une épaule est désignée par un numéro. Les noms restent protégés par un code.

## Crédits

Développé par Hugo Francalanci au B-Lab, Biomechanics and Translational Research In Surgery.
Illustration PLANET : Julie Rozaire.

La programmation MATLAB et les données sont le travail de l'auteur. L'interface HTML a été faite avec Claude.

Interface construite avec [AdminLTE](https://adminlte.io), [Font Awesome](https://fontawesome.com) et Source Sans Pro.
