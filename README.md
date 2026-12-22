<p align="center">
  <img src="docs/banniere.png" alt="B-Lab, Biomechanics and Translational Research In Surgery, and PLANET" width="720">
</p>

<h1 align="center">Shoulder Biomechanics Registry</h1>

<p align="center">
  A local interface to view biomechanical and clinical shoulder data together,<br>
  before and after reverse total shoulder arthroplasty.
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.12-b3124f" alt="Python 3.12">
  <img src="https://img.shields.io/badge/Database-SQLite-b3124f" alt="SQLite database">
  <img src="https://img.shields.io/badge/Processing-MATLAB-b3124f" alt="MATLAB processing">
  <img src="https://img.shields.io/badge/Patient_data-not_included-2b1459" alt="Patient data not included">
</p>

<p align="center"><b>English</b> | <a href="README.fr.md">Français</a></p>

![Responders page: change in range of motion and pain, one point per shoulder](docs/repondeurs.png)

<p align="center"><sub>All screenshots show fictitious data. The interface is in French.</sub></p>

## How it works

```mermaid
flowchart LR
    A[Clinical data<br>REDCap, recruitment] --> R[(Registry)]
    B[Motion analysis<br>pre and post sessions] --> M[MATLAB processing]
    M --> R
    R --> V[Explore]
    R --> P[Build a study]
    P --> E[Export and archive]
```

| Step | What the registry does |
|---|---|
| **1. Gather** | Links clinical data, motion sessions and MATLAB results for each shoulder |
| **2. Check** | Flags missing data and mismatches between sources |
| **3. Explore** | Shows curves, range of motion, pain and posture, by shoulder or by cohort |
| **4. Select** | Builds a study cohort from criteria and keeps track of exclusions |
| **5. Export** | Produces the Excel tables of the study and archives the version used for the article |

## Preview

| Cohort | Patient summary |
|---|---|
| ![Cohort page: range of motion per joint and mean curves](docs/cohorte.png) | ![Patient summary page: cohort characteristics](docs/synthese.png) |
| Range of motion and mean curves: preoperative, postoperative and asymptomatic | Patient characteristics, for the whole cohort or for one study |

## Five factors

Data are organised by the factors under study:

1. Surgical parameters
2. Preoperative assessment
3. Patient characteristics
4. Postoperative assessment
5. Scapulohumeral rhythm (SHR) assessment

## Getting started

On Windows, with Python 3.12:

```powershell
powershell -ExecutionPolicy Bypass -File .\installer.ps1
```

The script checks the setup and creates the **Registre épaule** desktop shortcut. The interface opens at `http://127.0.0.1:8765`.

This repository contains the code only. Without access to the laboratory sources, the registry has no database to display.

Settings, backups, MATLAB link and role of each file: [technical guide](docs/GUIDE_TECHNIQUE.md) (in French).

## Privacy

- The patient database, exports and local settings are ignored by Git.
- The site only answers on the computer where it runs.
- Shoulders are identified by a number. Names are protected by a code.

## Credits

Developed by Hugo Francalanci at the B-Lab, Biomechanics and Translational Research In Surgery.
PLANET illustration: Julie Rozaire.

The MATLAB processing and the data are the author's own work. The HTML interface was built with Claude.

Interface built with [AdminLTE](https://adminlte.io), [Font Awesome](https://fontawesome.com) and Source Sans Pro.
