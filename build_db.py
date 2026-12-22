"""
Met à jour data/registre.db à partir des sources, sans jamais les modifier.

La base garde un référentiel : la cohorte d'épaules (numéro, côté, séances pré
et post, ID RedCap, code MyShoulder) et un instantané des anciennes valeurs de
Patient_classification (fichier supprimé le 26.11.2026, l'instantané reste dans la
base). Tout le reste est recalculé à chaque mise à jour, puis la base est
remplacée d'un coup.

Sources lues à chaque mise à jour (chemins dans config.json) :
  - fichier de recrutement du tuteur : examens, dates, nouvelles paires complètes
  - export REDCap le plus récent (CSV) : ASA, CMS, intervention, ID RedCap des nouvelles épaules
  - dossiers de données : séances (dossiers YYYYMMDD), Session.xlsx, STL du dossier CT
  - sorties du pipeline : dossier Registre du calcul COHORTE seulement (resultats.csv, courbes.csv,
    controles.csv, run.json, écrits par ExportRegistre.m) ; aucun Excel du pipeline n'est lu
Pas de reconstruction de zéro : base absente -> dernière sauvegarde (locale ou OneDrive).

Les nouvelles épaules (paire complète dans le recrutement, séances présentes sur
le disque) sont ajoutées automatiquement avec le numéro suivant.

Lancement : python build_db.py   (mise à jour ; base absente -> dernière sauvegarde)
"""

import collections
import csv
import datetime as dt
import glob
import hashlib
import json
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import time

import openpyxl

ICI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ICI)  # lancé avec python -I : le dossier du script n'est pas dans le chemin
import fiches  # noqa: E402
import config_registre  # noqa: E402
CFG = config_registre.charger()  # config.json + config.local.json, chemins « ~ » développés
SRC = CFG["sources"]
DB = CFG["base"]

COTE_CODE = {"L": "G", "R": "D"}
TACHES_EVA = ("Elevation_sagittal", "Elevation_coronal", "Rotation_external", "Rotation_internal")
# Tâches fonctionnelles (FUNCTIONAL1 à 4, Protocol01/userCommands.txt) : douleur par tâche seulement, hors de la
# moyenne EVA (qui reste celle des 4 tâches ANALYTIC)
TACHES_EVA_FONCTIONNEL = ("Arm_mouth", "Arm_head", "Arm_top", "Arm_back")


# ---------------------------------------------------------------------------
# Outils
# ---------------------------------------------------------------------------
def log(msg):
    print(f"[{time.strftime('%H:%M:%S')}] {msg}", flush=True)


def ouvrir_xlsx(chemin):
    """Ouvre un classeur en lecture seule ; s'il est verrouillé par Excel,
    en lit une copie temporaire (le fichier source n'est jamais modifié)."""
    try:
        return openpyxl.load_workbook(chemin, read_only=True, data_only=True)
    except PermissionError:
        tmp = os.path.join(tempfile.gettempdir(), "registre_" + os.path.basename(chemin))
        subprocess.run(["powershell", "-NoProfile", "-Command",
                        f"Copy-Item -LiteralPath '{chemin}' -Destination '{tmp}' -Force"],
                       check=True, capture_output=True)
        return openpyxl.load_workbook(tmp, read_only=True, data_only=True)


def iso(v):
    """datetime, 'YYYYMMDD', 'JJ.MM.AAAA' ou 'YYYY-MM-DD' -> 'YYYY-MM-DD' ; sinon None."""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%Y-%m-%d")
    if v is None:
        return None
    s = str(v).strip()
    for fmt in ("%Y%m%d", "%d.%m.%Y", "%Y-%m-%d", "%d.%m.%y", "%Y-%m-%d %H:%M:%S"):
        try:
            return dt.datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return None


def brut(v):
    if v is None:
        return None
    return iso(v) if isinstance(v, (dt.datetime, dt.date)) else str(v)


def nombre(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip().replace(",", "."))
    except ValueError:
        return None


def cote_texte(v):
    """'Droite' / 'Gauche' / 'D&G' -> 'D' / 'G' / 'DG'."""
    s = str(v or "").strip().lower()
    if "d&g" in s or ("droit" in s and "gauche" in s) or "bilat" in s:
        return "DG"
    if s.startswith("gauche") or s.startswith("left"):
        return "G"
    if s.startswith("droit") or s.startswith("right"):
        return "D"
    return None


def cote_myshoulder(ms):
    ms = str(ms or "")
    return "G" if "_LTS_" in ms else "D" if "_RTS_" in ms else None


def enregistrer_import(con, source, chemin):
    modif, empreinte = None, None
    if os.path.isfile(chemin):
        modif = dt.datetime.fromtimestamp(os.path.getmtime(chemin)).strftime("%Y-%m-%d %H:%M")
        try:
            h = hashlib.sha1()
            with open(chemin, "rb") as f:
                for bloc in iter(lambda: f.read(1 << 20), b""):
                    h.update(bloc)
            empreinte = h.hexdigest()
        except PermissionError:  # fichier ouvert dans Excel : empreinte non calculée
            empreinte = None
    cur = con.execute("INSERT INTO import (source, chemin, modifie_le, importe_le, empreinte) VALUES (?,?,?,?,?)",
                      (source, chemin, modif, dt.datetime.now().strftime("%Y-%m-%d %H:%M"), empreinte))
    return cur.lastrowid


# Catalogue des sources affiché dans le site : (clé, groupe, nom, ce qu'on y prend, lecture, chemin)
# Le chemin est une fonction pour les sources dont le fichier change (export REDCap le plus récent).
def _registre(nom):
    return lambda: os.path.join(SRC.get("registre_matlab") or "", nom)


SOURCES = [
    ("recrutement", "Données cliniques", "Fichier de recrutement",
     "Patients recrutés, dates des examens pré et post, épaule ciblée ; nouvelles épaules ajoutées automatiquement",
     "à chaque mise à jour", lambda: SRC["tuteur"]),
    ("redcap", "Données cliniques", "REDCap",
     "Intervention, prothèse, planification et géométrie MyShoulder, classifications radiologiques, ASA, CMS, complications",
     "à chaque mise à jour (export CSV le plus récent)", lambda: dernier_export_redcap(SRC["redcap_dossier"])),
    ("redcap_old", "Données cliniques", "REDCap Old",
     "Ancienne base REDCap figée (décembre 2024) : remplit les champs vides de l'export actuel pour la même "
     "intervention (même patient, même date) et fournit les interventions absentes de l'actuel (ID Old)",
     "à chaque mise à jour (export Old le plus récent, s'il existe)",
     lambda: dernier_export_redcap_old(SRC["redcap_dossier"])),
    ("seances", "Données cliniques", "Dossiers des séances",
     "Une séance par dossier ; Session.xlsx (identité, taille, masse, douleur, diagnostics, antécédents), rapports, STL du CT",
     "à chaque mise à jour", lambda: SRC["donnees"]),
    ("disponibilite", "Pipeline MATLAB", "Disponibilité des données",
     "Tableau de statut : essais, cycles, marqueurs, clusters, EMG, force (Registre/controles.csv)", "à chaque mise à jour",
     _registre("controles.csv")),
    ("resultats", "Pipeline MATLAB", "Résultats biomécaniques",
     "Contributions cliniques et fonctionnelles, angles 3D, données brutes, posture et thorax, qualité SCoRE et des courbes, "
     "éligibilité controlatérale, épaules asymptomatiques, courbes pré / post, historique des runs (Registre/resultats.csv, "
     "courbes.csv et run.json, section « Registre » de MAIN_MULTI)", "à chaque mise à jour", _registre("run.json")),
    ("selection", "Référentiel", "Sélections du pipeline",
     "PatientSelection de userCommands_Multi.m lue une fois pour créer la cohorte ; épaules asymptomatiques tenues dans "
     "le registre (page Exports pour le pipeline), lues par MATLAB", "à la création (puis tenues dans le registre)",
     lambda: SRC["user_commands"]),
]


# Noms de source du dictionnaire des données, harmonisés sur le catalogue
NOMS_SOURCE = {"Session.xlsx": "Dossiers des séances", "Dossiers de données": "Dossiers des séances",
               "Dossiers CT": "Dossiers des séances",
               "Patient_classification": "Ancien classeur Patient_classification",
               "AsymptomaticSelection": "Sélections du pipeline",
               "REDCap + Session.xlsx": "REDCap et dossiers des séances", "Registre": "Calcul du registre",
               "Calcul": "Calcul du registre", "Règle": "Règle du registre"}


FICHIERS_PIPELINE = [("controles.csv", "Disponibilité des données"), ("resultats.csv", "Résultats biomécaniques"),
                     ("courbes.csv", "Résultats biomécaniques"), ("run.json", "Résultats biomécaniques")]


def nom_source(s, emplacement):
    if s == "Pipeline MATLAB":  # source précisée par le fichier lu
        return next((n for f, n in FICHIERS_PIPELINE if f in (emplacement or "")), s)
    return NOMS_SOURCE.get(s, s)


def lignes_indication(lignes):
    """(rubrique, donnée, définition, source, emplacement, règle) avec le nom de source harmonisé."""
    return [(r, d, df, nom_source(s, e), e, rg) for r, d, df, s, e, rg in lignes]


def catalogue_sources(con):
    for i, (cle, groupe, nom, role, lecture, chemin) in enumerate(SOURCES):
        try:
            p = chemin()
        except SystemExit:  # pas d'export REDCap
            p = None
        modif = None
        if p and os.path.isdir(p):  # dossier : date du sous-dossier le plus récent
            dates = [os.path.getmtime(os.path.join(p, n)) for n in os.listdir(p)]
            modif = max(dates) if dates else None
        elif p and os.path.isfile(p):
            modif = os.path.getmtime(p)
        con.execute("INSERT INTO source VALUES (?,?,?,?,?,?,?,?,?)",
                    (cle, i, groupe, nom, role, lecture, p,
                     dt.datetime.fromtimestamp(modif).strftime("%Y-%m-%d %H:%M") if modif else None, int(modif is not None)))


# Catégories de contrôle retirées (tri du 22.11.2026) : sans effet ou déjà traitées.
#   Espaces cachés (le registre nettoie le code MyShoulder), Cluster F (attend la relance unique, visible dans le
#   tableau de statut), Date décalée (date du dossier toujours retenue), Séance non rattachée (nouvelles paires
#   détectées à part), Séance partagée (côté déjà géré), Post différent (n°8 tranché).
CONTROLES_RETIRES = {"Espaces cachés", "Cluster F", "Date décalée", "Séance non rattachée", "Séance partagée", "Post différent"}


def anomalie(con, gravite, categorie, message, patient_id=None, epaule_id=None, source=None):
    if categorie in CONTROLES_RETIRES:
        return
    con.execute("INSERT INTO anomalie (gravite, categorie, patient_id, epaule_id, message, source) VALUES (?,?,?,?,?,?)",
                (gravite, categorie, patient_id, epaule_id, message, source))


# ---------------------------------------------------------------------------
# Lecture des sources
# ---------------------------------------------------------------------------
LIGNE_SELECTION = re.compile(r"'([^']*)',\s*'([^']*)',\s*'([^']*)',\s*'([^']*)';\s*\.\.\.\s*%\s*(\d+)")


def lire_selection(chemin, nom):
    texte = open(chemin, encoding="utf-8").read()
    bloc = texte.split(f"{nom} = {{")[1].split("};")[0]
    return [dict(id=a.strip(), code=b.strip(), cle3=c.strip(), cle4=d.strip(), numero=int(n))
            for a, b, c, d, n in LIGNE_SELECTION.findall(bloc)]


def lire_tuteur(chemin):
    ws = ouvrir_xlsx(chemin)["RSA"]
    lignes = []
    for i, r in enumerate(ws.iter_rows(min_row=3, max_col=27, values_only=True), start=3):
        if r[0] is None:
            continue
        lignes.append(dict(
            ligne=i, id_cinesio=str(r[0]).strip(), myshoulder=r[1], nom=r[2], prenom=r[3],
            date_intervention=iso(r[4]), type=r[5], epaule_ciblee=r[6],
            pre=brut(r[9]), post=brut(r[11]), pre_post=r[13], commentaire=r[25],
            classification_hugo=r[26] if isinstance(r[26], (int, float)) else None))
    return lignes


SYNONYMES = {("Cinématique", "F"): "Cluster F"}


def nom_colonne(groupe, nom):
    """Harmonise les en-têtes de Validity et de DataAvailability
    (espaces, 'F' / 'Cluster F', 'DELTA D' / 'RDELTA')."""
    groupe, nom = str(groupe or "").strip(), str(nom or "").strip()
    nom = SYNONYMES.get((groupe, nom), nom)
    m = re.match(r"^([A-Z]+) ([DG])$", nom)
    if groupe == "Electromyographie" and m:
        nom = ("R" if m.group(2) == "D" else "L") + m.group(1)
    return groupe, nom


def lire_grille(chemin, feuille=None):
    """Feuille à 2 lignes d'en-tête (groupe, colonne) et 2 lignes par patient
    (Pre puis Post). Renvoie (codes de colonnes, {(numéro, 'Pre'|'Post'): {code: valeur}})."""
    wb = ouvrir_xlsx(chemin)
    ws = wb[feuille] if feuille else wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    groupe, vus, codes = "", collections.Counter(), []
    for a, b in zip(rows[0], rows[1]):
        if a:
            groupe = a
        g, n = nom_colonne(groupe, b if b is not None else a)
        vus[(g, n)] += 1
        codes.append((f"{g}|{n}|{vus[(g, n)]}", g, n))
    i_ex = next(i for i, c in enumerate(codes) if c[2] == "Examen")
    lignes, num = {}, None
    for r in rows[2:]:
        if isinstance(r[0], (int, float)):
            num = int(r[0])
        if num is not None and len(r) > i_ex and r[i_ex] in ("Pre", "Post"):
            lignes[(num, r[i_ex])] = {codes[i][0]: r[i] for i in range(min(len(r), len(codes)))}
    wb.close()
    return codes, lignes


def lire_controles(chemin):
    """Disponibilité des données écrite par ExportRegistre.m (Registre/controles.csv : une ligne par épaule, examen et
    colonne du tableau de DataAvailability_Summary.xlsx, en-têtes bruts des deux lignes et valeur de la cellule).
    Mêmes sorties que lire_grille sur l'Excel : (codes de colonnes, {(numéro, 'Pre'|'Post'): {code: valeur}})."""
    if not os.path.isfile(chemin):
        raise SystemExit(f"{chemin} absent : mise à jour arrêtée, base inchangée (relancer la section Registre de MAIN_MULTI).")
    with open(chemin, encoding="utf-8-sig", newline="") as f:
        lignes_csv = [r for r in csv.DictReader(f) if r.get("source") == "Disponibilite"]
    if not lignes_csv:
        raise SystemExit(f"{chemin} sans ligne de disponibilité : mise à jour arrêtée, base inchangée.")
    entetes = {}
    for r in lignes_csv:
        entetes.setdefault(int(r["rang"]), (r["entete1"] or None, r["entete2"] or None))
    groupe, vus, codes = "", collections.Counter(), []
    for rang in sorted(entetes):
        a, b = entetes[rang]
        if a:
            groupe = a
        g, n = nom_colonne(groupe, b if b is not None else a)
        vus[(g, n)] += 1
        codes.append((f"{g}|{n}|{vus[(g, n)]}", g, n))
    lignes = {}
    for r in lignes_csv:
        if r["examen"] in ("Pre", "Post"):
            lignes.setdefault((int(r["numero"]), r["examen"]), {})[codes[int(r["rang"]) - 1][0]] = r["valeur"] if r["valeur"] != "" else None
    return codes, lignes


def valeur_grille(v):
    if v is None or (isinstance(v, str) and v.strip() in ("", "-")):
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


# Colonnes de Validity calculées par une règle dans build_db.py (regles_validity)
REGLES = {("Imagerie", "Nombre"), ("Imagerie", "Scapula"), ("Imagerie", "Humérus"), ("Imagerie", "Elbow"),
          ("Notes", "Recup CT"), ("Cinématique", "SCoRE Quality"), ("Cinématique", "SCoRE (mm)"), ("Puissance", "Force (kg)"),
          ("Cinématique", "Saut de cardan"), ("Cinématique", "Saut de cardan GH"), ("Cinématique", "Saut de cardan ST")}
# Colonne ajoutée au référentiel des variables (absente de l'ancienne grille Validity), placée après SCoRE Quality
VARIABLE_SCORE_MM = ("Cinématique|SCoRE (mm)|1", "Cinématique", "SCoRE (mm)")
# Force isométrique du deltoïde (kg, dynamomètre), côté opéré, placée après Puissance|Force : lue dans
# Session.xlsx (lire_session, lignes Isometric_right / Isometric_left)
VARIABLE_FORCE_KG = ("Puissance|Force (kg)|1", "Puissance", "Force (kg)")
# Saut de cardan (gimbal lock) sur les élévations, placé après SCoRE (mm) : saut de plus de 180° entre deux points
# consécutifs des composantes X ou Z de l'humérothoracique brut (cycle retenu, source Brut de ExportRegistre.m).
# La composante Y (rotation axiale, séquence YXY) passe souvent de +180° à -180° sans fausser les contributions :
# elle n'est pas comptée. Règle calée le 26.11.2026 sur les n°118 et 177 (HT replié à ±180°), seules épaules trouvées.
VARIABLE_CARDAN = ("Cinématique|Saut de cardan|1", "Cinématique", "Saut de cardan")
# Même règle pour la glénohumérale et la scapulothoracique (projet SHR, 26.11.2026), sur les trois composantes :
# la valeur nomme la tâche et la composante, pour juger au cas par cas
VARIABLE_CARDAN_GH = ("Cinématique|Saut de cardan GH|1", "Cinématique", "Saut de cardan GH")
VARIABLE_CARDAN_ST = ("Cinématique|Saut de cardan ST|1", "Cinématique", "Saut de cardan ST")
CARDAN_TACHES, CARDAN_SEUIL = ("ANALYTIC1", "ANALYTIC2"), 180
# variable -> composantes brutes comptées
CARDAN_REGLES = {VARIABLE_CARDAN: ("HTX", "HTZ"), VARIABLE_CARDAN_GH: ("GHX", "GHY", "GHZ"),
                 VARIABLE_CARDAN_ST: ("STX", "STY", "STZ")}
CARDAN_AUCUN = "Aucun"
FORCE_NON_MESUREE = fiches.FORCE_NON_MESUREE  # valeur quand Session.xlsx ne note aucune force en kg


def verifier_export(run, resultats, courbes, n_controles):
    """Export du pipeline complet : run.json, écrit en dernier par ExportRegistre.m, donne le nombre de valeurs, de
    courbes et de lignes de contrôle ; des fichiers lus pendant l'écriture d'un export n'y correspondent pas. Sinon
    arrêt, base inchangée (une disponibilité vide réduirait pour de bon le référentiel des variables)."""
    if not run:
        raise SystemExit("Registre/run.json absent : mise à jour arrêtée, base inchangée.")
    for cle, n in (("nb_valeurs", len(resultats)), ("nb_courbes", len(courbes)), ("nb_controles", n_controles)):
        if cle in run and run[cle] != n:
            raise SystemExit(f"Export du pipeline incomplet ou en cours d'écriture (run.json : {cle} = {run[cle]}, lus : {n}) : "
                             "mise à jour arrêtée, base inchangée.")


def flags_cor(resultats):
    """Qualité SCoRE du pipeline, lue dans Registre/resultats.csv (source QualiteCoR, variables Flag et
    SCoRE_Residual_mean_mm, pré et post) : {numéro: {'id', 'pre': flag, 'post': flag, 'pre_mm': résidu moyen, 'post_mm'}}."""
    out = {}
    for r in resultats:
        if r.get("source") != "QualiteCoR":
            continue
        try:
            num = int(r["numero"])
        except (TypeError, ValueError, KeyError):
            continue
        d = out.setdefault(num, {"id": str(r.get("patient_id")).strip(), "pre": None, "post": None, "pre_mm": None, "post_mm": None})
        m = r.get("moment")
        if m not in ("pre", "post"):
            continue
        if r.get("variable") == "Flag":
            d[m] = r.get("valeur")
        elif r.get("variable") == "SCoRE_Residual_mean_mm":
            d[m + "_mm"] = nombre(r.get("valeur"))
    return out


def regles_validity(dossier_patient, cote, flags):
    """Valeurs calculées de Validity pour une épaule : {('pre'|'post', groupe, nom): valeur}.
    - Imagerie : STL de segmentation du dossier CT du patient, du côté de l'épaule
      (le code MyShoulder du nom de fichier contient _LTS_ ou _RTS_).
    - Recup CT : 1 quand aucun STL n'existe pour cette épaule (CT à récupérer).
    - SCoRE Quality : flag du pipeline (OK -> 1, A verifier -> 0).
    - SCoRE (mm) : résidu moyen du SCoRE (SCoRE_Residual_<PRE|POST>_mean_mm), une décimale."""
    stl = []
    ct = os.path.join(dossier_patient, "CT") if dossier_patient else None
    if ct and os.path.isdir(ct):
        for _, _, fichiers in os.walk(ct):
            stl += [f.lower() for f in fichiers if f.lower().endswith(".stl")]
    marque = "_lts_" if cote == "G" else "_rts_"
    miens = [f for f in stl if marque in f]
    sca = int(any("scapula" in f for f in miens))
    hum = int(any("humerus" in f and "osteo" not in f for f in miens))
    elb = int(any("elbow" in f for f in miens))
    out = {("pre", "Imagerie", "Scapula"): sca, ("pre", "Imagerie", "Humérus"): hum, ("pre", "Imagerie", "Elbow"): elb,
           ("pre", "Imagerie", "Nombre"): sca + hum + elb, ("pre", "Notes", "Recup CT"): int(sca + hum + elb == 0),
           ("pre", "Notes", "Recup STL"): int(bool(stl))}
    for role in ("pre", "post"):
        f = str((flags or {}).get(role) or "").strip().lower()
        out[(role, "Cinématique", "SCoRE Quality")] = 1 if f == "ok" else 0 if f.startswith("a verifier") else None
        mm = (flags or {}).get(role + "_mm")
        out[(role, "Cinématique", "SCoRE (mm)")] = round(mm, 1) if mm is not None else None
    return out


# Dictionnaire des données (onglet Indications). Une ligne par information :
# (rubrique, donnée, définition, source, emplacement, règle)
INDICATIONS = [
    ("Cohorte", "Liste des épaules", "Épaules incluses dans la classification, numérotées", "Registre",
     "Table epaule (référentiel conservé)", "Initialisée une fois depuis PatientSelection ; les nouvelles épaules sont ajoutées "
     "automatiquement avec le numéro suivant"),
    ("Cohorte", "Nouvelles épaules", "Ajout automatique à chaque mise à jour", "Fichier de recrutement",
     "RSA : Pre+Post = 1 avec une date post (un commentaire « droite + gauche » teste aussi l'autre épaule)",
     "Séance post à 21 jours de la date post ; pré à 21 jours de la ligne pré du même côté, sinon dernière séance avant "
     "l'intervention ; refus signalé si le côté du code MyShoulder contredit l'Épaule ciblée"),
    ("Cohorte", "Côté", "Épaule analysée (G / D)", "Registre", "Épaule ciblée du recrutement à l'ajout",
     "Fait foi pour la latéralité, l'EVA et le choix des STL"),
    ("Patient", "ID Cinésiologie", "Numéro patient", "Fichier de recrutement", "RSA : colonne A", None),
    ("Patient", "Nom, prénom", "Identité", "Fichier de recrutement", "Protocole01_Recrutement_Cinesiologie.xlsx, RSA : colonnes C et D",
     "Première ligne du patient"),
    ("Patient", "Date de naissance", None, "Session.xlsx", "Feuille Cinesiologie : « Date de n. »", "Première séance qui la renseigne"),
    ("Patient", "Sexe", None, "Session.xlsx", "Feuille Cinesiologie : « Sexe » ou « Genre »", "Première séance qui le renseigne"),
    ("Épaule", "ID RedCap", "Dossier REDCap de l'intervention", "REDCap", "Export CSV : id_redcap",
     "Nouvelles épaules : dossier du même numpatient, côté compatible, intervention la plus proche (60 jours). "
     "Épaules initiales : reprises de Validity. Toujours contrôlé contre numpatient"),
    ("Épaule", "Code MyShoulder", "Code du cas de planification", "REDCap", "Export CSV : mys_case_code",
     "Sinon colonne B du recrutement. Épaules initiales : reprises de Validity"),
    ("Épaule", "Date d'intervention", None, "REDCap", "Export CSV : jourinterv",
     "Sinon colonne E (Date intervention) du fichier de recrutement"),
    ("Épaule", "Prothèse", "Type d'implant", "REDCap", "Export CSV : art_implant_type (1 anatomique, 2 anatomique totale, 3 inversée)", None),
    ("Séance", "Liste des séances", "Un dossier par séance, nommé YYYYMMDD", "Dossiers de données",
     "KLAB-UPPERLIMB-PROTOCOL01/Data/<Nom_Prénom_ID>/<YYYYMMDD>", "Le dossier patient se termine par _ID"),
    ("Séance", "Rôle pré / post", "Séance utilisée comme pré ou post pour une épaule", "Registre",
     "Table epaule : seance_pre, seance_post (nom du dossier)", "Fixé à l'ajout de l'épaule. Une séance peut servir à deux épaules"),
    ("Séance", "Date d'examen", None, "Dossiers de données", "Nom du dossier de séance",
     "Fait foi ; les dates du fichier de recrutement servent seulement au rattachement (21 jours de tolérance)"),
    ("Séance", "Côté affecté, diagnostic, intervention prévue", None, "Session.xlsx", "Feuille Cinesiologie", None),
    ("Séance", "N° EDS", "Épisode de soins de l'examen dans le DPI (facturation)", "Session.xlsx",
     "Feuille Cinesiologie : « N/Réf. (n° EDS sur DPI) »",
     "Si absent ou mal formé : nom du .mat du K-Lab. Affiché seulement dans la Liste des épaules, ni exporté ni archivé"),
    ("Séance", "Ligne du fichier de recrutement", "Ligne correspondant à l'examen", "Fichier de recrutement",
     "RSA : colonnes J (PreOP) et L (PostOP)", "Même patient, même rôle, date la plus proche à 21 jours près ; erreurs d'année ou de mois signalées"),
    ("Mesures", "ASA", "Score ASA", "REDCap", "Export CSV : classeasa", "REDCap, sinon ancienne valeur de Patient_classification ; repris au post"),
    ("Mesures", "CMS pré", "Constant-Murley total", "REDCap", "Export CSV : cms_total, événement pre_operative_arm_1",
     "REDCap, sinon ancienne valeur de PREOP"),
    ("Mesures", "CMS post", "Constant-Murley total à 1 an", "REDCap", "Export CSV : cms_total, événement fuy1_arm_1",
     "REDCap, sinon ancienne valeur de POSTOP"),
    ("Mesures", "EVA", "Douleur moyenne des 4 tâches ANALYTIC", "Session.xlsx",
     "Feuille Cinesiologie : Elevation_sagittal, Elevation_coronal, Rotation_external, Rotation_internal (B droite, C gauche)",
     "Côté de l'épaule analysée ; si sa colonne est vide, l'autre colonne (même règle que ComputePatientInfos, "
     "EVA_fallback : séances de 2022 de l'ancien modèle, une seule colonne B pour l'épaule examinée)"),
    ("Mesures", "Latéralité", "1 gauche, 0 droite", "Registre", "Côté de l'épaule", "Jamais lue dans Session.xlsx (faux pour les séances partagées)"),
    ("Mesures", "Taille, masse", None, "Session.xlsx", "Feuille Cinesiologie : « Taille », « Masse »", None),
    ("Mesures", "Durée de séjour, durée d'intervention", None, "REDCap", "Export CSV : dureesejourjour, dureeintervmin", None),
    ("Contrôles", "À ajouter", "Paire complète du recrutement que la mise à jour n'a pas pu ajouter", "Fichier de recrutement",
     "RSA : Pre+Post = 1 avec une date post", "Signalée avec le motif (séance introuvable, côté contradictoire)"),
    ("Contrôles", "Cluster F", "Cluster de l'avant-bras", "Pipeline MATLAB", "Registre/controles.csv : Cinématique / Type (N) du cluster F",
     "5 marqueurs attendus ; signalé sinon"),
    ("Contrôles", "Pipeline", "Épaule pas encore traitée", "Pipeline MATLAB", "Registre/controles.csv",
     "Signalée quand le numéro et l'ID de l'épaule ne sont pas dans le dernier reprocessing"),
    ("Biomécanique", "Résultats par épaule", "Contributions cliniques et fonctionnelles, angles 3D, posture et thorax, "
     "qualité SCoRE et des courbes, éligibilité controlatérale",
     "Pipeline MATLAB", "Registre/resultats.csv (ExportRegistre.m, section « Registre » de MAIN_MULTI)",
     "Rattachés par numéro, ID et côté ; les sections non lancées sont absentes"),
    ("Biomécanique", "Courbes pré / post", "Cycle retenu, 101 points, HT/GH/ST/TX (clinique) et HG/GH/ST/TX (fonctionnel)",
     "Pipeline MATLAB", "Registre/courbes.csv", "Tracées dans la fiche de l'épaule"),
    ("Biomécanique", "Historique des runs", "Date, machine, commit Git du code", "Pipeline MATLAB", "Registre/run.json",
     "Conservé d'une mise à jour à l'autre"),
    ("Biomécanique", "Figures et rapport clinique", "Élévation, plan, rythme, douleur, amplitudes, squelette ; rapport PDF et Word",
     "Dossiers de données", "Data/<patient>/<séance>/Report/*.png, *.pdf, *.docx", "Figures filtrées sur le côté de l'épaule"),
    ("Historique", "Valeurs saisies dans Patient_classification", "Validity, PREOP, POSTOP, ASYMPTO", "Patient_classification",
     "Lues une seule fois (tables instantane_*)", "Reprises seulement quand la source d'une colonne est vide (cellule grisée)"),
]

REGLES_TEXTE = {
    ("Imagerie", "Scapula"): "1 si le dossier CT du patient contient un ct_scapula_*.stl du côté de l'épaule (_LTS_ / _RTS_)",
    ("Imagerie", "Humérus"): "1 si le dossier CT contient un ct_humerus_*.stl du côté de l'épaule (humerus_osteo exclu)",
    ("Imagerie", "Elbow"): "1 si le dossier CT contient un ct_elbow_*.stl du côté de l'épaule",
    ("Imagerie", "Nombre"): "Scapula + Humérus + Elbow",
    ("Notes", "Recup CT"): "1 si l'épaule n'a aucun STL (CT à récupérer)",
    ("Cinématique", "SCoRE Quality"): "Flag pré et post de la source QualiteCoR de Registre/resultats.csv (OK → 1, "
                                      "A verifier → 0) ; le flag fait foi",
    ("Cinématique", "SCoRE (mm)"): "Résidu moyen du SCoRE, SCoRE_Residual_mean_mm pré et post de la source QualiteCoR de "
                                   "Registre/resultats.csv, en mm, une décimale",
    ("Puissance", "Force (kg)"): "Force du dynamomètre notée dans Session.xlsx (Isometric_right / Isometric_left), côté "
                                 "de l'épaule, en kg",
}


# Source retenue pour chaque mesure, de la plus fiable à la moins fiable
PRIORITES = {
    "ASA": ("redcap", "classification"),
    "CMS": ("redcap", "classification"),
    "EVA": ("session", "classification"),
    "Taille (cm)": ("session",),
    "Masse (kg)": ("session",),
    "Durée séjour (j)": ("redcap",),
    "Durée intervention (min)": ("redcap",),
}
# Douleur de chaque tâche (fiches PREOP / POSTOP, colonnes CA à CH, fiches.EVA_TACHES)
PRIORITES.update({f"EVA {t}{k}": ("session",) for t in ("ANALYTIC", "FUNCTIONAL") for k in range(1, 5)})


def dernier_export_redcap(dossier):
    fichiers = sorted(glob.glob(os.path.join(dossier, "BASESDEDONNEESEPAULE_DATA_*.csv")))
    if not fichiers:
        sys.exit(f"Aucun export REDCap dans {dossier}")
    return fichiers[-1]


# Ancienne base REDCap (« Old », figée en décembre 2024), exportée dans le même dossier que l'export actuel.
# L'export actuel fait foi : les lignes Old de la même intervention (même numpatient et même date) sont ajoutées
# après les lignes actuelles, donc ne remplissent que les champs vides ; une intervention absente de l'actuel
# garde son ID Old (préfixe ART_). Même règle que redcap_common.py (scripts d'extraction REDCap).
ASA_ACTUEL = {"1": "1 - un", "2": "2 - deux", "3": "3 - trois", "4": "4 - quatre", "5": "5 - cinq"}
COTE_OLD = {"1": "RTS", "2": "LTS"}  # id_intervention_cote (Old) -> cote (actuel)
CLES_LIGNE = ("id_redcap", "redcap_event_name", "redcap_repeat_instrument", "redcap_repeat_instance")


def dernier_export_redcap_old(dossier):
    fichiers = sorted(glob.glob(os.path.join(dossier, "BASESDEDONNEESEPAULE_DATAOLD_*.csv")))
    return fichiers[-1] if fichiers else None


def ligne_old(r):
    """Ligne Old au format de l'export actuel : nombres sans zéros inutiles ('35.00' -> '35'),
    date 'JJ.MM.AAAA' -> 'AAAAMMJJ', ASA 'ASA 2' -> '2 - deux', côté 1/2 -> RTS/LTS."""
    out = {}
    for k, v in r.items():
        v = (v or "").strip()
        if k not in CLES_LIGNE and re.fullmatch(r"-?\d+\.\d+", v):
            v = v.rstrip("0").rstrip(".")
            v = "0" if v == "-0" else v
        out[k] = v
    out["jourinterv"] = re.sub(r"^(\d{2})\.(\d{2})\.(\d{4})$", r"\3\2\1", out.get("jourinterv", ""))
    out["classeasa"] = ASA_ACTUEL.get(re.sub(r"^ASA\s*", "", out.get("classeasa", "")), "")
    out["cote"] = COTE_OLD.get(out.get("id_intervention_cote", ""), "")
    return out


def cle_intervention(rs):
    """(numpatient, date ISO de l'intervention, côté RTS/LTS ou None) d'un dossier REDCap."""
    def premier(champ):
        return next(((r.get(champ) or "").strip() for r in rs if (r.get(champ) or "").strip()), None)
    m = re.search(r"_(R|L)TS_", premier("mys_case_code") or "")
    return premier("numpatient"), iso(premier("jourinterv")), m.group(1) + "TS" if m else premier("cote")


def apparier_old(par_id, par_old):
    """ID Old -> ID actuel de la même intervention : même numpatient et même date, une seule intervention
    de chaque côté, pas de côté contradictoire. Les autres interventions Old gardent leur ID."""
    par_cle = collections.defaultdict(lambda: ([], []))
    for i, dossiers in enumerate((par_id, par_old)):
        for rid, rs in dossiers.items():
            npat, date, cote = cle_intervention(rs)
            if npat and date:
                par_cle[(npat, date)][i].append((rid, cote))
    paires = {}
    for actuel, anciens in par_cle.values():
        if len(actuel) == 1 and len(anciens) == 1:
            (ra, ca), (ro, co) = actuel[0], anciens[0]
            if not (ca and co and ca != co):
                paires[ro] = ra
    return paires


def lire_redcap(chemin, chemin_old=None):
    with open(chemin, encoding="utf-8-sig", newline="") as f:
        lignes = list(csv.DictReader(f))
    par_id = collections.defaultdict(list)
    for r in lignes:
        par_id[r["id_redcap"]].append(r)
    old_seuls = set()
    if chemin_old:
        with open(chemin_old, encoding="utf-8-sig", newline="") as f:
            par_old = collections.defaultdict(list)
            for r in csv.DictReader(f):
                r = ligne_old(r)
                if not r["id_redcap"] or r["id_redcap"].lower() == "nan":
                    continue
                par_old[r["id_redcap"]].append(r)
                if r["redcap_event_name"] == "post_operative_arm_1":  # suivi à 1 an dans Old (CMS = fuy1 actuel)
                    par_old[r["id_redcap"]].append({**r, "redcap_event_name": "fuy1_arm_1"})
        paires = apparier_old(par_id, par_old)
        for oid, rs in par_old.items():
            if oid in paires:
                par_id[paires[oid]].extend(rs)  # après les lignes actuelles : l'actuel fait foi
            else:
                par_id[oid] = rs
                old_seuls.add(oid)
        log(f"REDCap Old : {len(paires)} interventions appariées à l'export actuel, {len(old_seuls)} seulement dans Old")

    def premier(rs, champ, evenement=None):
        for r in rs:
            if evenement and r.get("redcap_event_name") != evenement:
                continue
            v = (r.get(champ) or "").strip()
            if v:
                return v
        return None

    sortie = {}
    for rid, rs in par_id.items():
        asa = premier(rs, "classeasa")
        m = re.match(r"\s*(\d+)", asa or "")
        sortie[rid] = dict(
            id_redcap=rid, numpatient=premier(rs, "numpatient"), mys_case_code=premier(rs, "mys_case_code"),
            date_intervention=iso(premier(rs, "jourinterv")), type_implant=premier(rs, "art_implant_type"),
            asa=m.group(1) if m else None,
            cms_pre=premier(rs, "cms_total", "pre_operative_arm_1"), cms_1an=premier(rs, "cms_total", "fuy1_arm_1"),
            duree_sejour=premier(rs, "dureesejourjour"), duree_intervention=premier(rs, "dureeintervmin"),
            base="old" if rid in old_seuls else "actuel",
            _lignes=rs)  # toutes les lignes du dossier, pour les fiches PREOP / POSTOP
    return sortie


EDS_VALIDE = re.compile(r"\d{2}\.\d{8}")


def lire_eds(note, dossier):
    """N° EDS de l'examen (épisode de soins du DPI). Renvoie (numéro ou None, problème ou None).
    Session.xlsx (« N/Réf. ») fait foi ; s'il n'y est pas au bon format, le nom du .mat du K-Lab, à la racine de la
    séance (<ID>-<EDS>-<date>-<date>.mat), le remplace. Un texte noté à la place n'est jamais recopié (nom possible)."""
    note = str(note or "").strip()
    if EDS_VALIDE.fullmatch(note):
        return note, None
    probleme = ("pas de n° EDS" if note in ("", "-") else
                f"n° EDS mal formé ({note})" if re.fullmatch(r"[\d. ]+", note) else "texte à la place du n° EDS")
    try:
        noms = os.listdir(dossier)
    except OSError:
        noms = []
    trouves = {m.group(1) for m in (re.match(r"\w+-(\d{2}\.\d{8})-.*\.mat$", n, re.I) for n in noms) if m}
    if len(trouves) == 1:
        return trouves.pop(), probleme + " dans Session.xlsx, numéro repris du nom du .mat"
    return None, probleme + " dans Session.xlsx"


def lire_session(chemin):
    """Lit Session.xlsx (feuille Cinesiologie). Renvoie un dict, ou None."""
    if not os.path.isfile(chemin):
        return None
    try:
        wb = ouvrir_xlsx(chemin)
        toutes = list(wb["Cinesiologie"].iter_rows(min_row=1, max_row=60, max_col=8, values_only=True))
        wb.close()  # read_only garde le fichier ouvert : on le ferme tout de suite
    except Exception:  # fichier illisible ou feuille absente
        return None
    lignes = [r for r in toutes if r and r[0]]

    def bloc(debut, fin):
        """Colonne B des lignes debut..fin (texte libre, '-' = vide)."""
        out = []
        for r in toutes[debut - 1:fin]:
            v = r[1] if r and len(r) > 1 else None
            if v is not None and str(v).strip() not in ("", "-"):
                out.append(" ".join(str(v).split()))
        return out
    etiquettes = {}
    for r in lignes:
        etiquettes.setdefault(str(r[0]).strip(), r)

    def champ(*prefixes):
        for k, r in etiquettes.items():
            if any(k.lower().startswith(p.lower()) for p in prefixes):
                return r[1]
        return None

    douleur = {t: (nombre(etiquettes[t][1]), nombre(etiquettes[t][2])) for t in TACHES_EVA if t in etiquettes}
    # Clé à part : « douleur » sert aussi à la moyenne EVA de l'épaule controlatérale (fiches.py)
    douleur_fonc = {t: (nombre(etiquettes[t][1]), nombre(etiquettes[t][2])) for t in TACHES_EVA_FONCTIONNEL if t in etiquettes}
    # Force du dynamomètre (deltoïde) notée par Florent, en kg, sur les lignes Isometric_right (épaule droite,
    # CALIBRATION5) et Isometric_left (épaule gauche, CALIBRATION6) : « 4.0 kg », « Pas possible 0kg »... Les
    # colonnes changent selon le modèle (2022 : B douleur, C commentaire ; depuis 2023 : B et C douleur droite et
    # gauche, D commentaire), et la valeur est parfois notée plus loin (E ou F : n°12 post, n°63 et 66 pré) : toutes
    # les colonnes B à H sont lues, la première cellule « nombre kg » fait foi (« < 1kg » n'est pas une valeur).
    # Séances de 2022 et début 2023 : souvent aucune valeur notée (« Pas de capteur de force »). Le calibrage du
    # signal C3D (CALIBRATION4) ne concorde avec ces valeurs qu'une fois sur deux à ±15 % (25.11.2026) :
    # Session.xlsx fait foi.
    force = {}
    for etiquette, cote in (("Isometric_right", "D"), ("Isometric_left", "G")):
        for v in (etiquettes.get(etiquette) or ())[1:]:
            m = re.search(r"(?<![<>\d.,])(\d+(?:[.,]\d+)?)\s*kg", str(v or ""), re.I)
            if m and not re.search(r"[<>]\s*\d", str(v)):
                force[cote] = float(m.group(1).replace(",", "."))
                break
    eds, eds_probleme = lire_eds(champ("N/Réf"), os.path.dirname(chemin))
    return dict(cote=cote_texte(champ("Côté affecté")), diagnostic=champ("Diagnostic"), eds=eds, eds_probleme=eds_probleme,
                intervention=champ("Intervention prévue"), naissance=iso(champ("Date de n")),
                sexe=champ("Sexe", "Genre"), taille=nombre(champ("Taille")), masse=nombre(champ("Masse", "Poids")),
                douleur=douleur, douleur_fonc=douleur_fonc, force=force, diagnostics=bloc(13, 17), interventions=bloc(18, 22), antecedents=bloc(23, 27))


def douleurs(session, cote, cle="douleur"):
    """Douleur de chaque tâche ANALYTIC (cle = « douleur ») ou fonctionnelle (« douleur_fonc ») pour le côté
    donné : {tâche: valeur}.
    Modèle actuel de Session.xlsx : colonne B = droite, C = gauche.
    Ancien modèle (séances de 2022) : une seule colonne, B, pour l'épaule examinée, et C sert de commentaire.
    Il est reconnu quand la colonne C n'a aucun nombre et que la séance porte sur ce côté."""
    if not session:
        return {}
    # Même règle que ComputePatientInfos.m (painEvaFormula) : colonne du côté analysé en priorité ; si elle est
    # entièrement vide, repli sur l'autre colonne (EVA_fallback). Sur la cohorte actuelle, ce repli ne concerne
    # que les 12 séances pré de 2022 de l'ancien modèle, épaules gauches notées en colonne B.
    d = session.get(cle) or {}
    idx = 0 if cote == "D" else 1
    if all(v[idx] is None for v in d.values()):
        idx = 1 - idx
    return {t: v[idx] for t, v in d.items() if v[idx] is not None}


def eva(session, cote):
    """Moyenne des 4 tâches ANALYTIC pour le côté donné (voir douleurs)."""
    vals = list(douleurs(session, cote).values())
    return round(sum(vals) / len(vals), 4) if vals else None


def trouver_ligne_tuteur(lignes, role, date, cote, tolerance=21):
    """Ligne du fichier de recrutement pour un examen : même patient, même rôle,
    date la plus proche du dossier (les dates saisies sont souvent décalées de
    quelques jours). Renvoie (ligne, écart en jours, mode) avec mode = exacte,
    decalee, annee (même jour et mois, autre année) ou None."""
    d0 = dt.date.fromisoformat(date)
    meilleur = None
    for t in lignes:
        d = iso(t[role])
        if not d:
            continue
        d = dt.date.fromisoformat(d)
        ecart = abs((d - d0).days)
        cote_ok = cote_texte(t["epaule_ciblee"]) == cote
        if ecart <= tolerance:
            cle = (ecart, not cote_ok)
            if meilleur is None or cle < meilleur[0]:
                meilleur = (cle, t["ligne"], ecart, "exacte" if ecart == 0 else "decalee")
        elif meilleur is None and (d.month, d.day) == (d0.month, d0.day) and abs(d.year - d0.year) == 1:
            meilleur = ((999, not cote_ok), t["ligne"], ecart, "annee")
        elif meilleur is None and (d.year, d.day) == (d0.year, d0.day) and abs(d.month - d0.month) == 1:
            meilleur = ((999, not cote_ok), t["ligne"], ecart, "mois")
    return (meilleur[1], meilleur[2], meilleur[3]) if meilleur else (None, None, None)


# ---------------------------------------------------------------------------
# Référentiel : ce que la base garde d'une mise à jour à l'autre
# ---------------------------------------------------------------------------
def charger_referentiel(chemin):
    """Cohorte et instantanés de la base existante ; None si absente ou ancien format."""
    if not os.path.exists(chemin):
        return None
    con = sqlite3.connect(chemin)
    try:
        cohorte = [dict(numero=r[0], id=r[1], cote=r[2], seance_pre=r[3], seance_post=r[4], id_redcap=r[5],
                        myshoulder=r[6], origine=r[7], ajoutee_le=r[8]) for r in con.execute(
            "SELECT e.numero, p.id_cinesio, e.cote, e.seance_pre, e.seance_post, e.id_redcap, e.myshoulder, "
            "e.origine, e.ajoutee_le FROM epaule e JOIN patient p ON p.id = e.patient_id ORDER BY e.numero")]
        variables = [tuple(r) for r in con.execute("SELECT code, groupe, nom FROM variable ORDER BY ordre")]
        inst_v = collections.defaultdict(dict)
        for n, role, code, v in con.execute("SELECT numero, role, code, valeur FROM instantane_validity"):
            inst_v[(n, role)][code] = v
        inst_m = collections.defaultdict(dict)
        for n, moment, var, v in con.execute("SELECT numero, moment, variable, valeur FROM instantane_mesure"):
            inst_m[(n, moment)][var] = v
    except sqlite3.OperationalError:  # base d'avant le référentiel
        con.close()
        return None
    try:  # tables ajoutées après coup : facultatives
        executions = [dict(zip(("date", "machine", "commit_code", "nb_epaules", "nb_valeurs", "nb_courbes", "vue_le"), r))
                      for r in con.execute("SELECT date, machine, commit_code, nb_epaules, nb_valeurs, nb_courbes, vue_le FROM execution")]
    except sqlite3.OperationalError:
        executions = []
    try:
        inst_f = collections.defaultdict(dict)
        for f, n, l, v in con.execute("SELECT feuille, numero, lettre, valeur FROM instantane_fiche"):
            inst_f[(f, n)][l] = v
    except sqlite3.OperationalError:
        inst_f = {}
    try:  # None : table absente (base d'avant le journal) -> journal prérempli
        journal = [dict(zip(("id", "date", "type", "sujet", "texte", "statut", "ferme_le"), r))
                   for r in con.execute("SELECT id, date, type, sujet, texte, statut, ferme_le FROM journal ORDER BY id")]
    except sqlite3.OperationalError:
        journal = None
    try:  # None : table absente (base d'avant la refonte) -> liste créée depuis userCommands_Multi.m
        asympto = [dict(zip(("id", "id_dossier", "cote", "condition", "seance", "numero", "note", "modifie_le"), r))
                   for r in con.execute("SELECT id, id_dossier, cote, condition, seance, numero, note, modifie_le "
                                        "FROM selection_asympto ORDER BY id")]
    except sqlite3.OperationalError:
        asympto = None
    ensembles = {}  # référence et test (ML, 01.12.2026) : tables absentes -> pas encore de gel ; revue des répondeurs
    for t in ("ensemble_epaule", "gel_reference", "revue_repondeur"):
        try:
            cur = con.execute(f"SELECT * FROM {t}")
            cols = [d[0] for d in cur.description]
            ensembles[t] = [dict(zip(cols, r)) for r in cur]
        except sqlite3.OperationalError:
            ensembles[t] = []
    projets = {}
    for t in TABLES_PROJET:  # None : table absente -> projet Classification rTSA créé
        try:
            cur = con.execute(f"SELECT * FROM {t} ORDER BY id")
            cols = [d[0] for d in cur.description]
            projets[t] = [dict(zip(cols, r)) for r in cur]
        except sqlite3.OperationalError:
            projets[t] = None
    con.close()
    return dict(cohorte=cohorte, variables=variables, inst_v=inst_v, inst_m=inst_m, executions=executions,
                inst_f=inst_f, journal=journal, projets=projets, asympto=asympto, ensembles=ensembles) if cohorte else None


def lire_tableau(chemin, feuille=None):
    """Feuille Excel d'une sortie du pipeline (en-têtes en ligne 1) : liste de dicts ; [] si absente."""
    if not chemin or not os.path.exists(chemin):
        return []
    try:
        wb = ouvrir_xlsx(chemin)
        ws = wb[feuille] if feuille else wb.worksheets[0]
    except (KeyError, OSError):
        return []
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        return []
    h = [str(x).strip() if x is not None else "" for x in rows[0]]
    return [dict(zip(h, r)) for r in rows[1:] if any(x is not None for x in r)]


def seances_patient(dossiers, pid):
    dossier = dossiers.get(pid)
    if not dossier:
        return []
    chemin = os.path.join(SRC["donnees"], dossier)
    return sorted(s for s in os.listdir(chemin) if os.path.isdir(os.path.join(chemin, s)) and re.match(r"^\d{8}", s))


def fusionner_posture(resultats):
    """Lignes de resultats.csv à insérer dans la table resultat (09.12.2026) :
    - variables regroupées (fiches.FUSION : SIR_deg, valeur absolue de la protraction) retirées, après contrôle de
      l'égalité avec la variable qui les garde (|Protraction_deg| = SIR_deg à 0.05° près) ; un écart ou une
      protraction absente est signalé dans le log et la ligne est quand même retirée ;
    - variables de posture (fiches.ORDRE_POSTURE) remises dans l'ordre inclinaison, protraction, rotation médiale,
      bascule antérieure, Moroder au sein de chaque épaule, source, tâche et moment ; le reste garde l'ordre du
      fichier (le catalogue des variables de sortie suit l'ordre d'insertion)."""
    def cle(r):
        return tuple(r.get(k) for k in ("source", "numero", "patient_id", "cote", "tache", "moment"))

    def nombre(x):
        try:
            return float(x)
        except (TypeError, ValueError):
            return None

    gardes = {(cle(r), r["variable"]): nombre(r.get("valeur")) for r in resultats if r.get("variable") in fiches.FUSION.values()}
    ecarts, sortie = [], []
    for r in resultats:
        cible = fiches.FUSION.get(r.get("variable"))
        if cible is None:
            sortie.append(r)
            continue
        a, b = nombre(r.get("valeur")), gardes.get((cle(r), cible))
        if a is not None and a == a and (b is None or abs(abs(b) - a) > 0.05):
            ecarts.append(f"n°{r.get('numero')} {r.get('source')} {r.get('tache')} {r.get('moment')}")
    if ecarts:
        log(f"Attention : {len(ecarts)} valeurs de {', '.join(fiches.FUSION)} différentes de {', '.join(fiches.FUSION.values())} "
            f"ou sans elle, retirées quand même : {', '.join(ecarts[:10])}")
    premier = {}

    def rang(i, r):  # posture : à la place de la première ligne du groupe, dans l'ordre de fiches.POSTURE
        k = fiches.ORDRE_POSTURE.get(r.get("variable"))
        return (i, 0, i) if k is None else (premier.setdefault(cle(r), i), k, i)
    return [r for _, r in sorted(((rang(i, r), r) for i, r in enumerate(sortie)), key=lambda x: x[0])]


def lire_registre_matlab(dossier):
    """Fichiers écrits par ExportRegistre.m : (résultats, courbes, run) ; listes vides si absents."""
    def lire(nom):
        chemin = os.path.join(dossier, nom)
        if not os.path.isfile(chemin):
            return []
        with open(chemin, encoding="utf-8-sig", newline="") as f:
            return list(csv.DictReader(f))
    run = None
    if os.path.isfile(os.path.join(dossier, "run.json")):
        with open(os.path.join(dossier, "run.json"), encoding="utf-8-sig") as f:
            run = json.load(f)
    return lire("resultats.csv"), lire("courbes.csv"), run


def plus_proche(seances, date, tolerance=21):
    """Dossier de séance le plus proche d'une date ISO, à `tolerance` jours près."""
    if not date:
        return None
    d0 = dt.date.fromisoformat(date)
    ecarts = [(abs((dt.date.fromisoformat(iso(s[:8])) - d0).days), s) for s in seances]
    ecarts = [x for x in ecarts if x[0] <= tolerance]
    return min(ecarts)[1] if ecarts else None


def detecter_nouvelles(cohorte, tuteur_par_id, dossiers, redcap):
    """Épaules dont le fichier de recrutement annonce une paire complète
    (Pre+Post = 1, date post) et qui ne sont pas encore dans la cohorte.
    Renvoie (nouvelles épaules, refus [(ligne du tuteur, motif)])."""
    deja = {(e["id"], e["cote"]) for e in cohorte}
    redcap_par_patient = collections.defaultdict(list)
    for r in redcap.values():
        if r["numpatient"] and r["base"] == "actuel":  # interventions seulement dans Old : pas d'ajout automatique
            redcap_par_patient[r["numpatient"]].append(r)
    nouvelles, refus = [], []
    for pid, lignes in tuteur_par_id.items():
        candidats = []
        for t in lignes:
            if t["pre_post"] != 1 or not iso(t["post"]):
                continue
            cote = cote_texte(t["epaule_ciblee"])
            candidats.append((t, cote, False))
            # Post bilatéral (commentaire « PostOP droite + gauche ») : le tuteur ne fait
            # qu'une ligne post, on teste aussi l'autre épaule
            com = str(t["commentaire"] or "").lower()
            if cote in ("G", "D") and (("droit" in com and "gauche" in com) or "bilat" in com):
                candidats.append((t, "D" if cote == "G" else "G", True))
        for t, cote, autre_cote in candidats:
            if cote not in ("G", "D") or (pid, cote) in deja:
                continue
            ms_cote = cote_myshoulder(t["myshoulder"])
            if ms_cote and ms_cote != cote and not autre_cote:
                refus.append((t, f"Épaule ciblée « {t['epaule_ciblee']} » mais code MyShoulder {str(t['myshoulder']).strip()}"))
                continue
            seances = seances_patient(dossiers, pid)
            post = plus_proche(seances, t["post"])
            # Pré : ligne pré du recrutement pour ce côté, sinon dernière séance avant l'intervention
            pres = [x for x in lignes if iso(x["pre"]) and cote_texte(x["epaule_ciblee"]) == cote and x["pre"] < t["post"]]
            pres.sort(key=lambda x: x["pre"], reverse=True)  # la plus récente d'abord,
            pres.sort(key=lambda x: x["date_intervention"] != t["date_intervention"])  # même intervention en priorité
            pre = plus_proche(seances, pres[0]["pre"]) if pres else None
            if autre_cote and not pres:
                continue  # aucun pré de l'autre côté : rien à ajouter
            if pre is None and t["date_intervention"] and not autre_cote:
                avant = [s for s in seances if iso(s[:8]) <= t["date_intervention"]]
                pre = avant[-1] if avant else None
            if not post or not pre:
                refus.append((t, "séance " + ("post" if not post else "pré") + " introuvable dans le dossier de données"))
                continue
            # Dossier REDCap : même patient, côté compatible, intervention la plus proche
            ref = (pres[0]["date_intervention"] if autre_cote else t["date_intervention"]) or iso(pre[:8])
            cands = [r for r in redcap_par_patient.get(pid, [])
                     if cote_myshoulder(r["mys_case_code"]) in (None, cote) and r["date_intervention"]]
            cands.sort(key=lambda r: abs((dt.date.fromisoformat(r["date_intervention"]) - dt.date.fromisoformat(ref)).days))
            rc = cands[0] if cands and abs((dt.date.fromisoformat(cands[0]["date_intervention"])
                                            - dt.date.fromisoformat(ref)).days) <= 60 else None
            source_ms = pres[0] if autre_cote else t
            ms = (rc and rc["mys_case_code"]) or (str(source_ms["myshoulder"]).strip() if source_ms["myshoulder"] else None)
            nouvelles.append(dict(id=pid, cote=cote, seance_pre=pre, seance_post=post, id_redcap=rc and rc["id_redcap"],
                                  myshoulder=ms, origine="automatique", ajoutee_le=dt.date.today().isoformat(),
                                  ligne_tuteur=t["ligne"]))
            deja.add((pid, cote))
    nouvelles.sort(key=lambda e: e["seance_post"])
    return nouvelles, refus


# ---------------------------------------------------------------------------
# Construction
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# Sauvegardes : copie datée de la base avant chaque remplacement, dans data/sauvegardes et sur OneDrive
# (dossier « sauvegardes » de config.json), 30 dernières gardées dans chacun. Une nouvelle installation
# (autre PC) repart de la plus récente au lieu de réimporter les Excel.
# ---------------------------------------------------------------------------
GARDER = 30


def dossiers_sauvegarde(base):
    locale = os.path.join(os.path.dirname(base), "sauvegardes")
    return [d for d in (locale, CFG.get("sauvegardes")) if d]


def sauvegarder(base):
    if not os.path.exists(base):
        return
    nom = f"registre_{dt.datetime.now():%Y%m%d_%H%M%S}.db"
    for d in dossiers_sauvegarde(base):
        try:
            os.makedirs(d, exist_ok=True)
            shutil.copy2(base, os.path.join(d, nom))
            anciennes = sorted(f for f in os.listdir(d) if f.startswith("registre_") and f.endswith(".db"))
            for f in anciennes[:-GARDER]:
                os.remove(os.path.join(d, f))
        except OSError as x:  # OneDrive absent ou verrouillé : la sauvegarde locale suffit
            log(f"Sauvegarde impossible dans {d} : {x}")


def restaurer(base):
    """Base absente : copie la sauvegarde la plus récente (locale ou OneDrive). Renvoie son chemin, ou None."""
    candidates = []
    for d in dossiers_sauvegarde(base):
        if os.path.isdir(d):
            candidates += [os.path.join(d, f) for f in os.listdir(d) if f.startswith("registre_") and f.endswith(".db")]
    if not candidates:
        return None
    derniere = max(candidates, key=os.path.basename)
    os.makedirs(os.path.dirname(base), exist_ok=True)
    shutil.copy2(derniere, base)
    return derniere


def construire(base=DB):
    os.makedirs(os.path.dirname(base), exist_ok=True)
    if not os.path.exists(base):
        source = restaurer(base)
        if source:
            log(f"Base absente : référentiel restauré depuis la sauvegarde {source}")
    dossiers = {nom.rsplit("_", 1)[-1]: nom for nom in os.listdir(SRC["donnees"])
                if os.path.isdir(os.path.join(SRC["donnees"], nom))}
    ref = charger_referentiel(base)
    if ref is None:  # pas de reconstruction de zéro : le référentiel (cohorte, numéros, projets, journal) vit dans la base
        sys.exit("Base du registre absente et aucune sauvegarde trouvée (data/sauvegardes ou OneDrive) : "
                 "copier une sauvegarde registre_*.db dans data/sauvegardes puis relancer.")

    tmp = base + ".construction"
    if os.path.exists(tmp):
        os.remove(tmp)
    con = sqlite3.connect(tmp)
    con.executescript(open(os.path.join(ICI, "schema.sql"), encoding="utf-8").read())

    csv_redcap = dernier_export_redcap(SRC["redcap_dossier"])
    csv_old = dernier_export_redcap_old(SRC["redcap_dossier"])
    sources = [("tuteur", SRC["tuteur"]), ("redcap", csv_redcap), ("donnees", SRC["donnees"])]
    if csv_old:
        sources.append(("redcap_old", csv_old))
    imp ={k: enregistrer_import(con, k, p) for k, p in sources}

    log("Lecture du fichier de recrutement")
    tuteur = lire_tuteur(SRC["tuteur"])
    log(f"Lecture de l'export REDCap ({os.path.basename(csv_redcap)}"
        + (f", complété par {os.path.basename(csv_old)})" if csv_old else ")"))
    redcap = lire_redcap(csv_redcap, csv_old)
    con.executemany("INSERT INTO source_tuteur VALUES (:ligne,:id_cinesio,:myshoulder,:nom,:prenom,:date_intervention,"
                    ":type,:epaule_ciblee,:pre,:post,:pre_post,:commentaire,:classification_hugo)",
                    [{**t, "myshoulder": t["myshoulder"] and str(t["myshoulder"])} for t in tuteur])
    con.executemany("INSERT INTO source_redcap VALUES (:id_redcap,:numpatient,:mys_case_code,:date_intervention,"
                    ":type_implant,:asa,:cms_pre,:cms_1an,:duree_sejour,:duree_intervention)", redcap.values())
    tuteur_par_id = collections.defaultdict(list)
    for t in tuteur:
        tuteur_par_id[t["id_cinesio"]].append(t)

    # --- Nouvelles épaules ---------------------------------------------------
    cohorte = ref["cohorte"]
    nouvelles, refus = detecter_nouvelles(cohorte, tuteur_par_id, dossiers, redcap)
    suivant = max((e["numero"] for e in cohorte), default=0) + 1
    for e in nouvelles:
        e["numero"] = suivant
        suivant += 1
    cohorte = cohorte + nouvelles
    if nouvelles:
        log(f"{len(nouvelles)} nouvelle(s) épaule(s) ajoutée(s) : n°{nouvelles[0]['numero']} à {nouvelles[-1]['numero']}")

    # --- Patients, identités, épaules ----------------------------------------
    patients = {}
    for e in cohorte:
        pid = e["id"]
        if pid not in patients:
            patients[pid] = con.execute("INSERT INTO patient (id_cinesio) VALUES (?)", (pid,)).lastrowid
            t0 = tuteur_par_id.get(pid, [{}])[0]
            con.execute("INSERT INTO identite (patient_id, nom, prenom, dossier) VALUES (?,?,?,?)",
                        (patients[pid], t0.get("nom"), " ".join(str(t0.get("prenom") or "").split()) or None,
                         dossiers.get(pid)))
        rc = redcap.get(e["id_redcap"] or "", {})
        tut = [t for t in tuteur_par_id.get(pid, []) if cote_texte(t["epaule_ciblee"]) == e["cote"]]
        e["patient_id"] = patients[pid]
        e["epaule_id"] = con.execute(
            "INSERT INTO epaule (patient_id, cote, numero, seance_pre, seance_post, id_redcap, myshoulder, origine, "
            "ajoutee_le, date_intervention, prothese) VALUES (?,?,?,?,?,?,?,?,?,?,?)",
            (patients[pid], e["cote"], e["numero"], e["seance_pre"], e["seance_post"], e["id_redcap"], e["myshoulder"],
             e["origine"], e["ajoutee_le"], rc.get("date_intervention") or (tut[0]["date_intervention"] if tut else None),
             {"1": "Anatomique", "2": "Anatomique totale", "3": "Inversée"}.get(rc.get("type_implant") or "", rc.get("type_implant")))
        ).lastrowid
        if e["origine"] == "automatique":
            anomalie(con, "info", "Ajout automatique",
                     f"Épaule ajoutée automatiquement le {e['ajoutee_le']} depuis le fichier de recrutement"
                     f"{' (ligne ' + str(e['ligne_tuteur']) + ')' if e.get('ligne_tuteur') else ''} : pré {e['seance_pre']}, "
                     f"post {e['seance_post']}, ID RedCap {e['id_redcap'] or 'non trouvé'}.", e["patient_id"], e["epaule_id"])
    for t, motif in refus:
        anomalie(con, "attention", "À ajouter",
                 f"Ligne {t['ligne']} : {t['nom']} {' '.join(str(t['prenom'] or '').split())} ({t['id_cinesio']}), "
                 f"post du {t['post']} : non ajoutée automatiquement, {motif}.", patients.get(t["id_cinesio"]), None,
                 "Fichier de recrutement")

    ecrire_projets(con, ref.get("projets") or {})
    ecrire_selection_asympto(con, ref.get("asympto"))
    for t, lignes in (ref.get("ensembles") or {}).items():  # référence et test, revue des répondeurs : recopiés tels quels
        if lignes:
            cols = list(lignes[0])
            con.executemany(f"INSERT INTO {t} ({', '.join(cols)}) VALUES ({', '.join('?' * len(cols))})",
                            [tuple(l[c] for c in cols) for l in lignes])

    # --- Séances ----------------------------------------------------------------
    log(f"Lecture des séances de {len(patients)} patients (Session.xlsx)")
    seances = {}  # (pid, dossier_seance) -> (seance_id, date, session)
    for pid, patient_id in patients.items():
        if not dossiers.get(pid):
            anomalie(con, "erreur", "Dossier de données", f"Aucun dossier de données ne se termine par _{pid}.", patient_id)
            continue
        chemin = os.path.join(SRC["donnees"], dossiers[pid])
        for s in seances_patient(dossiers, pid):
            info = lire_session(os.path.join(chemin, s, "Session.xlsx"))
            sid = con.execute("INSERT INTO seance (patient_id, date, dossier, cote_session, diagnostic, intervention_prevue, "
                              "taille_cm, masse_kg, eds) VALUES (?,?,?,?,?,?,?,?,?)",
                              (patient_id, iso(s[:8]), s, info and info["cote"], info and info["diagnostic"],
                               info and info["intervention"], info and info["taille"], info and info["masse"],
                               info and info["eds"])).lastrowid
            seances[(pid, s)] = (sid, iso(s[:8]), info)
            if info is None:
                anomalie(con, "attention", "Session.xlsx", f"Séance {s} sans Session.xlsx lisible.", patient_id)
                continue
            if info["naissance"]:
                con.execute("UPDATE identite SET date_naissance = COALESCE(date_naissance, ?) WHERE patient_id = ?",
                            (info["naissance"], patient_id))
            if info["sexe"]:
                sx = str(info["sexe"]).strip().lower()
                sexe = "F" if sx.startswith("f") else "M" if sx[:1] in ("h", "m") else None
                con.execute("UPDATE patient SET sexe = COALESCE(sexe, ?) WHERE id = ?", (sexe, patient_id))

    # --- Liens séance <-> épaule (dossiers gardés dans le référentiel) ----------
    for e in cohorte:
        pid = e["id"]
        for role, dossier in (("pre", e["seance_pre"]), ("post", e["seance_post"])):
            if not dossier or (pid, dossier) not in seances:
                anomalie(con, "erreur", "Séance introuvable", f"Séance {role} {dossier or '(non définie)'} absente du dossier de données.",
                         e["patient_id"], e["epaule_id"])
                continue
            sid, date, info = seances[(pid, dossier)]
            ligne, ecart, mode = trouver_ligne_tuteur(tuteur_par_id.get(pid, []), role, date, e["cote"])
            if mode == "decalee":
                anomalie(con, "info", "Date décalée",
                         f"Ligne {ligne} du fichier de recrutement : {role} décalé de {ecart} jour(s) par rapport au dossier {dossier}.",
                         e["patient_id"], e["epaule_id"], "Fichier de recrutement")
            elif mode in ("annee", "mois"):
                quoi = "l'année" if mode == "annee" else "le mois"
                anomalie(con, "info", "Date du tuteur",
                         f"Ligne {ligne} du fichier de recrutement : la date {role} ne diffère du dossier {dossier} que par "
                         f"{quoi}. {quoi.capitalize()} probablement mal saisi{'e' if mode == 'annee' else ''}. Date retenue : celle du dossier.",
                         e["patient_id"], e["epaule_id"], "Fichier de recrutement")
            con.execute("INSERT OR IGNORE INTO seance_epaule (seance_id, epaule_id, role, ligne_tuteur) VALUES (?,?,?,?)",
                        (sid, e["epaule_id"], role, ligne))
            e[role] = (sid, date, info)

    # --- Mesures cliniques ------------------------------------------------------
    def mesure(epaule_id, moment, variable, valeur, source):
        if valeur is None or valeur == "":
            return
        con.execute("INSERT INTO clinique (epaule_id, moment, variable, valeur, source, import_id) VALUES (?,?,?,?,?,?)",
                    (epaule_id, moment, variable, str(valeur), source, imp.get(source if source != "session" else "donnees")))

    for e in cohorte:
        rc = redcap.get(e["id_redcap"] or "", {})
        mesure(e["epaule_id"], "pre", "ASA", rc.get("asa"), "redcap")
        mesure(e["epaule_id"], "post", "ASA", rc.get("asa"), "redcap")  # ASA évalué une fois, repris au post comme dans POSTOP
        mesure(e["epaule_id"], "pre", "CMS", rc.get("cms_pre"), "redcap")
        mesure(e["epaule_id"], "post", "CMS", rc.get("cms_1an"), "redcap")
        mesure(e["epaule_id"], "intervention", "Durée séjour (j)", rc.get("duree_sejour"), "redcap")
        mesure(e["epaule_id"], "intervention", "Durée intervention (min)", rc.get("duree_intervention"), "redcap")
        for role in ("pre", "post"):
            if role in e:
                info = e[role][2]
                mesure(e["epaule_id"], role, "EVA", eva(info, e["cote"]), "session")
                if info:  # douleur de chaque tâche ANALYTIC (1 à 4, ordre de TACHES_EVA), côté de l'épaule
                    dl = douleurs(info, e["cote"])
                    for k, t in enumerate(TACHES_EVA, start=1):
                        mesure(e["epaule_id"], role, f"EVA ANALYTIC{k}", dl.get(t), "session")
                    dl = douleurs(info, e["cote"], "douleur_fonc")  # tâches fonctionnelles (FUNCTIONAL1 à 4)
                    for k, t in enumerate(TACHES_EVA_FONCTIONNEL, start=1):
                        mesure(e["epaule_id"], role, f"EVA FUNCTIONAL{k}", dl.get(t), "session")
                if info:
                    mesure(e["epaule_id"], role, "Taille (cm)", info["taille"], "session")
                    mesure(e["epaule_id"], role, "Masse (kg)", info["masse"], "session")
            for var, val in ref["inst_m"].get((e["numero"], role), {}).items():
                mesure(e["epaule_id"], role, var, val, "classification")

    groupes = collections.defaultdict(dict)
    for eid, moment, var, val, src in con.execute("SELECT epaule_id, moment, variable, valeur, source FROM clinique"):
        groupes[(eid, moment, var)][src] = val
    for (eid, moment, var), vals in groupes.items():
        ordre = PRIORITES.get(var)
        src = next((s for s in ordre if s in vals), None) if ordre else None
        if src is None:
            continue
        refv = nombre(vals[src])
        autres = [f"{s} : {v}" for s, v in vals.items() if s != src and
                  (nombre(v) is None or refv is None or abs(nombre(v) - refv) > 0.01) and str(v) != str(vals[src])]
        con.execute("INSERT INTO mesure VALUES (?,?,?,?,?,?)", (eid, moment, var, vals[src], src, "; ".join(autres) or None))
    for e in cohorte:  # la latéralité suit l'épaule analysée
        for moment in ("pre", "post"):
            con.execute("INSERT INTO mesure VALUES (?,?,?,?,?,?)",
                        (e["epaule_id"], moment, "Latéralité", "1" if e["cote"] == "G" else "0", "cohorte", None))

    # --- Disponibilité des données (feuille Validity) ---------------------------
    # Dossier Registre du calcul COHORTE (ExportRegistre.m) : seule sortie du pipeline lue par le registre
    log("Lecture de la disponibilité des données (pipeline)")
    dossier_reg = SRC.get("registre_matlab") or ""
    resultats_reg, courbes_reg, run_reg = lire_registre_matlab(dossier_reg)
    imp["disponibilite"] = enregistrer_import(con, "pipeline", os.path.join(dossier_reg, "controles.csv"))
    codes_da, lignes_da = lire_controles(os.path.join(dossier_reg, "controles.csv"))
    verifier_export(run_reg, resultats_reg, courbes_reg, sum(len(v) for v in lignes_da.values()))
    pipeline = {c for c, _, _ in codes_da if any(valeur_grille(l.get(c)) is not None for l in lignes_da.values())}
    variables = [v for v in ref["variables"] if (v[1], v[2]) in REGLES or v[0] in pipeline]
    if VARIABLE_SCORE_MM not in variables:  # après SCoRE Quality (ou en fin de liste)
        i = next((k for k, v in enumerate(variables) if v[1:] == ("Cinématique", "SCoRE Quality")), len(variables) - 1)
        variables.insert(i + 1, VARIABLE_SCORE_MM)
    if VARIABLE_FORCE_KG not in variables:  # après Puissance|Force (ou en fin de liste)
        i = next((k for k, v in enumerate(variables) if v[1:] == ("Puissance", "Force")), len(variables) - 1)
        variables.insert(i + 1, VARIABLE_FORCE_KG)
    for k, var in enumerate(CARDAN_REGLES):  # après SCoRE (mm), dans l'ordre HT, GH, ST
        if var not in variables:
            i = next((j for j, v in enumerate(variables) if v == VARIABLE_SCORE_MM), len(variables) - 1)
            variables.insert(i + 1 + k, var)

    def origine(c, g, n):
        return "regle" if (g, n) in REGLES else "pipeline"

    con.executemany("INSERT INTO variable VALUES (?,?,?,?,?)",
                    [(c, g, n, i, origine(c, g, n)) for i, (c, g, n) in enumerate(variables)])
    imp["cor"] = enregistrer_import(con, "qualite_cor", os.path.join(dossier_reg, "resultats.csv"))
    flags = flags_cor(resultats_reg)
    code_de = {(g, n): c for c, g, n in variables}
    code_id = next((c for c, _, n in codes_da if n == "ID Cinésiologie"), None)
    for e in cohorte:
        dossier = dossiers.get(e["id"])
        f = flags.get(e["numero"]) if (flags.get(e["numero"]) or {}).get("id") in (None, e["id"]) else None
        for (role, g, n), v in regles_validity(os.path.join(SRC["donnees"], dossier) if dossier else None, e["cote"], f).items():
            if v is not None and (g, n) in code_de:
                con.execute("INSERT INTO disponibilite VALUES (?,?,?,?,?)", (e["epaule_id"], role, code_de[(g, n)], str(v), "regle"))
        # Force du dynamomètre (kg) du côté opéré, notée dans Session.xlsx de la séance ; séance lue sans valeur
        # en kg = « Non mesurée » (2022 et début 2023 : force jamais notée, vérifié le 26.11.2026)
        for role in ("pre", "post"):
            s = seances.get((e["id"], e.get("seance_" + role)))
            if not s or not s[2]:
                continue
            kg = (s[2].get("force") or {}).get(e["cote"])
            con.execute("INSERT INTO disponibilite VALUES (?,?,?,?,?)",
                        (e["epaule_id"], role, VARIABLE_FORCE_KG[0],
                         fiches.nombre_texte(kg) if kg is not None else FORCE_NON_MESUREE, "regle"))
        # Les lignes du pipeline sont numérotées comme PatientSelection : on vérifie l'ID avant de les prendre
        ligne_pre = lignes_da.get((e["numero"], "Pre"))
        traitee = ligne_pre is not None and str(ligne_pre.get(code_id) or "").strip() == e["id"]
        if not traitee:
            anomalie(con, "attention", "Pipeline",
                     "Pas encore dans le dernier reprocessing (Registre/controles.csv) : copier PatientSelection "
                     "depuis l'onglet Exports et relancer le pipeline.", e["patient_id"], e["epaule_id"])
        for role, examen in (("pre", "Pre"), ("post", "Post")):
            if traitee:
                ligne = lignes_da.get((e["numero"], examen), {})
                for c, _, _ in variables:
                    v = valeur_grille(ligne.get(c)) if c in pipeline else None
                    if v is not None:
                        con.execute("INSERT INTO disponibilite VALUES (?,?,?,?,?)", (e["epaule_id"], role, c, v, "pipeline"))
            for c, v in ref["inst_v"].get((e["numero"], role), {}).items():
                if v is not None and c in {x[0] for x in variables}:
                    con.execute("INSERT INTO disponibilite VALUES (?,?,?,?,?)", (e["epaule_id"], role, c, v, "feuille"))

    # --- Résultats biomécaniques du pipeline (ExportRegistre.m) ---------------
    if dossier_reg:
        log("Lecture des résultats du pipeline (Registre)")
        imp["registre"] = enregistrer_import(con, "pipeline_resultats", os.path.join(dossier_reg, "run.json"))
        resultats, courbes, run = resultats_reg, courbes_reg, run_reg
        par_cle = {(e["numero"], e["id"], e["cote"]): e["epaule_id"] for e in cohorte}
        par_num = {(e["numero"], e["id"]): e["epaule_id"] for e in cohorte}
        orphelins = collections.Counter()

        def epaule_de(r):
            """Épaule opérée d'une ligne du pipeline : numéro, ID et côté ; pour les épaules asymptomatiques
            (sources « ...Asym ») et l'éligibilité controlatérale, numéro et ID seulement."""
            try:
                num, pid = int(r["numero"]), str(r["patient_id"]).strip()
            except (ValueError, KeyError, TypeError):
                return None
            controlat = r["source"].endswith("Asym") or r["source"] == "Eligibilite"
            eid = par_num.get((num, pid)) if controlat else par_cle.get((num, pid, COTE_CODE.get(r["cote"], r["cote"])))
            if eid is None:
                orphelins[f"n°{r.get('numero')} {r.get('patient_id')} {r.get('cote')}"] += 1
            return eid

        resultats = fusionner_posture(resultats)
        con.executemany("INSERT INTO resultat VALUES (?,?,?,?,?,?)",
                        [(eid, r["source"], r["tache"] or None, r["moment"] or None, r["variable"], r["valeur"])
                         for r in resultats if r.get("valeur") not in (None, "") and (eid := epaule_de(r)) is not None])
        # Thorax en élévation (départ, au pic, variation, min et max de la flexion et de l'inclinaison latérale) :
        # sources « Thorax » et « ThoraxAsym » de resultats.csv (Registre/ThoraxRows.m, feuilles
        # Thorax_Flexion_Signed de Posture_Summary.xlsx avant la phase 3), insérées avec les autres résultats
        lignes_c = []
        for r in courbes:
            eid = epaule_de(r)
            if eid is None:
                continue
            pts = [nombre(r.get(f"p{i}")) for i in range(101)]
            lignes_c.append((eid, r["source"], r["tache"] or None, r["moment"], r["articulation"], json.dumps(pts)))
        con.executemany("INSERT INTO courbe VALUES (?,?,?,?,?,?)", lignes_c)
        # Saut de cardan : « Aucun », ou les tâches et composantes touchées (« ANALYTIC1 HTZ ») ; rien sans courbes brutes
        sauts, brutes = collections.defaultdict(list), set()
        for eid, src, tache, moment, art, pts in lignes_c:
            if src != "Brut" or tache not in CARDAN_TACHES:
                continue
            brutes.add((eid, moment))
            p = [x for x in json.loads(pts) if x is not None]
            for var, comps in CARDAN_REGLES.items():
                if art in comps and any(abs(b - a) > CARDAN_SEUIL for a, b in zip(p, p[1:])):
                    sauts[(eid, moment, var)].append(f"{tache} {art}")
        con.executemany("INSERT INTO disponibilite VALUES (?,?,?,?,?)",
                        [(eid, moment, var[0], ", ".join(sorted(sauts[(eid, moment, var)])) or CARDAN_AUCUN, "regle")
                         for eid, moment in sorted(brutes) if moment in ("pre", "post") for var in CARDAN_REGLES])
        if orphelins:
            anomalie(con, "attention", "Pipeline",
                     f"{sum(orphelins.values())} résultat(s) du pipeline ne correspondent à aucune épaule (numéro, ID et côté) : "
                     f"{', '.join(list(orphelins)[:8])}{'…' if len(orphelins) > 8 else ''}. Relancer le pipeline avec la "
                     f"PatientSelection actuelle.", None, None, "Pipeline")
        if run and not any(x["date"] == run.get("date") for x in ref["executions"]):
            ref["executions"].append(dict(date=run.get("date"), machine=run.get("machine"), commit_code=run.get("commit"),
                                          nb_epaules=run.get("nb_epaules"), nb_valeurs=run.get("nb_valeurs"),
                                          nb_courbes=run.get("nb_courbes"), vue_le=dt.datetime.now().strftime("%Y-%m-%d %H:%M")))
        log(f"{len(resultats)} valeurs et {len(courbes)} courbes du pipeline lues")

    # --- Fiches PREOP et POSTOP ---------------------------------------------------
    # Instantané des feuilles PREOP, POSTOP et ASYMPTO de l'ancien Patient_classification, gardé dans la base
    ref["inst_f"] = ref.get("inst_f") or {}
    construire_fiches(con, cohorte, redcap, ref["inst_f"])
    construire_asympto(con, cohorte, ref["inst_f"], imp)

    # Cluster de l'avant-bras : 5 marqueurs attendus
    code_f = next((c for c, g, n in variables if g == "Cinématique" and n == "Type (N)" and c.endswith("|3")), None)
    for eid, role, v in con.execute("SELECT epaule_id, role, valeur FROM disponibilite WHERE variable = ? AND source = 'pipeline'",
                                    (code_f,)).fetchall():
        if v != "F (5)":
            pid = con.execute("SELECT patient_id FROM epaule WHERE id = ?", (eid,)).fetchone()[0]
            anomalie(con, "info", "Cluster F", f"Cluster de l'avant-bras {v} au {role} : 5 marqueurs attendus.", pid, eid, "Pipeline")

    # --- Référentiel conservé ---------------------------------------------------
    con.executemany("INSERT INTO execution VALUES (:date,:machine,:commit_code,:nb_epaules,:nb_valeurs,:nb_courbes,:vue_le)",
                    ref["executions"])
    con.executemany("INSERT INTO instantane_validity VALUES (?,?,?,?)",
                    [(n, role, c, v) for (n, role), d in ref["inst_v"].items() for c, v in d.items() if v is not None])
    con.executemany("INSERT INTO instantane_mesure VALUES (?,?,?,?)",
                    [(n, moment, var, v) for (n, moment), d in ref["inst_m"].items() for var, v in d.items() if v is not None])
    con.executemany("INSERT INTO instantane_fiche VALUES (?,?,?,?)",
                    [(f, n, l, v) for (f, n), d in ref["inst_f"].items() for l, v in d.items() if v is not None])

    # --- Dictionnaire des données -------------------------------------------------
    con.executemany("INSERT INTO indication (rubrique, donnee, definition, source, emplacement, regle) VALUES (?,?,?,?,?,?)",
                    lignes_indication(INDICATIONS))
    for c, g, n in variables:
        if (c, g, n) == VARIABLE_FORCE_KG:
            ligne = (f"Validity · {g}", n, "Force isométrique du deltoïde au dynamomètre, côté opéré", "Session.xlsx",
                     "Feuille Cinesiologie : lignes Isometric_right (épaule droite) et Isometric_left (épaule gauche), "
                     "valeur en kg notée par l'opérateur",
                     "Valeur notée telle quelle (0 kg = contraction impossible) ; « Non mesurée » quand la séance "
                     "ne note aucune valeur en kg (2022 et début 2023)")
        elif (c, g, n) in CARDAN_REGLES:
            comps = CARDAN_REGLES[(c, g, n)]
            ligne = (f"Validity · {g}", n, "Saut de cardan (gimbal lock) sur les élévations", "Pipeline MATLAB",
                     f"Registre/courbes.csv : source Brut, ANALYTIC1 et ANALYTIC2, composantes {', '.join(comps)} (cycle retenu)",
                     f"Saut de plus de {CARDAN_SEUIL}° entre deux points consécutifs ; sinon « {CARDAN_AUCUN} »"
                     + (". La rotation axiale HTY n'est pas comptée (passage de +180° à -180° sans effet)"
                        if (c, g, n) == VARIABLE_CARDAN else ""))
        elif origine(c, g, n) == "pipeline":
            ligne = (f"Validity · {g}", n, None, "Pipeline MATLAB",
                     f"Registre/controles.csv : {g} / {n} (ComputeDataAvailability.m, DataAvailabilityTable.m)",
                     "Valeur du dernier reprocessing")
        else:
            score = n.startswith("SCoRE")
            ligne = (f"Validity · {g}", n, None, "Pipeline MATLAB" if score else "Dossiers CT",
                     ("Registre/resultats.csv : QualiteCoR / SCoRE_Residual_mean_mm (pré, post)" if n == "SCoRE (mm)"
                      else "Registre/resultats.csv : QualiteCoR / Flag (pré, post)") if score else "Data/<patient>/CT/*.stl",
                     REGLES_TEXTE.get((g, n)))
        con.execute("INSERT INTO indication (rubrique, donnee, definition, source, emplacement, regle) VALUES (?,?,?,?,?,?)", lignes_indication([ligne])[0])

    catalogue_sources(con)
    ecrire_dictionnaire(con)
    ecrire_journal(con, ref.get("journal"))
    log("Contrôles de cohérence")
    controles(con, cohorte, tuteur, tuteur_par_id, redcap, ref["inst_m"], seances, patients)

    con.commit()
    con.close()
    sauvegarder(base)  # état précédent, avant remplacement
    os.replace(tmp, base)
    log(f"Base écrite : {base} ({len(cohorte)} épaules)")


def construire_fiches(con, cohorte, redcap, inst_f):
    """Tables fiche_colonne et fiche (voir fiches.py). La valeur vivante prime ; vide -> ancienne valeur
    de la feuille (source « feuille »), sauf pour les colonnes codées depuis le texte de Session.xlsx."""
    for feuille, cols in fiches.FEUILLES.items():
        con.executemany("INSERT INTO fiche_colonne VALUES (?,?,?,?,?,?,?,?)",
                        [(feuille, l, i, g, c, s, e, r) for i, (l, g, c, s, e, r) in enumerate(cols)])
        con.executemany("INSERT INTO indication (rubrique, donnee, definition, source, emplacement, regle) VALUES (?,?,?,?,?,?)",
                        lignes_indication([(f"{feuille} · {g}", c, None, s, e, r) for l, g, c, s, e, r in cols]))
    mesures = collections.defaultdict(dict)
    for eid, moment, var, val, src in con.execute("SELECT epaule_id, moment, variable, valeur, source FROM mesure"):
        mesures[(eid, moment)][var] = (val, src)
    resultats = collections.defaultdict(dict)
    for eid, src, tache, moment, var, val in con.execute("SELECT epaule_id, source, tache, moment, variable, valeur FROM resultat"):
        resultats[eid].setdefault((src, tache, moment, var), val)
    ident = {r[0]: r[1:] for r in con.execute(
        "SELECT p.id, i.nom, i.prenom, i.date_naissance, p.sexe FROM patient p JOIN identite i ON i.patient_id = p.id")}
    texte = {f"session|{l}" for l in fiches.lettres("M", 12) + fiches.lettres("Z", 15)}  # codage du texte : pas de reprise
    lignes = []
    for e in cohorte:
        nom, prenom, naissance, sexe = ident.get(e["patient_id"], (None,) * 4)
        seance = {r: dict(dossier=e[r][0], date=e[r][1], info=e[r][2]) for r in ("pre", "post") if r in e}
        rc = fiches.Redcap((redcap.get(e["id_redcap"] or "") or {}).get("_lignes"))
        for feuille in ("PREOP", "POSTOP"):
            moment = "post" if feuille == "POSTOP" else "pre"
            ep = dict(numero=e["numero"], cote=e["cote"], nom=nom, prenom=prenom, naissance=naissance, sexe=sexe,
                      seance=seance.get(moment), seance_pre=seance.get("pre"), rc=rc,
                      mesures=mesures.get((e["epaule_id"], moment), {}), resultats=resultats.get(e["epaule_id"], {}))
            vals = fiches.calculer(feuille, ep)
            if feuille == "PREOP" and vals["M"][0] == "1" and not any(vals[l][0] == "1" for l in fiches.lettres("N", 11)):
                anomalie(con, "attention", "Diagnostic",
                         f"Aucun diagnostic codable du côté de l'épaule dans Session.xlsx de la séance pré ({vals['M'][2]}) : "
                         "colonnes Pathologie à 0.", e["patient_id"], e["epaule_id"], "Session.xlsx")
            for l, val, src, detail in lignes_fiche(lignes, e["epaule_id"], feuille, vals, inst_f.get((feuille, e["numero"]), {}), texte):
                # Inversions diamètre / inclinaison REDCap : corrigées ici, suivies dans le Journal (pas dans les Contrôles)
                if detail and detail.startswith("Code REDCap") and feuille == "PREOP":
                    anomalie(con, "info", "REDCap", f"{detail}, laissé vide (R) dans PREOP et POSTOP.", e["patient_id"],
                             e["epaule_id"], "REDCap")
    con.executemany("INSERT INTO fiche VALUES (?,?,?,?,?,?,?,?)", lignes)


def journal_initial(con):
    """Journal prérempli à sa création : décisions prises et points ouverts au 22.11.2026."""
    inv = [n for (n,) in con.execute(
        "SELECT e.numero FROM fiche f JOIN epaule e ON e.id = f.epaule_id WHERE f.feuille = 'PREOP' AND f.lettre = 'AP' "
        "AND f.detail LIKE 'Corrigé :%' ORDER BY e.numero")]
    walch = [n for (n,) in con.execute(
        "SELECT e.numero FROM fiche f JOIN epaule e ON e.id = f.epaule_id WHERE f.feuille = 'PREOP' AND f.detail LIKE 'Code REDCap%walch%' "
        "ORDER BY e.numero")]
    D, P = "decision", "point"
    return [
        ("2026-11-21", D, "Fiches PREOP / POSTOP", "Opérateur : toujours Nicolas Holzer (règle définitive, REDCap non lu)."),
        ("2026-11-21", D, "Fiches PREOP / POSTOP", "REDCap fait foi sur l'ancienne feuille Patient_classification (ASA, complications, "
                                                  "type) : les écarts relevés étaient des erreurs de saisie."),
        ("2026-11-21", D, "Fiche POSTOP · Type", "1 prothèse primaire, 0 secondaire (révision) : révision si REDCap l'indique ou si une "
                                                 "prothèse est déjà notée du côté de l'épaule dans Session.xlsx."),
        ("2026-11-21", D, "Fiche PREOP · Pathologie et antécédents", "Un seul diagnostic et un seul antécédent principal par épaule "
         "(convention de l'ancienne feuille), côté de l'épaule seulement. Le nouveau format codera tous les éléments (phase 3)."),
        ("2026-11-21", D, "Posture", "Inclinaison thoracique = tâche ANALYTIC2 (identique à l'ancienne feuille : 364 valeurs sur 364)."),
        ("2026-11-21", D, "Complications", "Pas d'instance du formulaire répété complication_postop = 0 ; R seulement sans dossier REDCap."),
        ("2026-11-21", D, "Contrôles internes", "Les écarts avec l'ancienne feuille Patient_classification restent des contrôles "
                                                "internes, non affichés dans le site."),
        ("2026-11-22", D, "Contrôles", "Catégories retirées : espaces cachés, cluster F, date décalée, séance non rattachée, "
                                       "séance partagée, post différent."),
        ("2026-11-22", D, "Douleur (EVA)", "Colonne du côté analysé, repli sur l'autre colonne si elle est vide (même règle que "
         "ComputePatientInfos, EVA_fallback) : 12 séances pré de 2022 de l'ancien modèle de Session.xlsx."),
        ("2026-11-22", D, "Tableau de bord", "Épaules améliorées / aggravées selon les MCID de Simovitch et al., J Shoulder Elbow Surg "
         "2018;27(2):298-305 : douleur 1,6 point, élévation antérieure 12°, abduction 7°, rotation externe 3° ; rotation interne 10° indicatif."),
        ("2026-11-22", D, "Pipeline MATLAB", "Une seule relance complète, à la phase 4bis (vérification globale), après le stockage des données."),
        ("2026-11-22", P, "REDCap · géométrie", f"Diamètre de la tête et inclinaison humérale inversés dans REDCap pour {len(inv)} épaules "
         f"(n°{', '.join(map(str, inv))}) : ancienne erreur de saisie, corrigée automatiquement dans le site. À corriger dans REDCap."),
        ("2026-11-22", P, "REDCap · Walch", f"Code 3 sans libellé connu (n°{', '.join(map(str, walch)) or '—'}), laissé en R : "
                                            "demander sa signification."),
        ("2026-11-22", P, "REDCap · ID manquants", "4 épaules sans ID RedCap : n°26, 81, 83, 134."),
        ("2026-11-22", P, "Cluster F", "Cluster de l'avant-bras à 3 marqueurs au lieu de 5 : retraitement complet des C3D (phase 4bis)."),
        ("2026-11-22", P, "Fichier du tuteur", "Corrections à transmettre : dates lignes 105, 270, 271, 273 ; « 2026Fevrier » ligne 455."),
        ("2026-11-22", P, "Phase 2 · Biomécanique", "Relancer MATLAB (phase 4bis) pour la colonne Asymptomatiques et les courbes ; "
                                                    "vérifier le code MATLAB modifié (checkcode, VPN)."),
        ("2026-11-22", P, "MCID", "Lire le texte intégral de Simovitch 2018 pour les MCID propres à la prothèse inversée."),
        ("2026-11-22", P, "Shoulder_Dev", "Commiter les changements MATLAB de la phase 2 (export Registre complet)."),
    ]


TABLES_PROJET = ("projet", "projet_critere", "projet_exclusion", "projet_version", "projet_valeur_ecartee", "projet_fichier")

# Exceptions REDCap connues, gardées volontairement (REDCap n'est pas modifié) : ID RedCap -> (numpatient dans
# REDCap, ID dossier du registre, explication). Lues dans config.local.json (redcap_numpatient_connus), car ce sont
# des identifiants de patients : jamais dans le code. Sans effet ailleurs : l'ajout automatique d'épaules ne
# concerne pas une épaule déjà dans la cohorte, et les fiches lisent REDCap par ID RedCap.
REDCAP_NUMPATIENT_CONNUS = {k: tuple(v) for k, v in (CFG.get("redcap_numpatient_connus") or {}).items()}


def ecrire_projets(con, projets):
    """Référentiel des projets ; à la création, projet Classification rTSA avec les critères du tableau de statut."""
    if projets.get("projet") is None:
        pid = con.execute("INSERT INTO projet (code, nom, description, cree_le) VALUES (?,?,?,?)",
                          ("CLASSIF", "Classification rTSA", "Classification des épaules opérées (prothèse inversée)",
                           dt.date.today().isoformat())).lastrowid
        for k in range(1, 5):
            con.execute("INSERT INTO projet_critere (projet_id, ordre, definition) VALUES (?,?,?)",
                        (pid, k, json.dumps({"type": "statut", "code": f"Mouvements|Analytical {k}|1", "population": "prepost"})))
        return
    for t in TABLES_PROJET:
        lignes = projets.get(t) or []
        if lignes:
            cols = list(lignes[0])
            con.executemany(f"INSERT INTO {t} ({', '.join(cols)}) VALUES ({', '.join('?' * len(cols))})",
                            [tuple(l[c] for c in cols) for l in lignes])


def ecrire_selection_asympto(con, lignes):
    """Liste des épaules asymptomatiques du pipeline (table selection_asympto) ; à la première mise à jour après la
    refonte, créée depuis AsymptomaticSelection de userCommands_Multi.m (commentaire % n° = épaule opérée)."""
    if lignes is None:
        try:
            sel = lire_selection(SRC["user_commands"], "AsymptomaticSelection")
        except (IndexError, OSError):
            log("AsymptomaticSelection introuvable : liste des épaules asymptomatiques vide")
            return
        jour = dt.date.today().isoformat()
        lignes = [dict(id=k + 1, id_dossier=a["id"], cote=a["code"], condition=a["cle3"].upper(), seance=a["cle4"],
                       numero=a["numero"], note="Reprise de userCommands_Multi.m", modifie_le=jour) for k, a in enumerate(sel)]
        log(f"Liste des épaules asymptomatiques créée depuis userCommands_Multi.m ({len(lignes)} épaules)")
    con.executemany("INSERT INTO selection_asympto VALUES (:id,:id_dossier,:cote,:condition,:seance,:numero,:note,:modifie_le)",
                    lignes)


def ecrire_dictionnaire(con):
    """Dictionnaire des facteurs (facteurs.json, PLAN_FACTEURS.md phase 1) dans la base : à quel domaine et quel facteur
    appartient chaque source (groupe de fiche, groupe du tableau de statut, famille de sorties du pipeline)."""
    with open(os.path.join(ICI, "facteurs.json"), encoding="utf-8") as f:
        dico = json.load(f)
    facteurs = {}
    for fx in dico["facteurs"]:
        for nom, roles in fx["bulles"]:
            facteurs.setdefault(nom, []).append(fx["n"])
    lignes = []
    for ordre, d in enumerate(dico["domaines"]):
        fx = ",".join(map(str, facteurs.get(d["nom"], [])))
        for type_, cles in d["sources"].items():
            lignes += [(d["nom"], fx, ordre, type_, c) for c in cles]
        if not any(d["sources"].values()):
            lignes.append((d["nom"], fx, ordre, None, None))
    con.executemany("INSERT INTO dictionnaire (domaine, facteurs, ordre, type, cle) VALUES (?,?,?,?,?)", lignes)
    log(f"Dictionnaire des facteurs : {len(dico['domaines'])} domaines, {len(lignes)} sources rattachées")


def ecrire_journal(con, journal):
    if journal is None:  # première fois : journal prérempli
        con.executemany("INSERT INTO journal (date, type, sujet, texte) VALUES (?,?,?,?)", journal_initial(con))
        return
    con.executemany("INSERT INTO journal VALUES (:id,:date,:type,:sujet,:texte,:statut,:ferme_le)", journal)


def lignes_fiche(sortie, epaule_id, feuille, vals, ancien, texte=frozenset()):
    """Ajoute à sortie les lignes de la table fiche d'une épaule ; renvoie (lettre, valeur, source, détail).
    Source vivante vide -> valeur saisie dans Patient_classification (source « feuille »)."""
    out = []
    for l, *_ in fiches.FEUILLES[feuille]:
        val, src, detail = vals.get(l, (None, None, None))
        a = ancien.get(l)
        if val is None and fiches.normaliser(a) is not None and f"{src}|{l}" not in texte:
            val, src, detail = a, "feuille", "Source vide : valeur saisie dans Patient_classification"
        # contrôle interne : 1 différente de l'ancienne feuille, 2 nouvelle (vide ou R dans la feuille)
        ecart = 0 if not ancien or fiches.egal(val, a) else 2 if fiches.normaliser(a) is None else 1
        sortie.append((epaule_id, feuille, l, val, src, detail, a, ecart))
        out.append((l, val, src, detail))
    return out


def construire_asympto(con, cohorte, inst_f, imp):
    """Feuille ASYMPTO : épaules controlatérales de la liste du registre (table selection_asympto, lue aussi par
    MATLAB), rattachées à l'épaule opérée du même patient. Valeurs des sources « ...Asym » et Eligibilite de
    Registre/resultats.csv."""
    selection = [dict(id=r[0], code=r[1], cle3=r[2], cle4=r[3], numero=r[4]) for r in con.execute(
        "SELECT id_dossier, cote, condition, seance, numero FROM selection_asympto ORDER BY id")]
    if not selection:
        log("Liste des épaules asymptomatiques vide : feuille ASYMPTO vide")
        return
    mesures = collections.defaultdict(dict)
    for eid, moment, var, val, src in con.execute("SELECT epaule_id, moment, variable, valeur, source FROM mesure"):
        mesures[(eid, moment)][var] = (val, src)
    ident = {r[0]: r[1:] for r in con.execute(
        "SELECT p.id, i.nom, i.prenom, i.date_naissance, p.sexe FROM patient p JOIN identite i ON i.patient_id = p.id")}
    par_id = collections.defaultdict(list)
    for e in cohorte:
        par_id[e["id"]].append(e)
    # Export Registre du pipeline : {(épaule, source, tâche, moment): {variable: valeur}}
    reg = collections.defaultdict(dict)
    for eid, src, tache, moment, var, val in con.execute(
            "SELECT epaule_id, source, tache, moment, variable, valeur FROM resultat "
            "WHERE source LIKE '%Asym' OR source = 'Eligibilite'"):
        reg[(eid, src, tache, moment)][var] = val
    lignes = []
    for a in selection:
        cote_asym, cond = COTE_CODE.get(a["code"], a["code"]), a["cle3"].upper()
        ops = [e for e in par_id.get(a["id"], []) if e["cote"] != cote_asym]
        if not ops:
            anomalie(con, "erreur", "Asymptomatique", f"Liste asymptomatique : {a['id']} {a['code']} sans épaule opérée de "
                     "l'autre côté dans la cohorte.", None, None, "Registre")
            continue
        e = next((x for x in ops if x["numero"] == a["numero"]), ops[0])
        if e["numero"] != a["numero"]:
            anomalie(con, "info", "Asymptomatique", f"Liste asymptomatique : n°{a['numero']} indiqué pour {a['id']}, "
                     f"épaule opérée n°{e['numero']}.", e["patient_id"], e["epaule_id"], "Registre")
        moment = "post" if cond == "POST" else "pre"
        seance = {r: dict(date=e[r][1], info=e[r][2]) for r in ("pre", "post") if r in e}
        textes = [l for r in ("pre", "post") if r in seance and seance[r]["info"]
                  for k in ("diagnostics", "interventions", "antecedents") for l in seance[r]["info"].get(k) or []]
        nom, prenom, naissance, sexe = ident.get(e["patient_id"], (None,) * 4)
        E = e["epaule_id"]
        ep = dict(numero=e["numero"], cote=e["cote"], cote_asym=cote_asym, condition=cond, nom=nom, prenom=prenom,
                  naissance=naissance, sexe=sexe, seance=seance.get(moment), seance_pre=seance.get("pre"),
                  rc=fiches.Redcap(None), mesures=mesures.get((E, moment), {}), resultats={},
                  elig=reg.get((E, "Eligibilite", None, None)),
                  score_mm=(reg.get((E, "QualiteCoRAsym", None, moment)) or {}).get("SCoRE_Residual_mean_mm"),
                  func=reg.get((E, "FonctionnelAsym", fiches.TACHE_CINE, moment)) or {},
                  clin=reg.get((E, "CliniqueAsym", fiches.TACHE_CINE, moment)) or {},
                  posture=reg.get((E, "PostureAsym", fiches.TACHE_POSTURE, moment)), seances_textes=textes)
        vals = fiches.calculer_asympto(ep)
        lignes_fiche(lignes, e["epaule_id"], "ASYMPTO", vals, inst_f.get(("ASYMPTO", e["numero"]), {}))
    con.executemany("INSERT INTO fiche VALUES (?,?,?,?,?,?,?,?)", lignes)


# ---------------------------------------------------------------------------
# Contrôles
# ---------------------------------------------------------------------------
def controles(con, cohorte, tuteur, tuteur_par_id, redcap, inst_m, seances, patients):
    utilisees = collections.Counter()
    for e in cohorte:
        for role in ("pre", "post"):
            if role in e:
                utilisees[e[role][0]] += 1

    for e in cohorte:
        pid, cote, num = e["id"], e["cote"], e["numero"]
        P, E = e["patient_id"], e["epaule_id"]

        # Côté de la séance (Session.xlsx) vs côté de l'épaule
        for role in ("pre", "post"):
            if role not in e:
                continue
            sid, date, info = e[role]
            if info and info["cote"] and info["cote"] not in (cote, "DG"):
                texte = str(info["intervention"] or "").lower()
                cote_prevue = "G" if "gauche" in texte else "D" if "droit" in texte else None
                if utilisees[sid] > 1 or (role == "post" and cote_prevue == info["cote"]):
                    anomalie(con, "info", "Séance partagée",
                             f"La séance {role} du {date} sert aux deux épaules ; Session.xlsx indique {info['cote']}. "
                             f"Latéralité et EVA prises sur l'épaule {cote}.", P, E, "Session.xlsx")
                else:
                    anomalie(con, "attention", "Côté incohérent",
                             f"Séance {role} du {date} : Session.xlsx indique {info['cote']}, l'épaule est {cote}.", P, E, "Session.xlsx")
            elif role == "post" and utilisees[sid] > 1:
                anomalie(con, "info", "Séance partagée", f"La séance post du {date} sert aussi à l'autre épaule.", P, E)

        # Code MyShoulder et REDCap
        ms = e["myshoulder"] or ""
        if ms and cote_myshoulder(ms) and cote_myshoulder(ms) != cote:
            anomalie(con, "attention", "MyShoulder", f"Le code MyShoulder ({ms}) indique l'autre côté.", P, E)
        rid = e["id_redcap"]
        if not rid:
            anomalie(con, "attention", "REDCap", "Pas d'ID RedCap.", P, E)
        elif rid not in redcap:
            anomalie(con, "erreur", "REDCap", f"L'ID RedCap {rid} n'existe pas dans l'export.", P, E)
        else:
            rc = redcap[rid]
            connu = REDCAP_NUMPATIENT_CONNUS.get(rid)
            if connu and (rc["numpatient"], pid) == connu[:2]:
                anomalie(con, "info", "REDCap", f"Exception connue : l'ID RedCap {rid} porte le numpatient {connu[0]} dans "
                                                f"REDCap au lieu de {connu[1]}. {connu[2]}", P, E)
            elif rc["numpatient"] and rc["numpatient"] != pid:
                anomalie(con, "erreur", "REDCap", f"L'ID RedCap {rid} appartient au patient {rc['numpatient']} dans REDCap.", P, E)
            if rc["mys_case_code"] and cote_myshoulder(rc["mys_case_code"]) not in (None, cote):
                anomalie(con, "info", "REDCap", f"Le code MyShoulder REDCap ({rc['mys_case_code']}) indique l'autre côté. "
                                                f"Côté retenu : {cote}.", P, E)

        # Fichier de recrutement
        for role in ("pre", "post"):
            if role not in e:
                continue
            sid, date, info = e[role]
            ligne = con.execute("SELECT ligne_tuteur FROM seance_epaule WHERE seance_id=? AND epaule_id=?", (sid, E)).fetchone()[0]
            if ligne is None:
                gravite = "info" if utilisees[sid] > 1 else "attention"
                anomalie(con, gravite, "Fichier de recrutement",
                         f"Pas de ligne {role} {'propre pour la séance partagée' if gravite == 'info' else 'pour la séance'} du {date}.", P, E)
                continue
            t = next(x for x in tuteur_par_id[pid] if x["ligne"] == ligne)
            ep = cote_texte(t["epaule_ciblee"])
            if ep and ep != cote and utilisees[sid] == 1:
                anomalie(con, "info", "Fichier de recrutement", f"Ligne {ligne} : Épaule ciblée « {t['epaule_ciblee']} », l'épaule est {cote}.", P, E)
            tms = str(t["myshoulder"] or "")
            if tms and cote_myshoulder(tms) and cote_myshoulder(tms) != cote and utilisees[sid] == 1:
                anomalie(con, "info", "Fichier de recrutement", f"Ligne {ligne} : MyShoulder {tms.strip()} indique l'autre côté.", P, E)
            if tms != tms.strip():
                anomalie(con, "info", "Espaces cachés", f"Ligne {ligne} : MyShoulder avec tabulation ou espace.", P, E)

        # Les comparaisons avec l'ancienne feuille Patient_classification sont des contrôles internes
        # (tables instantane_* et fiche.ancienne) : elles ne remontent pas dans les Contrôles du site.

    # N° EDS des examens pré et post (facturation) : absent, mal formé, partagé entre deux patients
    patients_eds = collections.defaultdict(set)
    for (pid, _s), (_sid, _date, info) in seances.items():
        if info and info["eds"]:
            patients_eds[info["eds"]].add(pid)
    identiques = 0
    for e in cohorte:
        infos = {role: e[role][2] for role in ("pre", "post") if role in e and e[role][2]}
        for role, info in infos.items():
            if info["eds_probleme"]:
                anomalie(con, "attention", "N° EDS", f"Séance {role} du {e[role][1]} : {info['eds_probleme']}.",
                         e["patient_id"], e["epaule_id"], "Session.xlsx")
            if info["eds"] and len(patients_eds[info["eds"]]) > 1:
                autres = ", ".join(sorted(patients_eds[info["eds"]] - {e["id"]}))
                anomalie(con, "attention", "N° EDS", f"Séance {role} du {e[role][1]} : le n° EDS {info['eds']} est aussi "
                                                     f"celui d'un autre patient (ID dossier {autres}).",
                         e["patient_id"], e["epaule_id"], "Session.xlsx")
        if len(infos) == 2 and infos["pre"]["eds"] and infos["pre"]["eds"] == infos["post"]["eds"]:
            identiques += 1
    if identiques:  # une seule ligne : trop fréquent pour une alerte par épaule
        anomalie(con, "info", "N° EDS", f"{identiques} épaules ont le même n° EDS en pré et en post. À confirmer avec le K-Lab "
                                        "avant de s'en servir pour la facturation du post.", source="Session.xlsx")

    # Séances non rattachées
    rattachees = {r[0] for r in con.execute("SELECT seance_id FROM seance_epaule")}
    for (pid, s), (sid, date, info) in seances.items():
        if sid not in rattachees:
            anomalie(con, "info", "Séance non rattachée",
                     f"Séance {s} ({info and info['cote'] or 'côté inconnu'}) n'est rattachée à aucune épaule de la cohorte.", patients[pid])

    # Paires complètes du recrutement dont le post n'est pas celui de la cohorte
    lignes_liees = {r[0] for r in con.execute("SELECT ligne_tuteur FROM seance_epaule WHERE ligne_tuteur IS NOT NULL")}
    par_cote = {(e["id"], e["cote"]): e for e in cohorte}
    for t in tuteur:
        if t["pre_post"] == 1 and iso(t["post"]) and t["ligne"] not in lignes_liees:
            e = par_cote.get((t["id_cinesio"], cote_texte(t["epaule_ciblee"])))
            if e and "post" in e:
                anomalie(con, "info", "Post différent",
                         f"Le fichier de recrutement compte le post du {t['post']} (ligne {t['ligne']}), la cohorte utilise "
                         f"celui du {e['post'][1]}.", e["patient_id"], e["epaule_id"], "Fichier de recrutement")
        val = t["pre"]
        if val and not iso(val) and val.strip().upper() not in ("OK", "NON"):
            anomalie(con, "info", "Date en texte", f"Ligne {t['ligne']} : PreOP « {val} » est du texte, pas une date.",
                     patients.get(t["id_cinesio"]), None, "Fichier de recrutement")


if __name__ == "__main__":
    import argparse
    p = argparse.ArgumentParser(description="Met à jour le registre depuis les sources.")
    p.add_argument("--base", default=DB, help="Chemin de la base (test)")
    a = p.parse_args()
    t0 = time.time()
    construire(os.path.abspath(a.base))
    log(f"Terminé en {time.time() - t0:.0f} s")
