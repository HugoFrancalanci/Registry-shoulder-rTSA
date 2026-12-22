"""
Interface locale du registre : http://127.0.0.1:8765

N'écoute que sur cette machine (127.0.0.1). Lit data/registre.db en lecture
seule. Une mise à jour (build_db.py) est lancée par le bouton « Mettre à jour »,
par MATLAB à la fin d'un run (POST /api/matlab/run, voir ExportRegistre.m), ou
quand un fichier source change (surveillance toutes les minutes). MATLAB lit la
cohorte sur GET /api/matlab/patient_selection.

Lancement : python serve.py
"""

import collections
import hmac
import json
import os
import re
import sqlite3
import subprocess
import sys
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, quote, unquote, urlparse

ICI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ICI)  # lancé avec python -I : le dossier du script n'est pas dans le chemin
import archives  # noqa: E402
import carte  # noqa: E402
import methodes  # noqa: E402
import config_registre  # noqa: E402
import domaines  # noqa: E402
from fiches import ORDRE_POSTURE  # noqa: E402
CFG =config_registre.charger()  # config.json + config.local.json, chemins « ~ » développés
DB = CFG["base"]
HOTE, PORT = "127.0.0.1", CFG.get("port", 8765)
ETAT = {"en_cours": False, "journal": "", "declencheur": "", "fin": ""}
VERROU = threading.Lock()
SURVEILLANCE_S = 60  # intervalle de surveillance des fichiers sources


def requete(sql, *args):
    con = sqlite3.connect(f"file:{DB}?mode=ro", uri=True)
    con.row_factory = sqlite3.Row
    try:
        return [dict(r) for r in con.execute(sql, args)]
    finally:
        con.close()


# ---------------------------------------------------------------------------
# API
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# Ensembles pour l'apprentissage automatique (01.12.2026) : cohorte de référence (études, entraînement) et ensemble
# de test (épaules arrivées après le gel, traitées de la même manière par MATLAB, jamais utilisées par les études).
# Sans gel : toutes les épaules sont de référence. Après le gel : épaule absente de ensemble_epaule = test.
# Le curseur se déplace à la main (épaules de test passées en référence, ou l'inverse), chaque action est notée dans
# gel_reference avec un instantané (liste des épaules, export du dernier calcul MATLAB).
# ---------------------------------------------------------------------------
def ensembles():
    """{epaule_id: 'reference' | 'test'} et la date du gel (None sans gel)."""
    try:
        gel = requete("SELECT date FROM gel_reference WHERE action = 'geler' ORDER BY id LIMIT 1")
    except sqlite3.OperationalError:  # base d'avant les ensembles (reconstruire)
        gel = []
    eps = requete("SELECT e.id, e.cote, p.id_cinesio FROM epaule e JOIN patient p ON p.id = e.patient_id")
    if not gel:
        return {e["id"]: "reference" for e in eps}, None
    ens = {(r["id_dossier"], r["cote"]): r["ensemble"] for r in requete("SELECT id_dossier, cote, ensemble FROM ensemble_epaule")}
    return {e["id"]: ens.get((e["id_cinesio"], e["cote"]), "test") for e in eps}, gel[0]["date"]


def ids_test():
    return {i for i, x in ensembles()[0].items() if x == "test"}


def version_set():
    """Version en cours du set de référence (v1 = gel, puis une version par mise à jour du set) : {version, date,
    n_reference, action} ; None sans gel. Citée par les archives et la clôture des projets."""
    try:
        h = requete("SELECT id, date, action, n_reference FROM gel_reference ORDER BY id")
    except sqlite3.OperationalError:
        return None
    if not h:
        return None
    return {"version": len(h), "date": h[-1]["date"], "n_reference": h[-1]["n_reference"], "action": h[-1]["action"]}


def api_ensembles(_q):
    """Ensembles de référence et de test : tailles, date du gel, historique, épaules de test (patient déjà en
    référence signalé : risque de fuite entre les ensembles)."""
    ens, gel = ensembles()
    eps = requete("SELECT e.id, e.numero, e.cote, e.patient_id, e.ajoutee_le, p.id_cinesio FROM epaule e "
                  "JOIN patient p ON p.id = e.patient_id ORDER BY e.numero")
    patients_ref = {e["patient_id"] for e in eps if ens.get(e["id"]) == "reference"}
    test = [{"epaule_id": e["id"], "numero": e["numero"], "id": e["id_cinesio"], "cote": e["cote"], "ajoutee_le": e["ajoutee_le"],
             "patient_en_reference": e["patient_id"] in patients_ref} for e in eps if ens.get(e["id"]) == "test"]
    hist = requete("SELECT * FROM gel_reference ORDER BY id")
    for k, h in enumerate(hist, 1):
        h["version"] = k
    return {"gel": gel, "n_reference": sum(1 for x in ens.values() if x == "reference"), "n_test": len(test), "test": test,
            "version": version_set(), "historique": hist[::-1]}


def instantane_ensembles(action, numeros, note, version):
    """Instantané d'une version du set : liste des épaules et de leur ensemble, export du dernier calcul MATLAB
    (resultats, courbes, run.json, compressés) et facteurs.json, dans Registre\\Gel_reference d'OneDrive et sur le SSD."""
    import shutil
    import zipfile
    racine = os.path.join(os.path.dirname(CFG["sauvegardes"]), "Gel_reference")
    nom = time.strftime("%Y-%m-%d_%H%M") + f"_v{version}_" + action
    dossier = os.path.join(racine, nom)
    os.makedirs(dossier, exist_ok=True)
    ens, _ = ensembles()
    lignes = requete("SELECT e.id, e.numero, e.cote, p.id_cinesio FROM epaule e JOIN patient p ON p.id = e.patient_id ORDER BY e.numero")
    with open(os.path.join(dossier, "ensembles.csv"), "w", encoding="utf-8-sig", newline="") as f:
        f.write("numero;id_dossier;cote;ensemble\n")
        f.writelines(f"{e['numero']};{e['id_cinesio']};{e['cote']};{ens.get(e['id'])}\n" for e in lignes)
    reg = CFG["sources"]["registre_matlab"]
    with zipfile.ZipFile(os.path.join(dossier, "calcul_registre.zip"), "w", zipfile.ZIP_DEFLATED) as z:
        for n in ("resultats.csv", "courbes.csv", "controles.csv", "run.json"):
            if os.path.isfile(os.path.join(reg, n)):
                z.write(os.path.join(reg, n), n)
    shutil.copy2(os.path.join(ICI, "facteurs.json"), os.path.join(dossier, "facteurs.json"))
    with open(os.path.join(dossier, "LISEZMOI.txt"), "w", encoding="utf-8") as f:
        f.write(f"Set de référence v{version}\nAction : {action} ({time.strftime('%d.%m.%Y %H:%M')})\n"
                f"Épaules : {numeros or 'toutes celles de la cohorte'}\n"
                f"Note : {note or ''}\nensembles.csv : ensemble de chaque épaule après l'action ; calcul_registre.zip : export "
                "du dernier calcul MATLAB (valeurs, courbes, contrôles, recette) ; facteurs.json : dictionnaire des facteurs.\n")
    ssd = (CFG.get("ssd") or {}).get("archives")
    if ssd and os.path.isdir(os.path.splitdrive(ssd)[0] + os.sep):
        try:
            shutil.copytree(dossier, os.path.join(ssd, "_GEL_REFERENCE", nom), dirs_exist_ok=True)
        except OSError:
            pass
    return dossier


def ecrire_ensembles(d):
    """POST /api/ensembles : {action: 'geler'} (une fois : toutes les épaules actuelles en référence) ou
    {action: 'vers_reference' | 'vers_test', numeros: [..], note} (déplacement du curseur après le gel)."""
    if ETAT["en_cours"]:
        return 409, {"erreur": "Mise à jour en cours : réessayer dans quelques secondes."}
    action, note = d.get("action"), str(d.get("note") or "").strip() or None
    jour = time.strftime("%Y-%m-%d")
    ens, gel = ensembles()
    eps = {e["numero"]: e for e in requete("SELECT e.id, e.numero, e.cote, p.id_cinesio FROM epaule e "
                                           "JOIN patient p ON p.id = e.patient_id")}
    con = sqlite3.connect(DB)
    try:
        if action == "geler":
            if gel:
                return 400, {"erreur": f"La référence est déjà gelée depuis le {gel}."}
            con.executemany("INSERT INTO ensemble_epaule (id_dossier, cote, ensemble, depuis, note) VALUES (?,?,?,?,?)",
                            [(e["id_cinesio"], e["cote"], "reference", jour, "Gel de la référence") for e in eps.values()])
            numeros = None
        elif action in ("vers_reference", "vers_test"):
            if not gel:
                return 400, {"erreur": "Geler d'abord la référence."}
            try:
                numeros = sorted({int(x) for x in d.get("numeros") or []})
            except (TypeError, ValueError):
                return 400, {"erreur": "Numéros d'épaules attendus."}
            inconnus = [n for n in numeros if n not in eps]
            if not numeros or inconnus:
                return 400, {"erreur": "Numéros inconnus : " + ", ".join(map(str, inconnus)) if inconnus else "Aucun numéro."}
            vers = "reference" if action == "vers_reference" else "test"
            deja = [n for n in numeros if ens.get(eps[n]["id"]) == vers]
            if deja:
                return 400, {"erreur": f"Déjà en {'référence' if vers == 'reference' else 'test'} : " + ", ".join(map(str, deja))}
            con.executemany("INSERT OR REPLACE INTO ensemble_epaule (id_dossier, cote, ensemble, depuis, note) VALUES (?,?,?,?,?)",
                            [(eps[n]["id_cinesio"], eps[n]["cote"], vers, jour, note) for n in numeros])
        else:
            return 400, {"erreur": "Action inconnue."}
        con.commit()
    finally:
        con.close()
    ens, _ = ensembles()
    calcul = calcul_cohorte() or {}
    version = (version_set() or {}).get("version", 0) + 1
    dossier = instantane_ensembles(action, ", ".join(map(str, numeros)) if numeros else None, note, version)
    con = sqlite3.connect(DB)
    try:
        con.execute("INSERT INTO gel_reference (date, action, numeros, n_reference, n_test, commit_calcul, dossier, note) "
                    "VALUES (?,?,?,?,?,?,?,?)", (time.strftime("%Y-%m-%d %H:%M"), action,
                                                 ",".join(map(str, numeros)) if numeros else None,
                                                 sum(1 for x in ens.values() if x == "reference"),
                                                 sum(1 for x in ens.values() if x == "test"), calcul.get("commit"), dossier, note))
        con.commit()
    finally:
        con.close()
    return 200, {"ok": True, "dossier": dossier}


MOIS_FR = {"janvier": 1, "fevrier": 2, "février": 2, "mars": 3, "avril": 4, "mai": 5, "juin": 6, "juillet": 7, "aout": 8,
           "août": 8, "septembre": 9, "octobre": 10, "novembre": 11, "decembre": 12, "décembre": 12}
NOM_MOIS = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet", "août", "septembre", "octobre", "novembre", "décembre"]


def mois_tuteur(x):
    """(année, mois) d'une date du fichier du tuteur : 2026-12-09 ou « 2027Novembre » ; None sinon (OK, NON, vide)."""
    s = str(x or "").strip()
    m = re.match(r"^(\d{4})-(\d{2})", s)
    if m:
        return int(m.group(1)), int(m.group(2))
    m = re.match(r"^(\d{4})\s*([A-Za-zÀ-ÿ]+)", s)
    if m and m.group(2).lower() in MOIS_FR:
        return int(m.group(1)), MOIS_FR[m.group(2).lower()]
    return None


def api_a_venir(_q):
    """Épaules à venir (futur ensemble de test) : lignes du fichier du tuteur absentes du registre, pré fait et post
    prévu (le registre n'ajoute une épaule qu'avec sa paire pré et post). Comptes par mois de post prévu, patients
    déjà dans la référence (autre épaule), posts prévus déjà passés (à vérifier). Aucun nom n'est renvoyé."""
    dans = {(r["id_cinesio"], r["cote"]) for r in requete("SELECT p.id_cinesio, e.cote FROM epaule e JOIN patient p ON p.id = e.patient_id")}
    ens, _ = ensembles()
    ref_patients = {r["id_cinesio"] for r in requete("SELECT e.id, p.id_cinesio FROM epaule e JOIN patient p ON p.id = e.patient_id")
                    if ens.get(r["id"]) == "reference"}
    cote = {"Droite": "D", "Gauche": "G"}
    aujourd_hui = (int(time.strftime("%Y")), int(time.strftime("%m")))
    attente, depasses, sans_post = [], 0, 0
    for r in requete("SELECT ligne, id_cinesio, epaule_ciblee, pre, post FROM source_tuteur"):
        if (str(r["id_cinesio"]), cote.get(r["epaule_ciblee"], r["epaule_ciblee"])) in dans or not mois_tuteur(r["pre"]):
            continue
        if str(r["post"] or "").strip().upper() == "NON":
            sans_post += 1
            continue
        mp = mois_tuteur(r["post"])
        if mp and mp < aujourd_hui:
            depasses += 1
            continue
        attente.append({"mois": mp, "patient_en_reference": str(r["id_cinesio"]) in ref_patients})
    par_mois = collections.Counter(a["mois"] for a in attente if a["mois"])
    prochains = [{"mois": f"{NOM_MOIS[m - 1]} {a}", "n": n} for (a, m), n in sorted(par_mois.items())]
    return {"n_attente": len(attente), "n_patient_reference": sum(a["patient_en_reference"] for a in attente),
            "n_sans_mois": sum(1 for a in attente if not a["mois"]), "prochains": prochains,
            "n_post_depasse": depasses, "n_sans_post": sans_post}


def calcul_cohorte():
    """Dernier calcul MATLAB de COHORTE : run.json de l'export Registre et recette (archives.recette)."""
    reg = CFG["sources"]["registre_matlab"]
    try:
        with open(os.path.join(reg, "run.json"), encoding="utf-8") as f:
            run = json.load(f)
    except (OSError, ValueError):
        return None
    rc = archives.recette(os.path.dirname(reg))
    return {k: run.get(k) for k in ("date", "commit", "code_modifie_non_commite", "matlab", "nb_epaules", "nb_valeurs",
                                    "nb_courbes", "nb_controles")} | {"recette_complete": rc["complete"], "recette_manque": rc["manque"]}


def api_resume(_q):
    n = lambda sql: requete(sql)[0]["n"]
    return {
        "epaules": n("SELECT COUNT(*) n FROM epaule"),
        "patients": n("SELECT COUNT(*) n FROM patient"),
        "bilateraux": n("SELECT COUNT(*) n FROM (SELECT patient_id FROM epaule GROUP BY patient_id HAVING COUNT(*) > 1)"),
        "seances": n("SELECT COUNT(*) n FROM seance"),
        "a_ajouter": n("SELECT COUNT(*) n FROM anomalie WHERE categorie = 'À ajouter'"),
        "automatiques": n("SELECT COUNT(*) n FROM epaule WHERE origine = 'automatique'"),
        "avec_resultats": n("SELECT COUNT(DISTINCT epaule_id) n FROM courbe"),
        "executions": requete("SELECT * FROM execution ORDER BY date DESC LIMIT 5"),
        "anomalies": requete("SELECT gravite, COUNT(*) n FROM anomalie GROUP BY gravite"),
        "categories": requete("SELECT gravite, categorie, COUNT(*) n FROM anomalie GROUP BY gravite, categorie "
                              "ORDER BY CASE gravite WHEN 'erreur' THEN 0 WHEN 'attention' THEN 1 ELSE 2 END, n DESC"),
        "imports": requete("SELECT source, chemin, modifie_le, importe_le FROM import ORDER BY id"),
        "par_annee": requete("SELECT substr(s.date,1,4) annee, se.role, COUNT(*) n FROM seance_epaule se "
                             "JOIN seance s ON s.id = se.seance_id GROUP BY annee, se.role ORDER BY annee"),
        "sans_redcap": requete("SELECT e.id, e.numero, p.id_cinesio FROM epaule e JOIN patient p ON p.id = e.patient_id "
                               "WHERE COALESCE(TRIM(e.id_redcap), '') = '' ORDER BY e.numero"),
        "asymptomatiques": n("SELECT COUNT(DISTINCT epaule_id) n FROM fiche WHERE feuille = 'ASYMPTO'"),
        "n_test": len(ids_test()),
        "set_reference": version_set(),
        # Dernier calcul MATLAB de COHORTE (run.json de l'export Registre et recette, tableau de bord)
        "calcul": calcul_cohorte(),
        "sources": requete("SELECT * FROM source ORDER BY ordre"),
        # Prothèse primaire (1) ou secondaire, c'est-à-dire révision (0) : colonne Type de la fiche POSTOP
        "types": requete("SELECT valeur, COUNT(*) n FROM fiche WHERE feuille = 'POSTOP' AND lettre = 'S' GROUP BY valeur"),
    }


# N° EDS des examens (facturation) : servis seulement pour les deux tableaux de la Liste des épaules, jamais exportés
EDS_SQL = """
       (SELECT s.eds FROM seance_epaule se JOIN seance s ON s.id = se.seance_id WHERE se.epaule_id = e.id AND se.role = 'pre')  AS eds_pre,
       (SELECT s.eds FROM seance_epaule se JOIN seance s ON s.id = se.seance_id WHERE se.epaule_id = e.id AND se.role = 'post') AS eds_post"""

LISTE_SQL = f"""
SELECT e.id, e.numero, e.cote, p.id_cinesio, e.id_redcap, e.myshoulder, e.origine,{EDS_SQL},
       (SELECT s.date FROM seance_epaule se JOIN seance s ON s.id = se.seance_id WHERE se.epaule_id = e.id AND se.role = 'pre')  AS date_pre,
       (SELECT s.date FROM seance_epaule se JOIN seance s ON s.id = se.seance_id WHERE se.epaule_id = e.id AND se.role = 'post') AS date_post,
       (SELECT COUNT(*) FROM epaule e2 WHERE e2.patient_id = e.patient_id) > 1 AS bilateral,
       (SELECT COUNT(*) FROM anomalie a WHERE a.epaule_id = e.id AND a.gravite = 'erreur')    AS n_erreur,
       (SELECT COUNT(*) FROM anomalie a WHERE a.epaule_id = e.id AND a.gravite = 'attention') AS n_attention,
       (SELECT COUNT(*) FROM anomalie a WHERE a.epaule_id = e.id AND a.gravite = 'info')      AS n_info
FROM epaule e JOIN patient p ON p.id = e.patient_id
ORDER BY e.numero
"""


def api_epaules(_q):
    ens, _ = ensembles()
    return [dict(e, ensemble=ens.get(e["id"], "reference")) for e in requete(LISTE_SQL)]


def identites(corps):
    """Noms et prénoms : seule route qui les sert (carte « Informations patients » de la Liste des épaules),
    avec le code défini dans config.local.json (code_identites). Partout ailleurs, l'épaule est désignée
    par son numéro et son ID."""
    attendu = str(CFG.get("code_identites") or "")
    if not attendu:
        return 403, {"erreur": "Aucun code défini (code_identites dans config.local.json)."}
    if not hmac.compare_digest(str(corps.get("code", "")).strip(), attendu):
        return 403, {"erreur": "Code incorrect."}
    return 200, requete(f"SELECT e.id, e.numero, e.cote, p.id_cinesio, e.id_redcap, e.myshoulder, i.nom, i.prenom,{EDS_SQL} FROM epaule e "
                        "JOIN patient p ON p.id = e.patient_id JOIN identite i ON i.patient_id = e.patient_id ORDER BY e.numero")


def api_epaule(q):
    eid = int(q.get("id", ["0"])[0])
    ep = requete("SELECT e.*, p.id_cinesio, p.sexe, i.date_naissance "
                 "FROM epaule e JOIN patient p ON p.id = e.patient_id JOIN identite i ON i.patient_id = p.id WHERE e.id = ?", eid)
    if not ep:
        return None
    ep = ep[0]
    pid = ep["patient_id"]
    return {
        "epaule": ep,
        "autres": requete("SELECT id, numero, cote FROM epaule WHERE patient_id = ? AND id != ?", pid, eid),
        "seances": requete(
            "SELECT s.id, s.date, s.dossier, s.cote_session, s.diagnostic, s.intervention_prevue, s.taille_cm, s.masse_kg, "
            "group_concat(e.numero || ':' || e.cote || ':' || se.role || ':' || COALESCE(se.ligne_tuteur, ''), '|') liens "
            "FROM seance s LEFT JOIN seance_epaule se ON se.seance_id = s.id LEFT JOIN epaule e ON e.id = se.epaule_id "
            "WHERE s.patient_id = ? GROUP BY s.id ORDER BY s.date", pid),
        "mesures": requete("SELECT moment, variable, valeur, source, ecart FROM mesure WHERE epaule_id = ?", eid),
        "resultats": requete("SELECT source, tache, moment, variable, valeur FROM resultat WHERE epaule_id = ? "
                             "ORDER BY source, tache, variable", eid),
        "courbes": requete("SELECT source, tache, moment, articulation, points FROM courbe WHERE epaule_id = ?", eid),
        "execution": (requete("SELECT * FROM execution ORDER BY date DESC LIMIT 1") or [None])[0],
        "clinique": requete("SELECT moment, variable, valeur, source FROM clinique WHERE epaule_id = ? "
                            "ORDER BY CASE moment WHEN 'pre' THEN 0 WHEN 'intervention' THEN 1 ELSE 2 END, variable, source", eid),
        "tuteur": requete("SELECT ligne, id_cinesio, myshoulder, date_intervention, type, epaule_ciblee, pre, post, pre_post, "
                          "commentaire, classification_hugo FROM source_tuteur WHERE id_cinesio = ? ORDER BY ligne", ep["id_cinesio"]),
        "anomalies": requete("SELECT gravite, categorie, message, source FROM anomalie WHERE epaule_id = ? "
                             "OR (patient_id = ? AND epaule_id IS NULL) "
                             "ORDER BY CASE gravite WHEN 'erreur' THEN 0 WHEN 'attention' THEN 1 ELSE 2 END", eid, pid),
    }


def api_anomalies(_q):
    return requete("SELECT a.gravite, a.categorie, a.message, a.source, e.id epaule_id, e.numero, p.id_cinesio "
                   "FROM anomalie a LEFT JOIN epaule e ON e.id = a.epaule_id LEFT JOIN patient p ON p.id = a.patient_id "
                   "ORDER BY CASE a.gravite WHEN 'erreur' THEN 0 WHEN 'attention' THEN 1 ELSE 2 END, a.categorie, e.numero")


def selection_lignes():
    """Cohorte dans l'ordre des numéros, avec les clés de séance du pipeline :
    date complète quand le patient a deux séances la même année, sinon l'année."""
    lignes = requete("""
        SELECT e.numero, e.cote, p.id_cinesio, e.id_redcap, e.patient_id,
               (SELECT s.dossier FROM seance_epaule se JOIN seance s ON s.id = se.seance_id WHERE se.epaule_id = e.id AND se.role='pre')  pre,
               (SELECT s.dossier FROM seance_epaule se JOIN seance s ON s.id = se.seance_id WHERE se.epaule_id = e.id AND se.role='post') post
        FROM epaule e JOIN patient p ON p.id = e.patient_id ORDER BY e.numero""")
    dossiers = {}
    for r in requete("SELECT patient_id, dossier FROM seance"):
        dossiers.setdefault(r["patient_id"], []).append(r["dossier"])

    def cle(patient_id, dossier):
        if not dossier:
            return "?"
        meme_annee = [d for d in dossiers.get(patient_id, []) if d[:4] == dossier[:4]]
        return dossier[:8] if len(meme_annee) > 1 else dossier[:4]

    return [dict(numero=r["numero"], id=r["id_cinesio"], cote="L" if r["cote"] == "G" else "R",
                 pre=cle(r["patient_id"], r["pre"]), post=cle(r["patient_id"], r["post"]), id_redcap=r["id_redcap"] or "")
            for r in lignes]


def api_exports(_q):
    """PatientSelection et ID_REDCAP générés depuis la base."""
    lignes = selection_lignes()
    ps = [f"    '{r['id']}', '{r['cote']}', '{r['pre']}', '{r['post']}'; ... % {r['numero']}" for r in lignes]
    rc = [f"    '{r['id_redcap']}',{' ' * max(1, 24 - len(r['id_redcap']) - 3)}# {r['numero']}" for r in lignes]
    return {"patient_selection": "PatientSelection = { ...\n" + "\n".join(ps) + "\n    };",
            "id_redcap": "ID_REDCAP = [\n" + "\n".join(rc) + "\n]",
            "n": len(lignes)}


def api_validity(_q):
    """Feuille Validity reconstruite : valeur retenue (pipeline ou règle ; la comparaison avec l'ancienne
    feuille reste interne et n'est pas servie)."""
    variables = requete("SELECT code, groupe, nom, origine FROM variable ORDER BY ordre")
    origine = {v["code"]: v["origine"] for v in variables}
    valeurs = {}
    for r in requete("SELECT epaule_id, role, variable, valeur, source FROM disponibilite"):
        valeurs.setdefault((r["epaule_id"], r["role"]), {}).setdefault(r["variable"], {})[r["source"]] = r["valeur"]
    cles = {(r["epaule_id"], r["role"]): r["dossier"] for r in requete(
        "SELECT se.epaule_id, se.role, s.dossier, s.patient_id FROM seance_epaule se JOIN seance s ON s.id = se.seance_id")}
    annees = {}
    for r in requete("SELECT patient_id, substr(dossier,1,4) a, COUNT(*) n FROM seance GROUP BY patient_id, a"):
        annees[(r["patient_id"], r["a"])] = r["n"]
    lignes = []
    for e in requete("SELECT e.id, e.numero, e.patient_id, e.id_redcap, e.myshoulder, p.id_cinesio FROM epaule e "
                     "JOIN patient p ON p.id = e.patient_id ORDER BY e.numero"):
        for role, examen in (("pre", "Pre"), ("post", "Post")):
            d = cles.get((e["id"], role)) or ""
            date = d[:8] if annees.get((e["patient_id"], d[:4]), 0) > 1 else d[:4]
            vals = []
            for v in variables:
                src = valeurs.get((e["id"], role), {}).get(v["code"], {})
                vals.append(src.get("feuille") if v["origine"] == "saisie" else src.get(v["origine"]))  # le calcul prime
            lignes.append({"epaule_id": e["id"], "numero": e["numero"], "id": e["id_cinesio"],
                           "redcap": (e["id_redcap"] or "").strip(), "myshoulder": (e["myshoulder"] or "").strip(),
                           "examen": examen, "date": date, "valeurs": vals})
    return {"variables": variables, "lignes": lignes}


FEUILLES = ("PREOP", "POSTOP", "ASYMPTO")


def donnees_fiche(feuille):
    """(colonnes, lignes) d'une feuille ; chaque cellule : [valeur, source, détail]. Les comparaisons avec
    l'ancienne feuille (colonnes ancienne / ecart) restent internes et ne sont pas servies."""
    colonnes = requete("SELECT lettre, groupe, colonne, source, emplacement, regle FROM fiche_colonne "
                       "WHERE feuille = ? ORDER BY ordre", feuille)
    rang = {c["lettre"]: i for i, c in enumerate(colonnes)}
    ident = {e["id"]: e for e in requete("SELECT e.id, e.numero, e.cote, p.id_cinesio FROM epaule e "
                                         "JOIN patient p ON p.id = e.patient_id")}
    lignes = {}
    for r in requete("SELECT epaule_id, lettre, valeur, source, detail FROM fiche WHERE feuille = ?", feuille):
        e = ident.get(r["epaule_id"])
        if not e or r["lettre"] not in rang:
            continue
        l = lignes.setdefault(e["id"], {"epaule_id": e["id"], "numero": e["numero"], "cote": e["cote"], "id": e["id_cinesio"],
                                        "cellules": [None] * len(colonnes)})
        l["cellules"][rang[r["lettre"]]] = [r["valeur"], r["source"], r["detail"]]
    return colonnes, sorted(lignes.values(), key=lambda l: l["numero"])


def api_fiche(q):
    """Feuille PREOP, POSTOP ou ASYMPTO reconstruite."""
    feuille = q.get("f", ["PREOP"])[0]
    if feuille not in FEUILLES:
        return None
    colonnes, lignes = donnees_fiche(feuille)
    return {"feuille": feuille, "colonnes": colonnes, "lignes": lignes}


# Synthèse patients : colonnes ignorées, libellé des colonnes 0/1, dénominateurs particuliers
SYNTH_IGNOREES = {"Numéro", "ID", "Date", "Pathologie", "Condition"}
SYNTH_BINAIRE = {"Genre": "Femme", "Latéralité": "Gauche", "Type": "Primaire"}
SYNTH_PARMI = {("État pré-opératoire", "Antécédents"): "parmi les épaules avec antécédent",
               ("État post-opératoire", "Complications"): "parmi les épaules avec complication"}


def nombre(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def stats_fiche(colonnes, lignes):
    """Statistiques descriptives d'une fiche sur les épaules données : {n, variables}."""
    n = len(lignes)
    blocs, sous_groupe = [], None
    for i, c in enumerate(colonnes):
        vals = [l["cellules"][i][0] if l["cellules"][i] else None for l in lignes]
        presents = [v for v in vals if v is not None]
        if c["colonne"] in SYNTH_IGNOREES or not presents:
            continue
        item = {"groupe": c["groupe"], "colonne": c["colonne"], "n": len(presents), "total": n}
        # sous-colonnes d'un groupe « parmi » : dénominateur = épaules dont la colonne de tête vaut 1
        cle = (c["groupe"], c["colonne"])
        if cle in SYNTH_PARMI:
            sous_groupe = (c["groupe"], [k for k, v in enumerate(vals) if v == "1"], SYNTH_PARMI[cle])
        elif sous_groupe and sous_groupe[0] != c["groupe"]:
            sous_groupe = None
        nums = [nombre(v) for v in presents]
        if set(presents) <= {"0", "1"}:
            if sous_groupe and cle not in SYNTH_PARMI:
                base = [vals[k] for k in sous_groupe[1] if vals[k] is not None]
                item.update(type="pct", pct=100 * base.count("1") / len(base) if base else None, n=len(base), note=sous_groupe[2])
            else:
                item.update(type="pct", pct=100 * presents.count("1") / len(presents),
                            libelle=SYNTH_BINAIRE.get(c["colonne"]))
        elif all(x is not None for x in nums) and c["colonne"] not in ("ASA",):
            m = sum(nums) / len(nums)
            sd = (sum((x - m) ** 2 for x in nums) / (len(nums) - 1)) ** 0.5 if len(nums) > 1 else None
            item.update(type="num", moyenne=m, ecart_type=sd, min=min(nums), max=max(nums))
        else:
            cpt = {}
            for v in presents:
                cpt[v] = cpt.get(v, 0) + 1
            item.update(type="cat", repartition=sorted(([k, 100 * x / len(presents)] for k, x in cpt.items()),
                                                       key=lambda kv: (nombre(kv[0]) is None, nombre(kv[0]) or 0, kv[0])))
        blocs.append(item)
    return {"n": n, "variables": blocs}


def api_synthese(_q):
    """Synthèse patients (statistiques descriptives par colonne) et Synthèse données (valeurs manquantes)."""
    sortie, manquants, par_feuille = {}, [], {}
    test = ids_test()  # synthèse patients (étude) : référence seulement ; données manquantes : toutes les épaules
    for feuille in FEUILLES:
        colonnes, lignes = donnees_fiche(feuille)
        par_feuille[feuille] = (colonnes, lignes)
        for i, c in enumerate(colonnes):
            manquants.append({"feuille": feuille, "groupe": c["groupe"], "colonne": c["colonne"], "lettre": c["lettre"],
                              "manquants": sum(not l["cellules"][i] or l["cellules"][i][0] is None for l in lignes),
                              "n": len(lignes)})
        sortie[feuille] = stats_fiche(colonnes, [l for l in lignes if l["epaule_id"] not in test])
    manquants.sort(key=lambda r: (-r["manquants"], r["feuille"], r["colonne"]))
    # Épaules sans dossier REDCap : leurs variables lues dans REDCap restent vides (R) dans toutes les fiches
    sans_redcap = [dict(r, introuvable=REDCAP_INTROUVABLES.get(r["numero"]))
                   for r in requete("SELECT numero, cote, date_intervention FROM epaule WHERE id_redcap IS NULL ORDER BY numero")]
    return {"patients": sortie, "manquants": manquants, "sans_redcap": sans_redcap,
            "prioritaires": prioritaires(par_feuille)}


def api_synthese_projet(q):
    """Synthèse patients d'un projet : statistiques des épaules retenues, fiche par fiche (fiches sans épaule
    retenue omises), et décompte de la cohorte."""
    try:
        pid = int(q.get("id", ["0"])[0])
    except ValueError:
        return None
    r = inclusion(pid)
    if not r:
        return None
    retenues = {l["epaule_id"] for l in r["epaules"] if l["statut"] == "incluse"}
    patients = {}
    for feuille in FEUILLES:
        colonnes, lignes = donnees_fiche(feuille)
        lignes = [l for l in lignes if l["epaule_id"] in retenues]
        if lignes:
            patients[feuille] = stats_fiche(colonnes, lignes)
    return {"projet": {k: v for k, v in r["projet"].items() if k != "cloture"}, "base": r["base"], "inclus": r["inclus"],
            "exclues_critere": sum(l["statut"] == "exclue (critère)" for l in r["epaules"]),
            "exclues_manuel": sum(l["statut"] == "exclue (manuel)" for l in r["epaules"]),
            "criteres": [c["libelle"] for c in r["criteres"]], "patients": patients}


# Répondeurs (08.12.2026) : variation pré → post de l'amplitude HT (HT_deg, cycle retenu, comme le graphe des gains du
# tableau de bord) et de l'EVA globale (colonne EVA des fiches PREOP et POSTOP), seuil zéro. Une épaule perd de
# l'amplitude si la variation est négative, a plus de douleur si l'EVA monte (EVA inchangée : pas plus de douleur).
# Revue des cas à la main (table revue_repondeur) : un artefact reste sur la carte mais sort de la comparaison.
REPONDEURS_TACHES = ("ANALYTIC1", "ANALYTIC2", "ANALYTIC3", "ANALYTIC4")  # élévations et rotations
REPONDEURS_GROUPES = {
    "pp": ("Perd de l'amplitude, plus de douleur", lambda a, d: a < 0 and d > 0),
    "pm": ("Perd de l'amplitude, pas plus de douleur", lambda a, d: a < 0 and d <= 0),
    "gp": ("Gagne de l'amplitude, plus de douleur", lambda a, d: a >= 0 and d > 0),
    "gm": ("Gagne de l'amplitude, pas plus de douleur", lambda a, d: a >= 0 and d <= 0),
    "perd": ("Toutes celles qui perdent de l'amplitude", lambda a, d: a < 0),
    "douleur": ("Toutes celles qui ont plus de douleur", lambda a, d: d > 0),
}
REVUE_SQL = ("CREATE TABLE IF NOT EXISTS revue_repondeur (id INTEGER PRIMARY KEY, numero INTEGER NOT NULL, "
             "tache TEXT NOT NULL, verdict TEXT NOT NULL CHECK (verdict IN ('reel', 'artefact')), motif TEXT, "
             "date TEXT NOT NULL, UNIQUE (numero, tache))")  # = schema.sql (base d'avant la table)


def colonne_fiche(colonnes, lignes, nom):
    """{epaule_id: valeur} de la première colonne de ce nom."""
    i = next((k for k, c in enumerate(colonnes) if c["colonne"] == nom), None)
    if i is None:
        return {}
    return {l["epaule_id"]: l["cellules"][i][0] if l["cellules"][i] else None for l in lignes}


def api_repondeurs(q):
    """Carte des répondeurs d'une cohorte (référence, ou épaules retenues d'un projet) pour une tâche ; avec groupe :
    statistiques des fiches PREOP et POSTOP du groupe et du reste de la cohorte (artefacts retirés des deux)."""
    tache = q.get("tache", ["ANALYTIC1"])[0]
    if tache not in REPONDEURS_TACHES:
        return None
    projet, pid = None, q.get("projet", [""])[0]
    if pid:
        r = inclusion(int(pid))
        if not r:
            return None
        projet = {k: r["projet"][k] for k in ("id", "code", "nom")}
        ids = {l["epaule_id"] for l in r["epaules"] if l["statut"] == "incluse"}
    else:
        test = ids_test()
        ids = {r["id"] for r in requete("SELECT id FROM epaule")} - test
    ht = {"pre": {}, "post": {}}
    for r in requete("SELECT epaule_id, moment, valeur FROM resultat WHERE source = 'Clinique' AND variable = 'HT_deg' "
                     "AND tache = ?", tache):
        if r["moment"] in ht:
            ht[r["moment"]][r["epaule_id"]] = nombre(r["valeur"])
    fiches = {f: donnees_fiche(f) for f in ("PREOP", "POSTOP")}
    eva_pre = colonne_fiche(*fiches["PREOP"], "EVA")
    eva_post, suivi, compl = (colonne_fiche(*fiches["POSTOP"], n) for n in ("EVA", "Suivi", "Complications"))
    try:
        revue = {r["numero"]: r for r in requete("SELECT * FROM revue_repondeur WHERE tache = ?", tache)}
    except sqlite3.OperationalError:
        revue = {}
    points, sans = [], []
    for e in requete("SELECT id, numero, cote FROM epaule ORDER BY numero"):
        if e["id"] not in ids:
            continue
        v = [ht["pre"].get(e["id"]), ht["post"].get(e["id"]), nombre(eva_pre.get(e["id"])), nombre(eva_post.get(e["id"]))]
        if None in v:
            sans.append(e["numero"])
            continue
        rv = revue.get(e["numero"])
        points.append({"epaule_id": e["id"], "numero": e["numero"], "cote": e["cote"], "ht": v[:2], "eva": v[2:],
                       "d_ht": v[1] - v[0], "d_eva": v[3] - v[2], "suivi": nombre(suivi.get(e["id"])),
                       "complication": compl.get(e["id"]) == "1",
                       "revue": {k: rv[k] for k in ("verdict", "motif", "date")} if rv else None})
    for p in points:
        p["groupes"] = [g for g, (_, f) in REPONDEURS_GROUPES.items() if f(p["d_ht"], p["d_eva"])]
    sortie = {"projet": projet, "tache": tache, "nom_tache": NOMS_TACHE.get(tache, tache), "points": points,
              "sans_donnees": sans, "groupes": {g: lib for g, (lib, _) in REPONDEURS_GROUPES.items()}}
    groupe = q.get("groupe", [""])[0]
    if groupe in REPONDEURS_GROUPES:
        valides = [p for p in points if not (p["revue"] and p["revue"]["verdict"] == "artefact")]
        dedans = {p["epaule_id"] for p in valides if groupe in p["groupes"]}
        reste = {p["epaule_id"] for p in valides} - dedans
        sortie["comparaison"] = {
            "groupe": groupe, "n_groupe": len(dedans), "n_reste": len(reste),
            "fiches": {f: {"groupe": stats_fiche(c, [l for l in lg if l["epaule_id"] in dedans]),
                           "reste": stats_fiche(c, [l for l in lg if l["epaule_id"] in reste])}
                       for f, (c, lg) in fiches.items()}}
    return sortie


def ecrire_revue_repondeur(d):
    """Verdict de la revue d'un cas (réel ou artefact, motif obligatoire pour un artefact), ou retour à « à revoir »."""
    numero, tache, verdict = int(d["numero"]), d.get("tache"), d.get("verdict")
    if tache not in REPONDEURS_TACHES:
        return 400, {"erreur": "Tâche inconnue."}
    motif = str(d.get("motif") or "").strip() or None
    if verdict == "artefact" and not motif:
        return 400, {"erreur": "Donner le motif de l'artefact."}
    con = sqlite3.connect(DB)
    try:
        con.execute(REVUE_SQL)
        con.execute("DELETE FROM revue_repondeur WHERE numero = ? AND tache = ?", (numero, tache))
        if verdict in ("reel", "artefact"):
            con.execute("INSERT INTO revue_repondeur (numero, tache, verdict, motif, date) VALUES (?,?,?,?,?)",
                        (numero, tache, verdict, motif, time.strftime("%Y-%m-%d")))
        elif verdict != "a_revoir":
            return 400, {"erreur": "Verdict inconnu."}
        con.commit()
    finally:
        con.close()
    return 200, {"ok": True}


# Données manquantes prioritaires (29.11.2026) : scores cliniques et classifications morphologiques manquants pour plus
# de 40 % des épaules, et pour chaque épaule les variables à saisir dans sa fiche REDCap
PRIORITE_SEUIL = 0.40
PRIORITE_GROUPES = {"Classification morphologique"}
PRIORITE_COLONNES = ("CMS", "ASA", "EVA")  # scores cliniques (EVA : toutes les colonnes EVA…)


def prioritaires(par_feuille):
    variables, vues = [], set()
    for feuille in ("PREOP", "POSTOP"):
        colonnes, lignes = par_feuille[feuille]
        for i, c in enumerate(colonnes):
            if not (c["groupe"] in PRIORITE_GROUPES or c["colonne"].startswith(PRIORITE_COLONNES)):
                continue
            # la fiche post reprend les classifications de la radiographie pré : une seule entrée par source
            cle = (c["groupe"], c["colonne"], c["emplacement"])
            if cle in vues:
                continue
            vues.add(cle)
            vides = [l for l in lignes if not l["cellules"][i] or l["cellules"][i][0] is None]
            if lignes and len(vides) / len(lignes) > PRIORITE_SEUIL:
                autre = par_feuille["POSTOP" if feuille == "PREOP" else "PREOP"][0]
                deux = any(x["colonne"] == c["colonne"] and x["emplacement"] != c["emplacement"] for x in autre)
                nom = c["colonne"] + ((" pré" if feuille == "PREOP" else " post") if deux else "")
                variables.append({"feuille": feuille, "groupe": c["groupe"], "colonne": nom, "manquants": len(vides),
                                  "n": len(lignes), "epaules": [l["epaule_id"] for l in vides]})
    redcap = {r["id"]: r for r in requete("SELECT id, numero, cote, id_redcap FROM epaule")}
    a_saisir = {}
    for v in variables:
        for e in v.pop("epaules"):
            a_saisir.setdefault(e, []).append(v["colonne"])
    epaules = [{"numero": redcap[e]["numero"], "cote": redcap[e]["cote"], "id_redcap": redcap[e]["id_redcap"], "a_saisir": noms}
               for e, noms in a_saisir.items() if e in redcap]
    epaules.sort(key=lambda x: (x["id_redcap"] is None, -len(x["a_saisir"]), x["numero"]))
    variables.sort(key=lambda v: -v["manquants"])
    return {"seuil": PRIORITE_SEUIL, "variables": variables, "epaules": epaules}


# Épaules cherchées dans REDCap par l'utilisateur (nom, ID dossier, date d'intervention) et introuvables : numéro -> date
# de la vérification (Journal n°14). Une nouvelle épaule sans dossier REDCap apparaît « à chercher » tant qu'elle n'est
# pas ajoutée ici.
REDCAP_INTROUVABLES = {26: "29.11.2026", 81: "29.11.2026", 83: "29.11.2026", 134: "29.11.2026"}


ARTICULATIONS = {"Clinique": ["HT", "GH", "ST", "TX"], "Fonctionnel": ["HG", "GH", "ST", "TX"],
                 "Quaternion": ["HG", "HT", "GH", "ST", "TX"], "Brut": ["HT", "GH", "ST", "TX"]}


def axe_principal(art, tache):
    """Axe d'Euler retenu par les décompositions pour une articulation et une tâche (methodes.ARTICULATIONS, « Z, flexion
    et extension » -> Z) : axe des courbes brutes montrées dans la vue cohorte et la fiche. None si la tâche n'en a pas."""
    axe = methodes.ARTICULATIONS.get(art, {}).get("axe", {}).get(tache)
    return axe[0] if axe else None


def stats(vals):
    v = [x for x in vals if x is not None]
    if not v:
        return {"n": 0, "moyenne": None, "ecart_type": None}
    m = sum(v) / len(v)
    sd = (sum((x - m) ** 2 for x in v) / (len(v) - 1)) ** 0.5 if len(v) > 1 else None
    return {"n": len(v), "moyenne": m, "ecart_type": sd}


def courbe_moyenne(listes):
    """Moyenne et écart-type point par point de courbes de 101 points."""
    listes = [c for c in listes if c and len(c) == 101]
    if not listes:
        return None
    moy, sd = [], []
    for i in range(101):
        s = stats([c[i] for c in listes])
        moy.append(s["moyenne"])
        sd.append(s["ecart_type"])
    return {"n": len(listes), "moyenne": moy, "ecart_type": sd}


def api_courbes_moyennes(_q):
    """Page Fonctionnement : courbe moyenne et écart-type (101 points) de chaque articulation en flexion et en scaption,
    examen pré, toutes les épaules (Clinique : HT, GH, ST, TX ; Fonctionnel : HG)."""
    import statistics
    paquets = {}
    for r in requete("SELECT source, tache, articulation, points FROM courbe WHERE moment = 'pre' "
                     "AND tache IN ('ANALYTIC1', 'ANALYTIC2') AND ((source = 'Clinique' AND articulation IN ('HT', 'GH', 'ST', 'TX')) "
                     "OR (source = 'Fonctionnel' AND articulation = 'HG'))"):
        p = json.loads(r["points"])
        if len(p) == 101:
            paquets.setdefault(f"{r['articulation']}|{r['tache']}", []).append(p)
    sortie = {}
    for k, courbes in paquets.items():
        colonnes = [[c[i] for c in courbes if c[i] is not None] for i in range(101)]
        sortie[k] = {"n": len(courbes), "moyenne": [round(statistics.fmean(c), 2) if c else None for c in colonnes],
                     "et": [round(statistics.pstdev(c), 2) if len(c) > 1 else None for c in colonnes]}
    return sortie


def api_biomeca_epaules(_q):
    """Liste biomécanique : par épaule, source et examen, le nombre de tâches qui ont des courbes ;
    plus le dernier run du pipeline. Les sources « ...Asym » (épaule controlatérale) sont exclues."""
    lignes = requete("SELECT epaule_id, source, moment, COUNT(DISTINCT tache) n FROM courbe "
                     "WHERE source NOT LIKE '%Asym' GROUP BY epaule_id, source, moment")
    return {"courbes": lignes, "sources": sorted({l["source"] for l in lignes}),
            "execution": (requete("SELECT date, machine, commit_code FROM execution ORDER BY date DESC LIMIT 1") or [None])[0]}


def api_biomeca(q):
    """Vue cohorte : pour une décomposition et une tâche, valeurs pré / post / asymptomatiques par articulation
    (moyenne, écart-type, différence appariée) et courbes moyennes. ids : épaules retenues (sinon toutes)."""
    source = q.get("source", ["Clinique"])[0]
    tache = q.get("tache", ["ANALYTIC1"])[0]
    mesure = q.get("mesure", ["deg"])[0]
    if source not in ARTICULATIONS or mesure not in ("deg", "max_deg"):
        return None
    ids = {int(x) for x in q.get("ids", [""])[0].split(",") if x.strip().isdigit()}
    # Côté (D, G ou les deux) : nécessaire pour les données brutes, dont les signes diffèrent à gauche (HT en flexion)
    cote = q.get("cote", [""])[0]
    if cote in ("D", "G"):
        du_cote = {r["id"] for r in requete("SELECT id FROM epaule WHERE cote = ?", cote)}
        ids = (ids & du_cote) if ids else du_cote
        if not ids:
            ids = {-1}
    test = ids_test()  # vue de cohorte (étude) : référence seulement
    garder = (lambda e: e in ids and e not in test) if ids else (lambda e: e not in test)
    arts = ARTICULATIONS[source]
    val = {}
    for r in requete("SELECT epaule_id, source, moment, variable, valeur FROM resultat WHERE tache = ? AND source IN (?, ?)",
                     tache, source, source + "Asym"):
        if not garder(r["epaule_id"]):
            continue
        try:
            x = float(r["valeur"])
        except (TypeError, ValueError):
            continue
        groupe = "asym" if r["source"].endswith("Asym") else r["moment"]
        val[(r["epaule_id"], groupe, r["variable"].replace("_ASYM_", "_"))] = x
    lignes = []
    for a in arts:
        var = f"{a}_{mesure}"
        eps = {e for (e, g, v) in val if v == var}
        pre = [val.get((e, "pre", var)) for e in eps]
        post = [val.get((e, "post", var)) for e in eps]
        diff = [val[(e, "post", var)] - val[(e, "pre", var)] for e in eps if (e, "pre", var) in val and (e, "post", var) in val]
        lignes.append({"articulation": a, "pre": stats(pre), "post": stats(post), "difference": stats(diff),
                       "asym": stats([val.get((e, "asym", var)) for e in eps])})
    # Données brutes : articulation et axe dans le nom (« HTZ ») ; seul l'axe principal de la tâche est gardé
    brut = source == "Brut"
    axes = {a: axe_principal(a, tache) for a in arts} if brut else {}
    courbes = {}
    for r in requete("SELECT epaule_id, source, moment, articulation, points FROM courbe WHERE tache = ? AND source IN (?, ?)",
                     tache, source, source + "Asym"):
        a = r["articulation"]
        if brut:
            if a[-1:] != axes.get(a[:2]):
                continue
            a = a[:2]
        if garder(r["epaule_id"]):
            g = "asym" if r["source"].endswith("Asym") else r["moment"]
            p = json.loads(r["points"])
            if brut:
                # Tour de 360° arbitraire du calcul d'Euler (GH en rotation vers 350° au lieu de -10°) : courbe ramenée
                # entre -180 et 180° autour de sa médiane pour la moyenne, comme Orientation.recentre (forme inchangée)
                v = sorted(x for x in p if x is not None)
                if v:
                    tour = 360 * round(v[len(v) // 2] / 360)
                    p = [None if x is None else x - tour for x in p]
            courbes.setdefault(a, {}).setdefault(g, []).append(p)
    table = "courbe" if brut else "resultat"
    taches = [r["tache"] for r in requete(f"SELECT DISTINCT tache FROM {table} WHERE source = ? AND tache IS NOT NULL ORDER BY tache", source)]
    posture = {}
    for f, l, g in (("PREOP", fiches_lettre_posture("PREOP"), "pre"), ("POSTOP", fiches_lettre_posture("POSTOP"), "post"),
                    ("ASYMPTO", fiches_lettre_posture("ASYMPTO"), "asym")):
        vs = []
        for r in requete("SELECT epaule_id, valeur FROM fiche WHERE feuille = ? AND lettre = ?", f, l):
            try:
                if garder(r["epaule_id"]):
                    vs.append(float(r["valeur"]))
            except (TypeError, ValueError):
                pass
        posture[g] = stats(vs)
    if brut:
        lignes = []  # pas de valeurs pour les données brutes : courbes seulement
    return {"source": source, "tache": tache, "mesure": mesure, "taches": taches, "lignes": lignes, "axes": axes, "cote": cote,
            "courbes": {a: {g: courbe_moyenne(c) for g, c in d.items()} for a, d in courbes.items() if a in arts},
            "posture": posture, "n_asym_sources": bool(requete("SELECT 1 FROM resultat WHERE source = ? LIMIT 1", source + "Asym"))}


NOMS_TACHE = {"ANALYTIC1": "Élévation sagittale (flexion)", "ANALYTIC2": "Abduction (élévation coronale)",
              "ANALYTIC3": "Rotation externe", "ANALYTIC4": "Rotation interne"}


def api_tableau(_q):
    """Tableau de bord : douleur (EVA de la tâche) et amplitude humérothoracique (HT, cycle retenu) pré et post,
    par épaule et pour chacune des 4 tâches ANALYTIC."""
    eva, rom = {}, {}
    for r in requete("SELECT epaule_id, moment, variable, valeur FROM clinique WHERE variable LIKE 'EVA ANALYTIC_' AND source = 'session'"):
        eva[(r["variable"][4:], r["epaule_id"], r["moment"])] = nombre(r["valeur"])
    for r in requete("SELECT epaule_id, tache, moment, valeur FROM resultat WHERE source = 'Clinique' AND variable = 'HT_deg'"):
        rom[(r["tache"], r["epaule_id"], r["moment"])] = nombre(r["valeur"])
    sortie, numero = [], {r["id"]: r["numero"] for r in requete("SELECT id, numero FROM epaule")}
    test = ids_test()  # gains de la cohorte de référence seulement
    for t, nom in NOMS_TACHE.items():
        eps = sorted({e for (tt, e, _) in list(eva) + list(rom) if tt == t and e not in test})
        points = [{"e": e, "n": numero.get(e), "eva": [eva.get((t, e, "pre")), eva.get((t, e, "post"))],
                   "rom": [rom.get((t, e, "pre")), rom.get((t, e, "post"))]} for e in eps]
        resume = {k: [stats([p[k][i] for p in points]) for i in (0, 1)] for k in ("eva", "rom")}
        sortie.append({"tache": t, "nom": nom, "points": points, "resume": resume})
    return sortie


def fiches_lettre_posture(feuille):
    """Colonne « Inclinaison thoracique » de la feuille (lettre lue dans fiche_colonne)."""
    r = requete("SELECT lettre FROM fiche_colonne WHERE feuille = ? AND colonne = 'Inclinaison thoracique'", feuille)
    return r[0]["lettre"] if r else ""


def api_journal(_q):
    return requete("SELECT id, date, type, sujet, texte, statut, ferme_le FROM journal ORDER BY date DESC, id DESC")


def ecrire_journal(d):
    """Ajout d'une entrée ({type, sujet, texte}) ou changement de statut ({id, statut}). Refusé pendant une mise à
    jour : build_db.py réécrit la base à partir du journal lu au début, une écriture faite entre-temps serait perdue."""
    if ETAT["en_cours"]:
        return 409, {"erreur": "Mise à jour en cours : réessayer dans quelques secondes."}
    con = sqlite3.connect(DB)
    try:
        if "id" in d:
            statut = "fait" if d.get("statut") == "fait" else "ouvert"
            con.execute("UPDATE journal SET statut = ?, ferme_le = ? WHERE id = ?",
                        (statut, time.strftime("%Y-%m-%d") if statut == "fait" else None, int(d["id"])))
        else:
            sujet, texte = str(d.get("sujet", "")).strip(), str(d.get("texte", "")).strip()
            if not sujet or not texte or d.get("type") not in ("decision", "point"):
                return 400, {"erreur": "Type, sujet et texte sont nécessaires."}
            con.execute("INSERT INTO journal (date, type, sujet, texte) VALUES (?,?,?,?)",
                        (time.strftime("%Y-%m-%d"), d["type"], sujet, texte))
        con.commit()
    finally:
        con.close()
    return 200, {"ok": True}


# ---------------------------------------------------------------------------
# Versions : historique Git du registre et de Shoulder_Dev, en lecture seule
# ---------------------------------------------------------------------------
def git(dossier, *args):
    r = subprocess.run(["git", "-c", "core.quotepath=false", "-C", dossier, *args], capture_output=True, text=True,
                       encoding="utf-8", errors="replace", creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return r.stdout if r.returncode == 0 else None


def depots():
    """{clé: (nom, dossier)} : le registre et le dépôt du pipeline (dossier de userCommands_Multi.m)."""
    sortie = {"registre": ("Registre_Epaule", ICI)}
    racine = git(os.path.dirname(CFG["sources"]["user_commands"]), "rev-parse", "--show-toplevel")
    if racine:
        sortie["pipeline"] = ("Shoulder_Dev (pipeline MATLAB)", os.path.normpath(racine.strip()))
    return sortie


def etiqueter(code, a):
    """Étiquette git annotée de la recette d'une archive dans Shoulder_Dev, posée à la clôture : une seule, <CODE>,
    sur le commit des résultats (recette attestée sinon notée), le commit du traitement écrit dans son message.
    Locale : jamais poussée par le registre. Déjà posée sur un autre commit : nom suivi de la date de l'archive
    (AAAAMMJJ). {nom: commit court}."""
    dep = depots().get("pipeline")
    if not dep:
        return {"erreur": "dépôt Shoulder_Dev introuvable"}
    att, rec = a.get("recette_attestee") or {}, a.get("recette") or {}
    commit = att.get("resultats") or (rec.get("resultats") or {}).get("commit")
    traitement = att.get("traitement") or (rec.get("traitement") or {}).get("commit") or "non noté"
    voulu = (git(dep[1], "rev-parse", "-q", "--verify", f"{commit}^{{commit}}") or "").strip() if commit else ""
    if not voulu:
        return {code: f"commit {commit or 'non noté'} introuvable"}
    nom = code
    actuel = (git(dep[1], "rev-parse", "-q", "--verify", f"refs/tags/{nom}^{{commit}}") or "").strip()
    if actuel and actuel != voulu:
        nom += "_" + a["date"][:10].replace("-", "")
        actuel = (git(dep[1], "rev-parse", "-q", "--verify", f"refs/tags/{nom}^{{commit}}") or "").strip()
    if not actuel and git(dep[1], "tag", "-a", nom, voulu, "-m",
                          f"Recette du projet {code} (archive {os.path.basename(a['chemin'])}) : résultats au commit "
                          f"{voulu[:7]}, traitement au commit {traitement}") is None:
        return {nom: "échec de git tag"}
    return {nom: voulu[:7]}


def api_methodes(_q):
    """Méthode détaillée pour la page Fonctionnement (methodes.py, même texte que METHODES.txt des archives)."""
    return {"sections": methodes.SECTIONS + [("Courbes signées et orientées, par articulation", methodes.lignes_signes())],
            "articulations": methodes.tableau_articulations(),
            "relatifs": [[f"{a['nom']} ({k})", a["relatif"]] for k, a in methodes.ARTICULATIONS.items()],
            "signes": [[methodes.ARTICULATIONS[k]["nom"], v] for k, v in methodes.SIGNES.items()]}


def api_carte(_q):
    """Carte du code par facteurs (carte.py) : graphe recalculé depuis le code sur le disque."""
    return carte.construire(CFG, DB)


def api_versions(_q):
    sortie = []
    for cle, (nom, dossier) in depots().items():
        branche = (git(dossier, "rev-parse", "--abbrev-ref", "HEAD") or "").strip()
        statut = [{"etat": l[:2].strip(), "fichier": l[3:]} for l in (git(dossier, "status", "--porcelain") or "").splitlines() if l]
        commits = []
        journal = git(dossier, "log", "-n", "40", "--date=format:%Y-%m-%d %H:%M", "--shortstat",
                      "--pretty=format:\x1e%h\x1f%ad\x1f%an\x1f%s") or ""
        for bloc in journal.split("\x1e"):
            if not bloc.strip():
                continue
            tete, _, stat = bloc.partition("\n")
            h, date, auteur, titre = (tete.split("\x1f") + [""] * 4)[:4]
            commits.append({"hash": h, "date": date, "auteur": auteur, "titre": titre, "stat": stat.strip()})
        distant = (git(dossier, "remote") or "").split()
        sortie.append({"cle": cle, "nom": nom, "dossier": dossier, "branche": branche, "modifies": statut,
                       "commits": commits, "distant": distant})
    return sortie


def ouvrir_outil(d):
    """Ouvre VS Code ou gitk sur un des deux dépôts, ou l'explorateur sur le dossier d'un projet (liste fermée :
    rien d'autre n'est lancé ; le dossier vient du code d'un projet de la base, jamais d'un chemin reçu)."""
    if d.get("outil") == "archives":  # dossier Archives du dossier de l'article d'un projet
        p = requete("SELECT dossier FROM projet WHERE id = ?", d.get("projet_id"))
        chemin = os.path.join(p[0]["dossier"] or "", archives.NOM_DOSSIER) if p and p[0]["dossier"] else ""
        if not chemin or not os.path.isdir(chemin):
            return 400, {"erreur": "aucune archive pour ce projet"}
        os.startfile(chemin)
        return 200, {"ok": True}
    if d.get("outil") == "dossier_projet":
        p = requete("SELECT code FROM projet WHERE id = ?", d.get("projet_id"))
        chemin = dossier_du_projet(p[0]["code"]) if p else ""
        if not chemin or not os.path.isdir(chemin):
            return 400, {"erreur": "dossier du projet absent"}
        os.startfile(chemin)
        return 200, {"ok": True}
    dep = depots().get(d.get("depot"))
    outils = {"code": ["code", "-n"], "gitk": ["gitk", "--all"]}
    if not dep or d.get("outil") not in outils:
        return 400, {"erreur": "dépôt ou outil inconnu"}
    cmd = outils[d["outil"]] + ([dep[1]] if d["outil"] == "code" else [])
    subprocess.Popen(cmd, cwd=dep[1], shell=(d["outil"] == "code"), creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return 200, {"ok": True}


# ---------------------------------------------------------------------------
# Projets : cohorte de chaque projet = critères automatiques + exclusions manuelles (motif obligatoire)
# Critère (JSON) :
#   {"type": "statut", "code": "Mouvements|Analytical 1|1", "population": "pre" | "post" | "prepost"}
#       donnée du tableau de statut présente (1, nombre ou type non vide et différent de 0) ; l'imagerie, renseignée
#       au pré, vaut pour les deux examens
#   {"type": "fiche", "feuille": "PREOP", "lettre": "Y", "valeurs": ["Arthropathie de coiffe", ...]}
#       valeur de la fiche dans la liste (liste vide : valeur présente)
#   {"type": "domaine", "domaine": "Cinématique", "population": "pre" | "post" | "prepost", "etat": "complet" | "present"}
#       état du domaine de la carte Disponibilité (domaines.py) : complet, ou présent (complet ou partiel) ; un domaine
#       suivi à un seul examen (Prothèse, Opération...) ne regarde que cet examen
# ---------------------------------------------------------------------------
POP = {"pre": "en pré", "post": "en post", "prepost": "en pré et en post"}
ETAT_CRITERE = {"complet": ("complet", ("v",)), "present": ("complet ou partiel", ("v", "j"))}
# Valeurs codées affichées en clair dans les libellés de critère (fiches : comme FICHE_FORMAT de index.html)
FORMAT_VALEUR = {"Genre": {"1": "Femme", "0": "Homme"}, "Type": {"1": "Primaire", "0": "Révision"},
                 "SCoRE Quality": {"1": "OK", "0": "À vérifier"}}


def remplit(v):
    # « Non mesurée » (force absente de Session.xlsx) n'est pas une donnée présente
    return v is not None and str(v).strip() not in ("", "0", "-", "Non mesurée")


def contexte_inclusion():
    """Données lues une fois pour évaluer les critères de tous les projets."""
    variables = {v["code"]: v for v in requete("SELECT code, groupe, nom, origine FROM variable")}
    statut = {}
    for r in requete("SELECT epaule_id, role, variable, valeur, source FROM disponibilite"):
        v = variables.get(r["variable"])
        if v and r["source"] == (v["origine"] if v["origine"] in ("pipeline", "regle") else "feuille"):
            statut[(r["epaule_id"], r["role"], r["variable"])] = r["valeur"]
    fiche = {(r["epaule_id"], r["feuille"], r["lettre"]): r["valeur"] for r in requete(
        "SELECT epaule_id, feuille, lettre, valeur FROM fiche")}
    colonnes = {(r["feuille"], r["lettre"]): r for r in requete("SELECT feuille, lettre, groupe, colonne FROM fiche_colonne")}
    epaules = requete("SELECT e.id, e.numero, e.cote, p.id_cinesio FROM epaule e "
                      "JOIN patient p ON p.id = e.patient_id ORDER BY e.numero")
    asympto = {r["epaule_id"] for r in requete("SELECT DISTINCT epaule_id FROM fiche WHERE feuille = 'ASYMPTO'")}
    # États des domaines de la carte Disponibilité (critères « domaine »)
    ordre_vars = requete("SELECT code, groupe, nom FROM variable ORDER BY ordre")
    ordre_cols = [(r["feuille"], r["lettre"], r["groupe"], r["colonne"]) for r in requete(
        "SELECT feuille, lettre, groupe, colonne FROM fiche_colonne ORDER BY feuille, ordre")]
    dates = {(r["epaule_id"], r["role"]): r["date"] for r in requete(
        "SELECT se.epaule_id, se.role, s.date FROM seance_epaule se JOIN seance s ON s.id = se.seance_id")}
    etats = domaines.calculer([e["id"] for e in epaules], ordre_vars, statut, ordre_cols, fiche, dates)
    return dict(variables=variables, statut=statut, fiche=fiche, colonnes=colonnes, epaules=epaules, asympto=asympto,
                domaines=etats, test=ids_test())


def api_facteurs(_q):
    """Dictionnaire des facteurs et des domaines (facteurs.json), lu par le site au démarrage."""
    return {**domaines.DICTIONNAIRE, "lib_etat": domaines.LIB_ETAT}


def api_etats(_q):
    """États et lignes de détail de chaque domaine, par épaule et par examen (domaines.py, seul calcul) :
    {epaule_id: {domaine: {examen: [état, lignes]}}}."""
    ordre_vars = requete("SELECT code, groupe, nom FROM variable ORDER BY ordre")
    ctx = contexte_inclusion()
    ordre_cols = [(r["feuille"], r["lettre"], r["groupe"], r["colonne"]) for r in requete(
        "SELECT feuille, lettre, groupe, colonne FROM fiche_colonne ORDER BY feuille, ordre")]
    dates = {(r["epaule_id"], r["role"]): r["date"] for r in requete(
        "SELECT se.epaule_id, se.role, s.date FROM seance_epaule se JOIN seance s ON s.id = se.seance_id")}
    detail = domaines.calculer([e["id"] for e in ctx["epaules"]], ordre_vars, ctx["statut"], ordre_cols, ctx["fiche"], dates,
                               detail=True)
    sortie = {}
    for (eid, nom, role), (etat, lignes) in detail.items():
        sortie.setdefault(eid, {}).setdefault(nom, {})[role] = [etat, lignes]
    return sortie


def colonnes_fiche(d):
    """Colonnes d'un critère « fiche » : [[feuille, lettre], ...] (pré et post), ou l'ancienne forme feuille + lettre."""
    return d.get("colonnes") or [[d.get("feuille"), d.get("lettre")]]


def libelle_critere(d, ctx):
    """Libellé d'un critère, rangé par domaine quand l'éditeur l'a donné (« Cinématique SCoRE Quality égal à OK en
    pré et en post »)."""
    if d.get("type") == "domaine":
        dom = domaines.PAR_NOM.get(d.get("domaine"))
        etat = ETAT_CRITERE.get(d.get("etat"), ETAT_CRITERE["complet"])[0]
        quand = "" if dom and len(dom[2]) == 1 else " " + POP.get(d.get("population"), POP["prepost"])
        return f"Domaine {d.get('domaine')} {etat}{quand}"
    if d.get("type") == "statut":
        v = ctx["variables"].get(d.get("code"), {})
        nom = v.get("nom", d.get("code"))
        vals = [FORMAT_VALEUR.get(nom, {}).get(x, x) for x in d.get("valeurs") or []]
        occ = str(d.get("code", "")).split("|")[-1]  # même nom de colonne que le site (nomColonneVL)
        nom = {"Type (N)": "Type " + {"1": "S", "2": "A", "3": "F"}.get(occ, occ), "Nombre": "Nombre total"}.get(nom, nom)
        quand = "" if str(d.get("code", "")).startswith("Imagerie|") else " " + POP.get(d.get("population"), POP["prepost"])
        return f"{d.get('domaine') or v.get('groupe', '?')} {nom} " + (f"égal à {' ou '.join(vals)}" if vals else "présent") + quand
    cols = colonnes_fiche(d)
    c = ctx["colonnes"].get(tuple(cols[0]), {})
    nom = c.get("colonne", cols[0][1])
    vals = [FORMAT_VALEUR.get(nom, {}).get(x, x) for x in d.get("valeurs") or []]
    quand = " " + POP[d["population"]] if d.get("population") in POP else ""
    return f"{d.get('domaine') or c.get('groupe', '')} {nom} ".lstrip() + (f"égal à {' ou '.join(vals)}" if vals else "renseigné") + quand


def critere_ok(d, eid, ctx):
    if d.get("type") == "domaine":
        dom = domaines.PAR_NOM.get(d.get("domaine"))
        if not dom:
            return False
        roles = dom[2] if len(dom[2]) == 1 else {"pre": ("pre",), "post": ("post",)}.get(d.get("population"), ("pre", "post"))
        ok = ETAT_CRITERE.get(d.get("etat"), ETAT_CRITERE["complet"])[1]
        return all(ctx["domaines"].get((eid, dom[0], r)) in ok for r in roles)
    vals = d.get("valeurs") or []
    ok = (lambda v: v in vals) if vals else remplit  # liste de valeurs, sinon valeur présente
    if d.get("type") == "statut":
        code, pop = d.get("code"), d.get("population", "prepost")
        pre = ctx["statut"].get((eid, "pre", code))
        post = pre if code.startswith("Imagerie|") else ctx["statut"].get((eid, "post", code))
        return ok(pre) if pop == "pre" else ok(post) if pop == "post" else ok(pre) and ok(post)
    # Fiche sans liste de valeurs : renseignée (0 est une valeur, par exemple Genre 0 = homme)
    rens = (lambda v: v in vals) if vals else (lambda v: v is not None and str(v).strip() not in ("", "-"))
    return all(rens(ctx["fiche"].get((eid, f, l))) for f, l in colonnes_fiche(d))


def inclusion(pid, ctx=None):
    """Statut de chaque épaule pour un projet : inclus, exclue par un critère, exclue à la main."""
    ctx = ctx or contexte_inclusion()
    projet = requete("SELECT * FROM projet WHERE id = ?", pid)
    if not projet:
        return None
    projet = projet[0]
    criteres = [dict(id=r["id"], ordre=r["ordre"], definition=json.loads(r["definition"]))
                for r in requete("SELECT * FROM projet_critere WHERE projet_id = ? ORDER BY ordre, id", pid)]
    for c in criteres:
        c["libelle"] = libelle_critere(c["definition"], ctx)
    exclusions = requete("SELECT * FROM projet_exclusion WHERE projet_id = ? ORDER BY date DESC, id DESC", pid)
    actives = {x["numero"]: x for x in exclusions if not x["reintegree_le"]}
    # Cohorte de référence seulement : les épaules de test (ML) n'entrent jamais dans un projet
    base = [e for e in ctx["epaules"] if (projet["type"] != "asymptomatiques" or e["id"] in ctx["asympto"])
            and e["id"] not in ctx["test"]]
    lignes, restantes, etapes = [], len(base), []
    passe = {e["id"]: True for e in base}
    for c in criteres:
        for e in base:
            if passe[e["id"]] and not critere_ok(c["definition"], e["id"], ctx):
                passe[e["id"]] = False
        etapes.append({"libelle": c["libelle"], "restantes": sum(passe.values())})
    for e in base:
        echecs = [c["libelle"] for c in criteres if not critere_ok(c["definition"], e["id"], ctx)]
        manuelle = actives.get(e["numero"])
        statut = "exclue (critère)" if echecs else "exclue (manuel)" if manuelle else "incluse"
        lignes.append({"epaule_id": e["id"], "numero": e["numero"], "id": e["id_cinesio"], "cote": e["cote"],
                       "statut": statut, "echecs": echecs,
                       "motif": manuelle["motif"] if manuelle else None})
    n_inclus = sum(l["statut"] == "incluse" for l in lignes)
    if actives:
        etapes.append({"libelle": f"Exclusions manuelles ({len(actives)})", "restantes": n_inclus})
    try:  # base d'avant ces tables (pas encore reconstruite) : aucune valeur écartée, aucun fichier
        ecartees = requete("SELECT * FROM projet_valeur_ecartee WHERE projet_id = ? ORDER BY numero, cle", pid)
        fichiers = requete("SELECT * FROM projet_fichier WHERE projet_id = ? ORDER BY ordre, id", pid)
    except sqlite3.OperationalError:
        ecartees, fichiers = [], []
    return {"projet": projet, "criteres": criteres, "epaules": lignes, "etapes": etapes, "base": len(base),
            "inclus": n_inclus, "exclusions": exclusions, "ecartees": ecartees, "fichiers": fichiers,
            "versions": requete("SELECT id, nom, date, epaules, criteres, exclusions, code, sources FROM projet_version "
                                "WHERE projet_id = ? ORDER BY date DESC, id DESC", pid)}


def api_projets(_q):
    ctx = contexte_inclusion()
    sortie = []
    for p in requete("SELECT id FROM projet ORDER BY id"):
        r = inclusion(p["id"], ctx)
        dp = dossier_projet(r["projet"]["code"], [l["numero"] for l in r["epaules"] if l["statut"] == "incluse"])
        sortie.append({**{k: v for k, v in r["projet"].items() if k != "cloture"}, "base": r["base"], "inclus": r["inclus"],
                       # même décompte que la page du projet : exclues à la main et par aucun critère
                       "exclus_manuels": sum(1 for l in r["epaules"] if l["statut"] == "exclue (manuel)"),
                       "n_criteres": len(r["criteres"]),
                       "archive": next(({k: a.get(k) for k in ("date", "recette_complete", "set_reference")}
                                        for a in archives.lister(r["projet"].get("dossier"), r["projet"]["code"])), None),
                       "dossier_projet": {"existe": dp["existe"], "calcule_le": (dp["resume"] or {}).get("date"),
                                          "n_epaules": sum(e["mat"] for e in dp["epaules"]),
                                          "a_jour": dp["existe"] and not dp["manquantes"] and not dp["en_trop"]}})
    return sortie


def api_projet(q):
    try:
        pid = int(q.get("id", ["0"])[0])
    except ValueError:
        return None
    ctx = contexte_inclusion()
    r = inclusion(pid, ctx)
    if not r:
        return None
    # Choix proposés dans l'éditeur de critères : colonnes du tableau de statut, colonnes des fiches et leurs valeurs
    valeurs = {}
    for (eid, f, l), v in ctx["fiche"].items():
        if v is not None:
            valeurs.setdefault((f, l), set()).add(v)
    vals_statut = {}
    for (eid, role, code), v in ctx["statut"].items():
        if v is not None:
            vals_statut.setdefault(code, set()).add(v)
    r["options"] = {
        "statut": [{"code": c, "groupe": v["groupe"], "nom": v["nom"],
                    "valeurs": sorted(vals_statut.get(c, []))[:40] if len(vals_statut.get(c, [])) <= 40 else []}
                   for c, v in ctx["variables"].items()],
        "fiche": [{"feuille": f, "lettre": l, "groupe": c["groupe"], "colonne": c["colonne"],
                   "valeurs": sorted(valeurs.get((f, l), []))[:40] if len(valeurs.get((f, l), [])) <= 40 else []}
                  for (f, l), c in ctx["colonnes"].items()],
        "domaines": [{"nom": nom, "facteurs": list(fx), "examens": list(ex)} for nom, fx, ex, _, _ in domaines.DOMAINES],
        "facteurs": domaines.FACTEURS}
    code = r["projet"]["code"]
    r["dossiers_pipeline"] = [{"cle": k, "nom": v["nom"], "present": os.path.isdir(v["dossier"] or "")}
                              for k, v in dossiers_pipeline(code).items()]
    r["dossier_projet"] = dossier_projet(code, [l["numero"] for l in r["epaules"] if l["statut"] == "incluse"])
    # Archives du projet (dossier de l'article) et recette du calcul COHORTE actuel (archives.py)
    r["archives"] = archives.lister(r["projet"].get("dossier"), code)
    r["recette"] = archives.recette(valeurs_cohorte())
    r["projet"]["cloture"] = json.loads(r["projet"]["cloture"]) if r["projet"].get("cloture") else None
    return r


def valeurs_cohorte():
    """Dossier Valeurs du calcul COHORTE (celui que le registre lit) : sa recette est dans projet.json (dossier parent)
    et Registre\\run.json."""
    return os.path.dirname(CFG["sources"]["disponibilite"])


def archiver_projet(d):
    """Archive d'un projet (archives.py) : d = {projet_id, fichiers: [{nom, classeur}]}, classeurs des fichiers de sortie
    construits par la page. Toujours possible ; la recette complète n'est exigée qu'à la clôture."""
    r = inclusion(d.get("projet_id"))
    if not r:
        return 400, {"erreur": "Projet introuvable."}
    fichiers, colonnes = [], {}
    for f in d.get("fichiers") or []:
        nom, octets = classeur_export({**(f.get("classeur") or {}), "nom": f.get("nom")})
        fichiers.append((nom, octets))
        colonnes[f.get("nom")] = f.get("colonnes")
    # Archive de la clôture : jamais retirée (seule la plus récente est gardée sinon, archives.retirer_anciennes)
    cl = json.loads(r["projet"].get("cloture") or "null") or {}
    try:
        resume = archives.ecrire(DB, classeur_export, r, CFG["sources"]["donnees"], valeurs_cohorte(), fichiers, colonnes,
                                 CFG.get("ssd"), garder=[cl.get("archive")])
    except (ValueError, OSError) as x:
        return 400, {"erreur": str(x)}
    return 200, resume


def dossiers_pipeline(code=None):
    """Dossiers d'Excels du pipeline proposés pour les exports : Valeurs\\ du projet s'il a été calculé, le
    pipeline lu par le registre, puis les copies figées."""
    d = {}
    if code and os.path.isdir(os.path.join(dossier_du_projet(code), "Valeurs")):
        d["projet"] = {"nom": f"Valeurs du projet {code}", "dossier": os.path.join(dossier_du_projet(code), "Valeurs")}
    d["pipeline"] = {"nom": "Pipeline actuel (dossier lu par le registre)",
                     "dossier": os.path.dirname(CFG["sources"]["disponibilite"])}
    d.update(CFG.get("copies_pipeline", {}))
    return d


# ---------------------------------------------------------------------------
# Stockage par projet : MATLAB range chaque projet dans <projets_racine>\<CODE> (Patients\<n°>_<ID>_<côté>\ avec
# le .mat et les copies PRE\ POST\, Valeurs\ avec les Excels, projet.json). Le registre lit ce dossier.
# ---------------------------------------------------------------------------
def dossier_du_projet(code):
    return os.path.join(CFG["projets_racine"], str(code or "").strip().upper())


def date_fichier(chemin):
    return time.strftime("%Y-%m-%d %H:%M", time.localtime(os.path.getmtime(chemin)))


def dossier_projet(code, inclus=None):
    """État du dossier d'un projet : chemin, projet.json, Excels de Valeurs\\, épaules présentes et écart avec les
    épaules retenues par le projet (numéros manquants ou en trop : relancer MATLAB)."""
    racine = dossier_du_projet(code)
    d = {"chemin": racine, "existe": os.path.isdir(racine), "resume": None, "valeurs": [], "epaules": [],
         "manquantes": [], "en_trop": [], "taille_go": 0}
    if not d["existe"]:
        d["manquantes"] = sorted(inclus or [])
        return d
    resume = os.path.join(racine, "projet.json")
    if os.path.isfile(resume):
        try:
            d["resume"] = json.load(open(resume, encoding="utf-8"))
            d["resume_date"] = date_fichier(resume)
        except ValueError:
            d["resume"] = {"erreur": "projet.json illisible"}
    valeurs = os.path.join(racine, "Valeurs")
    if os.path.isdir(valeurs):
        d["valeurs"] = [{"nom": f, "date": date_fichier(os.path.join(valeurs, f))}
                        for f in sorted(os.listdir(valeurs)) if f.lower().endswith(".xlsx") and not f.startswith("~$")]
    patients, taille = os.path.join(racine, "Patients"), 0
    if os.path.isdir(patients):
        for nom in sorted(os.listdir(patients)):
            m = re.match(r"^(\d+)_(.+)_([LR]+)$", nom)
            if not m or not os.path.isdir(os.path.join(patients, nom)):
                continue
            mat = any(f.lower().endswith(".mat") for f in os.listdir(os.path.join(patients, nom)))
            d["epaules"].append({"numero": int(m.group(1)), "id": m.group(2), "cote": m.group(3), "mat": mat})
    for base, _, fichiers in os.walk(racine):
        taille += sum(os.path.getsize(os.path.join(base, f)) for f in fichiers)
    d["taille_go"] = round(taille / 1e9, 1)
    if inclus is not None:
        presents = {e["numero"] for e in d["epaules"] if e["mat"]}
        d["manquantes"] = sorted(set(inclus) - presents)
        d["en_trop"] = sorted(presents - set(inclus))
    return d


# Résultats biomécaniques proposés comme variables de sortie (carte « Variables de sortie » d'un projet) :
# source -> filtre SQL des variables (qualité des courbes : seulement les verdicts)
SOURCES_SORTIE = {"Clinique": "", "Fonctionnel": "", "Thorax": "", "Quaternion": "", "Posture": "", "QualiteCoR": "", "SHR": "",
                  "QualiteCourbes": " AND variable LIKE '%\\_Verdict' ESCAPE '\\'",
                  "CliniqueAsym": "", "FonctionnelAsym": "", "ThoraxAsym": "", "PostureAsym": "", "QualiteCoRAsym": ""}


# Douleur de chaque tâche (Session.xlsx, côté de l'épaule) : table clinique, variables « EVA ANALYTIC1 » à 4 et
# « EVA FUNCTIONAL1 » à 4 (build_db.py), proposée comme la source de résultats « Douleur » (variable EVA par tâche)
SQL_DOULEUR = ("SELECT epaule_id, substr(variable, 5) tache, moment, 'EVA' variable, valeur FROM clinique "
               "WHERE source = 'session' AND (variable LIKE 'EVA ANALYTIC_' OR variable LIKE 'EVA FUNCTIONAL_')")


def api_courbes_catalogue(_q):
    """Courbes disponibles comme variables de sortie : [{source, tache, articulation, n épaules}]."""
    return requete("SELECT source, tache, articulation, COUNT(DISTINCT epaule_id) n FROM courbe "
                   "WHERE source NOT LIKE '%Asym' GROUP BY source, tache, articulation ORDER BY source, articulation, tache")


def api_courbes_sortie(q):
    """Courbes demandées (?c=source|tâche|articulation, plusieurs fois) : {epaule_id: {clé: {pre: [...], post: [...]}}}."""
    voulues = {tuple(c.split("|")) for c in q.get("c", [])[:400] if len(c.split("|")) == 3}
    sortie = {}
    for s in {c[0] for c in voulues}:
        for r in requete("SELECT epaule_id, tache, moment, articulation, points FROM courbe WHERE source = ?", s):
            k = (s, r["tache"], r["articulation"])
            if k in voulues:
                sortie.setdefault(r["epaule_id"], {}).setdefault("|".join(k), {})[r["moment"]] = json.loads(r["points"])
    return sortie


def ecrire_fichier_projet(d):
    """Écrit un fichier de sortie du projet dans son dossier de l'article (projet.dossier) : classeur construit par
    la page (d["classeur"], variables choisies). Renvoie (code, réponse JSON) ou (200, (nom, octets)) quand le projet
    n'a pas de dossier (téléchargement)."""
    pid, fid = d.get("projet_id"), d.get("fichier_id")
    r = inclusion(pid)
    f = next((x for x in (r or {}).get("fichiers", []) if x["id"] == fid), None)
    if not r or not f:
        return 400, {"erreur": "Fichier introuvable."}
    nom = f["nom"] + ".xlsx"
    dossier = (r["projet"].get("dossier") or "").strip()
    if dossier and not os.path.isdir(dossier):
        return 400, {"erreur": f"Dossier de l'article introuvable : {dossier}"}
    cible = os.path.join(dossier, nom) if dossier else None
    if cible and os.path.exists(cible) and not d.get("remplacer"):
        return 409, {"existe": cible}
    temp = os.path.join(ICI, "data", "exports", f"_{pid}_{fid}_{time.strftime('%Y%m%d_%H%M%S')}.xlsx")
    os.makedirs(os.path.dirname(temp), exist_ok=True)
    try:
        _, octets = classeur_export({**(d.get("classeur") or {}), "nom": f["nom"]})
    except (ValueError, TypeError) as x:
        return 400, {"erreur": str(x)}
    if not cible:  # pas de dossier de l'article : téléchargement
        return 200, (nom, octets)
    with open(temp, "wb") as fo:
        fo.write(octets)
    os.replace(temp, cible)
    return 200, {"ecrit": cible}


def api_resultats_catalogue(_q):
    """Variables de résultat disponibles : [{source, tache, moment, variable, n épaules}], dans l'ordre d'export."""
    sortie = requete("SELECT 'Douleur' source, tache, moment, variable, COUNT(DISTINCT epaule_id) n FROM (" + SQL_DOULEUR +
                     ") GROUP BY tache, moment ORDER BY tache LIKE 'FUNCTIONAL%', tache, moment DESC")
    for s, filtre in SOURCES_SORTIE.items():
        sortie += requete("SELECT source, COALESCE(tache, '') tache, COALESCE(moment, '') moment, variable, "
                          "COUNT(DISTINCT epaule_id) n, MIN(rowid) premier FROM resultat WHERE source = ?" + filtre +
                          " GROUP BY source, tache, moment, variable ORDER BY premier", s)
    return [{k: r[k] for k in ("source", "tache", "moment", "variable", "n")} for r in sortie]


def api_resultats(q):
    """Valeurs des résultats demandés (?c=source|tâche|moment|variable, plusieurs fois) : {epaule_id: {clé: valeur}}."""
    cles = [c.split("|") for c in q.get("c", [])[:2000]]
    voulues = {tuple(c) for c in cles if len(c) == 4 and (c[0] in SOURCES_SORTIE or c[0] == "Douleur")}
    sortie = {}
    for s in {c[0] for c in voulues}:
        lignes = requete(SQL_DOULEUR) if s == "Douleur" else requete(
            "SELECT epaule_id, COALESCE(tache, '') tache, COALESCE(moment, '') moment, variable, valeur "
            "FROM resultat WHERE source = ?", s)
        for r in lignes:
            k = (s, r["tache"], r["moment"], r["variable"])
            if k in voulues:
                sortie.setdefault(r["epaule_id"], {})["|".join(k)] = r["valeur"]
    return sortie


def classeur_export(d):
    """Export du site en Excel (.xlsx). Une feuille (d : nom, feuille, groupes, entetes, lignes, figer, notes) ou
    plusieurs (d : nom, feuilles = [{feuille, groupes, entetes, lignes, figer}], notes) : ligne des groupes (domaines)
    fusionnés si fournie, ligne des colonnes, puis une ligne par épaule ; valeur absente = cellule vide ; notes =
    feuille finale facultative (valeurs écartées et leur motif). Renvoie (nom du fichier, octets)."""
    import io
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    feuilles = d.get("feuilles") or [d]
    if not any(f.get("entetes") and isinstance(f.get("lignes"), list) for f in feuilles):
        raise ValueError("Export vide.")
    nom = re.sub(r'[\\/:*?"<>|]+', "_", str(d.get("nom") or "Export"))[:120] + ".xlsx"
    gras, centre = Font(bold=True), Alignment(horizontal="center", vertical="center", wrap_text=True)
    fond_groupe, fond_entete = PatternFill("solid", fgColor="E9D3DE"), PatternFill("solid", fgColor="F6EDF1")
    titre = lambda t, defaut: re.sub(r"[\[\]:*?/\\]+", " ", str(t or defaut))[:31].strip() or defaut
    wb = Workbook()
    wb.remove(wb.active)
    pris = set()

    def feuille(f, defaut, largeur_max=40):
        t, k = titre(f.get("feuille"), defaut), 2
        base = t
        while t.lower() in pris:  # noms de feuille uniques (Excel ne distingue pas la casse)
            t = f"{base[:28]} {k}"
            k += 1
        pris.add(t.lower())
        ws = wb.create_sheet(t)
        entetes, lignes, groupes = f.get("entetes") or [], f.get("lignes") or [], f.get("groupes") or []
        ligne_entete = 1
        if groupes:
            col = 1
            for lib, n in groupes:
                n = max(int(n), 1)
                c = ws.cell(1, col, lib)
                c.font, c.alignment, c.fill = gras, centre, fond_groupe
                if n > 1:
                    ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + n - 1)
                col += n
            ligne_entete = 2
        for j, e in enumerate(entetes, 1):
            c = ws.cell(ligne_entete, j, e)
            c.font, c.alignment, c.fill = gras, centre, fond_entete
        largeurs = [len(str(e)) for e in entetes]
        for i, ligne in enumerate(lignes, ligne_entete + 1):
            for j, v in enumerate(ligne[:len(entetes)], 1):
                if v is None or v == "":
                    continue
                ws.cell(i, j, v)
                largeurs[j - 1] = max(largeurs[j - 1], len(str(v)))
        for j, w in enumerate(largeurs, 1):
            ws.column_dimensions[get_column_letter(j)].width = min(max(w + 2, 8), largeur_max)
        fige = int(f.get("figer") or 0)  # colonnes d'identification gardées à l'écran (Numéro, ID dossier, côté)
        ws.freeze_panes = ws.cell(ligne_entete + 1, fige + 1)
        if entetes:
            ws.auto_filter.ref = f"A{ligne_entete}:{get_column_letter(len(entetes))}{ligne_entete + len(lignes)}"

    for f in feuilles:
        feuille(f, "Export")
    notes = d.get("notes")
    if notes and notes.get("entetes"):
        feuille(notes, "Notes", 70)
    sortie = io.BytesIO()
    wb.save(sortie)
    return nom, sortie.getvalue()


VIDEOS_SANS_SSD = {".avi", ".mp4", ".mov", ".mkv", ".wmv", ".mpg", ".mpeg", ".m4v", ".webm"}
# Dossiers de premier niveau hors patients (essais, normes, FES), retirés de la copie par l'utilisateur le 28.11.2026
DOSSIERS_SANS_SSD = re.compile(r"^(_|test_)", re.I)


def api_copie_sources(_q):
    """Copie des sources sur le SSD (Journal n°31) : compare le dossier Data d'OneDrive (sources.donnees) à sa copie
    (ssd.sources, copie sans suppression) par chemin relatif, taille et date, sans ouvrir les fichiers (un fichier en
    ligne seulement n'est pas téléchargé). Renvoie les comptes et les premiers chemins de chaque écart, réduits au
    dossier de la séance (le nom du dossier du patient n'est jamais renvoyé : numéro ID seulement). Les vidéos ne sont
    pas copiées sur le SSD (choix du 28.11.2026), ni les dossiers hors patients (DOSSIERS_SANS_SSD) : ils sont comptés
    à part et sortis de la comparaison."""
    src, dst = CFG["sources"]["donnees"], (CFG.get("ssd") or {}).get("sources")
    if not dst:
        return {"etat": "non configurée", "texte": "Pas de dossier ssd.sources dans config.json."}
    if not os.path.isdir(os.path.splitdrive(dst)[0] + os.sep):
        return {"etat": "SSD absent", "texte": f"Le SSD n'est pas branché ({dst})."}
    if not os.path.isdir(dst):
        return {"etat": "pas de copie", "texte": f"Aucune copie dans {dst}."}

    def lister(racine):
        out = {}
        for d, _, fs in os.walk(racine):
            for f in fs:
                p = os.path.join(d, f)
                try:
                    st = os.stat(p)
                except OSError:
                    continue
                out[os.path.relpath(p, racine)] = (st.st_size, int(st.st_mtime))
        return out
    t0 = time.time()
    a, b = lister(src), lister(dst)
    video = lambda rel: os.path.splitext(rel)[1].lower() in VIDEOS_SANS_SSD
    hors = lambda rel: bool(DOSSIERS_SANS_SSD.match(rel))
    videos = {r: v for r, v in a.items() if video(r) and not hors(r)}
    exclus = {r: v for r, v in a.items() if hors(r)}
    a = {r: v for r, v in a.items() if not video(r) and not hors(r)}
    b = {r: v for r, v in b.items() if not video(r) and not hors(r)}
    def anonyme(rel):
        """Dossier d'un patient (à tout niveau) -> son ID ; premier dossier sans ID -> son premier mot (TEST, NORME…)."""
        parties = re.split(r"[\\/]", rel)
        for i, s in enumerate(parties[:-1]):
            m = re.search(r"_(\d+)$", s)
            if m:
                parties[i] = m.group(1)
            elif i == 0:
                parties[i] = (re.findall(r"[^_\s]+", s) or ["dossier"])[0]
        return "\\".join(parties)
    manquants = sorted(r for r in a if r not in b)
    modifies = sorted(r for r in a if r in b and (a[r][0] != b[r][0] or a[r][1] > b[r][1] + 2))
    retires = sorted(r for r in b if r not in a)
    octets = lambda L, d: sum(d[r][0] for r in L)
    return {"etat": "à jour" if not manquants and not modifies else "à compléter", "secondes": round(time.time() - t0, 1),
            "sources": len(a), "copie": len(b), "go_sources": round(octets(a, a) / 1e9, 1), "go_copie": round(octets(b, b) / 1e9, 1),
            "manquants": len(manquants), "go_manquants": round(octets(manquants, a) / 1e9, 1), "modifies": len(modifies),
            "retires": len(retires), "videos": len(videos), "go_videos": round(octets(videos, videos) / 1e9, 1),
            "exclus": len(exclus), "go_exclus": round(octets(exclus, exclus) / 1e9, 1),
            "exemples": {"manquants": [anonyme(r) for r in manquants[:8]],
                                                  "modifies": [anonyme(r) for r in modifies[:8]],
                                                  "retires": [anonyme(r) for r in retires[:8]]},
            "source": src, "destination": dst}


# Excels Summary du pipeline générés par le registre depuis la table resultat (refonte, décision 3) : un classeur par
# famille, une feuille par source, une ligne par épaule et par examen, les colonnes groupées par tâche
RESUMES_PIPELINE = {
    "ClinicalContributions_Summary": ("Contributions cliniques", ["Clinique", "CliniqueAsym"]),
    "FunctionalContributions_Summary": ("Contributions fonctionnelles", ["Fonctionnel", "FonctionnelAsym"]),
    "Quaternion_Summary": ("Angles 3D (quaternions)", ["Quaternion"]),
    "Posture_Summary": ("Posture et thorax", ["Posture", "PostureAsym", "Thorax", "ThoraxAsym"]),
    "CoRQuality_Summary": ("Qualité SCoRE", ["QualiteCoR", "QualiteCoRAsym"]),
    "CurveQuality_Summary": ("Qualité des courbes", ["QualiteCourbes", "QualiteCourbesAsym"]),
    "ContralateralEligibility_Summary": ("Éligibilité controlatérale", ["Eligibilite"]),
}


def _nombre(v):
    try:
        x = float(v)
        return int(x) if x.is_integer() and "." not in str(v) and "e" not in str(v).lower() else x
    except (TypeError, ValueError):
        return v


def api_resume_pipeline(q):
    """Classeur d'une famille (?famille=...) pour POST /api/export_xlsx ; sans famille, la liste des familles."""
    fam = q.get("famille", [""])[0]
    if fam not in RESUMES_PIPELINE:
        run = (requete("SELECT date, commit_code FROM execution ORDER BY date DESC LIMIT 1") or [{}])[0]
        return {"familles": [[k, v[0], v[1]] for k, v in RESUMES_PIPELINE.items()], "run": run}
    ep = {r["id"]: r for r in requete("SELECT e.id, e.numero, e.cote, p.id_cinesio FROM epaule e JOIN patient p ON p.id = e.patient_id")}
    feuilles = []
    for src in RESUMES_PIPELINE[fam][1]:
        lignes = requete("SELECT epaule_id, tache, moment, variable, valeur FROM resultat WHERE source = ?", src)
        if not lignes:
            continue
        # par tâche ; posture dans l'ordre de fiches.POSTURE (inclinaison, trois angles de la scapula, Moroder), le reste alphabétique
        cols = sorted({(r["tache"] or "", r["variable"]) for r in lignes},
                      key=lambda c: (c[0], ORDRE_POSTURE.get(c[1], len(ORDRE_POSTURE)), c[1]))
        idx = {c: k for k, c in enumerate(cols)}
        par = collections.defaultdict(lambda: [None] * len(cols))
        for r in lignes:
            par[(r["epaule_id"], r["moment"] or "")][idx[(r["tache"] or "", r["variable"])]] = _nombre(r["valeur"])
        asym = src.endswith("Asym")
        ordre = sorted(par, key=lambda k: (ep[k[0]]["numero"], {"pre": 0, "post": 1}.get(k[1], 2)))
        sortie = [[ep[e]["numero"], ep[e]["id_cinesio"], ("Droit" if ep[e]["cote"] == "G" else "Gauche") if asym
                   else ("Gauche" if ep[e]["cote"] == "G" else "Droit"), {"pre": "Pré", "post": "Post"}.get(m, "")] + par[(e, m)]
                  for e, m in ordre]
        groupes = [["Épaule", 4]]  # ligne des groupes : [libellé, nombre de colonnes], une tâche par groupe
        for t, _ in cols:
            if groupes[-1][0] == (t or "Sans tâche") and len(groupes) > 1:
                groupes[-1][1] += 1
            else:
                groupes.append([t or "Sans tâche", 1])
        feuilles.append({"feuille": src, "figer": 4, "groupes": groupes if any(t for t, _ in cols) else None,
                         "entetes": ["Numéro", "ID dossier", "Côté asymptomatique" if asym else "Côté", "Examen"] + [v for _, v in cols],
                         "lignes": sortie})
    return {"nom": fam, "feuilles": feuilles}


def api_matlab_asympto(_q):
    """Épaules asymptomatiques pour userCommands_Multi.m (webread) : la liste tenue dans le registre (table
    selection_asympto, refonte décisions 1 et 2), dans le format de AsymptomaticSelection."""
    try:
        lignes = requete("SELECT id_dossier AS id, cote, condition, seance, numero FROM selection_asympto ORDER BY numero, id")
    except sqlite3.OperationalError:
        return {"erreur": "liste des épaules asymptomatiques absente : lancer une mise à jour du registre"}
    return lignes or {"erreur": "liste des épaules asymptomatiques vide"}


def api_selection_asympto(_q):
    """Liste des épaules asymptomatiques pour la page Exports pour le pipeline, avec l'épaule opérée rattachée et les
    épaules de la cohorte qui peuvent en recevoir une (patient opéré d'un seul côté)."""
    try:
        lignes = requete("""SELECT s.id, s.id_dossier, s.cote, s.condition, s.seance, s.numero, s.note, s.modifie_le,
                                   e.cote AS cote_operee, e.id AS epaule_id
                            FROM selection_asympto s LEFT JOIN epaule e ON e.numero = s.numero ORDER BY s.numero, s.id""")
    except sqlite3.OperationalError:
        return {"lignes": [], "candidates": [], "erreur": "Table absente : lancer une mise à jour du registre."}
    pris = {l["numero"] for l in lignes}
    par_patient = collections.Counter(r["patient_id"] for r in requete("SELECT patient_id FROM epaule"))
    candidates = [dict(numero=r["numero"], id=r["id"], cote=r["cote"]) for r in selection_lignes()
                  if r["numero"] not in pris]
    deux_cotes = {r["numero"] for r in requete("SELECT numero, patient_id FROM epaule") if par_patient[r["patient_id"]] > 1}
    return {"lignes": lignes, "candidates": [c for c in candidates if c["numero"] not in deux_cotes]}


def ecrire_selection_asympto(d):
    """Ajout, modification ou retrait d'une épaule asymptomatique. Depuis le numéro de l'épaule opérée : ID dossier,
    côté opposé et clé de la séance retenue (même règle que PatientSelection) ; puis mise à jour du registre (fiches
    ASYMPTO). MATLAB relit la liste au run suivant (l'étape 2 recalcule les valeurs asymptomatiques)."""
    if ETAT["en_cours"]:
        return 409, {"erreur": "Mise à jour en cours : réessayer dans quelques secondes."}
    action, jour = d.get("action"), time.strftime("%Y-%m-%d")
    con = sqlite3.connect(DB)
    try:
        if action == "retirer":
            con.execute("DELETE FROM selection_asympto WHERE id = ?", (int(d["id"]),))
        elif action in ("ajouter", "modifier"):
            numero, condition = int(d["numero"]), str(d.get("condition", "")).upper()
            if condition not in ("PRE", "POST"):
                return 400, {"erreur": "Séance retenue : PRE ou POST."}
            ligne = next((r for r in selection_lignes() if r["numero"] == numero), None)
            if not ligne:
                return 400, {"erreur": f"Épaule n°{numero} absente de la cohorte."}
            seance = ligne["pre" if condition == "PRE" else "post"]
            if seance == "?":
                return 400, {"erreur": f"Épaule n°{numero} : pas de séance {condition.lower()} dans le registre."}
            cote = "R" if ligne["cote"] == "L" else "L"
            note = str(d.get("note") or "").strip() or None
            if action == "ajouter":
                if con.execute("SELECT 1 FROM selection_asympto WHERE numero = ?", (numero,)).fetchone():
                    return 400, {"erreur": f"L'épaule n°{numero} a déjà son épaule asymptomatique dans la liste."}
                con.execute("INSERT INTO selection_asympto (id_dossier, cote, condition, seance, numero, note, modifie_le) "
                            "VALUES (?,?,?,?,?,?,?)", (ligne["id"], cote, condition, seance, numero, note, jour))
            else:
                con.execute("UPDATE selection_asympto SET id_dossier = ?, cote = ?, condition = ?, seance = ?, numero = ?, "
                            "note = ?, modifie_le = ? WHERE id = ?", (ligne["id"], cote, condition, seance, numero, note, jour,
                                                                       int(d["id"])))
        else:
            return 400, {"erreur": "Action inconnue."}
        con.commit()
    finally:
        con.close()
    reconstruire("liste des épaules asymptomatiques")
    return 200, {"ok": True}


def texte_facteurs(liste):
    """Facteurs d'un projet : numéros connus de facteurs.json, triés, « 3,5 » ; None si aucun."""
    try:
        ns = sorted({int(x) for x in liste or []} & set(domaines.FACTEURS))
    except (TypeError, ValueError):
        ns = []
    return ",".join(map(str, ns)) or None


def ecrire_projet(d):
    """Création et modification d'un projet, de ses critères, exclusions et versions."""
    if ETAT["en_cours"]:
        return 409, {"erreur": "Mise à jour en cours : réessayer dans quelques secondes."}
    action, aujourd_hui = d.get("action"), time.strftime("%Y-%m-%d")
    con = sqlite3.connect(DB)
    try:
        pid = d.get("projet_id")
        # Projet clôturé : cohorte verrouillée (seuls la description, le statut et la réouverture restent possibles)
        cloture = pid and con.execute("SELECT cloture_le FROM projet WHERE id = ?", (pid,)).fetchone()
        if cloture and cloture[0] and (action in ("critere_ajouter", "critere_supprimer", "exclure", "reintegrer", "cloturer",
                                                  "ecarter", "retablir")
                                       or (action == "modifier" and "code" in d)):
            return 400, {"erreur": f"Projet clôturé le {cloture[0]} : le rouvrir pour modifier sa cohorte."}
        if action == "creer":
            code, nom = str(d.get("code", "")).strip().upper(), str(d.get("nom", "")).strip()
            if not code or not nom:
                return 400, {"erreur": "Code et nom nécessaires."}
            pid = con.execute("INSERT INTO projet (code, nom, description, type, dossier, cree_le, facteurs) VALUES (?,?,?,?,?,?,?)",
                              (code, nom, d.get("description") or None, d.get("type") or "operees", d.get("dossier") or None,
                               aujourd_hui, texte_facteurs(d.get("facteurs")))).lastrowid
        elif action == "modifier":
            if "nom" in d and not str(d["nom"] or "").strip():
                return 400, {"erreur": "Le nom ne peut pas être vide."}
            if "code" in d:  # code : majuscules, unique (sert aux noms des exports et à confirmer la suppression)
                code = str(d["code"] or "").strip().upper()
                if not code:
                    return 400, {"erreur": "Le code ne peut pas être vide."}
                if con.execute("SELECT 1 FROM projet WHERE code = ? AND id <> ?", (code, pid)).fetchone():
                    return 400, {"erreur": f"Le code {code} est déjà utilisé par un autre projet."}
                ancien = con.execute("SELECT code FROM projet WHERE id = ?", (pid,)).fetchone()[0]
                if code != ancien.upper() and os.path.isdir(dossier_du_projet(ancien)):
                    return 400, {"erreur": f"Le dossier {dossier_du_projet(ancien)} porte le code {ancien} : "
                                           "le renommer d'abord, sinon le projet perd ses données."}
                con.execute("UPDATE projet SET code = ? WHERE id = ?", (code, pid))
            if "nom" in d:
                d["nom"] = str(d["nom"]).strip()
            for champ in ("nom", "description", "statut", "dossier"):
                if champ in d:
                    con.execute(f"UPDATE projet SET {champ} = ? WHERE id = ?", (d[champ] or None, pid))
            if "facteurs" in d:  # facteurs étudiés par le projet (PLAN_FACTEURS.md, phase 2), modifiables même clôturé
                con.execute("UPDATE projet SET facteurs = ? WHERE id = ?", (texte_facteurs(d["facteurs"]), pid))
        elif action == "critere_ajouter":
            definition = d.get("definition") or {}
            if definition.get("type") not in ("statut", "fiche", "domaine") or (
                    definition.get("type") == "domaine" and definition.get("domaine") not in domaines.PAR_NOM) or (
                    definition.get("type") == "fiche" and not all(f and l for f, l in colonnes_fiche(definition))):
                return 400, {"erreur": "Critère inconnu."}
            ordre = con.execute("SELECT COALESCE(MAX(ordre), 0) + 1 FROM projet_critere WHERE projet_id = ?", (pid,)).fetchone()[0]
            con.execute("INSERT INTO projet_critere (projet_id, ordre, definition) VALUES (?,?,?)",
                        (pid, ordre, json.dumps(definition, ensure_ascii=False)))
        elif action == "supprimer":  # projet, critères, exclusions et versions figées (sauvegarde : dernière mise à jour)
            if str(d.get("confirmation", "")).strip().upper() != str(con.execute(
                    "SELECT code FROM projet WHERE id = ?", (pid,)).fetchone()[0]).upper():
                return 400, {"erreur": "Confirmer en tapant le code du projet."}
            for t in ("projet_critere", "projet_exclusion", "projet_version", "projet_valeur_ecartee", "projet_fichier"):
                con.execute(f"DELETE FROM {t} WHERE projet_id = ?", (pid,))
            con.execute("DELETE FROM projet WHERE id = ?", (pid,))
        elif action == "sorties":  # variables de sortie de l'Excel d'analyse : liste de clés (index.html, colonnesSortie)
            cles = d.get("sorties")
            if not isinstance(cles, list) or not all(isinstance(x, str) for x in cles):
                return 400, {"erreur": "Liste de variables invalide."}
            con.execute("UPDATE projet SET sorties = ? WHERE id = ?", (json.dumps(cles, ensure_ascii=False), pid))
        elif action == "critere_supprimer":
            con.execute("DELETE FROM projet_critere WHERE id = ? AND projet_id = ?", (d.get("critere_id"), pid))
        elif action == "exclure":
            motif = str(d.get("motif", "")).strip()
            if not motif:
                return 400, {"erreur": "Le motif est obligatoire."}
            con.execute("INSERT INTO projet_exclusion (projet_id, numero, motif, date) VALUES (?,?,?,?)",
                        (pid, int(d["numero"]), motif, aujourd_hui))
        elif action == "ecarter":  # valeur écartée de l'Excel d'analyse : épaule, variable de sortie, motif obligatoire
            motif, cle = str(d.get("motif", "")).strip(), str(d.get("cle", "")).strip()
            if not motif or not cle:
                return 400, {"erreur": "Variable et motif obligatoires."}
            if con.execute("SELECT 1 FROM projet_valeur_ecartee WHERE projet_id = ? AND numero = ? AND cle = ?",
                           (pid, int(d["numero"]), cle)).fetchone():
                return 400, {"erreur": "Valeur déjà écartée."}
            con.execute("INSERT INTO projet_valeur_ecartee (projet_id, numero, cle, motif, date) VALUES (?,?,?,?,?)",
                        (pid, int(d["numero"]), cle, motif, aujourd_hui))
        elif action == "retablir":
            con.execute("DELETE FROM projet_valeur_ecartee WHERE id = ? AND projet_id = ?", (d.get("ecartee_id"), pid))
        elif action == "fichier_ajouter":  # fichier de sortie libre (variables choisies ensuite)
            nom, modele = str(d.get("nom", "")).strip(), d.get("modele") or None
            if not nom or re.search(r'[\\/:*?"<>|]', nom):
                return 400, {"erreur": "Nom de fichier vide ou avec un caractère interdit."}
            if modele is not None:  # plus de modèles à format fixe : fichiers libres seulement
                return 400, {"erreur": "Modèle inconnu."}
            if con.execute("SELECT 1 FROM projet_fichier WHERE projet_id = ? AND lower(nom) = lower(?)", (pid, nom)).fetchone():
                return 400, {"erreur": "Un fichier de ce nom existe déjà dans le projet."}
            ordre = con.execute("SELECT COALESCE(MAX(ordre), 0) + 1 FROM projet_fichier WHERE projet_id = ?", (pid,)).fetchone()[0]
            con.execute("INSERT INTO projet_fichier (projet_id, ordre, nom, modele, mise_en_page, variables) VALUES (?,?,?,?,?,?)",
                        (pid, ordre, nom, modele, "une", json.dumps(d.get("variables") or [], ensure_ascii=False)))
        elif action == "fichier_modifier":
            f = con.execute("SELECT modele FROM projet_fichier WHERE id = ? AND projet_id = ?", (d.get("fichier_id"), pid)).fetchone()
            if not f:
                return 400, {"erreur": "Fichier introuvable."}
            if "nom" in d:
                nom = str(d["nom"] or "").strip()
                if not nom or re.search(r'[\\/:*?"<>|]', nom):
                    return 400, {"erreur": "Nom de fichier vide ou avec un caractère interdit."}
                con.execute("UPDATE projet_fichier SET nom = ? WHERE id = ?", (nom, d["fichier_id"]))
            if "mise_en_page" in d and d["mise_en_page"] in ("une", "groupes"):
                con.execute("UPDATE projet_fichier SET mise_en_page = ? WHERE id = ?", (d["mise_en_page"], d["fichier_id"]))
            if isinstance(d.get("options"), dict):
                # courbes : examens écrits dans les feuilles de courbes ('' = pré et post, 'pre' ou 'post' seul)
                opts = {"asym_hors_cohorte": bool(d["options"].get("asym_hors_cohorte")),
                        "courbes": d["options"].get("courbes") if d["options"].get("courbes") in ("pre", "post") else ""}
                con.execute("UPDATE projet_fichier SET options = ? WHERE id = ?", (json.dumps(opts), d["fichier_id"]))
            if "variables" in d and not f[0]:
                cles = d["variables"]
                if not isinstance(cles, list) or not all(isinstance(x, str) for x in cles):
                    return 400, {"erreur": "Liste de variables invalide."}
                con.execute("UPDATE projet_fichier SET variables = ? WHERE id = ?", (json.dumps(cles, ensure_ascii=False), d["fichier_id"]))
        elif action == "fichier_supprimer":
            con.execute("DELETE FROM projet_fichier WHERE id = ? AND projet_id = ?", (d.get("fichier_id"), pid))
        elif action == "reintegrer":
            con.execute("UPDATE projet_exclusion SET reintegree_le = ?, motif_reintegration = ? WHERE id = ? AND projet_id = ?",
                        (aujourd_hui, str(d.get("motif", "")).strip() or None, d.get("exclusion_id"), pid))
        elif action == "cloturer":
            # Clôture = cohorte verrouillée sur une archive (archives.py) : la plus récente doit avoir une recette
            # complète, être postérieure au dernier calcul COHORTE et porter sur la cohorte actuelle du projet
            con.close()
            r = inclusion(pid)
            con = sqlite3.connect(DB)
            inclus = [l for l in r["epaules"] if l["statut"] == "incluse"]
            liste = archives.lister(r["projet"].get("dossier"), r["projet"]["code"])
            if not liste:
                return 400, {"erreur": "Aucune archive du projet : archiver d'abord (bouton Archiver maintenant)."}
            a = liste[0]
            rc = archives.recette(valeurs_cohorte())
            dernier = max(filter(None, (rc["traitement"]["date"], rc["resultats"]["date"])), default="")
            if not a.get("recette_complete") and not a.get("recette_attestee"):
                return 400, {"erreur": "La dernière archive n'a pas une recette complète ni attestée (" + ", ".join(a.get("recette_manque") or [])
                                       + ") : commiter le code, relancer le calcul COHORTE, puis archiver."}
            if dernier.replace("T", " ")[:16] > a["date"]:
                return 400, {"erreur": f"Le calcul COHORTE ({dernier[:16].replace('T', ' ')}) est plus récent que la dernière "
                                       f"archive ({a['date']}) : archiver de nouveau avant de clôturer."}
            if sorted(l["numero"] for l in inclus) != a.get("numeros"):
                return 400, {"erreur": "La cohorte du projet a changé depuis la dernière archive : archiver de nouveau."}
            instantane = {"epaules": [{"numero": l["numero"], "id": l["id"], "cote": l["cote"]} for l in inclus],
                          "criteres": [c["libelle"] for c in r["criteres"]],
                          "exclusions": [{"numero": x["numero"], "motif": x["motif"]} for x in r["exclusions"]
                                         if not x["reintegree_le"]],
                          "archive": a["chemin"], "archive_date": a["date"], "recette": a.get("recette"),
                          "recette_attestee": a.get("recette_attestee"), "etiquettes": etiqueter(r["projet"]["code"], a),
                          "set_reference": version_set()}  # version du set de référence de l'étude
            con.execute("UPDATE projet SET cloture_le = ?, cloture = ? WHERE id = ?",
                        (time.strftime("%Y-%m-%d %H:%M"), json.dumps(instantane, ensure_ascii=False), pid))
        elif action == "rouvrir":
            if str(d.get("confirmation", "")).strip().upper() != str(con.execute(
                    "SELECT code FROM projet WHERE id = ?", (pid,)).fetchone()[0]).upper():
                return 400, {"erreur": "Confirmer en tapant le code du projet."}
            con.execute("UPDATE projet SET cloture_le = NULL, cloture = NULL WHERE id = ?", (pid,))
        else:
            return 400, {"erreur": "Action inconnue."}
        con.commit()
    except (KeyError, ValueError, sqlite3.Error) as x:
        return 400, {"erreur": str(x)}
    finally:
        con.close()
    return 200, {"ok": True, "projet_id": pid}


def domaines_de_variable(rubrique, donnee):
    """Domaines (facteurs.json) d'une donnée du dictionnaire : rubrique « PREOP · Groupe » (colonne de fiche, toutes
    feuilles) ou « Validity · Groupe » (tableau de statut). Une source « Groupe|Colonne » vise une seule colonne."""
    feuille, _, groupe = rubrique.partition(" · ")
    sortie = []
    for d in domaines.DICTIONNAIRE["domaines"]:
        src = d["sources"]
        if feuille == "Validity":
            ok = groupe in src["disponibilite"]
        elif feuille in ("PREOP", "POSTOP", "ASYMPTO"):
            ok = groupe in src["fiche"] or f"{groupe}|{donnee}" in src["fiche"]
        else:
            ok = False
        if ok:
            sortie.append(d["nom"])
    return sortie


def api_indications(_q):
    facteurs_de = {d[0]: list(d[1]) for d in domaines.DOMAINES}
    lignes = requete("SELECT rubrique, donnee, definition, source, emplacement, regle FROM indication ORDER BY id")
    for r in lignes:
        r["domaines"] = domaines_de_variable(r["rubrique"], r["donnee"])
        r["facteurs"] = sorted({n for d in r["domaines"] for n in facteurs_de.get(d, [])})
    return {"indications": lignes, "sources": requete("SELECT * FROM source ORDER BY ordre")}


TYPES_FIGURE = {"elevation": "Élévation", "elevationPlane": "Plan d'élévation", "rhythm": "Rythme scapulo-huméral",
                "pain": "Douleur", "range": "Amplitudes"}


def dossier_report(seance_id):
    r = requete("SELECT s.dossier, i.dossier patient FROM seance s JOIN identite i ON i.patient_id = s.patient_id "
                "WHERE s.id = ?", seance_id)
    if not r or not r[0]["patient"]:
        return None
    return os.path.join(CFG["sources"]["donnees"], r[0]["patient"], r[0]["dossier"], "Report")


def api_rapport(q):
    """Figures et rapport PDF des séances pré et post d'une épaule (dossier Report
    de chaque séance), filtrés sur le côté de l'épaule."""
    eid = int(q.get("id", ["0"])[0])
    ep = requete("SELECT cote FROM epaule WHERE id = ?", eid)
    if not ep:
        return None
    lettre = "L" if ep[0]["cote"] == "G" else "R"
    sortie = {"figures": {}, "seances": {}}
    for s in requete("SELECT se.role, s.id, s.date FROM seance_epaule se JOIN seance s ON s.id = se.seance_id "
                     "WHERE se.epaule_id = ?", eid):
        rep = dossier_report(s["id"])
        fichiers = sorted(os.listdir(rep)) if rep and os.path.isdir(rep) else []
        sortie["seances"][s["role"]] = {
            "id": s["id"], "date": s["date"],
            "documents": [f for f in fichiers if f.lower().endswith((".pdf", ".docx"))]}
        for f in fichiers:
            m = re.match(r"^Analytic(\d)_part(\d)_([A-Za-z]+?)([LR]?)\.png$", f)
            if m:
                tache, partie, type_, cote = m.groups()
                if type_ not in TYPES_FIGURE or (cote and cote != lettre):
                    continue
                cle = f"Analytic {tache}|{partie}|{type_}"
                sortie["figures"].setdefault(cle, {"tache": f"Analytic {tache}", "partie": int(partie),
                                                   "type": TYPES_FIGURE[type_], "ordre": list(TYPES_FIGURE).index(type_)})[s["role"]] = f
            elif f.lower().startswith("skeleton_") and f.lower().endswith(".png"):
                if ("left" in f.lower() and lettre == "R") or ("right" in f.lower() and lettre == "L"):
                    continue
                sortie["figures"].setdefault(f"Squelette|0|{f}", {"tache": "Squelette", "partie": 0, "type": f[9:-4].replace("_", " "),
                                                                  "ordre": 0})[s["role"]] = f
    return sortie


def api_etat(_q):
    return dict(ETAT)


def api_matlab_selection(q):
    """Épaules d'un projet pour userCommands_Multi.m (webread, ?projet=CODE) : numéro du registre, ID, côté et
    clés des séances. COHORTE (ou aucun code) = toutes les épaules. Le pipeline garde le numéro du registre
    (dossiers <n°>_<ID>_<côté>, colonne Numero des résultats), la numérotation peut donc avoir des trous."""
    code = (q.get("projet", [""])[0] or "COHORTE").strip().upper()
    lignes = selection_lignes()
    if code != "COHORTE":
        p = requete("SELECT id FROM projet WHERE UPPER(code) = ?", code)
        if not p:
            return {"erreur": f"projet {code} inconnu du registre"}
        inclus = {l["numero"] for l in inclusion(p[0]["id"])["epaules"] if l["statut"] == "incluse"}
        lignes = [r for r in lignes if r["numero"] in inclus]
    sans = [str(r["numero"]) for r in lignes if "?" in (r["pre"], r["post"])]
    if sans:
        return {"erreur": f"séance pré ou post manquante pour les épaules {', '.join(sans)}"}
    if not lignes:
        return {"erreur": f"aucune épaule retenue par le projet {code}"}
    return lignes


def reconstruire(declencheur="bouton"):
    """Lance build_db.py s'il ne tourne pas déjà. Renvoie False s'il tournait."""
    with VERROU:
        if ETAT["en_cours"]:
            return False
        ETAT.update(en_cours=True, journal="", declencheur=declencheur)
    try:
        r = subprocess.run([sys.executable, "-I", "-B", os.path.join(ICI, "build_db.py")],
                           capture_output=True, text=True, encoding="utf-8", errors="replace",
                           env={**os.environ, "PYTHONIOENCODING": "utf-8"})
        ETAT["journal"] = (r.stdout + r.stderr)[-4000:]
    finally:
        ETAT["en_cours"] = False
        ETAT["fin"] = time.strftime("%Y-%m-%d %H:%M:%S")
    return True


def signature_sources():
    """Date de modification des fichiers lus par build_db.py : un changement
    (run MATLAB sur la tour arrivé par OneDrive, nouvel export REDCap, fichier du
    tuteur enregistré, nouvelle séance) déclenche une mise à jour."""
    S, sig = CFG["sources"], []
    fichiers = [S["tuteur"], S["user_commands"]]
    if S.get("registre_matlab"):  # seule sortie du pipeline lue par build_db.py (ExportRegistre.m)
        fichiers += [os.path.join(S["registre_matlab"], n) for n in ("run.json", "resultats.csv", "courbes.csv", "controles.csv")]
    for f in fichiers:
        sig.append((f, os.path.getmtime(f) if os.path.exists(f) else None))
    if os.path.isdir(S["redcap_dossier"]):
        sig.append(("redcap", tuple(sorted(n for n in os.listdir(S["redcap_dossier"]) if n.endswith(".csv")))))
    if os.path.isdir(S["donnees"]):  # nouveaux dossiers patient ou séance
        sig.append(("donnees", sum(os.path.getmtime(os.path.join(S["donnees"], n)) for n in os.listdir(S["donnees"]))))
    return sig


def surveiller():
    precedente = None
    while True:
        try:
            sig = signature_sources()
            if precedente is not None and sig != precedente:
                reconstruire("changement d'un fichier source")
            precedente = sig
        except OSError:
            pass  # fichier en cours de synchronisation : on réessaie au tour suivant
        time.sleep(SURVEILLANCE_S)


ROUTES = {"/api/resume": api_resume, "/api/epaules": api_epaules, "/api/epaule": api_epaule,
          "/api/anomalies": api_anomalies, "/api/exports": api_exports, "/api/etat": api_etat,
          "/api/validity": api_validity, "/api/indications": api_indications, "/api/rapport": api_rapport,
          "/api/fiche": api_fiche, "/api/synthese": api_synthese, "/api/synthese/projet": api_synthese_projet, "/api/repondeurs": api_repondeurs,"/api/biomeca": api_biomeca, "/api/biomeca/epaules": api_biomeca_epaules,"/api/tableau": api_tableau, "/api/journal": api_journal, "/api/carte": api_carte, "/api/ensembles": api_ensembles, "/api/a_venir": api_a_venir, "/api/facteurs": api_facteurs, "/api/etats": api_etats, "/api/versions": api_versions, "/api/methodes": api_methodes, "/api/projets": api_projets, "/api/projet": api_projet,
          "/api/matlab/patient_selection": api_matlab_selection, "/api/matlab/asymptomatic_selection": api_matlab_asympto,
          "/api/selection_asympto": api_selection_asympto, "/api/resume_pipeline": api_resume_pipeline,
          "/api/copie_sources": api_copie_sources,
          "/api/resultats_catalogue": api_resultats_catalogue, "/api/resultats": api_resultats,
          "/api/courbes_moyennes": api_courbes_moyennes, "/api/courbes_catalogue": api_courbes_catalogue,
          "/api/courbes_sortie": api_courbes_sortie}
TYPES_MIME = {".png": "image/png", ".pdf": "application/pdf",
              ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"}


class Gestionnaire(BaseHTTPRequestHandler):
    def _envoyer(self, code, corps, type_="application/json; charset=utf-8"):
        donnees = corps if isinstance(corps, bytes) else json.dumps(corps, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", type_)
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(donnees)))
        self.end_headers()
        self.wfile.write(donnees)

    def do_GET(self):
        url = urlparse(self.path)
        if url.path in ("/", "/index.html"):
            with open(os.path.join(ICI, "index.html"), "rb") as f:
                return self._envoyer(200, f.read(), "text/html; charset=utf-8")
        if url.path == "/fichier":
            return self._fichier(parse_qs(url.query))
        if url.path == "/favicon.ico":  # icône de l'onglet : celle du raccourci du bureau
            url = urlparse("/static/registre.ico")
        if url.path.startswith("/static/"):  # logo, icône, AdminLTE, icônes et police (static/vendor), servis en local
            dossier = os.path.realpath(os.path.join(ICI, "static"))
            chemin = os.path.realpath(os.path.join(dossier, unquote(url.path[len("/static/"):])))
            types = {".png": "image/png", ".ico": "image/x-icon", ".css": "text/css; charset=utf-8",
                     ".woff2": "font/woff2", ".woff": "font/woff"}
            ext = os.path.splitext(chemin)[1].lower()
            if chemin.startswith(dossier + os.sep) and ext in types and os.path.isfile(chemin):
                with open(chemin, "rb") as f:
                    return self._envoyer(200, f.read(), types[ext])
            return self._envoyer(404, {"erreur": "introuvable"})
        fonction = ROUTES.get(url.path)
        if not fonction:
            return self._envoyer(404, {"erreur": "introuvable"})
        if not os.path.exists(DB):
            return self._envoyer(503, {"erreur": "Base absente : lancer build_db.py"})
        resultat = fonction(parse_qs(url.query))
        return self._envoyer(200 if resultat is not None else 404, resultat)

    def _fichier(self, q):
        """Fichier du dossier Report d'une séance. Seuls les noms réellement présents
        dans ce dossier sont servis (pas de chemin construit depuis la requête)."""
        try:
            rep = dossier_report(int(q.get("s", ["0"])[0]))
        except ValueError:
            rep = None
        nom = q.get("f", [""])[0]
        if not rep or not os.path.isdir(rep) or nom not in os.listdir(rep):
            return self._envoyer(404, {"erreur": "fichier introuvable"})
        mime = TYPES_MIME.get(os.path.splitext(nom)[1].lower())
        if not mime:
            return self._envoyer(403, {"erreur": "type de fichier non servi"})
        with open(os.path.join(rep, nom), "rb") as f:
            donnees = f.read()
        self.send_response(200)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(donnees)))
        self.send_header("Cache-Control", "max-age=3600")
        if mime != "image/png":
            self.send_header("Content-Disposition", f"inline; filename*=UTF-8''{quote(nom)}")
        self.end_headers()
        self.wfile.write(donnees)

    def do_POST(self):
        chemin = urlparse(self.path).path
        if chemin not in ("/api/reconstruire", "/api/matlab/run", "/api/journal", "/api/ouvrir", "/api/projet", "/api/identites",
                          "/api/export_xlsx", "/api/projet/fichier", "/api/projet/archiver", "/api/selection_asympto",
                          "/api/ensembles", "/api/repondeurs/revue"):
            return self._envoyer(404, {"erreur": "introuvable"})
        longueur = int(self.headers.get("Content-Length") or 0)
        corps = self.rfile.read(longueur) if longueur else b""
        if chemin == "/api/repondeurs/revue":  # verdict de la revue d'un cas de la page Répondeurs
            if ETAT["en_cours"]:
                return self._envoyer(409, {"erreur": "Mise à jour en cours : réessayer dans quelques secondes."})
            try:
                code, reponse = ecrire_revue_repondeur(json.loads(corps or b"{}"))
            except (ValueError, KeyError, TypeError, sqlite3.Error) as x:
                code, reponse = 400, {"erreur": str(x)}
            return self._envoyer(code, reponse)
        if chemin == "/api/selection_asympto":
            try:
                code, reponse = ecrire_selection_asympto(json.loads(corps or b"{}"))
            except (ValueError, KeyError, TypeError, sqlite3.Error) as x:
                code, reponse = 400, {"erreur": str(x)}
            return self._envoyer(code, reponse)
        if chemin == "/api/projet/archiver":  # archive du projet dans <dossier de l'article>\Archives (archives.py)
            if ETAT["en_cours"]:
                return self._envoyer(409, {"erreur": "Mise à jour en cours : réessayer dans quelques secondes."})
            try:
                code, reponse = archiver_projet(json.loads(corps or b"{}"))
            except (ValueError, TypeError) as x:
                code, reponse = 400, {"erreur": str(x)}
            return self._envoyer(code, reponse)
        if chemin == "/api/projet/fichier":  # fichier de sortie écrit dans le dossier de l'article (ou téléchargé)
            if ETAT["en_cours"]:
                return self._envoyer(409, {"erreur": "Mise à jour en cours : réessayer dans quelques secondes."})
            try:
                code, reponse = ecrire_fichier_projet(json.loads(corps or b"{}"))
            except (ValueError, OSError) as x:
                code, reponse = 400, {"erreur": str(x)}
            if code == 200 and isinstance(reponse, tuple):
                nom, donnees = reponse
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(nom)}")
                self.send_header("Content-Length", str(len(donnees)))
                self.end_headers()
                self.wfile.write(donnees)
                return
            return self._envoyer(code, reponse)
        if chemin == "/api/export_xlsx":  # tableau du site -> fichier Excel à télécharger
            try:
                nom, donnees = classeur_export(json.loads(corps or b"{}"))
            except (ValueError, TypeError) as x:
                return self._envoyer(400, {"erreur": str(x)})
            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(nom)}")
            self.send_header("Content-Length", str(len(donnees)))
            self.end_headers()
            self.wfile.write(donnees)
            return
        if chemin == "/api/identites":
            try:
                code, reponse = identites(json.loads(corps or b"{}"))
            except (ValueError, AttributeError):
                code, reponse = 400, {"erreur": "Requête invalide."}
            return self._envoyer(code, reponse)
        if chemin == "/api/projet":
            try:
                code, reponse = ecrire_projet(json.loads(corps or b"{}"))
            except ValueError as x:
                code, reponse = 400, {"erreur": str(x)}
            return self._envoyer(code, reponse)
        if chemin == "/api/ouvrir":
            try:
                code, reponse = ouvrir_outil(json.loads(corps or b"{}"))
            except (ValueError, OSError) as x:
                code, reponse = 400, {"erreur": str(x)}
            return self._envoyer(code, reponse)
        if chemin == "/api/ensembles":
            try:
                code, reponse = ecrire_ensembles(json.loads(corps or b"{}"))
            except (ValueError, sqlite3.Error, OSError) as x:
                code, reponse = 400, {"erreur": str(x)}
            return self._envoyer(code, reponse)
        if chemin == "/api/journal":
            try:
                code, reponse = ecrire_journal(json.loads(corps or b"{}"))
            except (ValueError, sqlite3.Error) as x:
                code, reponse = 400, {"erreur": str(x)}
            return self._envoyer(code, reponse)
        declencheur = "bouton"
        if chemin == "/api/matlab/run":
            try:
                run = json.loads(corps or b"{}")
                declencheur = f"run MATLAB du {run.get('date', '?')} ({run.get('machine', '?')})"
            except ValueError:
                declencheur = "run MATLAB"
        threading.Thread(target=reconstruire, args=(declencheur,), daemon=True).start()
        return self._envoyer(202, {"lance": True})

    def log_message(self, *_):
        pass


if __name__ == "__main__":
    if sys.stderr is None:  # lancé sans console (pythonw, raccourci « Ouvrir le registre ») : journal dans data/
        os.makedirs(os.path.join(ICI, "data"), exist_ok=True)
        sys.stdout = sys.stderr = open(os.path.join(ICI, "data", "serve.log"), "a", encoding="utf-8", buffering=1)
        print(time.strftime("%Y-%m-%d %H:%M:%S"), "démarrage sans console")
    print(f"Registre : http://{HOTE}:{PORT}  (Ctrl+C pour arrêter)")
    threading.Thread(target=surveiller, daemon=True).start()
    ThreadingHTTPServer((HOTE, PORT), Gestionnaire).serve_forever()
