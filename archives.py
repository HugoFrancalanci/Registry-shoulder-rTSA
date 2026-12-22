"""Archives des projets (décision du 27.11.2026, Journal « Archivage : trois zones, un seul calcul »).

Trois zones : les sources (OneDrive, dossier Data du protocole, jamais modifiées), le travail (Projets_epaule\\COHORTE,
un seul calcul vivant pour toutes les épaules) et les archives. Une archive est une photographie légère d'un projet,
écrite dans le dossier de l'article du projet : <projet.dossier>\\Archives\\<CODE>_<AAAA-MM-JJ_HHMM>\\

  Fichiers de sortie\\     les fichiers de sortie du projet, régénérés au moment de l'archive (classeurs de la page)
  Valeurs\\                les Excels du calcul COHORTE (toutes les épaules) et Registre.zip (export du registre :
                           courbes.csv des cycles retenus, 101 points, resultats.csv, run.json)
  recette_traitement.json  projet.json de COHORTE : C3D -> .mat (commit, code modifié, MATLAB, centre de rotation)
  recette_resultats.json   run.json de COHORTE : .mat -> valeurs et courbes (commit, code modifié, MATLAB)
  METHODES.txt             méthode du calcul (repères, centre de rotation, séquences d'Euler, axes, signes, cycles,
                           valeurs, posture), décrite d'après le code (methodes.py)
  dictionnaire_variables.xlsx  une ligne par colonne de chaque fichier de sortie : définition, unité, articulation,
                           tâche, examen, séquence, axe, signe, source, fonction MATLAB
  cohorte.xlsx             épaules (retenues et non retenues, motifs), critères, exclusions, valeurs écartées, fichiers
  manifeste_sources.csv    chaque C3D de Processed, chaque Session.xlsx et chaque .mat de la racine de la séance (bornes
                           des cycles choisies par l'opérateur, lues par CutCycles.m) des séances pré et post des épaules retenues :
                           chemin relatif sans nom de patient (n°_ID_côté), taille, date, empreinte SHA-256
  Donnees\\cycles\\        cycles.mat de chaque épaule retenue (n°_ID_côté.mat), extrait lu par l'étape 2 : suffit
                           à refaire toutes les valeurs ; Donnees\\etat\\ : etat.json de l'épaule (sources, version du code)
  manifeste_mat.csv        chaque .mat (cycles.mat dans l'archive, .mat complet dans le dépôt du SSD) : taille, date,
                           SHA-256, emplacement, date de l'anonymisation
  archive.json             résumé lisible par le registre (date, épaules, recette, recette complète ou non)
  LISEZMOI.txt             mode d'emploi pour refaire les résultats

.mat anonymes seulement (décision du 28.11.2026 : nom, prénom et date de naissance retirés de tout .mat, l'âge reste ;
le fichier du tuteur et le registre font le lien) ; une épaule sans date d'anonymisation dans etat.json n'est pas copiée.
SSD (config.json, ssd) : .mat complets déposés une fois par contenu (<depot_mat>\\n°_ID_côté\\<SHA-256>.mat), et copie
de l'archive entière (<archives>\\<CODE>\\<nom de l'archive>) ; SSD absent : noté dans archive.json.
Une seule archive par projet (02.12.2026) : après l'écriture, les précédentes vont à la corbeille (dossier de l'article
et SSD), sauf celle de la clôture du projet.
Une recette attestée (recette_attestee de archive.json) est reprise d'une archive à la suivante
tant que les dates des deux étapes du calcul COHORTE n'ont pas changé.
Une recette est complète si les deux étapes ont un commit sans code modifié non commité. La clôture d'un projet
demande une archive complète, faite après le dernier calcul COHORTE, sur la cohorte actuelle du projet.
"""
import csv
import hashlib
import json
import os
import shutil
import sqlite3
import time
import zipfile

import methodes

NOM_DOSSIER = "Archives"


def _lire_json(chemin):
    try:
        with open(chemin, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return None


def _version_set(db):
    """Version en cours du set de référence (gel_reference : v1 = gel, une version par mise à jour) ; None sans gel."""
    try:
        con = sqlite3.connect(f"file:{db}?mode=ro", uri=True)
        try:
            h = con.execute("SELECT date, n_reference FROM gel_reference ORDER BY id").fetchall()
        finally:
            con.close()
    except sqlite3.Error:
        return None
    return {"version": len(h), "date": h[-1][0], "n_reference": h[-1][1]} if h else None


def _dictionnaire():
    """Dictionnaire des facteurs (facteurs.json), pour noter les facteurs du projet dans archive.json."""
    return _lire_json(os.path.join(os.path.dirname(os.path.abspath(__file__)), "facteurs.json")) or {"facteurs": []}


def recette(valeurs):
    """Recette du calcul COHORTE à partir de son dossier Valeurs : traitement (projet.json, dossier parent) et
    résultats (Valeurs\\Registre\\run.json). Clés manquantes = non notées (calculs d'avant le 27.11.2026)."""
    tr = _lire_json(os.path.join(os.path.dirname(valeurs), "projet.json")) or {}
    rs = _lire_json(os.path.join(valeurs, "Registre", "run.json")) or {}
    etape = lambda d, commit: {"date": d.get("date"), "commit": d.get(commit), "modifie": d.get("code_modifie_non_commite"),
                               "matlab": d.get("matlab")}
    T, R = etape(tr, "commit_code"), etape(rs, "commit")
    if tr.get("centre_rotation"):
        T["centre_rotation"] = tr["centre_rotation"]
    manque = []
    for nom, e in (("traitement", T), ("résultats", R)):
        if not e["date"]:
            manque.append(f"{nom} : aucun calcul trouvé")
        elif not e["commit"]:
            manque.append(f"{nom} : commit non noté")
        elif e["modifie"] is not False:
            manque.append(f"{nom} : code modifié non commité" if e["modifie"] else f"{nom} : état du code non noté")
        if e["date"] and not e["matlab"]:
            manque.append(f"{nom} : version de MATLAB non notée")
    return {"traitement": T, "resultats": R, "complete": not manque, "manque": manque,
            "fichiers": {"traitement": os.path.join(os.path.dirname(valeurs), "projet.json"),
                         "resultats": os.path.join(valeurs, "Registre", "run.json")}}


def _sha256(chemin):
    h = hashlib.sha256()
    with open(chemin, "rb") as f:
        for bloc in iter(lambda: f.read(1 << 20), b""):
            h.update(bloc)
    return h.hexdigest()


def manifeste(db, donnees, epaules):
    """Lignes du manifeste des sources des épaules [(epaule_id, numero, id, cote)] : C3D de Processed et Session.xlsx de
    chaque séance pré et post, et les .mat de la racine de la séance (bornes des cycles, CutCycles.m lit le premier
    dans l'ordre alphabétique). Le dossier du patient (qui peut porter son nom) n'apparaît jamais : chemin relatif
    n°_ID_côté\\examen_séance\\..."""
    con = sqlite3.connect(db)
    lignes, absents = [], []
    for eid, numero, ident, cote in epaules:
        for role, seance, dossier_p in con.execute(
                "SELECT se.role, s.dossier, i.dossier FROM seance_epaule se JOIN seance s ON s.id = se.seance_id "
                "LEFT JOIN identite i ON i.patient_id = s.patient_id WHERE se.epaule_id = ? ORDER BY se.role DESC", (eid,)):
            base = f"n{numero:03d}_{ident}_{cote}\\{role}_{seance}"
            racine = os.path.join(donnees, dossier_p or "", seance)
            fichiers = [("Session.xlsx", os.path.join(racine, "Session.xlsx"))]
            if os.path.isdir(racine):
                fichiers += [(f, os.path.join(racine, f)) for f in sorted(os.listdir(racine)) if f.lower().endswith(".mat")]
            proc = os.path.join(racine, "Processed")
            if os.path.isdir(proc):
                fichiers += [(f"Processed\\{f}", os.path.join(proc, f)) for f in sorted(os.listdir(proc)) if f.lower().endswith(".c3d")]
            else:
                absents.append(f"{base}\\Processed")
            for rel, chemin in fichiers:
                if not os.path.isfile(chemin):
                    absents.append(f"{base}\\{rel}")
                    continue
                st = os.stat(chemin)
                lignes.append([numero, ident, cote, role, seance, f"{base}\\{rel}", st.st_size,
                               time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(st.st_mtime)), _sha256(chemin)])
    con.close()
    return lignes, absents


COTE_DOSSIER = {"D": "R", "G": "L"}  # côté du registre -> lettre du dossier MATLAB (Patients\<n°>_<ID>_<R|L>)


def _mats(patients, epaules):
    """.mat des épaules retenues dans le calcul COHORTE (Patients\\<n°>_<ID>_<côté>\\) : [{dossier, complet, cycles, etat,
    anonyme}], et les épaules sans dossier. anonyme = date notée dans etat.json par AnonymiseShoulderFiles.m ou la
    section 1 de MAIN_MULTI.m (décision du 28.11.2026 : aucun nom dans un .mat ; sans cette date, rien n'est copié)."""
    out, absents = [], []
    for _, numero, ident, cote in epaules:
        nom = f"{numero:03d}_{ident}_{COTE_DOSSIER.get(cote, cote)}"
        d = os.path.join(patients, nom)
        if not os.path.isdir(d):
            absents.append(f"{nom} : dossier absent du calcul COHORTE")
            continue
        complet = [f for f in sorted(os.listdir(d)) if f.lower().endswith(".mat") and f not in ("cycles.mat", "valeurs.mat")]
        etat = _lire_json(os.path.join(d, "etat.json")) or {}
        out.append({"dossier": nom, "complet": os.path.join(d, complet[0]) if complet else None,
                    "cycles": os.path.join(d, "cycles.mat") if os.path.isfile(os.path.join(d, "cycles.mat")) else None,
                    "etat": os.path.join(d, "etat.json") if etat else None, "anonyme": etat.get("anonyme")})
    return out, absents


def _copier(src, dest):
    """Copie par un fichier temporaire (pas de fichier à moitié écrit si la copie s'arrête)."""
    os.makedirs(os.path.dirname(dest), exist_ok=True)
    shutil.copy2(src, dest + ".tmp")
    os.replace(dest + ".tmp", dest)


def donnees_mat(temp, valeurs, epaules, depot):
    """.mat des épaules retenues : cycles.mat et etat.json copiés dans l'archive (Donnees\\), .mat complet déposé une
    seule fois par contenu dans le dépôt du SSD (<depot>\\<n°>_<ID>_<côté>\\<SHA-256, 16 caractères>.mat ; une épaule
    inchangée d'une archive à l'autre ne prend pas de place). Renvoie (lignes du manifeste, problèmes, dépôt utilisé)."""
    mats, problemes = _mats(os.path.join(os.path.dirname(valeurs), "Patients"), epaules)
    depot_ok = bool(depot) and os.path.isdir(os.path.splitdrive(depot)[0] + os.sep)
    if depot and not depot_ok:
        problemes.append(f"Dépôt des .mat complets absent ({depot}) : SSD non branché, .mat complets non déposés")
    lignes = []
    for m in mats:
        if not m["anonyme"]:
            problemes.append(f"{m['dossier']} : .mat non anonymes (lancer Multi/Outils/AnonymiseShoulderFiles.m), non copiés")
            continue
        for quoi, src in (("cycles.mat", m["cycles"]), ("etat.json", m["etat"]), ("complet", m["complet"])):
            if not src:
                problemes.append(f"{m['dossier']} : {quoi} absent")
                continue
            st, h = os.stat(src), _sha256(src)
            if quoi == "complet":
                if not depot_ok:
                    continue
                rel = os.path.join(m["dossier"], h[:16] + ".mat")
                if not os.path.isfile(os.path.join(depot, rel)):
                    _copier(src, os.path.join(depot, rel))
                place = f"Dépôt SSD\\{rel}"
            else:
                ext = ".mat" if quoi == "cycles.mat" else ".json"
                rel = os.path.join("Donnees", "cycles" if ext == ".mat" else "etat", m["dossier"] + ext)
                _copier(src, os.path.join(temp, rel))
                place = rel
            lignes.append([m["dossier"], os.path.basename(src), st.st_size,
                           time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(st.st_mtime)), h, place, m["anonyme"]])
    return lignes, problemes, depot if depot_ok else None


def lister(dossier, code):
    """Archives d'un projet (plus récente d'abord) : contenu de archive.json et chemin."""
    racine = os.path.join(dossier or "", NOM_DOSSIER)
    if not dossier or not os.path.isdir(racine):
        return []
    sortie = []
    for nom in sorted(os.listdir(racine), reverse=True):
        a = _lire_json(os.path.join(racine, nom, "archive.json"))
        if nom.upper().startswith(str(code).upper() + "_") and a:
            sortie.append({**a, "chemin": os.path.join(racine, nom)})
    return sortie


def classeur_cohorte(classeur_export, r):
    """cohorte.xlsx : feuilles Épaules, Critères, Exclusions, Valeurs écartées, Fichiers (classeur_export de serve.py)."""
    f = lambda nom, entetes, lignes: {"feuille": nom, "entetes": entetes, "lignes": lignes, "figer": 1}
    return classeur_export({"nom": "cohorte", "feuilles": [
        f("Épaules", ["Numéro", "ID dossier", "Côté", "Statut", "Critères non remplis", "Motif d'exclusion"],
          [[l["numero"], l["id"], l["cote"], l["statut"], " ; ".join(l["echecs"]) or None, l["motif"]] for l in r["epaules"]]),
        f("Critères", ["Ordre", "Critère"], [[k + 1, c["libelle"]] for k, c in enumerate(r["criteres"])] or [[None, "Aucun"]]),
        f("Exclusions", ["Numéro", "Motif", "Date", "Réintégrée le", "Motif de réintégration"],
          [[x["numero"], x["motif"], x["date"], x["reintegree_le"], x["motif_reintegration"]] for x in r["exclusions"]] or [[None, "Aucune"]]),
        f("Valeurs écartées", ["Numéro", "Variable", "Motif", "Date"],
          [[x["numero"], x["cle"], x["motif"], x["date"]] for x in r["ecartees"]] or [[None, "Aucune"]]),
        f("Fichiers", ["Fichier", "Mise en page", "Options", "Variables"],
          [[x["nom"] + ".xlsx", x["mise_en_page"], x.get("options"), " ; ".join(json.loads(x["variables"] or "[]"))] for x in r["fichiers"]]
          or [[None, "Aucun"]]),
    ]})[1]


LISEZMOI = """Archive du projet {code} ({nom})
Écrite le {date} par le registre biomécanique de l'épaule.

Contenu
  Fichiers de sortie\\     fichiers du projet tels qu'ils étaient ce jour-là
  Valeurs\\                Excels du calcul COHORTE (toutes les épaules) ; Registre.zip : courbes.csv (cycle
                           retenu, 101 points), resultats.csv et run.json de l'export du registre
  METHODES.txt             méthode du calcul : repères, centre de rotation, séquences d'Euler, axes, signes, cycles
  dictionnaire_variables.xlsx  définition de chaque colonne des fichiers de sortie
  recette_traitement.json  C3D vers .mat : commit {t_commit}, code modifié non commité : {t_mod}, MATLAB : {t_mat}
  recette_resultats.json   .mat vers valeurs : commit {r_commit}, code modifié non commité : {r_mod}, MATLAB : {r_mat}
  cohorte.xlsx             {n} épaules retenues, critères, exclusions, valeurs écartées, fichiers
  manifeste_sources.csv    {nf} fichiers sources (C3D de Processed, Session.xlsx, .mat des bornes des cycles), SHA-256
  Donnees\\cycles\\        cycles.mat anonymes des épaules retenues (lus par l'étape 2), Donnees\\etat\\ leurs etat.json
  manifeste_mat.csv        les .mat de cette archive et les .mat complets du dépôt du SSD : taille, date, SHA-256

Recette complète : {complete}{manque}

Refaire les résultats
  1. Vérifier les sources : chaque fichier du manifeste existe dans le dossier Data du protocole avec la même empreinte
     (le registre le contrôle ; sinon, recalculer l'empreinte SHA-256 du fichier).
  2. Shoulder_Dev : se placer sur le commit de recette_traitement.json, lancer le traitement des épaules (.mat).
  3. Se placer sur le commit de recette_resultats.json, lancer les sections de résultats et l'export du registre.
  4. Régénérer les fichiers de sortie du projet (mêmes variables, voir cohorte.xlsx, feuille Fichiers) et les comparer
     à ceux de « Fichiers de sortie ».
Raccourci : les valeurs se refont à partir des cycles.mat de Donnees\\cycles (étape 2 seule), et les .mat complets
(marqueurs, EMG, force) sont dans le dépôt du SSD sous leur empreinte. Tous les .mat sont anonymes (sans nom, prénom
ni date de naissance ; l'âge reste).
"""


def _registre_zip(valeurs, cible):
    """Valeurs/Registre (courbes.csv, resultats.csv, run.json) compressé dans cible ; False si absent."""
    reg = os.path.join(valeurs, "Registre")
    noms = [f for f in ("courbes.csv", "resultats.csv", "run.json") if os.path.isfile(os.path.join(reg, f))]
    if not noms:
        return False
    with zipfile.ZipFile(cible, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for f in noms:
            z.write(os.path.join(reg, f), f)
    return True


def _attestation(dossier, code, rc):
    """Recette attestée de l'archive précédente, reprise si les dates des deux étapes n'ont pas changé."""
    prec = lister(dossier, code)
    if not prec or not prec[0].get("recette_attestee"):
        return None
    p = prec[0].get("recette") or {}
    memes = all((p.get(k) or {}).get("date") == rc[k]["date"] for k in ("traitement", "resultats"))
    return {**prec[0]["recette_attestee"], "reprise_de": os.path.basename(prec[0]["chemin"])} if memes else None


def _reporter_ajouts(dossier, code, temp, generes):
    """Fichiers ajoutés à la main dans « Fichiers de sortie » de l'archive précédente (version transmise d'un fichier,
    par exemple) : recopiés dans la nouvelle archive avec leur note (ajouts de archive.json)."""
    prec = lister(dossier, code)
    if not prec:
        return []
    src = os.path.join(prec[0]["chemin"], "Fichiers de sortie")
    notes = list(prec[0].get("ajouts") or [])
    for f in sorted(os.listdir(src)) if os.path.isdir(src) else []:
        if f not in generes and not f.startswith("~$"):
            shutil.copy2(os.path.join(src, f), os.path.join(temp, "Fichiers de sortie", f))
            notes.append(f"{f} reporté de l'archive {os.path.basename(prec[0]['chemin'])}")
    return notes


def ecrire(db, classeur_export, r, donnees, valeurs, fichiers, colonnes=None, ssd=None, garder=()):
    """Écrit l'archive du projet r (inclusion de serve.py) : fichiers = [(nom, octets)] des fichiers de sortie,
    colonnes = {nom: [[feuille, colonne, clé]]} écrites par la page (dictionnaire des variables),
    ssd = {depot_mat, archives} (config.json) : dépôt des .mat complets et copie de l'archive sur le SSD,
    garder = noms d'archives à ne jamais retirer (archive de la clôture du projet).
    Renvoie le résumé (archive.json + chemin)."""
    pr, ssd = r["projet"], ssd or {}
    dossier = (pr.get("dossier") or "").strip()
    if not dossier or not os.path.isdir(dossier):
        raise ValueError("Dossier de l'article du projet absent ou introuvable : le renseigner avant d'archiver.")
    date = time.strftime("%Y-%m-%d %H:%M")
    cible = os.path.join(dossier, NOM_DOSSIER, f"{pr['code']}_{time.strftime('%Y-%m-%d_%H%M')}")
    temp = cible + "_en_cours"
    if os.path.exists(cible):
        raise ValueError(f"Archive déjà présente : {cible}")
    os.makedirs(os.path.join(temp, "Fichiers de sortie"))
    try:
        for nom, octets in fichiers:
            with open(os.path.join(temp, "Fichiers de sortie", nom), "wb") as f:
                f.write(octets)
        os.makedirs(os.path.join(temp, "Valeurs"))
        for f in sorted(os.listdir(valeurs)):
            if f.lower().endswith(".xlsx") and not f.startswith("~$"):
                shutil.copy2(os.path.join(valeurs, f), os.path.join(temp, "Valeurs", f))
        rc = recette(valeurs)
        zip_ok = _registre_zip(valeurs, os.path.join(temp, "Valeurs", "Registre.zip"))
        with open(os.path.join(temp, "METHODES.txt"), "w", encoding="utf-8") as f:
            f.write(methodes.texte(rc))
        con = sqlite3.connect(db)
        try:
            dico = methodes.dictionnaire(con, [{**x, "colonnes": (colonnes or {}).get(x["nom"])} for x in r["fichiers"]
                                               if x["nom"] + ".xlsx" in {n for n, _ in fichiers}])
        finally:
            con.close()
        with open(os.path.join(temp, "dictionnaire_variables.xlsx"), "wb") as f:
            f.write(classeur_export({"nom": "dictionnaire_variables", "feuilles": [
                {"feuille": "Variables", "entetes": methodes.ENTETES_DICTIONNAIRE, "lignes": dico, "figer": 3},
                {"feuille": "Articulations", "entetes": ["Articulation", "Mouvement décrit", "Joints MATLAB", "Tâche",
                                                         "Séquence d'Euler", "Axe retenu", "Sens du mouvement"],
                 "lignes": methodes.tableau_articulations(), "figer": 1}]})[1])
        for cle, nom in (("traitement", "recette_traitement.json"), ("resultats", "recette_resultats.json")):
            if os.path.isfile(rc["fichiers"][cle]):
                shutil.copy2(rc["fichiers"][cle], os.path.join(temp, nom))
        with open(os.path.join(temp, "cohorte.xlsx"), "wb") as f:
            f.write(classeur_cohorte(classeur_export, r))
        retenues = [(l["epaule_id"], l["numero"], l["id"], l["cote"]) for l in r["epaules"] if l["statut"] == "incluse"]
        lignes, absents = manifeste(db, donnees, retenues)
        with open(os.path.join(temp, "manifeste_sources.csv"), "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["numero", "id_dossier", "cote", "examen", "seance", "fichier", "taille_octets", "date_modification", "sha256"])
            w.writerows(lignes)
        lignes_mat, problemes_mat, depot = donnees_mat(temp, valeurs, retenues, ssd.get("depot_mat"))
        with open(os.path.join(temp, "manifeste_mat.csv"), "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["dossier", "fichier", "taille_octets", "date_modification", "sha256", "emplacement", "anonymise_le"])
            w.writerows(lignes_mat)
        noms_fx = {fx["n"]: fx["nom"] for fx in _dictionnaire()["facteurs"]}
        resume = {"projet": pr["code"], "nom": pr["nom"], "date": date, "epaules": len(retenues),
                  "facteurs": [{"n": int(n), "nom": noms_fx.get(int(n), "")} for n in (pr.get("facteurs") or "").split(",") if n],
                  "set_reference": _version_set(db),
                  "numeros": sorted(n for _, n, _, _ in retenues), "fichiers_sortie": [n for n, _ in fichiers],
                  "sources": len(lignes), "sources_absentes": absents,
                  "octets_sources": sum(l[6] for l in lignes), "recette": {k: rc[k] for k in ("traitement", "resultats")},
                  "recette_complete": rc["complete"], "recette_manque": rc["manque"], "courbes": zip_ok,
                  "variables_definies": len(dico),
                  "mat": {"cycles": sum(1 for l in lignes_mat if l[1] == "cycles.mat"),
                          "complets_deposes": sum(1 for l in lignes_mat if l[5].startswith("Dépôt SSD")),
                          "depot": depot, "problemes": problemes_mat}}
        att = _attestation(dossier, pr["code"], rc)
        ajouts = _reporter_ajouts(dossier, pr["code"], temp, {n for n, _ in fichiers})
        if ajouts:
            resume["ajouts"] = ajouts
        if att:
            resume["recette_attestee"] = att
        with open(os.path.join(temp, "archive.json"), "w", encoding="utf-8") as f:
            json.dump(resume, f, ensure_ascii=False, indent=2)
        T, R = rc["traitement"], rc["resultats"]
        oui = lambda v: "non" if v is False else "oui" if v else "non noté"
        with open(os.path.join(temp, "LISEZMOI.txt"), "w", encoding="utf-8") as f:
            f.write(LISEZMOI.format(code=pr["code"], nom=pr["nom"], date=date, n=len(retenues), nf=len(lignes),
                                    t_commit=T["commit"] or "non noté", t_mod=oui(T["modifie"]), t_mat=T["matlab"] or "non notée",
                                    r_commit=R["commit"] or "non noté", r_mod=oui(R["modifie"]), r_mat=R["matlab"] or "non notée",
                                    complete="oui" if rc["complete"] else "non",
                                    manque="" if rc["complete"] else "\n  " + "\n  ".join(rc["manque"])))
            if att:
                f.write(f"\nRecette attestée le {att['date']} ({att['par']}), reprise de l'archive {att['reprise_de']} : "
                        f"traitement au commit {att['traitement']}, résultats au commit {att['resultats']}.\n  {att['preuve']}\n")
        os.replace(temp, cible)
    except Exception:
        shutil.rmtree(temp, ignore_errors=True)
        raise
    resume["copie_ssd"] = copier_ssd(cible, pr["code"], ssd.get("archives"))
    # Seule la plus récente est gardée (02.12.2026) : les précédentes vont à la corbeille, sauf celle de la clôture
    resume["anciennes_archives"] = retirer_anciennes(dossier, pr["code"], cible, resume["copie_ssd"],
                                                     ssd.get("archives"), garder)
    with open(os.path.join(cible, "archive.json"), "w", encoding="utf-8") as f:
        json.dump(resume, f, ensure_ascii=False, indent=2)
    if resume["copie_ssd"] and not resume["copie_ssd"].startswith("non"):
        shutil.copy2(os.path.join(cible, "archive.json"), os.path.join(resume["copie_ssd"], "archive.json"))
    return {**resume, "chemin": cible}


def corbeille(chemin):
    """Envoie un dossier à la corbeille de Windows (récupérable) ; True si c'est fait."""
    import ctypes
    from ctypes import wintypes

    class SHFILEOPSTRUCTW(ctypes.Structure):
        _fields_ = [("hwnd", wintypes.HWND), ("wFunc", wintypes.UINT), ("pFrom", wintypes.LPCWSTR),
                    ("pTo", wintypes.LPCWSTR), ("fFlags", ctypes.c_uint16), ("fAnyOperationsAborted", wintypes.BOOL),
                    ("hNameMappings", ctypes.c_void_p), ("lpszProgressTitle", wintypes.LPCWSTR)]

    # FO_DELETE ; FOF_ALLOWUNDO (corbeille) | FOF_NOCONFIRMATION | FOF_SILENT | FOF_NOERRORUI
    op = SHFILEOPSTRUCTW(None, 3, os.path.abspath(chemin) + "\0", None, 0x40 | 0x10 | 0x04 | 0x400, False, None, None)
    return ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op)) == 0 and not os.path.exists(chemin)


def retirer_anciennes(dossier, code, cible, copie_ssd, racine_ssd, garder=()):
    """Archives précédentes du projet envoyées à la corbeille, dans le dossier de l'article et sur le SSD : seule la plus
    récente (cible) est gardée, avec celles de garder (clôture). Sur le SSD seulement si la nouvelle copie y est faite,
    pour garder un miroir. Renvoie les chemins retirés (ou la raison d'un échec)."""
    garder = {os.path.basename(cible)} | {os.path.basename(g) for g in garder if g}
    retirees = []
    for a in lister(dossier, code):
        if os.path.basename(a["chemin"]) not in garder:
            retirees.append(a["chemin"] if corbeille(a["chemin"]) else f"non retirée : {a['chemin']}")
    if racine_ssd and copie_ssd and not str(copie_ssd).startswith("non"):
        base = os.path.join(racine_ssd, code)
        for nom in sorted(os.listdir(base)) if os.path.isdir(base) else []:
            p = os.path.join(base, nom)
            if nom.upper().startswith(code.upper() + "_") and nom not in garder and os.path.isdir(p) \
                    and os.path.isfile(os.path.join(p, "archive.json")):
                retirees.append(p if corbeille(p) else f"non retirée : {p}")
    return retirees


def copier_ssd(cible, code, racine):
    """Copie de l'archive écrite sur le SSD (<racine>\\<CODE>\\<nom de l'archive>) : chemin, ou raison de l'absence."""
    if not racine:
        return None
    if not os.path.isdir(os.path.splitdrive(racine)[0] + os.sep):
        return f"non faite : SSD absent ({racine})"
    dest = os.path.join(racine, code, os.path.basename(cible))
    try:
        if os.path.exists(dest + "_en_cours"):
            shutil.rmtree(dest + "_en_cours")
        shutil.copytree(cible, dest + "_en_cours")
        os.replace(dest + "_en_cours", dest)
        return dest
    except OSError as e:
        shutil.rmtree(dest + "_en_cours", ignore_errors=True)
        return f"non faite : {e}"

