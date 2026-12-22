"""Carte du code par facteurs (Shoulder_Dev PLAN_FACTEURS.md, phase 0, 29.11.2026).

Graphe recalculé à chaque appel de /api/carte, à partir du code tel qu'il est sur le disque :
  - données sources (C3D, Session.xlsx, REDCap, fichier du tuteur, dossier CT) ;
  - fonctions MATLAB de Protocol01 (Solo, commun, Multi, modules de valeurs, analyses) et boîtes à outils de
    1-Processing\\dependencies ;
  - sorties du pipeline (familles de Valeurs\\Registre : resultats.csv, courbes.csv, disponibilité) ;
  - fichiers du registre ;
  - domaines et facteurs (dictionnaire facteurs.json).

Chaque lien porte une relation et une confiance : « extrait » (écrit tel quel dans le code ou dans facteurs.json :
appel, lecture, import, source d'un domaine) ou « déduit » (rapproché par le nom : module et famille de sorties du
même nom). Rien n'est exécuté, les fichiers sont seulement lus.
"""
import collections
import json
import os
import re
import sqlite3

ICI = os.path.dirname(os.path.abspath(__file__))

# Couches, de gauche à droite dans la disposition en couches
COUCHES = [
    ("donnees", "Données sources"), ("solo", "Solo"), ("commun", "Calcul commun"), ("dependances", "Dépendances"),
    ("multi", "Multi"), ("modules", "Modules de valeurs"), ("analyses", "Analyses"), ("sorties", "Sorties du pipeline"),
    ("registre", "Registre"), ("domaines", "Domaines"), ("facteurs", "Facteurs"),
]

DONNEES = {
    "C3D": ("Fichiers C3D des séances (KLAB-UPPERLIMB-PROTOCOL01\\Data)", r"\.c3d\b|btkReadAcquisition"),
    "Session.xlsx": ("Fiche de séance remplie par l'opérateur", r"Session\.xlsx"),
    "REDCap": ("Export CSV de la base REDCap", r"BASESDEDONNEES|redcap_dossier|dernier_export_redcap"),
    "Fichier du tuteur": ("Fichier de recrutement du tuteur (examens, dates)", r"[\"']tuteur[\"']|charger_tuteur|lire_tuteur"),
    "Dossier CT": ("Maillages STL et points du scanner", r"\.stl\b|\.fcsv\b"),
}
SOURCE_FICHE = {"REDCap": ["REDCap"], "Session.xlsx": ["Session.xlsx"], "REDCap + Session.xlsx": ["REDCap", "Session.xlsx"],
                "Fichier de recrutement": ["Fichier du tuteur"]}

SORTIE_AIDE = {
    "Clinique": "Contributions articulaires HT, GH, ST, TX par tâche (cycle retenu)",
    "Fonctionnel": "Contributions HG, GH, ST, TX des tâches fonctionnelles",
    "Quaternion": "Angles 3D (quaternions) par articulation",
    "Brut": "Courbes brutes (101 points) de chaque articulation",
    "QualiteCourbes": "Contrôle des courbes : cycles, amplitude, pics",
    "QualiteCoR": "Qualité du centre de rotation SCoRE et des clusters",
    "Posture": "Inclinaison thoracique, protraction (SIR), rotation médiale et bascule antérieure de la scapula, type de Moroder",
    "Thorax": "Flexion du thorax pendant l'élévation",
    "Eligibilite": "Âge, genre et éligibilité de l'épaule controlatérale",
    "SHR": "Rythme scapulohuméral de Robert-Lachaine (ComputeSHR) : SHR moyen entre 30 et 90 deg, montée et descente",
    "Disponibilite": "Tableau de disponibilité des données (controles.csv)",
}


def _lire(p):
    with open(p, encoding="utf-8", errors="replace") as f:
        return f.read()


def _masquer_chaines(ligne):
    """Ligne MATLAB où les chaînes sont remplacées par des espaces (même longueur), pour trouver le début du commentaire."""
    l = re.sub(r'"[^"\n]*"', lambda m: " " * len(m.group()), ligne)
    return re.sub(r"(?<=[\s(,=\[{;:])'[^'\n]*'", lambda m: " " * len(m.group()), " " + l)[1:]


def code_matlab(texte):
    """(code sans commentaires, code sans commentaires ni chaînes) d'un fichier .m."""
    texte = re.sub(r"(?ms)^\s*%\{.*?^\s*%\}", "", texte)
    avec, sans = [], []
    for l in texte.splitlines():
        m = _masquer_chaines(l)
        i = m.find("%")
        avec.append(l if i < 0 else l[:i])
        sans.append(m if i < 0 else m[:i])
    return "\n".join(avec), "\n".join(sans)


def description_matlab(texte):
    """Première phrase du bloc « Description: » de l'en-tête."""
    m = re.search(r"%\s*Description\s*:\s*(.*?)(?:\n%\s*-{5,}|\n%\s*Inputs?\s*:|\n[^%])", texte, re.S)
    if not m:
        return ""
    t = re.sub(r"\s*\n%\s*", " ", m.group(1)).strip()
    t = re.split(r"(?<=[a-zé)])\.\s", t)[0]
    return (t[:240] + "…") if len(t) > 240 else t


def couche_matlab(rel):
    p = rel.replace("/", "\\").split("\\")
    if p[0] == "Multi":
        if len(p) > 2 and p[1] == "Valeurs" and p[2] == "+Modules":
            return "modules"
        return "analyses" if len(p) > 1 and p[1] == "Analyses" else "multi"
    if p[0] in ("Core", "Init", "IO"):
        return "commun"
    return "solo"  # MAIN_Protocol_01.m, Plot, Tests


def construire(cfg, db):
    protocol01 = os.path.dirname(os.path.dirname(cfg["sources"]["user_commands"]))
    depend = os.path.join(os.path.dirname(protocol01), "dependencies")
    noeuds, liens = {}, []

    def noeud(i, label, couche, **x):
        noeuds.setdefault(i, {"id": i, "label": label, "couche": couche, **x})

    def lien(a, b, relation, confiance="extrait"):
        if a in noeuds and b in noeuds and a != b:
            liens.append({"source": a, "target": b, "relation": relation, "confiance": confiance})

    for nom, (aide, _) in DONNEES.items():
        noeud("don:" + nom, nom, "donnees", aide=aide)

    # Boîtes à outils : un nœud chacune, ses fonctions y renvoient
    par_nom = collections.defaultdict(list)
    if os.path.isdir(depend):
        for tb in sorted(os.listdir(depend)):
            d = os.path.join(depend, tb)
            if not os.path.isdir(d):
                continue
            i = "dep:" + tb
            n = 0
            for r, _, fs in os.walk(d):
                for f in fs:
                    if f.endswith(".m"):
                        par_nom[f[:-2]].append(i)
                        n += 1
            noeud(i, tb, "dependances", aide=f"Boîte à outils ({n} fichiers .m)", chemin=os.path.relpath(d, os.path.dirname(protocol01)))

    # Fonctions MATLAB de Protocol01
    fichiers = {}
    for r, ds, fs in os.walk(protocol01):
        ds[:] = [d for d in ds if not d.startswith(".") and d != "Results"]
        for f in fs:
            if not f.endswith(".m"):
                continue
            p = os.path.join(r, f)
            rel = os.path.relpath(p, protocol01)
            texte = _lire(p)
            nom = f[:-2]
            module = os.path.basename(r) == "+Modules"
            appel = "Modules." + nom if module else nom
            noeud(rel, appel, couche_matlab(rel), chemin="Protocol01\\" + rel, aide=description_matlab(texte),
                  dossier=os.path.relpath(r, protocol01), lignes=texte.count("\n") + 1)
            fichiers[rel] = texte
            if not module:
                par_nom[nom].append(rel)
    for rel, texte in fichiers.items():
        avec, sans = code_matlab(texte)
        vus = set()
        # jetons du code avec ses chaînes : un script lancé par son nom (run, eval) compte comme un appel
        for jeton in set(re.findall(r"\b[A-Za-z]\w*\b", avec)):
            for cible in par_nom.get(jeton, []):
                if cible != rel and cible not in vus:
                    vus.add(cible)
                    lien(rel, cible, "appelle")
        for m in set(re.findall(r"\bModules\.(\w+)", sans)):
            cible = os.path.join("Multi", "Valeurs", "+Modules", m + ".m")
            if cible in noeuds:
                lien(rel, cible, "appelle")
        for nom, (_, motif) in DONNEES.items():
            if re.search(motif, avec, re.I):
                lien("don:" + nom, rel, "lu par")

    # Sorties du pipeline : familles présentes dans la base (resultat, courbe) et la disponibilité
    con = sqlite3.connect(f"file:{db}?mode=ro", uri=True)
    try:
        familles = sorted({s for (s,) in con.execute("SELECT DISTINCT source FROM resultat UNION SELECT DISTINCT source FROM courbe")})
        groupes_fiche = collections.defaultdict(set)
        for g, s in con.execute("SELECT DISTINCT groupe, source FROM fiche_colonne WHERE feuille IN ('PREOP', 'POSTOP')"):
            groupes_fiche[g].add(s)
    finally:
        con.close()
    bases = sorted({f[:-4] if f.endswith("Asym") else f for f in familles}) + ["Disponibilite"]
    for b in bases:
        asym = b + "Asym" in familles
        noeud("out:" + b, b, "sorties", aide=SORTIE_AIDE.get(b, "") + (f" ; aussi {b}Asym (épaules asymptomatiques)" if asym else ""))
        cible = os.path.join("Multi", "Valeurs", "+Modules", b + ".m")
        if cible in noeuds:
            lien(cible, "out:" + b, "produit", "déduit")
    for rel in noeuds.copy():
        n = os.path.basename(rel)
        if n == "ThoraxRows.m":
            lien(rel, "out:Thorax", "produit", "déduit")
        if n in ("DataAvailabilityTable.m", "ComputeDataAvailability.m"):
            lien(rel, "out:Disponibilite", "produit", "déduit")
        if n == "ExportRegistre.m":
            for b in bases:
                lien(rel, "out:" + b, "écrit")

    # Registre : fichiers Python et page
    locaux = [f[:-3] for f in os.listdir(ICI) if f.endswith(".py")]
    for f in sorted(locaux):
        texte = _lire(os.path.join(ICI, f + ".py"))
        doc = re.match(r'\s*"""(.*?)(?:\n\n|""")', texte, re.S)
        noeud("reg:" + f, f + ".py", "registre", chemin="Registre_Epaule\\" + f + ".py",
              aide=re.sub(r"\s+", " ", doc.group(1)).strip()[:240] if doc else "", lignes=texte.count("\n") + 1)
    noeud("reg:index.html", "index.html", "registre", chemin="Registre_Epaule\\index.html", aide="Pages du registre")
    for f in locaux:
        texte = _lire(os.path.join(ICI, f + ".py"))
        for m in re.findall(r"^\s*(?:import|from)\s+(\w+)", texte, re.M):
            if m in locaux:
                lien("reg:" + f, "reg:" + m, "importe")
        for nom, (_, motif) in DONNEES.items():
            if f != "carte" and re.search(motif, texte, re.I):
                lien("don:" + nom, "reg:" + f, "lu par")
    for b in bases:
        lien("out:" + b, "reg:build_db", "lu par")

    # Domaines et facteurs : dictionnaire facteurs.json (sources de chaque domaine déclarées, plus rien de déduit)
    with open(os.path.join(ICI, "facteurs.json"), encoding="utf-8") as fj:
        dico = json.load(fj)
    noeud("reg:facteurs.json", "facteurs.json", "registre", chemin="Registre_Epaule\facteurs.json",
          aide="Dictionnaire unique des facteurs et des domaines (sources, examens)")
    for f in ("domaines", "serve", "build_db", "carte"):
        lien("reg:facteurs.json", "reg:" + f, "lu par")
    domaines = []
    for d in dico["domaines"]:
        nom, src = d["nom"], d["sources"]
        domaines.append(nom)
        noeud("dom:" + nom, nom, "domaines", aide=d.get("aide", ""), groupes_fiche=src["fiche"],
              groupes_disponibilite=src["disponibilite"], a_venir=d.get("a_venir"))
        lien("reg:facteurs.json", "dom:" + nom, "définit")
        lien("reg:domaines", "dom:" + nom, "calcule l'état")
        if src["disponibilite"]:
            lien("out:Disponibilite", "dom:" + nom, "état lu dans")
        sources = set()
        for g in sorted({x.split("|")[0] for x in src["fiche"]}):  # « Groupe » ou « Groupe|Colonne »
            for s in groupes_fiche.get(g, ()):
                sources.update(SOURCE_FICHE.get(s, []))
                if s == "Pipeline MATLAB":
                    lien("out:Posture" if "postur" in g.lower() else "out:Disponibilite", "dom:" + nom, "fiche")
        for s in sorted(sources):
            lien("don:" + s, "dom:" + nom, "fiche")
        if "Imagerie" in src["disponibilite"]:
            lien("don:Dossier CT", "dom:" + nom, "présence des STL")
        for fam in src["pipeline"]:
            lien("out:" + fam, "dom:" + nom, "alimente")
    for fx in dico["facteurs"]:
        i = "fac:" + str(fx["n"])
        noeud(i, f"{fx['n']} {fx['nom']}", "facteurs", aide=f"Facteur {fx['n']} de la scoping review", facteur=fx["n"])
        lien("reg:index.html", i, "dessine")
        for x, roles in fx["bulles"]:
            role = "pré et post" if len(roles) == 2 else "pré" if roles == ["pre"] else "post"
            lien("dom:" + x, i, "facteur (" + role + ")")
            noeuds["dom:" + x].setdefault("facteurs", []).append(fx["n"])

    # Rapport : fonctions sans appelant, domaines sans sortie du pipeline, sorties sans domaine
    entrants = collections.Counter(l["target"] for l in liens if l["relation"] == "appelle")
    orphelines = sorted(n["label"] for i, n in noeuds.items() if n["couche"] in ("commun", "multi", "modules")
                        and not entrants[i] and not n["label"].startswith(("MAIN", "Test", "Plot")))
    # domaines sans valeur : rien ne les alimente en dehors de leur état de disponibilité
    valeurs = {l["target"] for l in liens if l["relation"] in ("fiche", "alimente", "présence des STL")}
    sans_valeur = [d for d in domaines if "dom:" + d not in valeurs]
    for d in sans_valeur:
        noeuds["dom:" + d]["sans_valeur"] = True
    degre = collections.Counter()
    for l in liens:
        degre[l["source"]] += 1
        degre[l["target"]] += 1
    for i, n in noeuds.items():
        n["degre"] = degre[i]
    rapport = {
        "noeuds": len(noeuds), "liens": len(liens),
        "par_couche": {c: sum(1 for n in noeuds.values() if n["couche"] == c) for c, _ in COUCHES},
        "orphelines": orphelines,
        "domaines_sans_valeur": sans_valeur,
        "centraux": [noeuds[i]["label"] for i, _ in degre.most_common(8)],
        "deduits": sum(1 for l in liens if l["confiance"] == "déduit"),
    }
    return {"couches": [{"id": c, "nom": n} for c, n in COUCHES], "noeuds": list(noeuds.values()), "liens": liens,
            "rapport": rapport}
