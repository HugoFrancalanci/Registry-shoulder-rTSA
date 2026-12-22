"""États des domaines (Complet, Partiel, Absent, Pas de donnée) et leurs lignes de détail, seul calcul du registre
(Shoulder_Dev PLAN_FACTEURS.md, phase 1, 29.11.2026). La structure (facteurs, domaines, examens, feuille, sources) est
lue dans facteurs.json ; ce module garde la règle de chaque domaine (REGLES, sous le nom du domaine). Le site reçoit les
états et le détail par /api/etats ; les critères des projets et la cohorte envoyée à MATLAB lisent les mêmes états.

État : 'v' complet, 'j' partiel, 'r' absent, 'g' pas de donnée. Une règle rend (état, lignes de détail).
Lecteurs passés à chaque règle :
  v(groupe, nom, occ=1)  valeur de DataAvailability (tableau de statut) de l'examen, None si vide
  f(groupe, colonne)     valeur de la fiche de l'examen (PREOP pour le pré, POSTOP pour le post, ou la feuille du
                         domaine), None si vide ; f est None quand l'épaule n'est pas dans la fiche ;
                         f.colonnes(groupe) donne les colonnes du groupe dans l'ordre de la fiche
  variables              variables du tableau de statut dans l'ordre (dicts groupe, nom)
  seance                 True si l'épaule a une séance pour cet examen
"""
import json
import math
import os

ICI = os.path.dirname(os.path.abspath(__file__))
LIB_ETAT = {"v": "Complet", "j": "Partiel", "r": "Absent", "g": "Pas de donnée"}
LES_DEUX = ("pre", "post")
SEGMENTS = ("Thorax", "Scapula", "Humérus")
SANS_PIPELINE = ("g", ["Pas encore traité par le pipeline"])
FICHE_FORMAT = {"Genre": {"1": "femme", "0": "homme"}, "Type": {"1": "primaire", "0": "révision"}}
FICHE_UNITE = {"Âge": "ans", "Taille": "cm", "Masse": "kg", "IMC": "kg/m²", "Suivi": "ans", "Durée séjour": "jours",
               "Durée intervention": "min"}


def charger_dictionnaire():
    with open(os.path.join(ICI, "facteurs.json"), encoding="utf-8") as f:
        return json.load(f)


def oui(x):
    return x == "1"


def coche(x):
    return "✓" if oui(x) else "✗"


def compte(n, total):
    return "v" if n == total else "r" if n == 0 else "j"


def val_fiche(c, x):
    if x is None:
        return "à récupérer"
    unite = FICHE_UNITE.get(c)
    return FICHE_FORMAT.get(c, {}).get(x, x) + (" " + unite if unite else "")


def nombre_js(x):
    """+x de JavaScript, 0 pour une valeur vide ou illisible."""
    try:
        n = float(x)
    except (TypeError, ValueError):
        return 0
    return 0 if math.isnan(n) else n


def texte_nombre(n):
    return str(int(n)) if float(n).is_integer() else str(n)


def etat_fiche(f, seance, cols, seance_requise=False, lignes=None, plus=None):
    if f is None:
        return "g", ["Épaule absente de la fiche"]
    cs = cols(f) if callable(cols) else cols
    x = [f(g, c) for g, c in cs]
    n = sum(v is not None for v in x)
    if not n and seance_requise and not seance:
        return "g", ["Pas encore de séance pour cet examen"]
    ls = lignes(f) if lignes else [f"{c} : {val_fiche(c, x[i])}" for i, (_, c) in enumerate(cs)]
    return compte(n, len(cs)), ls + (plus(f) if plus else [])


def groupes(*gs):
    return lambda f: [(g, c) for g in gs for c in f.colonnes(g)]


def cochees(f, g, sauf):
    return [c for c in f.colonnes(g) if c not in sauf and f(g, c) == "1"]


def _fiche(cols, seance_requise=False, lignes=None, plus=None):
    return lambda v, variables, f, seance: etat_fiche(f, seance, cols, seance_requise, lignes, plus)


def _posture(v, variables, f, seance):
    t = ["CV7", "TV3", "TV5", "TV8", "S1"]
    x = {n: v("Posture", n) for n in t}
    valeurs = [f"{c} : {val_fiche(c, f('Classification posturale', c))}" for c in f.colonnes("Classification posturale")] if f else []
    if all(x[n] is None for n in t):
        return SANS_PIPELINE[0], list(SANS_PIPELINE[1])
    req = sum(oui(x[n]) for n in ("CV7", "TV8"))
    return compte(req, 2), ["Marqueurs : " + ", ".join(f"{n} {coche(x[n])}" for n in t),
                            "TV3 et S1 n'existent que dans le nouveau protocole", *valeurs]


def _morphologie(v, variables, f, seance):
    s, h, e = (oui(v("Imagerie", n)) for n in ("Scapula", "Humérus", "Elbow"))
    return compte(s + h, 2), [f"Scapula {'✓' if s else '✗'}, Humérus {'✓' if h else '✗'}, Elbow {'✓' if e else '✗'}",
                              "Aucun STL : CT à récupérer" if s + h + e == 0 else "Dossier CT du patient (règle)"]


def _diagnostic_lignes(f):
    ant, date = f("État pré-opératoire", "Antécédents"), f("État pré-opératoire", "Date")
    indic = f("Pathologie", "Indication (REDCap)")
    diag = "à récupérer" if f("Pathologie", "Pathologie") is None else \
        ", ".join(cochees(f, "Pathologie", ["Pathologie", "Indication (REDCap)"])) or "aucun codé"
    antec = "à récupérer" if ant is None else "aucun" if ant == "0" else \
        ", ".join(cochees(f, "État pré-opératoire", ["Antécédents", "Date"])) or "non codés"
    return [f"Indication : {indic if indic is not None else 'à récupérer'}", f"Diagnostics : {diag}", f"Antécédents : {antec}",
            *([f"Dernier antécédent : {date}"] if ant == "1" and date else [])]


def _scores_plus(f):
    sortie = []
    for t in ("Analytical", "Functional"):
        x = [f("Patient", f"EVA {t} {k}") for k in range(1, 5)]
        sortie.append(f"EVA {t} 1 à 4 : " + ("Non notée" if all(y is None for y in x) else
                                              ", ".join(y if y is not None else "Absente" for y in x)))
    return sortie


def _mouvements(v, variables, f, seance):
    t = [f"Analytical {k}" for k in range(1, 5)] + [f"Functional {k}" for k in range(1, 5)]
    x = [v("Mouvements", n) for n in t]
    if all(val is None for val in x):
        return SANS_PIPELINE[0], list(SANS_PIPELINE[1])
    manq = [n for n, val in zip(t, x) if not oui(val)]
    cal = [str(k) for k in range(1, 7) if oui(v("Mouvements", f"Calibration {k}"))]
    r, l = v("Mouvements", "Rcycle"), v("Mouvements", "Lcycle")
    return compte(8 - len(manq), 8), [
        "Manquants : " + ", ".join(manq) if manq else "Les 8 tâches sont présentes",
        f"Calibrations : {', '.join(cal) or 'aucune'} (sur 6)",
        f"Cycles : {r if r is not None else 'non renseigné'} à droite et {l if l is not None else 'non renseigné'} à gauche"]


def _cinematique(v, variables, f, seance):
    noms = ("Scapula", "Humérus", "Thorax")
    seg = [v("Cinématique", n) for n in noms]
    if all(x is None for x in seg):
        return SANS_PIPELINE[0], list(SANS_PIPELINE[1])
    ts, ta, tf = (v("Cinématique", "Type (N)", k) for k in (1, 2, 3))
    cf, sc = oui(v("Cinématique", "Cluster F")), v("Cinématique", "SCoRE Quality")
    pbs = [n + " absent" for n, x in zip(noms, seg) if not oui(x)]
    if cf and tf != "F (5)":
        pbs.append(f"cluster {tf or 'F'} : 5 marqueurs attendus")
    if sc == "0":
        pbs.append("SCoRE à vérifier")
    elif sc is None:
        pbs.append("SCoRE sans flag")
    etat = "r" if not any(oui(x) for x in seg) else "j" if pbs else "v"
    fs = v("Cinématique", "Fs")
    return etat, [f"Clusters : {ts or 'S non renseigné'}, {ta or 'A non renseigné'}, {(tf or 'F') if cf else 'pas de cluster F'}",
                  f"Protocole {'nouveau (S, A, F)' if cf else 'ancien (sans cluster F)'}",
                  f"SCoRE {'OK' if sc == '1' else 'à vérifier' if sc == '0' else 'sans flag'}",
                  f"Fréquence {fs if fs is not None else 'non renseignée'}{' Hz' if fs else ''}",
                  *(["À voir : " + ", ".join(pbs)] if pbs else [])]


def _emg(v, variables, f, seance):
    c = [x["nom"] for x in variables if x["groupe"] == "Electromyographie" and x["nom"] not in ("Nombre", "Fs")]
    x = [v("Electromyographie", n) for n in c]
    if all(val is None for val in x):
        return SANS_PIPELINE[0], list(SANS_PIPELINE[1])
    pres = [n for n, val in zip(c, x) if oui(val)]
    absents = [n for n, val in zip(c, x) if not oui(val)]
    attendu = nombre_js(v("Electromyographie", "Nombre")) or 14
    fs = v("Electromyographie", "Fs")
    return "v" if len(pres) >= attendu else "j" if pres else "r", [
        f"{len(pres)} canaux sur {texte_nombre(attendu)} attendus", "Non enregistrés : " + (", ".join(absents) or "aucun"),
        f"Fréquence {fs} Hz" if fs else "Fréquence non renseignée"]


def _force(v, variables, f, seance):
    x, kg = v("Puissance", "Force"), v("Puissance", "Force (kg)")
    if x is None and kg is None:
        return SANS_PIPELINE[0], list(SANS_PIPELINE[1])
    mesuree = kg is not None and kg != "Non mesurée"
    return "v" if mesuree else "r", [
        f"Force : {kg} kg{' (contraction impossible)' if kg == '0' else ''}" if mesuree else "Force non mesurée",
        "Signal de force enregistré" if oui(x) else "Pas de signal de force"]


def _segments(v):
    return [v("Cinématique", n) for n in SEGMENTS]


def _systeme_mesure(v, variables, f, seance):
    seg = _segments(v)
    if all(x is None for x in seg):
        return SANS_PIPELINE[0], list(SANS_PIPELINE[1])
    fs = v("Cinématique", "Fs")
    return "v" if any(oui(x) for x in seg) else "r", ["Système : optoélectronique",
                                                       f"Fréquence : {fs} Hz" if fs else "Fréquence : non renseignée"]


def _systeme_coordonnees(v, variables, f, seance):
    seg = _segments(v)
    if all(x is None for x in seg):
        return SANS_PIPELINE[0], list(SANS_PIPELINE[1])
    return compte(sum(oui(x) for x in seg), 3), ["Repères : recommandations ISB",
                                                  "Segments : " + ", ".join(f"{n} {coche(x)}" for n, x in zip(SEGMENTS, seg))]


def _calcul_shr(v, variables, f, seance):
    seg = _segments(v)
    if all(x is None for x in seg):
        return SANS_PIPELINE[0], list(SANS_PIPELINE[1])
    elev = [n for n in ("Analytical 1", "Analytical 2") if oui(v("Mouvements", n))]
    nseg = sum(oui(x) for x in seg)
    return "v" if nseg == 3 and elev else "j" if nseg or elev else "r", [
        "Formule : contributions articulaires 3D (Robert-Lachaine et al. 2015)", "Rythme : GH = HT − ST et SHR = GH / ST",
        "Intervalle : ajustement polynomial d'ordre 3 entre 30° et 90°", f"Élévations : {' et '.join(elev) or 'aucune'}",
        f"Segments : {nseg} sur 3"]


def _technique(v, variables, f, seance):
    if f is None:
        return "g", ["Épaule absente de la fiche"]
    x = f("Technique chirurgicale", "Greffon osseux (BIO-RSA)")
    return "r" if x is None else "j" if x == "Greffon, angle non renseigné" else "v", [
        f"Greffon osseux (BIO-RSA) : {x if x is not None else 'à récupérer'}"]


def _positionnement_lignes(f):
    sortie = []
    for g, lib in (("Planning", "Planning"), ("Paramètres intra-opératoires", "Intra-opératoire"), ("Simulation", "Simulation")):
        cs = f.colonnes(g)
        manq = [c for c in cs if f(g, c) is None]
        sortie.append(f"{lib} : {len(cs) - len(manq)} sur {len(cs)}")
        if manq and len(manq) < len(cs):
            sortie.append(f"{lib} à récupérer : {', '.join(manq)}")
    return sortie


def _complications_lignes(f):
    x = f("État post-opératoire", "Complications")
    t = "à récupérer (pas de dossier REDCap)" if x is None else "aucune déclarée" if x == "0" else \
        ", ".join(cochees(f, "État post-opératoire", ["Complications"])) or "déclarée, type non codé"
    return [f"Complications : {t}"]


def _ou(x, defaut):
    return x if x is not None else defaut


# Règle de chaque domaine de facteurs.json (même nom)
REGLES = {
    "Patient": _fiche([("Patient", c) for c in ("Âge", "Genre", "Taille", "Masse", "IMC")], True),
    "Posture": _posture,
    "Morphologie": _morphologie,
    "Radiographie": _fiche(groupes("Classification morphologique")),
    "Géométrie": _fiche(groupes("Géométrie articulaire pré-opératoire")),
    "Diagnostic": _fiche([("Pathologie", "Indication (REDCap)"), ("Pathologie", "Pathologie"), ("État pré-opératoire", "Antécédents")],
                         lignes=_diagnostic_lignes),
    "Scores cliniques": _fiche([("Patient", c) for c in ("ASA", "CMS", "EVA")], True, plus=_scores_plus),
    "Mouvements": _mouvements,
    "Cinématique": _cinematique,
    "Électromyographie": _emg,
    "Force": _force,
    "Système de mesure": _systeme_mesure,
    "Système de coordonnées": _systeme_coordonnees,
    "Calcul du SHR": _calcul_shr,
    "Prothèse": _fiche([("Prothèse", "Type"), ("Prothèse", "Marque")],
                       plus=lambda f: [f"Navigation : {_ou(f('Prothèse', 'Naviguation'), 'non')}"]),
    "Technique chirurgicale": _technique,
    "Positionnement": _fiche(groupes("Planning", "Paramètres intra-opératoires", "Simulation"), lignes=_positionnement_lignes),
    "Opération": _fiche([("Opération", c) for c in ("Date", "Durée séjour", "Durée intervention")],
                        plus=lambda f: [f"Opérateur : {_ou(f('Opération', 'Opérateur'), 'à récupérer')}"]),
    "Complications": _fiche([("État post-opératoire", "Complications")], lignes=_complications_lignes),
    "Suivi": _fiche([("Patient", "Suivi")], True, plus=lambda f: [f"Date de l'opération : {_ou(f('Opération', 'Date'), 'à récupérer')}"]),
}

DICTIONNAIRE = charger_dictionnaire()
_FACTEURS_DE = {}
for _fx in DICTIONNAIRE["facteurs"]:
    for _nom, _ in _fx["bulles"]:
        _FACTEURS_DE.setdefault(_nom, [])
        if _fx["n"] not in _FACTEURS_DE[_nom]:
            _FACTEURS_DE[_nom].append(_fx["n"])
# (nom, facteurs, examens, feuille imposée, règle) dans l'ordre de facteurs.json
DOMAINES = [(d["nom"], tuple(_FACTEURS_DE.get(d["nom"], ())), tuple(d["examens"]), d.get("feuille"), REGLES[d["nom"]])
            for d in DICTIONNAIRE["domaines"]]
PAR_NOM = {d[0]: d for d in DOMAINES}
FACTEURS = {fx["n"]: fx["nom"] for fx in DICTIONNAIRE["facteurs"]}
_manquantes = [d["nom"] for d in DICTIONNAIRE["domaines"] if d["nom"] not in REGLES]
if _manquantes:
    raise ValueError(f"facteurs.json : domaines sans règle dans domaines.py : {', '.join(_manquantes)}")


class _Fiche:
    """Lecteur d'une fiche pour une épaule : f(groupe, colonne) et f.colonnes(groupe)."""

    def __init__(self, idx, par_groupe, valeurs):
        self.idx, self.par_groupe, self.valeurs = idx, par_groupe, valeurs

    def __call__(self, g, c):
        lettre = self.idx.get((g, c))
        return self.valeurs.get(lettre) if lettre else None

    def colonnes(self, g):
        return self.par_groupe.get(g, [])


def calculer(epaules, variables, statut, colonnes, fiche, dates, detail=False):
    """{(epaule_id, domaine, examen): état} pour toutes les épaules, ou (état, lignes) avec detail=True.
    epaules : ids ; variables : [{code, groupe, nom}] dans l'ordre ; statut : {(eid, role, code): valeur} ;
    colonnes : [(feuille, lettre, groupe, colonne)] dans l'ordre des fiches ; fiche : {(eid, feuille, lettre): valeur} ;
    dates : {(eid, role): date de séance ou None}."""
    idx, par_groupe = {}, {}
    for feuille, lettre, g, c in colonnes:
        idx.setdefault(feuille, {})[(g, c)] = lettre  # nom en double : la dernière colonne, comme le site
        par_groupe.setdefault(feuille, {}).setdefault(g, []).append(c)
    valeurs = {}
    for (eid, feuille, lettre), val in fiche.items():
        valeurs.setdefault((eid, feuille), {})[lettre] = val
    sortie = {}
    for eid in epaules:
        for role in LES_DEUX:
            def v(g, n, occ=1, role=role):
                return statut.get((eid, role, f"{g}|{n}|{occ}"))
            for nom, _, examens, feuille_imposee, regle in DOMAINES:
                if role not in examens:
                    continue
                feuille = feuille_imposee or ("PREOP" if role == "pre" else "POSTOP")
                vals = valeurs.get((eid, feuille))
                f = _Fiche(idx.get(feuille, {}), par_groupe.get(feuille, {}), vals) if vals is not None else None
                etat, lignes = regle(v, variables, f, bool(dates.get((eid, role))))
                sortie[(eid, nom, role)] = (etat, lignes) if detail else etat
    return sortie
