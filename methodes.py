"""Méthode du calcul biomécanique, telle que le pipeline MATLAB (Shoulder_Dev, Protocol01) l'applique, et définition de
chaque variable de sortie du registre. Source unique pour METHODES.txt et dictionnaire_variables.xlsx des archives
(archives.py) et pour la carte « Méthode détaillée » de la page Fonctionnement.

Relu dans le code le 27.11.2026 : Core/DefineSegments.m (repères), Core/ComputeKinematics.m (angles, séquences),
Core/CutCycles.m (cycles), Multi/Valeurs/BestCycle.m (cycle retenu, valeurs), Multi/Valeurs/Orientation.m (signes),
Multi/Valeurs/+Modules/Clinique.m et Fonctionnel.m (axes retenus), Multi/Valeurs/+Modules/Posture.m (posture,
thorax), Core/ComputeQuaternionKinematics.m (angle 3D). Depuis la refonte (Multi/PLAN_REFONTE.md, phase 2), chaque
source de résultats a son module Multi/Valeurs/+Modules/<Source>.m, du même nom que la source du registre.
Sens des angles : ceux mesurés sur les 207 épaules (Orientation.m), qui priment sur certains commentaires de
ComputeKinematics.m (HT et GH en flexion y sont décrits « Z positif = extension », alors que la flexion mesurée est
positive dans la convention du côté droit).
"""

TACHES = {"ANALYTIC1": "Flexion (élévation sagittale)", "ANALYTIC2": "Scaption (élévation dans le plan de la scapula)",
          "ANALYTIC3": "Rotation externe, bras le long du corps", "ANALYTIC4": "Rotation interne",
          "FUNCTIONAL1": "Main à la bouche (Arm_mouth)", "FUNCTIONAL2": "Main à la tête (Arm_head)",
          "FUNCTIONAL3": "Main au sommet du crâne (Arm_top)", "FUNCTIONAL4": "Main dans le dos (Arm_back)",
          "CALIBRATION3": "Posture debout (calibration statique)"}
MOMENTS = {"pre": "Examen pré-opératoire", "post": "Examen post-opératoire", "": ""}
# Module MATLAB de chaque source de résultats (Multi/Valeurs/+Modules, PLAN_REFONTE.md phase 2) ; sources « ...Asym » :
# même module que la source de l'épaule opérée
MODULES = {s: f"Valeurs/+Modules/{s}.m" for s in ("Clinique", "Fonctionnel", "Quaternion", "Brut", "Posture", "QualiteCoR",
                                                 "QualiteCourbes", "Eligibilite")}
MODULES["Thorax"] = "Valeurs/+Modules/Posture.m (feuilles Thorax_Flexion_Signed), Registre/ThoraxRows.m"

# Articulations : segment distal par rapport au proximal, joints MATLAB (droit, gauche), séquence d'Euler et axe retenu
# par tâche (Clinique pour HT, GH, ST, thorax ; Fonctionnel pour HG), sens du mouvement dans la convention du côté
# droit (Orientation.Sens : +1, -1, None = pas de sens fixe)
ARTICULATIONS = {
    "HT": {"nom": "Humérothoracique", "relatif": "humérus par rapport au thorax", "joints": "1 (droit), 6 (gauche)",
           "sequence": {"ANALYTIC1": "ZXY", "ANALYTIC2": "XZY", "ANALYTIC3": "YXZ", "ANALYTIC4": "YXZ"},
           "axe": {"ANALYTIC1": "Z, flexion et extension", "ANALYTIC2": "X, élévation", "ANALYTIC3": "Y, rotation axiale",
                   "ANALYTIC4": "Y, rotation axiale"},
           "sens": {"ANALYTIC1": 1, "ANALYTIC2": -1, "ANALYTIC3": -1, "ANALYTIC4": 1}},
    "GH": {"nom": "Glénohumérale", "relatif": "humérus par rapport à la scapula", "joints": "2 (droit), 7 (gauche)",
           "sequence": {"ANALYTIC1": "ZXY", "ANALYTIC2": "XZY", "ANALYTIC3": "YXZ", "ANALYTIC4": "YXZ"},
           "axe": {"ANALYTIC1": "Z, flexion et extension", "ANALYTIC2": "X, élévation", "ANALYTIC3": "Y, rotation axiale",
                   "ANALYTIC4": "Y, rotation axiale"},
           "sens": {"ANALYTIC1": 1, "ANALYTIC2": -1, "ANALYTIC3": -1, "ANALYTIC4": 1}},
    "ST": {"nom": "Scapulothoracique", "relatif": "scapula par rapport au thorax", "joints": "3 (droit), 8 (gauche)",
           "sequence": {t: "YXZ" for t in ("ANALYTIC1", "ANALYTIC2", "ANALYTIC3", "ANALYTIC4")},
           "axe": {"ANALYTIC1": "X, rotation latérale et médiale", "ANALYTIC2": "X, rotation latérale et médiale",
                   "ANALYTIC3": "Y, protraction et rétraction", "ANALYTIC4": "Y, protraction et rétraction"},
           "sens": {"ANALYTIC1": -1, "ANALYTIC2": -1, "ANALYTIC3": -1, "ANALYTIC4": 1}},
    "TX": {"nom": "Thorax", "relatif": "thorax par rapport au repère du patient (verticale gravitaire)", "joints": "11 (commun)",
           "sequence": {t: "ZXY" for t in ("ANALYTIC1", "ANALYTIC2", "ANALYTIC3", "ANALYTIC4")},
           "axe": {"ANALYTIC1": "Z, flexion et extension", "ANALYTIC2": "Z, flexion et extension", "ANALYTIC3": "Y, rotation axiale",
                   "ANALYTIC4": "Y, rotation axiale"},
           "sens": {"ANALYTIC1": 1, "ANALYTIC2": 1, "ANALYTIC3": None, "ANALYTIC4": None}},
    "TXlat": {"nom": "Thorax, inclinaison latérale", "relatif": "thorax par rapport au repère du patient", "joints": "11 (commun)",
              "sequence": {t: "ZXY" for t in ("ANALYTIC1", "ANALYTIC2", "ANALYTIC3", "ANALYTIC4")},
              "axe": {t: "X, inclinaison latérale" for t in ("ANALYTIC1", "ANALYTIC2", "ANALYTIC3", "ANALYTIC4")},
              "sens": {t: None for t in ("ANALYTIC1", "ANALYTIC2", "ANALYTIC3", "ANALYTIC4")}},
    "HG": {"nom": "Humérogravitaire", "relatif": "humérus par rapport au repère du patient (verticale gravitaire)",
           "joints": "12 (droit), 13 (gauche)",
           "sequence": {t: "YXY" for t in ("ANALYTIC1", "ANALYTIC2", "ANALYTIC3", "ANALYTIC4")},
           "axe": {"ANALYTIC1": "X, élévation", "ANALYTIC2": "X, élévation", "ANALYTIC3": "Y (second), rotation axiale",
                   "ANALYTIC4": "Y (second), rotation axiale"},
           "sens": {"ANALYTIC1": -1, "ANALYTIC2": -1, "ANALYTIC3": -1, "ANALYTIC4": 1}},
}
SIGNES = {"HT": "Flexion positive ; scaption négative ; rotation externe négative, interne positive",
          "GH": "Flexion positive ; scaption négative ; rotation externe négative, interne positive",
          "ST": "Rotation latérale (vers le haut) négative en élévation ; autour de Y, négative pendant la rotation externe, positive pendant la rotation interne",
          "TX": "Extension positive, flexion négative ; rotation axiale sans sens fixe",
          "TXlat": "Inclinaison vers la droite positive (signal brut, sans orientation)",
          "HG": "Élévation négative ; rotation externe négative, interne positive"}

SECTIONS = [
    ("Données d'entrée", [
        "Essais C3D du dossier Processed de chaque séance (marqueurs déjà reconstruits et traités à l'acquisition ; aucun "
        "filtrage supplémentaire dans le pipeline MATLAB).",
        "Bornes des cycles : fichier .mat à la racine du dossier de la séance (chaîne du rapport clinique), cycles choisis "
        "par l'opérateur ; à défaut, sélection manuelle (pipeline solo seulement).",
        "Session.xlsx de la séance : côté, taille, masse, douleur par tâche, hauteur des marqueurs (régression de Rab).",
        "Tâches : 4 analytiques (flexion, scaption, rotations externe et interne), 3 cycles par tâche ; 4 fonctionnelles ; "
        "CALIBRATION3 (posture debout).",
    ]),
    ("Repères des segments (Wu et al. 2005, recommandations ISB)", [
        "Thorax : origine SJN ; Y = milieu (CV7, SJN) moins milieu (TV8, SXS) ; Z = normale au plan (SJN, CV7, milieu TV8 SXS) ; "
        "X = Y vectoriel Z. SXS virtuel corrigé quand il est mal placé (DetectSXSCorrection, ApplySXSCorrection).",
        "Humérus : origine au centre de la tête humérale ; Y = centre de la tête moins centre du coude (milieu épicondyles HME, "
        "HLE) ; X = normale au plan (centre de la tête, HLE, HME) en élévation (option 1), ou avant-bras (milieu styloïdes RSP, "
        "USP moins coude) en rotation (option 2) ; Z = X vectoriel Y.",
        "Scapula : origine SAA (angle acromial) ; Z = SAA moins SRS (racine de l'épine) ; X = normale au plan (SIA, SRS, SAA) ; "
        "Y = Z vectoriel X.",
        "Repère du patient : origine SJN (moyenne des 50 premières images) ; Y = verticale gravitaire (axe Z du laboratoire) ; "
        "Z = normale au plan thoracique (CV7, TV8, SJN, SXS, par décomposition en valeurs singulières) orientée vers la droite ; "
        "X = Y vectoriel Z (antérieur) (Moissenet et al. 2025).",
        "Côté gauche : repères construits de la même façon ; les angles sont ramenés à la convention du côté droit (changements "
        "de signe de ComputeKinematics.m, puis Orientation.m : seul HT en flexion change encore de signe).",
    ]),
    ("Centre de la tête humérale", [
        "SCoRE (Ehrig et al. 2006) : calibration fonctionnelle sur les essais ANALYTIC2, ANALYTIC4, FUNCTIONAL1 et FUNCTIONAL3, "
        "centre exprimé dans le cluster de l'humérus (réglages exacts : recette_traitement.json, centre_rotation).",
        "Repli par côté sur la régression de Rab (Rab et al. 2002 : CAJ moins 17 % de la distance acromiale le long de l'axe "
        "vertical du thorax) quand le cluster de l'humérus ou de la scapula manque ; épaules concernées dans "
        "recette_traitement.json (replis_rab).",
    ]),
    ("Angles articulaires", [
        "Angles d'Euler mobiles (boîte à outils de R. Dumas), séquence choisie par tâche pour éviter le blocage de cardan : "
        "voir le tableau des articulations. Un seul axe est retenu par articulation et par tâche (axe du mouvement étudié).",
        "Angle 3D total (complément) : angle de la rotation relative entre les deux segments, par quaternion, de 0 à 180°, "
        "sans séquence ni signe ; correction du miroir gauche pour HT, ST et HG (ComputeKinematics.m).",
    ]),
    ("Cycles", [
        "Chaque cycle (montée puis descente du bras) est normalisé sur 101 points (0 à 100 %) par interpolation spline.",
        "Cycle retenu (BestCycle.m), le même pour toutes les articulations d'une épaule, d'un examen et d'une tâche. En "
        "élévation : cycle valide au pic HG le plus haut (valeur absolue de HG, moyenne de 10 points autour du maximum) ; "
        "sauts contrôlés sur HG, HT, ST, thorax en flexion et thorax en inclinaison latérale (pas GH, blocage de cardan en "
        "flexion). En rotation : cycle valide à la plus grande rotation HT depuis le départ (HT orienté, rotation externe = "
        "moins l'angle, interne = l'angle) ; sauts contrôlés sur HT seul. Cycle non valide : saut de plus de 90° entre deux "
        "points, ou variation de plus de 120° sur 3 points (repli à 180° étalé par le rééchantillonnage), ou valeur à plus de "
        "20° de la médiane des cycles (si au moins 3 cycles). Si aucun cycle n'est valide, le plus haut est gardé avec une alerte.",
        "Contrôles de forme (alerte seulement, valeurs gardées) : sens opposé au groupe, courbe décalée au départ.",
    ]),
    ("Signe et valeurs", [
        "Courbes signées dans la convention du côté droit pour les deux épaules, sans valeur absolue ni repli ; chaque cycle est "
        "décalé d'un nombre entier de tours (360°) pour que sa médiane soit entre -180 et 180° (Orientation.recentre, forme inchangée).",
        "Courbe orientée : courbe signée multipliée par le sens du mouvement (+1 ou -1), pour que le mouvement aille vers le haut.",
        "Amplitude : moyenne de 10 points autour du maximum de la courbe orientée moins son minimum (non lissé : il tombe au "
        "repos, en bord de cycle). Inclinaison latérale du thorax : amplitude du signal brut.",
        "Pic, en élévation : moyenne de 10 points autour du maximum de la courbe orientée (angle atteint, garde le décalage au repos).",
        "Pic, en rotation : rotation depuis le départ (moyenne de 10 points autour du maximum moins moyenne des 3 premiers points).",
        "Thorax en rotation : pas de sens fixe, amplitude seulement. HG en rotation : peu fiable (blocage de cardan bras le long du corps).",
    ]),
    ("Posture et thorax", [
        "Inclinaison thoracique : angle 3D du segment TV8 vers CV7 par rapport à la verticale, moyenne des 100 premières images "
        "(0° = thorax vertical) ; assis au début de l'essai ANALYTIC2, debout pendant CALIBRATION3.",
        "Orientation scapulothoracique au repos (début de l'essai assis ANALYTIC2, moyenne des 100 premières images, séquence ISB "
        "YXZ) : protraction (Y, positive = protraction), rotation médiale (X, positive = rotation médiale), bascule antérieure "
        "(Z changé de signe, positive = bascule antérieure).",
        "La rotation scapulaire interne (SIR) du pipeline, approximation cinématique de la SIR de Moroder (scanner), non validée, "
        "est la valeur absolue de la protraction ; aucune épaule n'étant en rétraction, elle lui est identique et le registre la "
        "regroupe sous la protraction (09.12.2026). Type de Moroder : A jusqu'à 36°, B jusqu'à 46°, C au-delà, d'après la valeur "
        "absolue de la protraction.",
        "Rythme scapulohuméral (source SHR, Robert-Lachaine et al. 2015, Core/SHR/ComputeSHR.m) : élévations HT et ST 3D depuis la "
        "position de repos (séquence YXY), GH = HT moins ST, SHR = GH / ST, polynôme d'ordre 3 entre 30 et 90° de HT, moyenne de la "
        "courbe en montée et en descente du bras (cycle retenu). Bornes : premier et dernier angle de HT de la plage 30 à 90° où la "
        "courbe existe (elle s'arrête au dernier angle mesuré, fin à 87° ou plus quand le bras atteint 90°). SHR de 0 : HT n'atteint pas 30° depuis le repos, plage d'ajustement vide, courbe de zéros (le bras n'atteint pas 90°).",
        "Thorax pendant l'élévation (cycle retenu) : départ (3 premiers points), valeur au pic d'élévation HG, variation (pic moins "
        "départ, positive = le tronc se redresse), minimum, maximum ; inclinaison latérale ramenée au bras mesuré (positive = le "
        "tronc penche du côté opposé au bras).",
    ]),
]


# Mouvement décrit par le sens de chaque articulation et tâche (ANALYTIC1 à 4)
MOUVEMENT = {"HT": ["flexion", "élévation en scaption", "rotation externe", "rotation interne"],
             "GH": ["flexion", "élévation en scaption", "rotation externe", "rotation interne"],
             "HG": ["élévation", "élévation", "rotation externe", "rotation interne"],
             "ST": ["rotation latérale (vers le haut)", "rotation latérale (vers le haut)", "mouvement autour de Y pendant la rotation externe",
                    "mouvement autour de Y pendant la rotation interne"],
             "TX": ["extension (le tronc se redresse)", "extension (le tronc se redresse)", "rotation axiale", "rotation axiale"]}


def signe(art, tache, oriente=False):
    """Signe du mouvement de la tâche dans la courbe signée (convention du côté droit) ou orientée."""
    a = ARTICULATIONS.get(art, {})
    if art == "TXlat":
        return "Inclinaison vers la droite positive (signal brut, sans orientation)"
    if tache not in a.get("sens", {}):
        return SIGNES.get(art, "")
    s, m = a["sens"][tache], MOUVEMENT[art][int(tache[-1]) - 1]
    if s is None:
        return f"{m[0].upper() + m[1:]} sans sens fixe"
    if oriente:
        return f"{m[0].upper() + m[1:]} positive (courbe signée x {s:+d})"
    return f"{m[0].upper() + m[1:]} {'positive' if s == 1 else 'négative'}"


def lignes_signes():
    """Section « Courbes signées et orientées » : sens anatomique de chaque articulation et tâche, tiré des tables
    ARTICULATIONS (sens) et MOUVEMENT, pour que le texte suive toujours Orientation.Sens."""
    out = [
        "Courbe signée : angle dans la convention du côté droit pour les deux épaules (recommandations ISB) ; son signe garde "
        "le sens anatomique du mouvement. Elle sert à comparer à la littérature et à repérer une épaule qui bouge dans l'autre sens.",
        "Courbe orientée : courbe signée multipliée par le sens de la tâche (+1 ou -1, Orientation.Sens). Le mouvement étudié "
        "y est toujours positif et la courbe monte pendant le mouvement. Aucune valeur absolue : une valeur négative reste "
        "possible (départ sous zéro, épaule qui bouge à l'inverse du groupe) et elle est gardée comme information.",
    ]
    for code in ("HT", "GH", "ST", "HG", "TX"):
        a, parts = ARTICULATIONS[code], []
        for i, t in enumerate(("ANALYTIC1", "ANALYTIC2", "ANALYTIC3", "ANALYTIC4")):
            s, m = a["sens"][t], MOUVEMENT[code][i]
            parts.append(f"{t} {m}, sans sens fixe (courbe signée seulement)" if s is None else
                         f"{t} {m}, signe {'positif' if s == 1 else 'négatif'} dans la courbe signée (sens {s:+d})")
        fin = (" Dans la courbe orientée, les mouvements à sens fixe sont positifs." if None in a["sens"].values()
               else " Dans la courbe orientée, chacun de ces mouvements est positif.")
        if code == "HG":
            fin += " En rotation, HG reste peu fiable (blocage de cardan bras le long du corps)."
        out.append(f"{a['nom']} ({code}) : " + " ; ".join(parts) + "." + fin)
    out += [
        "Thorax, inclinaison latérale : signal brut, inclinaison vers la droite positive, sans courbe orientée ; dans les "
        "valeurs du thorax, ramenée au bras mesuré (positive = le tronc penche du côté opposé au bras).",
        "Utilisation : toutes les valeurs (amplitude, pic, rotation depuis le départ) sont calculées sur la courbe orientée. "
        "Les courbes « orientées » et « signées » des fichiers de sortie sont celles décrites ici. TPC2 (SHR) : HT orientée ; "
        "GH et ST signées, puis orientées dans TestSHRFormulas.m par le sens majoritaire de la cohorte pour chaque tâche et "
        "chaque côté. E02_01 : amplitudes orientées ; thorax signé (extension positive), identique à l'orienté en élévation.",
    ]
    return out


def tableau_articulations():
    """Lignes du tableau des articulations : [articulation, mouvement décrit, joints, tâche, séquence, axe retenu, sens]."""
    lignes = []
    for code, a in ARTICULATIONS.items():
        for t in ("ANALYTIC1", "ANALYTIC2", "ANALYTIC3", "ANALYTIC4"):
            s = a["sens"][t]
            lignes.append([f"{a['nom']} ({code})", a["relatif"], a["joints"], f"{t} {TACHES[t].split(' (')[0].split(',')[0]}",
                           a["sequence"][t], a["axe"][t], {1: "+1", -1: "-1", None: "aucun"}[s]])
    return lignes


def texte(recette=None):
    """METHODES.txt : sections, tableau des articulations, conventions de signe, réglages de la recette si fournie."""
    out = ["Méthode du calcul biomécanique (pipeline MATLAB Shoulder_Dev, Protocol01, calcul COHORTE)",
           "Décrite d'après le code (methodes.py du registre, relu le 27.11.2026).", ""]
    for titre, lignes in SECTIONS:
        out += [titre.upper()] + [f"  {l}" for l in lignes] + [""]
    out.append("ARTICULATIONS (séquence d'Euler et axe retenu par tâche, sens du mouvement dans la convention du côté droit)")
    for l in tableau_articulations():
        out.append(f"  {l[0]:<30} {l[3]:<22} séquence {l[4]}  axe {l[5]:<34} sens {l[6]}")
    out += ["", "COURBES SIGNÉES ET ORIENTÉES, PAR ARTICULATION"] + [f"  {l}" for l in lignes_signes()]
    if recette:
        cr = (recette.get("traitement") or {}).get("centre_rotation") or {}
        out += ["", "RÉGLAGES DE CE CALCUL",
                f"  Centre de rotation : méthode {cr.get('methode', '?')}, essais de calibration {cr.get('essais_calibration', '?')}, "
                f"vue {cr.get('vue', '?')}"]
    return "\n".join(out) + "\n"


def _art_var(v):
    """('HT', 'amplitude' | 'pic', asym) depuis une variable Clinique / Fonctionnel / Quaternion (HT_deg, HT_ASYM_max_deg)."""
    asym = "_ASYM" in v
    base = v.replace("_ASYM", "")
    art = base.split("_")[0]
    return art, "pic" if base.endswith("_max_deg") else "amplitude" if base.endswith("_deg") else None, asym


def definir(cle):
    """Définition d'une variable de sortie : dict(definition, unite, articulation, tache, examen, sequence, axe, signe,
    source, fonction). Clés dom|..., res|source|tâche|examen|variable, courbe|source|tâche|articulation|mode."""
    p = cle.split("|")
    vide = {"definition": "", "unite": "", "articulation": "", "tache": "", "examen": "", "sequence": "", "axe": "",
            "signe": "", "source": "", "fonction": ""}
    if p[0] == "dom":
        _, dom, examen, groupe, col = (p + [""] * 5)[:5]
        return {**vide, "definition": f"{col} (domaine {dom}, groupe {groupe})", "examen": MOMENTS.get(examen, examen),
                "source": "Fiche du registre (PREOP, POSTOP) ou disponibilité des données ; règle de la colonne : dictionnaire des données du registre",
                "fonction": "fiches.py, domaines.py (registre)"}
    if p[0] == "courbe":
        _, source, tache, art, mode = (p + [""] * 5)[:5]
        a = ARTICULATIONS.get(art) or ARTICULATIONS.get(art[:2]) or {}
        d = {**vide, "unite": "degrés", "tache": TACHES.get(tache, tache), "articulation": a.get("nom", art),
             "sequence": a.get("sequence", {}).get(tache, ""), "axe": a.get("axe", {}).get(tache, ""),
             "fonction": MODULES.get(source.replace("Asym", ""), source),
             "source": "Pipeline MATLAB, calcul COHORTE (Valeurs\\Registre\\courbes.csv)"}
        if source == "Quaternion":
            d.update(definition=f"Angle 3D total {a.get('nom', art)} sur le cycle retenu, 101 points pré puis post", sequence="aucune (quaternion)",
                     axe="aucun", signe="aucun (0 à 180°)")
        elif source == "Brut":
            d.update(definition=f"Angle d'Euler {a.get('nom', art[:2])} autour de l'axe {art[-1]} sur le cycle retenu, 101 points pré puis post, "
                                "angle tel que ComputeKinematics.m le range (position 1 = X, 2 = Y, 3 = Z), sans la convention d'Orientation.m "
                                "(ni miroir de HT en flexion à gauche, ni recentrage), moyenne des cycles si aucun n'est retenu",
                     axe=art[-1], signe="brut", fonction=MODULES["Brut"])
        else:
            s = a.get("sens", {}).get(tache)
            d.update(definition=f"Courbe {a.get('nom', art)} sur le cycle retenu, 101 points pré puis post, "
                                + ("orientée (x sens du mouvement)" if mode == "orientee" else "signée"),
                     signe=signe(art, tache, oriente=mode == "orientee"))
        return d
    _, source, tache, moment, var = (p + [""] * 5)[:5]
    d = {**vide, "tache": TACHES.get(tache, tache), "examen": MOMENTS.get(moment, moment),
         "source": "Pipeline MATLAB, calcul COHORTE (Valeurs\\Registre\\resultats.csv)",
         "fonction": MODULES.get(source.replace("Asym", ""), "")}
    asym_txt = " de l'épaule controlatérale asymptomatique (séance retenue)" if source.endswith("Asym") else ""
    if source in ("Clinique", "Fonctionnel", "CliniqueAsym", "FonctionnelAsym", "Quaternion"):
        art, quoi, _ = _art_var(var)
        a = ARTICULATIONS.get(art, {})
        if var.startswith("Cycle"):
            d.update(definition=("Alerte du choix du cycle" if "Alert" in var else "Numéro du cycle retenu") + asym_txt,
                     fonction="Valeurs/BestCycle.m")
            return d
        d.update(articulation=a.get("nom", art), unite="degrés", sequence=a.get("sequence", {}).get(tache, ""),
                 axe=a.get("axe", {}).get(tache, ""), signe=signe(art, tache, oriente=True))
        if source == "Quaternion":
            d.update(definition=("Amplitude (maximum moins minimum)" if quoi == "amplitude" else "Pic (angle total maximal)")
                     + f" de l'angle 3D total {a.get('nom', art)}, cycle retenu", sequence="aucune (quaternion)", axe="aucun", signe="aucun (0 à 180°)")
        elif quoi == "amplitude":
            crb = "de la courbe orientée" if a.get("sens", {}).get(tache) is not None else "de la courbe signée (pas de sens fixe)"
            if art == "TXlat":
                crb = "du signal brut"
            d["definition"] = f"Amplitude {a.get('nom', art)} sur le cycle retenu : moyenne de 10 points autour du maximum {crb} moins son minimum" + asym_txt
        else:
            rot = tache in ("ANALYTIC3", "ANALYTIC4")
            d["definition"] = (f"Rotation {a.get('nom', art)} depuis le départ : moyenne de 10 points autour du maximum moins moyenne des 3 premiers points"
                               if rot else f"Pic {a.get('nom', art)} : moyenne de 10 points autour du maximum de la courbe orientée (angle atteint)") + asym_txt
        return d
    if source in ("Thorax", "ThoraxAsym"):
        sig, stat = (var.split("_") + [""])[:2]
        lib = {"Start": "au départ du cycle (3 premiers points)", "AtPeak": "au pic d'élévation HG", "Change": "variation, valeur au pic moins départ",
               "Min": "minimum sur le cycle", "Max": "maximum sur le cycle", "nCycles": "nombre de cycles disponibles"}.get(stat, stat)
        d.update(definition=("Flexion et extension" if sig == "TXflex" else "Inclinaison latérale") + f" du thorax, {lib}, cycle retenu" + asym_txt,
                 articulation="Thorax", unite="" if stat == "nCycles" else "degrés", sequence="ZXY",
                 axe="Z, flexion et extension" if sig == "TXflex" else "X, inclinaison latérale",
                 signe=("Extension positive, flexion négative" if sig == "TXflex" else "Positive = le tronc penche du côté opposé au bras"),
                 fonction="Valeurs/+Modules/Posture.m (feuilles Thorax_Flexion_Signed), Registre/ThoraxRows.m")
        return d
    if source in ("Posture", "PostureAsym"):
        d.update(fonction="Valeurs/+Modules/Posture.m, Core/Thorax/ComputeThoraxPosture.m",
                 **({"definition": "Inclinaison thoracique : angle TV8 vers CV7 par rapport à la verticale, moyenne des 100 premières images"
                     + (" (debout)" if tache == "CALIBRATION3" else " (assis, début de l'essai)") + asym_txt, "unite": "degrés", "articulation": "Thorax"}
                    if var.startswith("Inclination") else
                    {"definition": {"Protraction": "Protraction", "MedialRotation": "Rotation médiale",
                                    "AnteriorTilt": "Bascule antérieure"}[var.split("_")[0]]
                     + " de la scapula au repos, moyenne des 100 premières images de l'essai assis"
                     + (" ; la SIR du pipeline (sa valeur absolue, identique) est regroupée ici" if var.startswith("Protraction") else "")
                     + asym_txt,
                     "unite": "degrés", "articulation": "Scapulothoracique", "sequence": "YXZ",
                     "axe": {"Protraction": "Y", "MedialRotation": "X", "AnteriorTilt": "Z (signe inversé)"}[var.split("_")[0]],
                     "signe": {"Protraction": "Positive = protraction", "MedialRotation": "Positive = rotation médiale",
                               "AnteriorTilt": "Positive = bascule antérieure"}[var.split("_")[0]]}
                    if var.split("_")[0] in ("Protraction", "MedialRotation", "AnteriorTilt") else
                    {"definition": "Type de Moroder (A jusqu'à 36°, B jusqu'à 46°, C au-delà) d'après la valeur absolue de la protraction (SIR)" + asym_txt}))
        return d
    if source == "SHR":
        phase = "en montée" if "montee" in var else "en descente"
        d.update(fonction="Valeurs/+Modules/SHR.m, Core/SHR/ComputeSHR.m", articulation="Scapulohuméral", sequence="YXY",
                 **({"definition": ("Premier" if "_debut_" in var else "Dernier") + f" angle de HT de la plage 30 à 90° où la courbe "
                     f"de SHR {phase} existe (fin à 87° ou plus : le bras atteint 90°)", "unite": "degrés"}
                    if var.startswith("HT_debut") or var.startswith("HT_fin") else
                    {"definition": f"Rythme scapulohuméral {phase} (Robert-Lachaine et al. 2015) : moyenne de GH / ST entre 30 et 90° de HT ; 0 = HT n'atteint pas 30° depuis le repos, plage d'ajustement vide, courbe de zéros",
                     "unite": "ratio"} if var.startswith("SHR") else
                    {"definition": "Cycle retenu (BestCycle)", "unite": ""}))
        return d
    if source == "Douleur":
        d.update(definition="Douleur pendant la tâche (EVA, 0 à 10), colonne du côté de l'épaule", unite="points (0 à 10)",
                 source="Session.xlsx de la séance", fonction="build_db.py (registre)")
        return d
    if source.startswith("QualiteCoR"):
        d.update(definition=f"Qualité du centre de rotation SCoRE : {var}" + asym_txt)
        return d
    if source.startswith("QualiteCourbes"):
        d.update(definition=f"Verdict du contrôle de forme des courbes : {var}" + asym_txt)
        return d
    if source == "Eligibilite":
        d.update(definition=f"Éligibilité de l'épaule controlatérale (critères de Gill et al. 2020, douleur, antécédents) : {var}")
        return d
    d["definition"] = f"{source} {var}"
    return d


def colonne(cle):
    """Nom de colonne dans les fichiers de sortie (même règle que colonnesSortie de index.html, sans les suffixes de doublon)."""
    p = cle.split("|")
    if p[0] == "res":
        _, source, tache, moment, var = (p + [""] * 5)[:5]
        if source.endswith("Asym") and "ASYM" not in var:
            var += "_ASYM"
        return "_".join(x for x in (var, tache, moment.upper()) if x)
    if p[0] == "courbe":
        _, source, tache, art, mode = (p + [""] * 5)[:5]
        return f"{tache}_{art}_{source}" + ("_oriente" if mode == "orientee" else "") + " (feuille)"
    return f"{p[4] if len(p) > 4 else cle} ({p[2] if len(p) > 2 else ''})"


ENTETES_DICTIONNAIRE = ["Fichier", "Feuille", "Colonne", "Clé du registre", "Définition", "Unité", "Articulation", "Tâche",
                        "Examen", "Séquence d'Euler", "Axe retenu", "Signe", "Source", "Fonction"]
IDENTIFIANTS = [("Numéro", "Numéro de l'épaule dans le registre"), ("ID dossier", "Identifiant du dossier patient (sans nom)"),
                ("Côté", "Côté de l'épaule (R droit, L gauche)"),
                ("Dans la cohorte", "1 = épaule de la cohorte, 0 = épaule opérée hors cohorte gardée pour son épaule saine (option)")]


def dictionnaire(con, fichiers):
    """Lignes de dictionnaire_variables.xlsx : une par colonne (ou feuille de courbe) de chaque fichier de sortie.
    fichiers = [{nom, options, variables, colonnes}] : colonnes = [[feuille, colonne, clé]] telles que la page les a
    écrites (classeurFichier) ; à défaut, noms refaits depuis les clés (variables). con : registre (fiche_colonne)."""
    import json
    regles = {(g, c): (src, empl, regle) for g, c, src, empl, regle in
              con.execute("SELECT groupe, colonne, source, emplacement, regle FROM fiche_colonne")}
    lignes = []
    for f in fichiers:
        nom = f["nom"] + ".xlsx"
        cols = f.get("colonnes")
        if not cols:
            cles = json.loads(f.get("variables") or "[]")
            cols = [["", colonne(k), k] for k in cles]
        opts = f.get("options") or {}
        opts = json.loads(opts) if isinstance(opts, str) else opts
        for col, defi in IDENTIFIANTS:
            if col != "Dans la cohorte" or opts.get("asym_hors_cohorte"):
                lignes.append([nom, "toutes", col, "", defi] + [""] * 9)
        for feuille, n, k in cols:
            d = definir(k)
            if k.startswith("dom|"):
                g, c = (k.split("|") + [""] * 5)[3:5]
                src, empl, regle = regles.get((g, c), ("", "", ""))
                if src or regle:
                    d["source"] = " ; ".join(x for x in (src, empl) if x)
                    d["definition"] = f"{c} (groupe {g}) : {regle}" if regle else d["definition"]
            lignes.append([nom, feuille, n, k, d["definition"], d["unite"], d["articulation"], d["tache"], d["examen"],
                           d["sequence"], d["axe"], d["signe"], d["source"], d["fonction"]])
    return lignes
