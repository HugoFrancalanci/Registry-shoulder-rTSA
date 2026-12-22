"""Fiches PREOP et POSTOP (transposition des feuilles de Patient_classification).

Une valeur par épaule et par colonne, calculée depuis la source la plus fiable :
- REDCap (géométrie, classifications radiologiques, opération, prothèse,
  planning, intra-opératoire, simulation, complications), selon les règles
  des scripts export_redcap_preOP.py / export_redcap_postOP.py ;
- Session.xlsx (taille, masse, diagnostics et antécédents codés par mots-clés,
  du côté de l'épaule) ;
- le pipeline MATLAB (cinématique, posture) ;
- le registre (numéro, côté, mesures retenues ASA / CMS / EVA).
Quand la source vivante est vide, l'ancienne valeur de la feuille est reprise
(source « feuille »). « R » (à récupérer) = valeur absente.
"""
import datetime as dt
import re
import unicodedata


# ---------------------------------------------------------------------------
# Codage des diagnostics et antécédents (texte libre de Session.xlsx)
# ---------------------------------------------------------------------------
def norm(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"\s+", " ", s)


def cote_ligne(t):
    """Côté mentionné dans une ligne : 'G', 'D', 'GD' ou None (non précisé)."""
    t = norm(t)
    g, d = "gauche" in t, bool(re.search(r"\bdroit", t))
    return "GD" if g and d else "G" if g else "D" if d else None


def du_cote(lignes, cote):
    """Lignes qui concernent l'épaule (côté non précisé, même côté ou les deux)."""
    return [l for l in lignes if cote_ligne(l) in (None, cote, "GD")]


def _massive(t):
    return "massive" in t or "large" in t or ("epineux et" in t and "rupture du" in t)


def _coiffe(t):
    return (("rupture" in t or "lesion" in t) and "biceps" not in t) or "atteinte de coiffe" in t \
        or "echec de rep" in t or "pseudoparalysie" in t


# (colonne de la feuille, test sur le texte normalisé, règle affichée)
DIAGNOSTICS = [
    ("Rupture massive de coiffe", lambda t: _coiffe(t) and _massive(t),
     "rupture ou lésion de coiffe « massive », « large », ou de deux tendons (« rupture du sus-épineux et infra-épineux »)"),
    ("Rupture de coiffe", lambda t: _coiffe(t) and not _massive(t),
     "« rupture », « lésion » ou « atteinte » de coiffe non massive (biceps exclu), « échec de réparation », « pseudoparalysie »"),
    ("Omarthrose", lambda t: "omarthrose" in t or "arthrose gleno" in t or "erosion" in t or "interligne" in t or "mur post" in t,
     "« omarthrose », « arthrose gléno-humérale », ou signe d'usure glénoïdienne (« érosion », « interligne », « mur postérieur »)"),
    ("Fracture humérus", lambda t: "fracture" in t, "« fracture » (humérus proximal, trochiter, post-fracture)"),
    ("Luxation", lambda t: re.search(r"(?<!sub)luxation", t) is not None, "« luxation », subluxation exclue"),
    ("Ostéonécrose", lambda t: "necrose" in t, "« nécrose »"),
    ("Polyarthrose", lambda t: "polyarthrose" in t, "« polyarthrose »"),
    ("Polyarthrite rhumatoïde", lambda t: "polyarthrite" in t, "« polyarthrite »"),
    ("Descellement prothétique", lambda t: "descellement" in t, "« descellement »"),
    ("Atrophie du deltoïde", lambda t: "deltoid" in t, "« deltoïde »"),
    ("Hémarthrose", lambda t: "hemarthrose" in t, "« hémarthrose »"),
]
ANTECEDENTS = [
    ("Réinsertion tendons", lambda t: "reinsertion" in t, "« réinsertion »"),
    ("Réparation coiffe", lambda t: "reparation" in t and ("coiffe" in t or "tendon" in t), "« réparation » de la coiffe ou d'un tendon"),
    ("Suture coiffe", lambda t: "suture" in t, "« suture »"),
    ("Infiltration coiffe", lambda t: "infiltration" in t, "« infiltration »"),
    ("Ténodèse biceps", lambda t: "tenodese" in t, "« ténodèse »"),
    ("Ténotomie biceps", lambda t: "tenotomie" in t, "« ténotomie »"),
    ("Réparation fracture humérus", lambda t: "fracture" in t, "« fracture » (réparée, ostéosynthèse de fracture)"),
    ("Ostéosynthèse", lambda t: "osteosynthese" in t, "« ostéosynthèse »"),
    ("Prothèse inversée", lambda t: "invers" in t, "« inversée »"),
    ("Prothèse totale", lambda t: ("prothese totale" in t or "arthroplastie totale" in t or "anatomique" in t) and "invers" not in t,
     "« prothèse / arthroplastie totale » ou « anatomique », non inversée"),
    ("Hémiarthroplastie", lambda t: "hemi" in t, "« hémi(arthroplastie) »"),
    ("Arthroscopie", lambda t: "arthroscopi" in t, "« arthroscopie / arthroscopique »"),
    ("Conservateur", lambda t: "conservat" in t, "« conservateur »"),
]


# Quand une même ligne cite plusieurs catégories, la plus spécifique l'emporte
PRIORITE_DIAG = ["Rupture massive de coiffe", "Rupture de coiffe", "Omarthrose", "Fracture humérus", "Ostéonécrose", "Luxation",
                 "Polyarthrose", "Polyarthrite rhumatoïde", "Descellement prothétique", "Atrophie du deltoïde", "Hémarthrose"]
PRIORITE_ANT = ["Prothèse inversée", "Prothèse totale", "Hémiarthroplastie", "Ostéosynthèse", "Réparation fracture humérus",
                "Réinsertion tendons", "Réparation coiffe", "Suture coiffe", "Ténodèse biceps", "Ténotomie biceps",
                "Infiltration coiffe", "Arthroscopie", "Conservateur"]


def coder_tout(lignes, tests):
    """Codage de tous les éléments (décision du 23.11.2026) : chaque colonne vaut 1 si au moins une ligne du côté de
    l'épaule correspond à sa catégorie ; une ligne peut en cocher plusieurs. Renvoie {colonne: (0|1, lignes)}."""
    out = {}
    for col, test, _ in tests:
        hits = [l for l in lignes if test(norm(l))]
        out[col] = (int(bool(hits)), " | ".join(hits) or None)
    return out


# Indication chirurgicale REDCap : code sort_diag_princ (libellés déduits du champ texte « indication », 168/169
# concordants), sinon le texte « indication » corrigé
INDICATIONS_REDCAP = {"1": "Arthrose primaire", "2": "Arthropathie de coiffe", "4": "Trauma", "5": "Séquelle de trauma",
                      "6": "Arthrose secondaire", "7": "Instabilité", "8": "Ostéonécrose", "99": "Autre"}
TEXTE_INDICATION = {"arthropatie de coiffe": "Arthropathie de coiffe", "osteonecrose": "Ostéonécrose",
                    "sequelle de trauma": "Séquelle de trauma", "instabilite": "Instabilité"}


def indication_redcap(rc):
    code, texte = rc.val("sort_diag_princ"), rc.val("indication")
    if code in INDICATIONS_REDCAP:
        return INDICATIONS_REDCAP[code], f"sort_diag_princ = {code}" + (f" · indication = {texte}" if texte else "")
    if texte:
        return TEXTE_INDICATION.get(norm(texte), texte), f"indication = {texte}"
    return None, None


def coder(lignes, tests, priorite=None):
    """Codage d'un seul élément principal, comme l'ancienne feuille : la première ligne qui correspond à
    une catégorie la détermine (priorité entre catégories citées sur la même ligne).
    Renvoie ({colonne: (0|1, détail)}, ligne principale)."""
    ordre = priorite or [c for c, _, _ in tests]
    test_de = {c: t for c, t, _ in tests}
    principal, ligne = None, None
    for l in lignes:
        hits = [c for c in ordre if test_de[c](norm(l))]
        if hits:
            principal, ligne = hits[0], l
            break
    out = {}
    for col, test, _ in tests:
        autres = [l for l in lignes if test(norm(l))]
        if col == principal:
            out[col] = (1, ligne)
        else:
            out[col] = (0, ("Cité, non principal : " + " | ".join(autres)) if autres else None)
    return out, ligne


# ---------------------------------------------------------------------------
# REDCap
# ---------------------------------------------------------------------------
MORPHO_LABELS = {
    "rxpreop_kellgren_arthro": {"1": "0", "2": "1", "3": "2", "4": "3", "5": "4"},
    "rxpreop_samilson_arthro": {"0": "0", "1": "1", "2": "2", "3": "3"},
    # 3 = B0 : correspondance du script de Florent (export_florent_preOP.py), retenue par l'utilisateur le 29.11.2026
    "rxpreop_walch_arthro": {"1": "A1", "2": "A2", "3": "B0", "4": "B1", "5": "B2", "6": "B3", "7": "C", "9": "D"},
    "rxpreop_hamada_arthro": {"1": "0", "2": "1", "3": "2", "4": "3", "5": "4a", "6": "4b", "7": "5"},
    "rxpreop_favard_arthro": {"1": "E0", "2": "E1", "3": "E2", "4": "E3", "5": "E4"},  # confirmé dans REDCap (24.11.2026)
}
OPERATEUR = "Nicolas Holzer"  # toujours, quel que soit nomoperateur1 dans REDCap
MARQUES = {"1": "Medacta Shoulder System", "2": "Tornier Aequalis Reverse FX", "3": "Tornier Ascend Flex",
           "4": "Tornier Aequalis Reverse", "5": "Biomet Comprehensive", "6": "Depuy Xtend", "7": "Smith & Nephew Neer III"}
COMPLICATIONS = {"AZ": "46", "BA": "47", "BB": "48", "BC": "50", "BD": "40", "BE": "49", "BF": "43", "BG": "42", "BH": "39"}
LIBELLES_COMPLICATIONS = {
    "36": "Hématome", "37": "Déhiscence de plaie", "38": "Infection", "39": "Raideur", "40": "Insuffisance rotateurs externes",
    "41": "Douleurs persistantes", "42": "Lésion vasculaire", "43": "Lésion nerveuse", "44": "Notching", "45": "Instabilité",
    "46": "Fracture périprothétique humérus", "47": "Fracture périprothétique omoplate", "48": "Fracture acromiale",
    "49": "Décompensation arthropathie AC", "50": "Descellement composant glénoïdien", "51": "Descellement composant huméral",
    "52": "Lésion deltoïde", "53": "Thrombose veineuse profonde", "54": "Embolie pulmonaire", "55": "Décès"}


# Greffon osseux BIO-RSA (ortho_croarthro_biorsa) : angle du greffon ; sans code, toujours un greffon (règle du 24.11.2026)
BIORSA = {"1": "Aucun", "2": "10°", "3": "15°", "4": "20°", "5": "30°"}
BIORSA_DEFAUT = "Greffon, angle non renseigné"
TYPES_STEM = {"short": 1, "standard": 2, "long160": 3}
TYPES_GLENOSPHERE = {"standard": 1, "inferior eccentric 2mm": 2}
VIDES = ("", "-", "/", "n/a", "na", "r")  # valeurs qui veulent dire « pas de valeur » (R : à récupérer)
# Force du dynamomètre absente de Session.xlsx (2022 et début 2023 : jamais notée) : ni valeur ni « à récupérer »
FORCE_NON_MESUREE = "Non mesurée"


def nombre_texte(v):
    """'43' -> '43', '43.0' -> '43', '-3.5' -> '-3.5' ; '-', '/', 'N/A' -> None ; texte laissé tel quel."""
    if v is None:
        return None
    s = str(v).strip()
    if s.lower() in VIDES:
        return None
    try:
        f = float(s)
    except ValueError:
        return s
    return str(int(f)) if f.is_integer() else str(round(f, 4))


class Redcap:
    """Toutes les lignes (événements, instruments répétés) d'un dossier REDCap."""

    def __init__(self, lignes):
        self.lignes = lignes or []

    def val(self, champ, evenement=None):
        for r in self.lignes:
            if evenement and r.get("redcap_event_name") != evenement:
                continue
            v = (r.get(champ) or "").strip()
            if v:
                return v
        return None

    def coche(self, code):
        """Case de arthro_comppostop_type (instrument répété complication_postop, créé seulement quand une
        complication est déclarée) : 1 si cochée sur une instance, 0 sinon, None (R) sans dossier REDCap."""
        if not self.lignes:
            return None
        return int(any((r.get(f"arthro_comppostop_type___{code}") or "").strip() == "1" for r in self.lignes))


# ---------------------------------------------------------------------------
# Colonnes des deux feuilles : (lettre, groupe, colonne, source, emplacement, règle)
# ---------------------------------------------------------------------------
def _patient(post):
    cols = [
        ("A", "Patient", "Numéro", "Registre", "Table epaule", "Numéro de l'épaule dans la cohorte"),
        ("B", "Patient", "ID", "Fichier de recrutement", "RSA : colonnes C et D", "Initiales prénom puis nom"),
        ("C", "Patient", "Âge", "Session.xlsx", "« Date de n. » et date de la séance", "(date de séance - naissance) / 365,25, 2 décimales"),
        ("D", "Patient", "Genre", "Session.xlsx", "« Genre »", "1 femme, 0 homme"),
        ("E", "Patient", "Taille", "Session.xlsx", "« Taille » de la séance", None),
        ("F", "Patient", "Masse", "Session.xlsx", "« Poids » de la séance", None),
        ("G", "Patient", "IMC", "Calcul", "Masse / (Taille / 100)²", "2 décimales"),
        ("H", "Patient", "ASA", "REDCap", "classeasa", "Mesure retenue du registre"),
        ("I", "Patient", "CMS", "REDCap", "cms_total, événement " + ("fuy1_arm_1" if post else "pre_operative_arm_1"), "Mesure retenue du registre"),
        ("J", "Patient", "EVA", "Session.xlsx", "Douleur des 4 tâches ANALYTIC, côté de l'épaule", "Mesure retenue du registre"),
        ("K", "Patient", "Latéralité", "Registre", "Côté de l'épaule", "1 gauche, 0 droite"),
    ]
    if post:
        cols.append(("L", "Patient", "Suivi", "Calcul", "Dates des dossiers de séance pré et post",
                     "(séance post - séance pré) / 365,25, 2 décimales, comme l'ancienne feuille"))
    return cols


CINE = [("Humérogravitaire", "Fonctionnel", "HG_deg"), ("Humérothoracique", "Clinique", "HT_deg"),
        ("Glénohumérale", "Fonctionnel", "GH_deg"), ("Scapulothoracique", "Fonctionnel", "ST_deg"),
        ("Thoracique", "Fonctionnel", "TX_deg")]
TACHE_CINE = "ANALYTIC1"
# La cinématique a sa propre section (Biomécanique) : plus de colonnes dans les fiches (décision du 21.11.2026)
CINE_DANS_FICHES = False
TACHE_POSTURE = "ANALYTIC2"  # celle de l'ancienne feuille (364/364 valeurs identiques)
REGLE_CINE = ("Contribution en degrés à l'élévation sagittale (ANALYTIC1), cycle retenu par le pipeline "
              "(résultats Clinique pour HT, Fonctionnel pour les autres)")
MORPHO = [("Kellgren et Lawrence", "rxpreop_kellgren_arthro"), ("Samilson Prieto", "rxpreop_samilson_arthro"),
          ("Walch", "rxpreop_walch_arthro"), ("Hamada", "rxpreop_hamada_arthro")]
MORPHO_PREOP = MORPHO + [("Favard", "rxpreop_favard_arthro")]  # colonne BG, vide dans l'ancienne feuille


def morpho_de(post):
    return MORPHO if post else MORPHO_PREOP
GEOMETRIE = [("Diamètre tête humérale", "mys_hum_preop_head_diam"), ("Inclinaison humérale", "mys_hum_preop_incl"),
             ("Retroversion humérale", "mys_hum_preop_retro"), ("Subluxation humérale", "mys_hum_preop_sublux"),
             ("Inclinaison glénoïdienne", "mys_glen_preop_sup_incl"), ("Retroversion glénoïdienne", "mys_glen_preop_retrov")]
PLANNING = [("Inclinaison coupe humérale", "mys_hum_plan_incl"), ("Retroversion humérale", "mys_hum_plan_retro"),
            ("liner inclinaison", "mys_hum_plan_rev_liner_incl"), ("Taille stem", "mys_hum_plan_stem_size"),
            ("Type stem", "mys_hum_plan_imp_type"), ("Inclinaison glénoïdienne", "mys_glen_plan_sup_incl"),
            ("Version glénoïdienne", "mys_glen_plan_retrov"), ("Offset médial glénoïde", "mys_glen_plan_med_off"),
            ("Taille glénosphère", "mys_glen_imp_gs_size"), ("Type de glenosphère", "mys_glen_imp_gs_type")]
SIMULATION = [("Distalisation CoR", "my3d_humeral_dist"), ("Antériorisation CoR", "my3d_humeral_ant"),
              ("Latéralisation CoR", "my3d_humeral_lat"), ("Flexion", "my3d_max_flex"), ("Abduction", "my3d_max_abd")]
# Posture au repos : inclinaison thoracique, les trois angles de la scapula, puis le type de Moroder (09.12.2026). La SIR
# du pipeline (SIR_deg, valeur absolue de la protraction, identique pour toute la cohorte) est regroupée sous
# Protraction_deg (FUSION, appliquée par build_db.py à la lecture de resultats.csv). ORDRE_POSTURE : ordre de ces
# variables partout dans le registre (catalogue des variables de sortie, résumés du pipeline). Lettres des fiches :
# BH à BL (PREOP), BU à BY (POSTOP, greffon BIO-RSA déplacé en BZ), Z à AD (ASYMPTO), vides dans l'ancienne feuille
# sauf l'inclinaison.
POSTURE = [("Inclinaison thoracique", "Inclination_deg"), ("Protraction", "Protraction_deg"),
           ("Rotation médiale", "MedialRotation_deg"), ("Bascule antérieure", "AnteriorTilt_deg"), ("Moroder", "Moroder")]
ORDRE_POSTURE = {var: k for k, (_, var) in enumerate(POSTURE)}
FUSION = {"SIR_deg": "Protraction_deg"}
# Précision de la règle de chaque colonne de posture (fiches PREOP, POSTOP et ASYMPTO)
REGLE_POSTURE = {
    "Inclination_deg": " ; angle TV8 vers CV7 par rapport à la verticale, assis au début de l'essai",
    "Protraction_deg": " ; angle ST autour de Y (YXZ), positive = protraction ; la SIR du pipeline (sa valeur absolue) "
                       "est regroupée ici",
    "MedialRotation_deg": " ; angle ST autour de X (YXZ), positive = rotation médiale",
    "AnteriorTilt_deg": " ; angle ST autour de Z changé de signe (YXZ), positive = bascule antérieure",
    "Moroder": " ; type A jusqu'à 36°, B jusqu'à 46°, C au-delà, d'après la valeur absolue de la protraction"}
# Douleur de chaque tâche, côté de l'épaule (Session.xlsx, mesures « EVA ANALYTIC1 »... du registre) : colonnes CA à
# CH des deux feuilles, ajoutées à la fin pour ne pas décaler les lettres des critères de projets
EVA_TACHES = [(f"EVA {n} {k}", f"EVA {t}{k}", ligne) for t, n, lignes in (
    ("ANALYTIC", "Analytical", ("Elevation_sagittal", "Elevation_coronal", "Rotation_external", "Rotation_internal")),
    ("FUNCTIONAL", "Functional", ("Arm_mouth", "Arm_head", "Arm_top", "Arm_back"))) for k, ligne in enumerate(lignes, start=1)]


def lettres(debut, n):
    """n lettres de colonne Excel à partir de debut ('AP', 6) -> ['AP', ..., 'AU']."""
    def num(s):
        k = 0
        for ch in s:
            k = k * 26 + ord(ch) - 64
        return k

    def let(k):
        s = ""
        while k:
            k, r = divmod(k - 1, 26)
            s = chr(65 + r) + s
        return s
    return [let(num(debut) + i) for i in range(n)]


def colonnes(feuille):
    post = feuille == "POSTOP"
    cols = _patient(post)
    if not post:
        cols.append(("M", "Pathologie", "Pathologie", "Session.xlsx", "Diagnostics (lignes 13 à 17) de la séance pré",
                     "1 si au moins un diagnostic"))
        cols.append(("Y", "Pathologie", "Indication (REDCap)", "REDCap", "sort_diag_princ, sinon indication",
                     "Indication chirurgicale, diagnostic de référence : 1 arthrose primaire, 2 arthropathie de coiffe, "
                     "4 trauma, 5 séquelle de trauma, 6 arthrose secondaire, 7 instabilité, 8 ostéonécrose, 99 autre. "
                     "Vide si REDCap ne la donne pas : les diagnostics de Session.xlsx font foi."))
        principal = "Tous les diagnostics du côté de l'épaule (ou sans côté) : chaque colonne à 1 si une ligne correspond. "
        for l, (c, _, r) in zip(lettres("N", 11), DIAGNOSTICS):
            cols.append((l, "Pathologie", c, "Session.xlsx", "Diagnostics de la séance pré", principal + r))
        cols.append(("Z", "État pré-opératoire", "Antécédents", "Session.xlsx",
                     "Antécédents chirurgicaux (lignes 23 à 27) de la séance pré", "1 si au moins un antécédent du côté de l'épaule"))
        principal = ("Tous les antécédents du côté de l'épaule : chaque colonne à 1 si une ligne correspond ; une ligne peut "
                     "en cocher plusieurs (ex. arthroscopie avec suture). ")
        for l, (c, _, r) in zip(lettres("AA", 13), ANTECEDENTS):
            cols.append((l, "État pré-opératoire", c, "Session.xlsx", "Antécédents de la séance pré", principal + r))
        cols.append(("AN", "État pré-opératoire", "Date", "Session.xlsx", "Antécédents du côté de l'épaule",
                     "Année la plus récente des antécédents du côté de l'épaule ; « - » sans antécédent ; R si aucune "
                     "année n'est écrite"))
        for l, (c, f) in zip(lettres("AP", 6), GEOMETRIE):
            cols.append((l, "Géométrie articulaire pré-opératoire", c, "REDCap", f,
                         "Planification MyShoulder ; « - », « N/A » → R ; diamètre > 90 et inclinaison < 90 : valeurs "
                         "inversées dans REDCap, remises à leur place et signalées"))
        cine, morpho, posture = "AW", "BC", "BH"
    else:
        cols += [("N", "Opération", "Date", "REDCap", "jourinterv", None),
                 ("O", "Opération", "Durée séjour", "REDCap", "dureesejourjour", None),
                 ("P", "Opération", "Durée intervention", "REDCap", "dureeintervmin", None),
                 ("Q", "Opération", "Opérateur", "Règle", "Registre",
                  "Toujours Nicolas Holzer (chirurgien de l'étude), REDCap non lu"),
                 ("S", "Prothèse", "Type", "REDCap + Session.xlsx",
                  "ortho_croarthro_revision ; antécédents et diagnostics de la séance pré",
                  "1 primaire, 0 révision : révision si REDCap l'indique ou si une prothèse (arthroplastie, hémi, révision) "
                  "est déjà notée du côté de l'épaule"),
                 ("T", "Prothèse", "Naviguation", "REDCap", "nxtar_syst_impl", "« NextAR Camera » dès que renseigné"),
                 ("U", "Prothèse", "Marque", "REDCap", "ortho_croarthro_model, sinon nxtar_syst_impl",
                  "1 → Medacta Shoulder System, … ; champ vide : système implanté noté dans nxtar_syst_impl"),
                 ("BZ", "Technique chirurgicale", "Greffon osseux (BIO-RSA)", "REDCap", "ortho_croarthro_biorsa",
                  "Angle du greffon : 1 aucun, 2 10°, 3 15°, 4 20°, 5 30° ; sans code, toujours un greffon "
                  "(« Greffon, angle non renseigné ») ; colonne absente de l'ancienne feuille")]
        code = {"mys_hum_plan_imp_type": " ; Short 1, Standard 2, Long160 3",
                "mys_glen_imp_gs_type": " ; Standard 1, inferior eccentric 2mm 2"}
        for l, (c, f) in zip(lettres("W", 10), PLANNING):
            cols.append((l, "Planning", c, "REDCap", f + "_prim", "Valeur planifiée ; « - », « / », « N/A » → R" + code.get(f, "")))
        for l, (c, f) in zip(lettres("AH", 5), SIMULATION):
            cols.append((l, "Simulation", c, "REDCap", f, "« - » → R"))
        for l, (c, f) in zip(lettres("AN", 10), PLANNING):
            cols.append((l, "Paramètres intra-opératoires", c, "REDCap", f + "_def",
                         "Valeur définitive ; « - » (identique au plan) → valeur planifiée" + code.get(f, "")))
        cols.append(("AY", "État post-opératoire", "Complications", "REDCap", "arthro_comppostop_type (toutes les cases)",
                     "1 si une case est cochée sur une instance du formulaire répété complication_postop ; 0 sans "
                     "instance (aucune complication déclarée) ; R sans dossier REDCap"))
        noms = {"AZ": "Fracture périprothétique humérus", "BA": "Fracture périprothétique scapula", "BB": "Fracture acromiale",
                "BC": "Descellement glenosphère", "BD": "Insuffisance rotateurs", "BE": "Decompensation arthropathie AC",
                "BF": "Lésion nerveuse", "BG": "Lésion vasculaire", "BH": "Raideur"}
        for l, code in COMPLICATIONS.items():
            cols.append((l, "État post-opératoire", noms[l], "REDCap", f"arthro_comppostop_type___{code}",
                         f"Case « {LIBELLES_COMPLICATIONS[code]} »"))
        cine, morpho, posture = "BJ", "BP", "BU"
    moment = "post-opératoire" if post else "pré-opératoire"
    if CINE_DANS_FICHES:
        for l, (c, src, var) in zip(lettres(cine, 5), CINE):
            cols.append((l, f"Cinématique {moment}", c, "Pipeline MATLAB", f"Registre/resultats.csv : {src} / {TACHE_CINE} / {var}", REGLE_CINE))
    for l, (c, f) in zip(lettres(morpho, 5), morpho_de(post)):
        cols.append((l, "Classification morphologique", c, "REDCap", f, "Radiographie pré-opératoire"
                     + (" ; codes REDCap 1 E0 migration humérale supérieure sans érosion, 2 E1 érosion concentrique, "
                        "3 E2 érosion à prédominance du pôle supérieur, 4 E3 érosion globale supérieure, "
                        "5 E4 érosion à prédominance inférieure" if c == "Favard" else " (même valeur au post)")))
    for l, (c, var) in zip(lettres(posture, len(POSTURE)), POSTURE):
        cols.append((l, "Classification posturale", c, "Pipeline MATLAB",
                     f"Registre/resultats.csv : Posture / {TACHE_POSTURE} / {var}",
                     f"Modules.Posture (Valeurs/+Modules/Posture.m), tâche {TACHE_POSTURE} ; sinon valeur saisie" + REGLE_POSTURE[var]))
    for l, (c, _, ligne) in zip(lettres("CA", 8), EVA_TACHES):
        cols.append((l, "Patient", c, "Session.xlsx", f"Ligne {ligne}, côté de l'épaule",
                     "Douleur de la tâche (0 à 10), même règle de colonne que l'EVA"))
    return cols


def colonnes_asympto():
    # Pas de CMS pour l'épaule asymptomatique (colonne I retirée, décision du 24.11.2026) ; K remplacée plus bas
    cols = [c for c in _patient(False) if c[0] not in ("I", "K")]
    cols += [("K", "Patient", "Latéralité", "AsymptomaticSelection", "Registre : liste des épaules asymptomatiques (page Exports pour le pipeline)", "Côté de l'épaule asymptomatique : 1 gauche, 0 droite"),
             ("L", "Patient", "Condition", "AsymptomaticSelection", "Registre : liste des épaules asymptomatiques (page Exports pour le pipeline)",
              "Séance retenue (PRE ou POST) ; les colonnes Patient sont celles de cette séance")]
    cols = [(l, g, c, s, e, (r or "") + (" (épaule opérée, séance retenue)" if l in "HJ" else "") or None) for l, g, c, s, e, r in cols]
    cols += [
        ("N", "Épaule controlatérale", "Amplitude humérogravitaire", "Pipeline MATLAB",
         "Registre/resultats.csv : Eligibilite / HG_Max_deg", "Max des amplitudes HG d'ANALYTIC1 et ANALYTIC2 (critère de Gill et al. 2020)"),
        ("O", "Épaule controlatérale", "Mouvement", "Pipeline MATLAB",
         "Registre/resultats.csv : Eligibilite / HG_ANALYTIC1_deg et HG_ANALYTIC2_deg", "Flexion si ANALYTIC1 donne le max, sinon Abduction"),
        ("P", "Épaule controlatérale", "SCoRE (mm)", "Pipeline MATLAB", "Registre/resultats.csv : QualiteCoRAsym / SCoRE_Residual_mean_mm",
         "Résidu moyen du SCoRE en mm, une décimale (remplace le flag OK / A verifier, décision du 25.11.2026)"),
        ("Q", "Épaule controlatérale", "EVA", "Session.xlsx", "Douleur des 4 tâches ANALYTIC, côté asymptomatique, séance retenue", None),
        ("R", "Épaule controlatérale", "Antécédents", "Session.xlsx",
         "Diagnostics, interventions prévues et antécédents des séances pré et post",
         "« Aucun » si aucune ligne ne cite le côté asymptomatique (ou « bilatéral »), sinon les lignes"),
        ("S", "Épaule controlatérale", "Force (kg)", "Session.xlsx",
         "Feuille Cinesiologie : Isometric_right ou Isometric_left selon le côté asymptomatique, séance retenue",
         "Force du dynamomètre notée par l'opérateur, en kg (les deux côtés sont mesurés à chaque séance)"),
    ]
    for l, (c, src, var) in zip(lettres("T", 5), CINE if CINE_DANS_FICHES else []):
        cols.append((l, "Cinématique controlatérale", c, "Pipeline MATLAB",
                     f"Registre/resultats.csv : {src}Asym / {TACHE_CINE} / {var.replace('_deg', '_ASYM_deg')}",
                     "Contribution en degrés à l'élévation sagittale (ANALYTIC1), cycle retenu, condition de AsymptomaticSelection"))
    for l, (c, var) in zip(lettres("Z", len(POSTURE)), POSTURE):
        cols.append((l, "Classification posturale", c, "Pipeline MATLAB",
                     f"Registre/resultats.csv : PostureAsym / {TACHE_POSTURE} / {var}",
                     f"Modules.Posture (Valeurs/+Modules/Posture.m), tâche {TACHE_POSTURE} ; sinon valeur saisie" + REGLE_POSTURE[var]))
    return cols


FEUILLES = {"PREOP": colonnes("PREOP"), "POSTOP": colonnes("POSTOP"), "ASYMPTO": colonnes_asympto()}


def calculer_asympto(ep):
    """ep : comme calculer(), plus cote_asym, condition, elig (ligne d'éligibilité), score_mm (résidu SCoRE), func / clin
    ({variable: valeur} ANALYTIC1), posture ({variable: valeur}), seances_textes (lignes de toutes les séances)."""
    base = calculer("PREOP" if ep["condition"] == "PRE" else "POSTOP", {**ep, "cote": ep["cote"]})
    v = {l: base[l] for l in "ABCDEFGHJ"}  # sans I : pas de CMS pour l'épaule asymptomatique
    v["K"] = ("1" if ep["cote_asym"] == "G" else "0", "selection", None)
    v["L"] = (ep["condition"], "selection", None)

    def met(l, val, src, detail=None):
        v[l] = (None if val is None or val == "" else str(val), src, detail)

    el = ep.get("elig") or {}
    a1, a2, mx = _float(el.get("HG_ANALYTIC1_deg")), _float(el.get("HG_ANALYTIC2_deg")), _float(el.get("HG_Max_deg"))
    met("N", round(mx, 1) if mx is not None else None, "pipeline")
    met("O", ("Flexion" if (a1 or -1) >= (a2 or -1) else "Abduction") if mx is not None else None, "pipeline")
    mm = _float(ep.get("score_mm"))
    met("P", round(mm, 1) if mm is not None else None, "pipeline")
    s = (ep.get("seance") or {}).get("info") or {}
    idx = 0 if ep["cote_asym"] == "D" else 1
    dl = s.get("douleur") or {}
    # Ancien modèle de Session.xlsx (2022) : colonne B seulement, pour l'épaule examinée ; l'autre côté n'est pas noté
    ancien = dl and all(x[1] is None for x in dl.values()) and s.get("cote") == ep["cote"] != ep["cote_asym"]
    vals = [] if ancien else [x[idx] for x in dl.values() if x[idx] is not None]
    met("Q", nombre_texte(round(sum(vals) / len(vals), 4)) if vals else None, "session")
    lignes =[l for l in ep.get("seances_textes") or [] if cote_ligne(l) in (ep["cote_asym"], "GD") or "bilat" in norm(l)]
    met("R", " | ".join(dict.fromkeys(lignes)) if lignes else "Aucun", "session")
    kg = (s.get("force") or {}).get(ep["cote_asym"])
    met("S", nombre_texte(kg) if kg is not None else FORCE_NON_MESUREE if s else None, "session")
    for l, (_, src, var) in zip(lettres("T", 5), CINE):
        x = (ep.get("clin") if src == "Clinique" else ep.get("func") or {}) or {}
        y = _float(x.get(var.replace("_deg", "_ASYM_deg")))
        met(l, round(y, 2) if y is not None else None, "pipeline")
    for l, (_, var) in zip(lettres("Z", len(POSTURE)), POSTURE):
        met(l, nombre_texte((ep.get("posture") or {}).get(var)), "pipeline")
    return v


# ---------------------------------------------------------------------------
# Calcul d'une fiche
# ---------------------------------------------------------------------------
def _date(s):
    try:
        return dt.date.fromisoformat(str(s)[:10])
    except (TypeError, ValueError):
        return None


def _float(x):
    try:
        return float(x)
    except (TypeError, ValueError):
        return None


def annees(d1, d0):
    return round((d1 - d0).days / 365.25, 2) if d1 and d0 else None


def calculer(feuille, ep):
    """ep : dict avec numero, cote, prenom, nom, naissance, sexe, seance (dict date/info/dossier du moment),
    seance_pre (idem), rc (Redcap), mesures {variable: (valeur, source)}, resultats {(source, tache, moment, var): v}.
    Renvoie {lettre: (valeur, source, detail)} ; valeur None = R."""
    post = feuille == "POSTOP"
    moment = "post" if post else "pre"
    s, rc = ep.get("seance") or {}, ep["rc"]
    info = s.get("info") or {}
    v = {}

    def met(l, val, src, detail=None):
        v[l] = (None if val is None or val == "" else str(val), src, detail)

    met("A", ep["numero"], "registre")
    met("B", (str(ep.get("prenom") or "").strip()[:1] + str(ep.get("nom") or "").strip()[:1]).upper() or None, "tuteur")
    met("C", annees(_date(s.get("date")), _date(ep.get("naissance"))), "session")
    met("D", {"F": 1, "M": 0}.get(ep.get("sexe")), "session")
    t, m = info.get("taille"), info.get("masse")
    met("E", nombre_texte(t), "session")
    met("F", nombre_texte(m), "session")
    met("G", round(m / (t / 100) ** 2, 2) if t and m else None, "calcul")
    for l, var in (("H", "ASA"), ("I", "CMS"), ("J", "EVA")):
        val, src = ep["mesures"].get(var, (None, None))
        met(l, nombre_texte(val), src or "registre")
    met("K", 1 if ep["cote"] == "G" else 0, "registre")
    if post:
        met("L", annees(_date((ep.get("seance") or {}).get("date")), _date((ep.get("seance_pre") or {}).get("date"))), "calcul")

    if not post:
        pre = (ep.get("seance_pre") or {}).get("info") or {}
        diag = pre.get("diagnostics") or []
        ant_toutes = pre.get("antecedents") or []
        diag_c, ant = du_cote(diag, ep["cote"]), du_cote(ant_toutes, ep["cote"])
        met("M", 1 if diag else None, "session", " | ".join(diag) or None)
        ind, ind_detail = indication_redcap(rc)
        met("Y", ind, "redcap", ind_detail)
        codes = coder_tout(diag_c, DIAGNOSTICS)
        for l, (val, detail) in zip(lettres("N", 11), codes.values()):
            met(l, val, "session", detail)
        met("Z", int(bool(ant)), "session", " | ".join(ant) or None)
        codes = coder_tout(ant, ANTECEDENTS)
        for l, (val, detail) in zip(lettres("AA", 13), codes.values()):
            met(l, val, "session", detail)
        ans = [a for t_ in ant for a in re.findall(r"\b(19\d\d|20\d\d)\b", t_)]  # année la plus récente
        met("AN", max(ans) if ans else (None if ant else "-"), "session", " | ".join(ant) or None)
        for l, (_, f) in zip(lettres("AP", 6), GEOMETRIE):
            met(l, nombre_texte(rc.val(f)), "redcap")
        diam, incl = _float(v["AP"][0]), _float(v["AQ"][0])
        if diam and incl and diam > 90 > incl:  # diamètre (~40-55 mm) et inclinaison (~120-145°) saisis l'un pour l'autre
            v["AP"], v["AQ"] = ((v["AQ"][0], "redcap", "Corrigé : diamètre et inclinaison inversés dans REDCap "
                                 f"(mys_hum_preop_head_diam = {v['AP'][0]}, mys_hum_preop_incl = {v['AQ'][0]})"),
                                (v["AP"][0], "redcap", "Corrigé : diamètre et inclinaison inversés dans REDCap"))
        cine, morpho, posture = "AW", "BC", "BH"
    else:
        j = re.sub(r"\D", "", rc.val("jourinterv") or "")
        met("N", f"{j[:4]}-{j[4:6]}-{j[6:8]}" if len(j) >= 8 else None, "redcap")
        met("O", nombre_texte(rc.val("dureesejourjour")), "redcap")
        met("P", nombre_texte(rc.val("dureeintervmin")), "redcap")
        met("Q", OPERATEUR, "regle")  # règle définitive (décision du 21.11.2026) : chirurgien de l'étude
        # Type : 1 primaire, 0 révision (prothèse déjà posée sur cette épaule)
        pre = (ep.get("seance_pre") or {}).get("info") or {}
        prot = [l for l in du_cote((pre.get("antecedents") or []) + (pre.get("diagnostics") or []), ep["cote"])
                if re.search(r"prothe|arthro?plastie|hemi|revision", norm(l))
                and not re.search(r"arthroscop|hanche|genou", norm(l))]
        rev = rc.val("ortho_croarthro_revision")
        if rev == "1" or prot:
            met("S", 0, "redcap" if rev == "1" else "session",
                " | ".join(prot) or "ortho_croarthro_revision = 1")
        else:
            met("S", 1, "redcap" if rev == "0" else "session",
                "ortho_croarthro_revision = 0" if rev == "0" else "Aucune prothèse antérieure sur cette épaule (Session.xlsx)")
        met("T", "NextAR Camera" if rc.val("nxtar_syst_impl") else None, "redcap")
        mq, nav = rc.val("ortho_croarthro_model"), rc.val("nxtar_syst_impl")
        if mq:
            met("U", MARQUES.get(mq, mq), "redcap")
        else:  # le champ de navigation porte le système implanté (« MEDACTA SHOULDER SYSTEM »)
            met("U", nav.title() if nav else None, "redcap", "Lu dans nxtar_syst_impl" if nav else None)
        bio = rc.val("ortho_croarthro_biorsa")
        if bio:
            met("BZ", BIORSA.get(bio, bio), "redcap", f"ortho_croarthro_biorsa = {bio}")
        else:
            met("BZ", BIORSA_DEFAUT, "regle", "Toujours un greffon osseux (BIO-RSA) ; angle absent de REDCap")
        def planif(f, x):
            codes = TYPES_STEM if f == "mys_hum_plan_imp_type" else TYPES_GLENOSPHERE if f == "mys_glen_imp_gs_type" else None
            if codes and x is not None:
                return codes.get(str(x).strip().lower(), nombre_texte(x))
            return nombre_texte(x)

        for l, (_, f) in zip(lettres("W", 10), PLANNING):
            met(l, planif(f, rc.val(f + "_prim")), "redcap")
        for l, (_, f) in zip(lettres("AH", 5), SIMULATION):
            met(l, nombre_texte(rc.val(f)), "redcap")
        for l, (_, f) in zip(lettres("AN", 10), PLANNING):
            d = rc.val(f + "_def")
            met(l, planif(f, rc.val(f + "_prim") if d == "-" else d), "redcap", "identique au plan" if d == "-" else None)
        cases = {code: rc.coche(code) for code in LIBELLES_COMPLICATIONS}
        cochees = [LIBELLES_COMPLICATIONS[c] for c, x in cases.items() if x == 1]
        met("AY", (int(bool(cochees)) if rc.lignes else None), "redcap", ", ".join(cochees) or None)
        for l, code in COMPLICATIONS.items():
            met(l, cases[code], "redcap")
        cine, morpho, posture = "BJ", "BP", "BU"
    res = ep["resultats"]
    for l, (_, src, var) in zip(lettres(cine, 5), CINE):
        x = res.get((src, TACHE_CINE, moment, var))
        met(l, round(float(x), 2) if x not in (None, "") else None, "pipeline")
    for l, (_, f) in zip(lettres(morpho, 5), morpho_de(post)):
        r = rc.val(f)
        if r and r not in MORPHO_LABELS[f]:
            met(l, None, "redcap", f"Code REDCap {r} sans libellé connu ({f})")
        else:
            met(l, MORPHO_LABELS[f].get(r) if r else None, "redcap")
    for l, (_, var) in zip(lettres(posture, len(POSTURE)), POSTURE):
        x = res.get(("Posture", TACHE_POSTURE, moment, var), res.get(("Posture", None, moment, var)))
        met(l, nombre_texte(x), "pipeline")
    for l, (_, var, _) in zip(lettres("CA", 8), EVA_TACHES):
        val, src = ep["mesures"].get(var, (None, None))
        met(l, nombre_texte(val), src or "session")
    return v


# ---------------------------------------------------------------------------
# Comparaison avec l'ancienne feuille
# ---------------------------------------------------------------------------
def normaliser(x):
    if x is None:
        return None
    s = str(x).strip()
    if s in ("", "R"):
        return None
    if re.match(r"^\d{4}-\d{2}-\d{2}", s):
        return s[:10]
    try:
        return round(float(s), 2)
    except ValueError:
        return s.lower()


def egal(a, b):
    a, b = normaliser(a), normaliser(b)
    if isinstance(a, float) and isinstance(b, float):
        return abs(a - b) <= 0.011
    return a == b
