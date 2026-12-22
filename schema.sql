-- Registre biomécanique épaule : schéma SQLite (draft)
-- Unité d'analyse : l'épaule opérée. Les séances sont reliées aux épaules
-- avec un rôle (pre / post / controle), ce qui gère les séances partagées.
-- Les tables source_* sont des copies brutes des sources (lecture seule),
-- gardées pour la traçabilité et les contrôles.
PRAGMA foreign_keys = ON;

CREATE TABLE import (
    id          INTEGER PRIMARY KEY,
    source      TEXT NOT NULL,          -- tuteur, classification, redcap, donnees, pipeline
    chemin      TEXT NOT NULL,
    modifie_le  TEXT,                   -- date de modification du fichier source
    importe_le  TEXT NOT NULL,
    empreinte   TEXT                    -- SHA-1 du fichier (fichiers uniquement)
);

-- Catalogue des sources : nom lisible, ce qu'on y prend, fichier lu et sa date
CREATE TABLE source (
    cle         TEXT PRIMARY KEY,
    ordre       INTEGER NOT NULL,
    groupe      TEXT NOT NULL,           -- Données cliniques, Pipeline MATLAB, Référentiel
    nom         TEXT NOT NULL,
    role        TEXT NOT NULL,           -- ce que le registre y prend
    lecture     TEXT NOT NULL,           -- à chaque mise à jour, ou une seule fois
    chemin      TEXT,
    modifie_le  TEXT,                    -- date de modification du fichier (ou du dossier le plus récent)
    present     INTEGER NOT NULL
);

-- Référentiel : journal des décisions et des points ouverts (saisi dans le site, conservé d'une mise à jour à l'autre)
CREATE TABLE journal (
    id        INTEGER PRIMARY KEY,
    date      TEXT NOT NULL,             -- YYYY-MM-DD
    type      TEXT NOT NULL CHECK (type IN ('decision', 'point')),
    sujet     TEXT NOT NULL,
    texte     TEXT NOT NULL,
    statut    TEXT NOT NULL DEFAULT 'ouvert' CHECK (statut IN ('ouvert', 'fait')),
    ferme_le  TEXT
);

CREATE TABLE patient (
    id          INTEGER PRIMARY KEY,
    id_cinesio  TEXT NOT NULL UNIQUE,   -- numéro patient (ID Cinésiologie)
    sexe        TEXT                    -- F / M
);

-- Données identifiantes, isolées pour la pseudonymisation
CREATE TABLE identite (
    patient_id      INTEGER PRIMARY KEY REFERENCES patient(id),
    nom             TEXT,
    prenom          TEXT,
    date_naissance  TEXT,
    dossier         TEXT                -- nom du dossier de données
);

-- Référentiel (conservé d'une mise à jour à l'autre) : la cohorte d'épaules,
-- avec ses séances pré / post, son ID RedCap et son code MyShoulder
CREATE TABLE epaule (
    id                 INTEGER PRIMARY KEY,
    patient_id         INTEGER NOT NULL REFERENCES patient(id),
    cote               TEXT NOT NULL CHECK (cote IN ('G', 'D')),
    numero             INTEGER UNIQUE,  -- numéro dans la classification
    seance_pre         TEXT,            -- dossier de séance (YYYYMMDD)
    seance_post        TEXT,
    id_redcap          TEXT,
    myshoulder         TEXT,
    origine            TEXT NOT NULL,   -- import initial, ou automatique
    ajoutee_le         TEXT,
    date_intervention  TEXT,            -- recalculée (REDCap, sinon recrutement)
    prothese           TEXT             -- recalculée (REDCap)
);

-- Référentiel : valeurs de Patient_classification lues une seule fois, à
-- l'initialisation, gardées pour comparaison
CREATE TABLE instantane_validity (
    numero  INTEGER NOT NULL,
    role    TEXT NOT NULL,
    code    TEXT NOT NULL,
    valeur  TEXT,
    PRIMARY KEY (numero, role, code)
);

CREATE TABLE instantane_mesure (
    numero    INTEGER NOT NULL,
    moment    TEXT NOT NULL,
    variable  TEXT NOT NULL,
    valeur    TEXT,
    PRIMARY KEY (numero, moment, variable)
);

-- Référentiel : feuilles PREOP et POSTOP de Patient_classification, lues une
-- seule fois (première mise à jour qui les trouve absentes), pour comparaison
CREATE TABLE instantane_fiche (
    feuille  TEXT NOT NULL,              -- PREOP, POSTOP
    numero   INTEGER NOT NULL,
    lettre   TEXT NOT NULL,              -- colonne Excel
    valeur   TEXT,
    PRIMARY KEY (feuille, numero, lettre)
);

-- Colonnes des fiches PREOP / POSTOP (ordre et lettres de l'ancienne feuille)
CREATE TABLE fiche_colonne (
    feuille     TEXT NOT NULL,
    lettre      TEXT NOT NULL,
    ordre       INTEGER NOT NULL,
    groupe      TEXT NOT NULL,
    colonne     TEXT NOT NULL,
    source      TEXT NOT NULL,
    emplacement TEXT,
    regle       TEXT,
    PRIMARY KEY (feuille, lettre)
);

-- Valeur calculée de chaque colonne, par épaule (vide = R, à récupérer)
CREATE TABLE fiche (
    epaule_id  INTEGER NOT NULL REFERENCES epaule(id),
    feuille    TEXT NOT NULL,
    lettre     TEXT NOT NULL,
    valeur     TEXT,
    source     TEXT,                     -- registre, tuteur, session, calcul, redcap, pipeline, feuille
    detail     TEXT,                     -- texte qui a déclenché le codage, code brut...
    ancienne   TEXT,                     -- valeur de l'ancienne feuille
    ecart      INTEGER NOT NULL DEFAULT 0,
    PRIMARY KEY (epaule_id, feuille, lettre)
);

CREATE TABLE seance (
    id                   INTEGER PRIMARY KEY,
    patient_id           INTEGER NOT NULL REFERENCES patient(id),
    date                 TEXT NOT NULL,  -- YYYY-MM-DD, depuis le nom du dossier
    dossier              TEXT NOT NULL,
    cote_session         TEXT,           -- "Côté affecté" de Session.xlsx
    diagnostic           TEXT,
    intervention_prevue  TEXT,
    taille_cm            REAL,
    masse_kg             REAL,
    eds                 TEXT,            -- n° EDS de l'examen (DPI), format 00.00000000, vide si absent ou mal formé
    UNIQUE (patient_id, dossier)
);

CREATE TABLE seance_epaule (
    seance_id     INTEGER NOT NULL REFERENCES seance(id),
    epaule_id     INTEGER NOT NULL REFERENCES epaule(id),
    role          TEXT NOT NULL CHECK (role IN ('pre', 'post', 'controle')),
    ligne_tuteur  INTEGER,               -- ligne du fichier de recrutement
    PRIMARY KEY (seance_id, epaule_id)
);

-- Mesures cliniques au format long (une ligne par valeur et par source)
CREATE TABLE clinique (
    id         INTEGER PRIMARY KEY,
    epaule_id  INTEGER NOT NULL REFERENCES epaule(id),
    moment     TEXT NOT NULL,            -- pre, post, intervention
    variable   TEXT NOT NULL,            -- ASA, CMS, EVA, Lateralite, ...
    valeur     TEXT,
    source     TEXT NOT NULL,            -- redcap, session, classification
    import_id  INTEGER REFERENCES import(id)
);

-- Valeur retenue pour chaque mesure clinique : une seule par épaule, moment
-- et variable, prise dans la source la plus fiable (voir PRIORITES dans build_db.py)
CREATE TABLE mesure (
    epaule_id   INTEGER NOT NULL REFERENCES epaule(id),
    moment      TEXT NOT NULL,
    variable    TEXT NOT NULL,
    valeur      TEXT,
    source      TEXT NOT NULL,           -- source retenue
    ecart       TEXT,                    -- autres valeurs différentes, si conflit
    PRIMARY KEY (epaule_id, moment, variable)
);

-- Colonnes de la feuille Validity, dans l'ordre de la feuille
CREATE TABLE variable (
    code     TEXT PRIMARY KEY,           -- groupe|nom|occurrence
    groupe   TEXT NOT NULL,
    nom      TEXT NOT NULL,
    ordre    INTEGER NOT NULL,
    origine  TEXT NOT NULL CHECK (origine IN ('pipeline', 'regle', 'saisie'))
);

-- Disponibilité et qualité des données par examen (une ligne par valeur et par source)
CREATE TABLE disponibilite (
    epaule_id  INTEGER NOT NULL REFERENCES epaule(id),
    role       TEXT NOT NULL CHECK (role IN ('pre', 'post')),
    variable   TEXT NOT NULL REFERENCES variable(code),
    valeur     TEXT,
    source     TEXT NOT NULL,            -- pipeline (DataAvailability), regle (calculée) ou feuille (instantané de Validity)
    PRIMARY KEY (epaule_id, role, variable, source)
);

-- Résultats biomécaniques exportés par le pipeline (ExportRegistre.m) :
-- une ligne par valeur, et une ligne par courbe de 101 points
CREATE TABLE resultat (
    epaule_id  INTEGER NOT NULL REFERENCES epaule(id),
    source     TEXT NOT NULL,            -- Clinique, Fonctionnel, Posture, QualiteCoR, QualiteCourbes
    tache      TEXT,
    moment     TEXT,                     -- pre, post ou vide
    variable   TEXT NOT NULL,
    valeur     TEXT
);
CREATE INDEX idx_resultat_epaule ON resultat(epaule_id);

CREATE TABLE courbe (
    epaule_id     INTEGER NOT NULL REFERENCES epaule(id),
    source        TEXT NOT NULL,
    tache         TEXT,
    moment        TEXT NOT NULL,
    articulation  TEXT NOT NULL,         -- HT, GH, ST, TX, HG
    points        TEXT NOT NULL          -- 101 valeurs JSON (0 à 100 % du cycle)
);
CREATE INDEX idx_courbe_epaule ON courbe(epaule_id);

-- Référentiel : historique des runs du pipeline (run.json de chaque export)
CREATE TABLE execution (
    date        TEXT PRIMARY KEY,
    machine     TEXT,
    commit_code TEXT,
    nb_epaules  INTEGER,
    nb_valeurs  INTEGER,
    nb_courbes  INTEGER,
    vue_le      TEXT                     -- première mise à jour qui l'a lue
);

-- Dictionnaire des données : d'où vient chaque information (onglet Indications)
CREATE TABLE indication (
    id          INTEGER PRIMARY KEY,
    rubrique    TEXT NOT NULL,
    donnee      TEXT NOT NULL,
    definition  TEXT,
    source      TEXT NOT NULL,           -- nom court de la source retenue
    emplacement TEXT,                    -- fichier, feuille, colonne ou champ
    regle       TEXT                     -- règle de calcul ou de priorité
);

-- Référentiel : projets (cohorte par projet). Les épaules sont désignées par leur numéro, stable d'une mise à
-- jour à l'autre (l'id interne des épaules est recréé à chaque mise à jour).
CREATE TABLE projet (
    id           INTEGER PRIMARY KEY,
    code         TEXT NOT NULL UNIQUE,
    nom          TEXT NOT NULL,
    description  TEXT,
    statut       TEXT NOT NULL DEFAULT 'en cours',   -- en cours, soumis, publié, archivé
    type         TEXT NOT NULL DEFAULT 'operees',    -- operees, asymptomatiques
    dossier      TEXT,                               -- dossier des fichiers du projet
    cree_le      TEXT NOT NULL,
    cloture_le   TEXT,                               -- projet clôturé : critères et exclusions verrouillés
    cloture      TEXT,                               -- JSON à la clôture : épaules, critères, exclusions,
                                                     -- projet.json et Excels du dossier du projet
    sorties      TEXT,                               -- JSON : variables de sortie de l'Excel d'analyse (clés de
                                                     -- colonnesSortie, index.html), dans l'ordre choisi
    facteurs     TEXT                                -- facteurs étudiés (numéros de facteurs.json, « 3,5 »)
);

-- Critère d'inclusion automatique (définition JSON, voir serve.py : critere_ok)
CREATE TABLE projet_critere (
    id          INTEGER PRIMARY KEY,
    projet_id   INTEGER NOT NULL REFERENCES projet(id),
    ordre       INTEGER NOT NULL,
    definition  TEXT NOT NULL
);

-- Exclusion manuelle, avec motif ; une réintégration ferme l'exclusion sans l'effacer
CREATE TABLE projet_exclusion (
    id               INTEGER PRIMARY KEY,
    projet_id        INTEGER NOT NULL REFERENCES projet(id),
    numero           INTEGER NOT NULL,
    motif            TEXT NOT NULL,
    date             TEXT NOT NULL,
    reintegree_le    TEXT,
    motif_reintegration TEXT
);

-- Valeur écartée de l'Excel d'analyse d'un projet (courbe aberrante...) : cellule laissée vide, motif écrit dans la
-- feuille « Valeurs écartées » ; cle = clé de la variable de sortie (res|source|tâche|examen|variable ou dom|...)
CREATE TABLE projet_valeur_ecartee (
    id          INTEGER PRIMARY KEY,
    projet_id   INTEGER NOT NULL REFERENCES projet(id),
    numero      INTEGER NOT NULL,
    cle         TEXT NOT NULL,
    motif       TEXT NOT NULL,
    date        TEXT NOT NULL
);

-- Fichier de sortie d'un projet : Excel écrit dans le dossier de l'article (projet.dossier), variables cochées,
-- mise_en_page « une » feuille ou une feuille par « groupes ». modele : plus utilisé (anciens formats fixes,
-- retirés le 27.11.2026), toujours NULL
CREATE TABLE projet_fichier (
    id           INTEGER PRIMARY KEY,
    projet_id    INTEGER NOT NULL REFERENCES projet(id),
    ordre        INTEGER NOT NULL,
    nom          TEXT NOT NULL,
    modele       TEXT,
    mise_en_page TEXT NOT NULL DEFAULT 'une',
    variables    TEXT NOT NULL DEFAULT '[]',  -- JSON : clés des variables (dom|..., res|..., courbe|...)
    options      TEXT NOT NULL DEFAULT '{}'   -- JSON : {asym_hors_cohorte: true} = lignes des épaules hors cohorte
                                              -- dont l'épaule saine a des valeurs (colonne « Dans la cohorte »)
);

-- Version figée d'une cohorte (pour un article) : liste exacte, critères, versions du code et des sources.
-- Plus créée depuis le stockage par projet (le dossier du projet et sa clôture font référence) ; les
-- anciennes restent lisibles.
CREATE TABLE projet_version (
    id          INTEGER PRIMARY KEY,
    projet_id   INTEGER NOT NULL REFERENCES projet(id),
    nom         TEXT NOT NULL,
    date        TEXT NOT NULL,
    epaules     TEXT NOT NULL,       -- JSON : [{numero, id, cote}]
    criteres    TEXT NOT NULL,       -- JSON : libellés des critères
    exclusions  TEXT NOT NULL,       -- JSON : exclusions manuelles actives (numero, motif)
    code        TEXT,                -- JSON : commits du registre et du pipeline
    sources     TEXT                 -- JSON : date de chaque source
);

-- Épaules asymptomatiques retenues pour le pipeline (refonte, décisions 1 et 2 du 27.11.2026) : la liste vit ici,
-- MATLAB la lit (GET /api/matlab/asymptomatic_selection) ; créée une fois depuis AsymptomaticSelection de
-- userCommands_Multi.m, puis modifiée sur la page Exports pour le pipeline. Gardée d'une mise à jour à l'autre.
CREATE TABLE selection_asympto (
    id          INTEGER PRIMARY KEY,
    id_dossier  TEXT NOT NULL,       -- ID dossier du patient
    cote        TEXT NOT NULL CHECK (cote IN ('L', 'R')),   -- côté asymptomatique, convention du pipeline
    condition   TEXT NOT NULL CHECK (condition IN ('PRE', 'POST')),  -- séance retenue de l'épaule opérée
    seance      TEXT NOT NULL,       -- clé de la séance (année, ou date complète AAAAMMJJ)
    numero      INTEGER NOT NULL,    -- numéro de l'épaule opérée du même patient
    note        TEXT,
    modifie_le  TEXT
);

-- Ensembles pour l'apprentissage automatique (01.12.2026) : cohorte de référence (études, entraînement) et ensemble
-- de test (épaules arrivées après le gel, traitées de la même manière, jamais utilisées par les études).
-- Conservées d'une reconstruction à l'autre. Sans gel : toutes les épaules sont de référence. Après le gel : une épaule
-- absente de ensemble_epaule est de test (arrivée après le gel).
CREATE TABLE ensemble_epaule (
    id_dossier  TEXT NOT NULL,       -- ID dossier du patient
    cote        TEXT NOT NULL,       -- côté de l'épaule (D, G), comme epaule.cote
    ensemble    TEXT NOT NULL CHECK (ensemble IN ('reference', 'test')),
    depuis      TEXT NOT NULL,       -- date de l'entrée dans cet ensemble
    note        TEXT,
    PRIMARY KEY (id_dossier, cote)
);

-- Historique du gel et des déplacements du curseur (épaules passées de test en référence, ou l'inverse)
CREATE TABLE gel_reference (
    id           INTEGER PRIMARY KEY,
    date         TEXT NOT NULL,
    action       TEXT NOT NULL CHECK (action IN ('geler', 'vers_reference', 'vers_test')),
    numeros      TEXT,               -- numéros des épaules concernées (déplacement), séparés par des virgules
    n_reference  INTEGER,            -- taille de la référence après l'action
    n_test       INTEGER,
    commit_calcul TEXT,              -- commit du dernier calcul MATLAB (run.json) au moment de l'action
    dossier      TEXT,               -- instantané écrit (liste, export du calcul)
    note         TEXT
);

-- Revue des cas de la page Répondeurs (08.12.2026) : verdict donné à la main sur une épaule pour une tâche (variation
-- d'amplitude HT et d'EVA réelle, ou artefact retiré de la comparaison). Sans ligne : à revoir. Conservée d'une
-- reconstruction à l'autre.
CREATE TABLE revue_repondeur (
    id          INTEGER PRIMARY KEY,
    numero      INTEGER NOT NULL,    -- numéro de l'épaule
    tache       TEXT NOT NULL,       -- ANALYTIC1 à ANALYTIC4
    verdict     TEXT NOT NULL CHECK (verdict IN ('reel', 'artefact')),
    motif       TEXT,
    date        TEXT NOT NULL,
    UNIQUE (numero, tache)
);

-- Dictionnaire des facteurs (facteurs.json, PLAN_FACTEURS.md phase 1) : une ligne par source rattachée à un domaine
CREATE TABLE dictionnaire (
    domaine     TEXT NOT NULL,       -- nom du domaine (facteurs.json)
    facteurs    TEXT,                -- numéros des facteurs du domaine, séparés par des virgules
    ordre       INTEGER NOT NULL,    -- ordre du domaine dans facteurs.json
    type        TEXT CHECK (type IN ('fiche', 'disponibilite', 'pipeline')),  -- NULL : domaine sans source déclarée
    cle         TEXT                 -- groupe de fiche, groupe du tableau de statut ou famille de sorties (resultat.source)
);

CREATE TABLE anomalie (
    id          INTEGER PRIMARY KEY,
    gravite     TEXT NOT NULL CHECK (gravite IN ('info', 'attention', 'erreur')),
    categorie   TEXT NOT NULL,
    patient_id  INTEGER REFERENCES patient(id),
    epaule_id   INTEGER REFERENCES epaule(id),
    message     TEXT NOT NULL,
    source      TEXT
);

-- Copies brutes des sources ------------------------------------------------
CREATE TABLE source_tuteur (
    ligne              INTEGER PRIMARY KEY,
    id_cinesio         TEXT,
    myshoulder         TEXT,
    nom                TEXT,
    prenom             TEXT,
    date_intervention  TEXT,
    type               TEXT,
    epaule_ciblee      TEXT,
    pre                TEXT,             -- date ISO, ou texte brut (OK, NON, 2027Mars...)
    post               TEXT,
    pre_post           INTEGER,
    commentaire        TEXT,
    classification_hugo INTEGER
);

CREATE TABLE source_redcap (
    id_redcap          TEXT PRIMARY KEY,
    numpatient         TEXT,
    mys_case_code      TEXT,
    date_intervention  TEXT,
    type_implant       TEXT,
    asa                TEXT,
    cms_pre            TEXT,
    cms_1an            TEXT,
    duree_sejour       TEXT,
    duree_intervention TEXT
);

CREATE INDEX idx_seance_patient ON seance(patient_id);
CREATE INDEX idx_clinique_epaule ON clinique(epaule_id);
CREATE INDEX idx_anomalie_epaule ON anomalie(epaule_id);
