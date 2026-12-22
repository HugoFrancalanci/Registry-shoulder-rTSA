"""Configuration du registre, commune à build_db.py et serve.py.

config.json (versionné) donne des chemins portables : « ~ » = dossier de l'utilisateur Windows
(C:/Users/<nom>), pour que le même dépôt marche sur plusieurs PC. config.local.json (non versionné,
facultatif) remplace n'importe quelle valeur pour ce PC seulement, par exemple :
  {"sources": {"disponibilite": "D:/Projets_epaule/COHORTE/Valeurs/DataAvailability_Summary.xlsx"}}
"""
import json
import os

ICI = os.path.dirname(os.path.abspath(__file__))


def _fusion(a, b):
    for k, v in b.items():
        if isinstance(v, dict) and isinstance(a.get(k), dict):
            _fusion(a[k], v)
        else:
            a[k] = v
    return a


def _chemin(p):
    return os.path.normpath(os.path.expandvars(os.path.expanduser(p))) if isinstance(p, str) and p else p


def charger():
    cfg = json.load(open(os.path.join(ICI, "config.json"), encoding="utf-8"))
    local = os.path.join(ICI, "config.local.json")
    if os.path.exists(local):
        _fusion(cfg, json.load(open(local, encoding="utf-8")))
    cfg["sources"] = {k: _chemin(v) for k, v in cfg["sources"].items()}
    cfg["base"] = os.path.join(ICI, _chemin(cfg["base"]))  # relatif au dossier du registre
    cfg["sauvegardes"] = _chemin(cfg.get("sauvegardes") or "")
    # Dossiers des projets écrits par MATLAB (stockage par projet) : <racine>\<CODE du projet>
    cfg["projets_racine"] = _chemin(cfg.get("projets_racine") or "~/Desktop/Projets_epaule")
    # Copies figées des Excels du pipeline (ex. celle d'un article), proposées pour les exports de projet
    cfg["copies_pipeline"] = {k: {**v, "dossier": _chemin(v.get("dossier"))} for k, v in (cfg.get("copies_pipeline") or {}).items()}
    # SSD des archives (28.11.2026) : dépôt des .mat complets anonymes (une copie par contenu) et copie de chaque archive
    cfg["ssd"] = {k: _chemin(v) for k, v in (cfg.get("ssd") or {}).items()}
    return cfg
