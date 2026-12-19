"""Repérage des exports Survey Solutions sur le disque, commun aux outils de l'apurement.

Un export porte sur une seule version du questionnaire. Quand le questionnaire est republié en cours
de collecte, les entretiens se répartissent entre plusieurs versions et il faut un export par version.
On appelle « lot » les dossiers d'export qui portent le même horodatage final :

    ENE_UPI_2026_1_STATA_All_20261219T1026Z      version 1
    ENE_UPI_2026_2_STATA_All_20261219T1026Z      version 2, même lot

telecharger_export.py donne le même horodatage à toutes les versions d'un téléchargement. Pour des
exports faits à la main (horodatages différents), lister les dossiers dans ENEUPI_EXPORT (données) ou
ENEUPI_PARADATA (paradonnées), séparés par des espaces.
"""
from __future__ import annotations

import os
import re
import sys
from pathlib import Path

RACINE = Path(__file__).resolve().parents[2]
LONGUEUR_HORODATAGE = 14  # 20261219T1026Z


def version(dossier: Path | str) -> int:
    """Version du questionnaire d'après le nom du dossier d'export (0 si le nom ne la donne pas)."""
    m = re.search(r"_(\d+)_(STATA|Tabular|SPSS|Paradata)_", Path(dossier).name)
    return int(m.group(1)) if m else 0


def lot(racine_exports: Path, variable_env: str) -> list[Path]:
    """Dossiers du dernier lot, de la version la plus ancienne à la plus récente."""
    voulus = os.environ.get(variable_env, "").split()
    if voulus:
        dossiers = [racine_exports / nom for nom in voulus]
        absents = [d.name for d in dossiers if not d.is_dir()]
        if absents:
            sys.exit(f"{variable_env} cite des dossiers absents de {racine_exports} : {absents}")
    else:
        tous = [p for p in racine_exports.iterdir() if p.is_dir()] if racine_exports.is_dir() else []
        if not tous:
            sys.exit(f"Aucun export dans {racine_exports}")
        dernier = max(p.name[-LONGUEUR_HORODATAGE:] for p in tous)
        dossiers = [p for p in tous if p.name[-LONGUEUR_HORODATAGE:] == dernier]
    return sorted(dossiers, key=lambda d: (version(d), d.name))


def lot_donnees() -> list[Path]:
    return lot(RACINE / "data/entrees/survey_data", "ENEUPI_EXPORT")


def lot_paradonnees() -> list[Path]:
    return lot(RACINE / "data/entrees/para_data", "ENEUPI_PARADATA")
