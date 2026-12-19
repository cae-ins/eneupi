"""Télécharge un export frais de l'ENE-UPI depuis Survey Solutions (données Stata et paradonnées).

Pour chaque type demandé, le script :
  1. crée un travail d'export sur le serveur (POST /api/v2/export) ;
  2. attend qu'il soit terminé en relisant son état (GET /api/v2/export/<n°>) ;
  3. télécharge l'archive par le lien que le serveur renvoie (Links.Download) ;
  4. la décompresse dans data/entrees/survey_data/<export>/ ou data/entrees/para_data/<export>/,
     avec le même nom de dossier que les exports faits à la main :
     <questionnaire>_<version>_<type>_<statut>_<horodatage UTC>.

    python 02_apurement/tools/telecharger_export.py                 # données Stata + paradonnées
    python 02_apurement/tools/telecharger_export.py --types STATA   # données seules
    python 02_apurement/tools/telecharger_export.py --lister        # travaux d'export déjà sur le serveur

Un export neuf est créé à chaque fois : le serveur garde les anciens, mais les réutiliser donnerait
des données périmées. Une fois le téléchargement réussi, les exports précédents sont supprimés du
disque (pas du serveur), sauf avec --garder-anciens : il ne reste que le lot du jour, toutes versions
du questionnaire sous le même horodatage. L'apurement réunit ensuite les versions. Les exports passent par la file d'attente du serveur, commune à l'interface web.

Identifiants dans .env (voir .env.example) : SUSO_URL, SUSO_WORKSPACE, SUSO_API_USER, SUSO_API_PASSWORD.
Facultatifs : SUSO_QUESTIONNAIRE (identifiant « guid$version » pour n'exporter qu'une version ; sinon toutes
les versions du questionnaire ENE_UPI_<cycle>), SUSO_EXPORT_PASSWORD (si l'administrateur protège les archives).
"""
from __future__ import annotations

import argparse
import os
import shutil
import sys
import tempfile
import time
import zipfile
from datetime import datetime, timezone
from pathlib import Path

RACINE = Path(__file__).resolve().parents[2]
DESTINATIONS = {"STATA": "survey_data", "Tabular": "survey_data", "SPSS": "survey_data", "Paradata": "para_data"}
INTERVALLE_S = 5


def lire_env() -> dict[str, str]:
    env: dict[str, str] = {}
    fichier = RACINE / ".env"
    if fichier.is_file():
        for ligne in fichier.read_text(encoding="utf-8").splitlines():
            ligne = ligne.strip()
            if ligne and not ligne.startswith("#") and "=" in ligne:
                k, v = ligne.split("=", 1)
                env[k.strip()] = v.strip().strip('"').strip("'")
    env.update({k: v for k, v in os.environ.items() if k.startswith("SUSO_")})
    manquants = [k for k in ("SUSO_URL", "SUSO_WORKSPACE", "SUSO_API_USER", "SUSO_API_PASSWORD") if not env.get(k)]
    if manquants:
        sys.exit(f"Identifiants Survey Solutions manquants : {', '.join(manquants)} (voir .env.example)")
    return env


def questionnaires(client, env: dict[str, str], cycle: str) -> list[tuple[str, str]]:
    """Versions du questionnaire à exporter : liste de (identifiant « guid$version », préfixe « ENE_UPI_2026_1 »).

    Un export Survey Solutions porte sur une seule version du questionnaire : si le questionnaire a été
    republié en cours de collecte, les entretiens sont répartis entre les versions et il faut un export par version.
    """
    from ssaw import QuestionnairesApi

    variable = f"ENE_UPI_{cycle}"
    voulu = env.get("SUSO_QUESTIONNAIRE", "")
    if voulu:
        return [(voulu, f"{variable}_{voulu.partition('$')[2]}")]
    versions = sorted((q for q in QuestionnairesApi(client).get_list(fields=["questionnaire_id", "version", "variable", "title"])
                       if q.variable == variable), key=lambda q: q.version)
    if not versions:
        sys.exit(f"Aucun questionnaire de variable {variable} dans l'espace {env['SUSO_WORKSPACE']} : préciser SUSO_QUESTIONNAIRE.")
    for q in versions:
        print(f"Questionnaire : {q.title} (version {q.version})")
    return [(f"{str(q.questionnaire_id).replace('-', '')}${q.version}", f"{variable}_{q.version}") for q in versions]


def decompresser(archive: Path, dossier: Path, mot_de_passe: str | None) -> int:
    dossier.mkdir(parents=True, exist_ok=False)
    racine = dossier.resolve()
    with zipfile.ZipFile(archive) as z:
        for membre in z.infolist():  # refuse un chemin qui sortirait du dossier
            if not (racine / membre.filename).resolve().is_relative_to(racine):
                sys.exit(f"Archive refusée : chemin suspect {membre.filename}")
        try:
            z.extractall(dossier, pwd=mot_de_passe.encode() if mot_de_passe else None)
        except RuntimeError as e:
            sys.exit(f"Archive protégée par mot de passe : renseigner SUSO_EXPORT_PASSWORD ({e})")
        return len(z.infolist())


def nombre_entretiens(dossier: Path) -> int:
    """Nombre de lignes du fichier principal de l'export (le plus gros .dta, une ligne par entretien)."""
    import pandas as pd

    principaux = [f for f in dossier.glob("*.dta") if "__" not in f.name]
    if not principaux:
        return 0
    return len(pd.read_stata(max(principaux, key=lambda f: f.stat().st_size), columns=["interview__key"]))


def exporter(api, client, identifiant: str, prefixe: str, type_export: str, statut: str, delai: int, mot_de_passe: str | None,
             horodatage: str) -> Path:
    from ssaw.models import ExportJob

    # 1. créer le travail d'export
    job = api.start(ExportJob(questionnaire_id=identifiant, export_type=type_export, interview_status=statut,
                              include_meta=(type_export != "Paradata")))
    print(f"[{type_export}] travail n° {job.job_id} créé (état : {job.export_status})")
    # 2. attendre la fin
    debut = time.time()
    while job.export_status not in ("Completed", "Fail", "Canceled"):
        if time.time() - debut > delai:
            sys.exit(f"[{type_export}] délai de {delai} s dépassé (travail n° {job.job_id}, état {job.export_status}, {job.progress} %). "
                     "Le travail continue sur le serveur : relancer plus tard.")
        time.sleep(INTERVALLE_S)
        job = api.get_info(job.job_id)
    if job.export_status != "Completed" or not job.has_export_file:
        sys.exit(f"[{type_export}] export non abouti : état {job.export_status}, erreur : {job.error}")
    print(f"[{type_export}] terminé en {time.time() - debut:.0f} s")
    # 3. télécharger l'archive par le lien renvoyé par le serveur
    dossier = RACINE / "data/entrees" / DESTINATIONS[type_export] / f"{prefixe}_{type_export}_{statut}_{horodatage}"
    with tempfile.TemporaryDirectory() as tmp:
        archive = Path(tmp) / "export.zip"
        with client.session.get(job.links.download, stream=True, timeout=600) as r:
            r.raise_for_status()
            with open(archive, "wb") as f:
                for bloc in r.iter_content(chunk_size=1 << 20):
                    f.write(bloc)
        taille = archive.stat().st_size
        # 4. décompresser
        n = decompresser(archive, dossier, mot_de_passe)
    print(f"[{type_export}] {taille / 1e6:.1f} Mo, {n} fichiers -> {dossier}")
    return dossier


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--types", nargs="+", default=["STATA", "Paradata"], choices=sorted(DESTINATIONS))
    ap.add_argument("--statut", default="All", help="statut des entretiens à exporter (All par défaut)")
    ap.add_argument("--cycle", default=os.environ.get("ENEUPI_CYCLE", "2026"))
    ap.add_argument("--delai", type=int, default=900, help="attente maximale par export, en secondes")
    ap.add_argument("--lister", action="store_true", help="lister les travaux d'export du serveur, sans rien créer")
    ap.add_argument("--garder-anciens", action="store_true", help="ne pas supprimer du disque les exports précédents")
    ap.add_argument("--garder-vides", action="store_true", help="conserver l'export d'une version sans entretien")
    a = ap.parse_args()

    import ssaw
    from ssaw import ExportApi

    env = lire_env()
    client = ssaw.Client(env["SUSO_URL"], api_user=env["SUSO_API_USER"], api_password=env["SUSO_API_PASSWORD"], workspace=env["SUSO_WORKSPACE"])
    versions = questionnaires(client, env, a.cycle)
    api = ExportApi(client)
    if a.lister:
        for identifiant, prefixe in versions:
            print(f"--- {prefixe}")
            for j in api.get_list(questionnaire_identity=identifiant):
                print(f"n° {j.job_id:<6} {j.export_type:<9} {j.interview_status:<22} {j.export_status:<10} {j.start_date:%Y-%m-%d %H:%M} fichier={j.has_export_file}")
        return
    # un seul horodatage pour toutes les versions : c'est lui qui fait d'elles un même lot (voir exports.py)
    horodatage = datetime.now(timezone.utc).strftime("%Y%m%dT%H%MZ")
    dossiers = []
    for identifiant, prefixe in versions:
        for t in sorted(a.types, key=lambda x: x == "Paradata"):  # les données d'abord
            dossier = exporter(api, client, identifiant, prefixe, t, a.statut, a.delai, env.get("SUSO_EXPORT_PASSWORD"), horodatage)
            if t != "Paradata" and not a.garder_vides and nombre_entretiens(dossier) == 0:
                # version sans entretien : on ne garde pas le dossier, sinon l'apurement (qui prend le dernier
                # dossier par ordre alphabétique) tournerait sur un export vide
                shutil.rmtree(dossier)
                print(f"[{t}] {prefixe} : aucun entretien, dossier non conservé ; paradonnées non demandées.")
                break
            dossiers.append(dossier)
    if not dossiers:
        sys.exit("Aucun export conservé : les exports précédents ne sont pas supprimés.")
    # Le téléchargement a réussi : on ne garde sur le disque que le lot du jour. Les exports précédents
    # sont supprimés, dans les seuls dossiers des types téléchargés (données, paradonnées).
    if not a.garder_anciens:
        for parent in {d.parent for d in dossiers}:
            for ancien in sorted(p for p in parent.iterdir() if p.is_dir() and not p.name.endswith(horodatage)):
                shutil.rmtree(ancien)
                print(f"Ancien export supprimé : {parent.name}/{ancien.name}")
    print("\nExport prêt. Suite : cd 02_apurement\\program ; Stata /e do run.do ; puis les scripts de qualité et de rapport.")
    for d in dossiers:
        print("  ", d)


if __name__ == "__main__":
    main()
