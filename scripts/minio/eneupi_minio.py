#!/usr/bin/env python3
"""Entrées-sorties MinIO de l'ENE-UPI (bucket dom-ddi, préfixe eneupi).

    python scripts/minio/eneupi_minio.py init            --cycle 2026 [--dry-run]
    python scripts/minio/eneupi_minio.py download-tirage --cycle 2026 [--dry-run]
    python scripts/minio/eneupi_minio.py download-precision --cycle 2026 [--dry-run]
    python scripts/minio/eneupi_minio.py upload-tirage   --cycle 2026 [--dry-run] [--overwrite]

Identifiants : variables MINIO_ENDPOINT, MINIO_ACCESS_KEY, MINIO_SECRET_KEY (MINIO_VERIFY_SSL),
lues dans l'environnement, puis dans le fichier désigné par ENE_MINIO_ENV, puis dans .env à la
racine du dépôt. Aucun identifiant n'est affiché ni versionné.
"""
from __future__ import annotations

import argparse
import hashlib
import io
import json
import os
import re
import sys
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
BUCKET = "dom-ddi"
PROJET = "eneupi"

# Couches et sous-préfixes de l'ENE-UPI (un cycle annuel = une année)
LAYOUT = {
    "staging": ["tirage", "brutes"],
    "bronze": ["upi"],
    "silver": ["apure", "poids"],
    "gold": ["base_ponderee", "base_indicateurs", "indicateurs", "precision"],
}

# Entrées du tirage : produits de l'ENE-M du trimestre de base
TRIMESTRE_BASE = {"2026": "T1_2026"}
ENTREES_TIRAGE = [
    "gold/enem/{t}/base_indicateurs/Traite_{aa}T{q}.dta",
    "bronze/enem/{t}/menage/QM_S0_identification.dta",
    "bronze/enem/{t}/individu/INDIV_S3_emploi_principal.dta",
]
# Entrée de la précision : image de calage de l'ENE-M (objet calib_lfs)
ENTREE_CALAGE = "silver/enem/{t}/poids/calibration_design/180X_1D/LFS_CALIBRATION_{annee}_T{q}_180X_1D_IMAGE.RData"
SORTIES_TIRAGE = ["Base_UPI_cadre.dta", "Base_UPI_tiree.dta", "UPI_tirees.xlsx"]


def read_env(path: Path) -> dict[str, str]:
    out = {}
    if path.is_file():
        for line in path.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                k, v = line.split("=", 1)
                out[k.strip()] = v.strip().strip('"').strip("'")
    return out


def client():
    from minio import Minio

    env = {}
    env.update(read_env(ROOT / ".env"))
    if os.environ.get("ENE_MINIO_ENV"):
        env.update(read_env(Path(os.environ["ENE_MINIO_ENV"])))
    env.update({k: v for k, v in os.environ.items() if k.startswith("MINIO_")})
    missing = [k for k in ("MINIO_ENDPOINT", "MINIO_ACCESS_KEY", "MINIO_SECRET_KEY") if not env.get(k)]
    if missing:
        sys.exit(f"Identifiants MinIO manquants : {', '.join(missing)} (voir .env.example)")
    endpoint = env["MINIO_ENDPOINT"]
    host = re.sub(r"^https?://", "", endpoint).rstrip("/")
    os.environ["NO_PROXY"] = ",".join(filter(None, [os.environ.get("NO_PROXY"), host.split(":")[0]]))
    return Minio(host, access_key=env["MINIO_ACCESS_KEY"], secret_key=env["MINIO_SECRET_KEY"],
                 secure=endpoint.startswith("https"),
                 cert_check=env.get("MINIO_VERIFY_SSL", "true").lower() not in ("false", "0", "no"))


def exists(c, key: str) -> bool:
    try:
        c.stat_object(BUCKET, key)
        return True
    except Exception:
        return False


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def cmd_init(c, cycle: str, dry: bool) -> None:
    for couche, subs in LAYOUT.items():
        for s in subs:
            key = f"{couche}/{PROJET}/{cycle}/{s}/.keep"
            if exists(c, key):
                print(f"existe   s3://{BUCKET}/{key}")
            elif dry:
                print(f"[essai]  créerait s3://{BUCKET}/{key}")
            else:
                c.put_object(BUCKET, key, io.BytesIO(b""), 0)
                print(f"créé     s3://{BUCKET}/{key}")


def cmd_download_tirage(c, cycle: str, dry: bool) -> None:
    t = TRIMESTRE_BASE[cycle]
    q, annee = t[1], t[3:]
    dest = ROOT / "data" / "entrees" / "enem" / t
    for tpl in ENTREES_TIRAGE:
        key = tpl.format(t=t, q=q, aa=annee[2:])
        out = dest / Path(key).name
        if dry:
            print(f"[essai]  s3://{BUCKET}/{key} -> {out.relative_to(ROOT)}")
            continue
        out.parent.mkdir(parents=True, exist_ok=True)
        c.fget_object(BUCKET, key, str(out))
        print(f"téléchargé {key} -> {out.relative_to(ROOT)}")


def cmd_download_precision(c, cycle: str, dry: bool) -> None:
    t = TRIMESTRE_BASE[cycle]
    key = ENTREE_CALAGE.format(t=t, q=t[1], annee=t[3:])
    out = ROOT / "data" / "entrees" / "enem" / t / "calage" / Path(key).name
    if dry:
        print(f"[essai]  s3://{BUCKET}/{key} -> {out.relative_to(ROOT)}")
        return
    out.parent.mkdir(parents=True, exist_ok=True)
    c.fget_object(BUCKET, key, str(out))
    print(f"téléchargé {key} -> {out.relative_to(ROOT)}")


def cmd_upload_tirage(c, cycle: str, dry: bool, overwrite: bool) -> None:
    src = ROOT / "data" / "sorties" / "tirage" / cycle
    prefix = f"staging/{PROJET}/{cycle}/tirage"
    manifest = {"projet": PROJET, "cycle": cycle, "etape": "tirage",
                "date": datetime.now(timezone.utc).isoformat(timespec="seconds"), "fichiers": []}
    for name in SORTIES_TIRAGE:
        f = src / name
        if not f.is_file():
            sys.exit(f"Sortie manquante : {f.relative_to(ROOT)} (lancer 01_tirage/UPI_SELECTION.do)")
        key = f"{prefix}/{name}"
        manifest["fichiers"].append({"objet": key, "octets": f.stat().st_size, "sha256": sha256(f)})
        if exists(c, key) and not overwrite:
            sys.exit(f"Existe déjà : s3://{BUCKET}/{key} (utiliser --overwrite pour remplacer)")
        if dry:
            print(f"[essai]  {f.relative_to(ROOT)} -> s3://{BUCKET}/{key}")
        else:
            c.fput_object(BUCKET, key, str(f))
            print(f"publié   s3://{BUCKET}/{key}")
    mkey = f"{prefix}/_manifests/upload_{datetime.now(timezone.utc):%Y%m%dT%H%M%SZ}.json"
    data = json.dumps(manifest, ensure_ascii=False, indent=2).encode("utf-8")
    if dry:
        print(f"[essai]  manifeste -> s3://{BUCKET}/{mkey}")
    else:
        c.put_object(BUCKET, mkey, io.BytesIO(data), len(data), content_type="application/json")
        print(f"manifeste s3://{BUCKET}/{mkey}")


def main(argv=None) -> int:
    p = argparse.ArgumentParser(description="Entrées-sorties MinIO de l'ENE-UPI")
    p.add_argument("commande", choices=["init", "download-tirage", "download-precision", "upload-tirage"])
    p.add_argument("--cycle", default="2026", help="année du cycle (défaut : 2026)")
    p.add_argument("--dry-run", action="store_true", help="affiche les opérations sans les faire")
    p.add_argument("--overwrite", action="store_true", help="remplace les objets existants (upload)")
    a = p.parse_args(argv)
    if a.cycle not in TRIMESTRE_BASE:
        sys.exit(f"Cycle inconnu : {a.cycle} (connus : {', '.join(TRIMESTRE_BASE)})")
    c = client()
    if a.commande == "init":
        cmd_init(c, a.cycle, a.dry_run)
    elif a.commande == "download-tirage":
        cmd_download_tirage(c, a.cycle, a.dry_run)
    elif a.commande == "download-precision":
        cmd_download_precision(c, a.cycle, a.dry_run)
    else:
        cmd_upload_tirage(c, a.cycle, a.dry_run, a.overwrite)
    return 0


if __name__ == "__main__":
    sys.exit(main())
