"""Rejette dans Survey Solutions les entretiens de l'ENE-UPI qui portent des erreurs.

Deux temps, pour qu'aucun entretien ne soit rejeté sans relecture :

1. Préparer (ne touche pas au serveur) : un classeur des rejets proposés, une ligne par entretien,
   avec le commentaire qui sera envoyé à l'agent. Il reprend les erreurs du rapport d'erreurs
   (rapport_erreurs.py), hors anomalies dues au questionnaire.

       python 02_apurement/tools/rejeter_entretiens.py

   Relire le classeur : mettre NON dans la colonne « rejeter » pour épargner un entretien, corriger
   un commentaire si besoin.

2. Exécuter : rejette les lignes marquées OUI, après lecture du statut réel de chaque entretien.

       python 02_apurement/tools/rejeter_entretiens.py --executer --fichier <classeur> [--limite 1]

   Tout entretien que le serveur permet de rejeter l'est, quel que soit son statut : terminé ou
   rejeté par le siège (rejet du superviseur), approuvé par le superviseur (rejet du siège),
   approuvé par le siège (approbation levée, puis rejet du siège). Ceux déjà rejetés par le
   superviseur ou encore sur la tablette sont laissés. Un journal CSV est écrit à côté du classeur.

Identifiants : variables SUSO_URL, SUSO_WORKSPACE, SUSO_API_USER, SUSO_API_PASSWORD, lues dans
l'environnement puis dans .env à la racine du dépôt (voir .env.example). Jamais dans le code.
"""
from __future__ import annotations

import argparse
import csv
import os
import sys
import time
from datetime import datetime
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from rapport_erreurs import QUESTIONNAIRE, RACINE, Sources, collecter  # noqa: E402

DOSSIER = RACINE / "data/sorties/rejets"
LONGUEUR_MAX = 900     # le commentaire part dans l'adresse de la requête : on le garde court
STATUTS_EXPORT = {65: "rejeté par le superviseur", 100: "terminé", 120: "approuvé par le superviseur", 130: "approuvé par le siège"}
# statut réel -> suite d'appels de l'API (statut absent : rien ne peut être rejeté, l'entretien est sur la tablette)
# Consigne du 20/12/2026 : rejeter chaque fois que le serveur le permet, quel que soit le statut.
# - rejeté par le siège : le rejet du superviseur le renvoie à l'agent ;
# - approuvé par le siège : l'approbation est d'abord levée, puis le siège rejette.
ACTIONS = {
    "COMPLETED": ["reject"],
    "REJECTEDBYHEADQUARTERS": ["reject"],
    "APPROVEDBYSUPERVISOR": ["hqreject"],
    "APPROVEDBYHEADQUARTERS": ["hqunapprove", "hqreject"],
}


def premiere_phrase(texte: str, limite: int = 170) -> str:
    phrase = texte.split(". ")[0].strip().rstrip(".")
    return phrase if len(phrase) <= limite else phrase[: limite - 1].rstrip() + "…"


def commentaire(erreurs: list[dict]) -> str:
    """Message à l'agent : une ligne numérotée par erreur, tronqué à LONGUEUR_MAX."""
    entete = f"Rejet ANStat ({len(erreurs)} point(s) à corriger) : "
    points, longueur = [], len(entete)
    for i, e in enumerate(erreurs, 1):
        point = f"{i}) {e['variable']} [{e['valeur']}] : {premiere_phrase(e['observation'])}."
        if longueur + len(point) + 1 > LONGUEUR_MAX - 45:
            points.append(f"… et {len(erreurs) - i + 1} autre(s) point(s) : voir le chef d'équipe.")
            break
        points.append(point)
        longueur += len(point) + 1
    return entete + " ".join(points)


def preparer(sortie: Path | None) -> Path:
    s = Sources()
    lignes = [l for l in collecter(s) if l["equipe"] != QUESTIONNAIRE]
    tableau = []
    for cle, g in pd.DataFrame(lignes).groupby("entretien", sort=True):
        erreurs = g.to_dict("records")
        statut = int(s.m.at[cle, "interview__status"])
        commence = s.final.at[cle, "statut_upi"] != 0
        if not commence:
            motif = "NON : entretien jamais commencé (rien à corriger sur la tablette)"
        else:
            # Le statut de l'export peut être périmé (un entretien rejeté puis renvoyé par l'agent) : on ne
            # s'en sert pas pour écarter un entretien. À l'exécution, le statut réel est relu sur le serveur
            # et un entretien encore rejeté est laissé.
            motif = "OUI"
        tableau.append({
            "interview__key": cle, "interview__id": s.m.at[cle, "interview__id"],
            "chef_equipe": erreurs[0]["equipe"], "agent": erreurs[0]["agent"],
            "statut_export": STATUTS_EXPORT.get(statut, str(statut)), "nb_erreurs": len(erreurs),
            "variables": " ; ".join(e["variable"] for e in erreurs),
            "rejeter": motif.split(" ")[0], "motif_non_rejet": motif[6:] if motif.startswith("NON") else "",
            "commentaire": commentaire(erreurs),
        })
    df = pd.DataFrame(tableau).sort_values(["chef_equipe", "agent", "interview__key"])
    sortie = sortie or DOSSIER / f"Rejets_proposes_{s.export[-14:]}.xlsx"
    sortie.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(sortie, engine="openpyxl") as xl:
        df.to_excel(xl, sheet_name="rejets", index=False)
        feuille = xl.sheets["rejets"]
        for lettre, largeur in zip("ABCDEFGHIJ", (14, 36, 30, 44, 26, 11, 40, 9, 46, 120)):
            feuille.column_dimensions[lettre].width = largeur
    print(df.groupby(["chef_equipe", "rejeter"]).size().unstack(fill_value=0).to_string())
    print(f"\n{(df['rejeter'] == 'OUI').sum()} rejets proposés sur {len(df)} entretiens avec erreur. "
          f"Commentaire le plus long : {df['commentaire'].str.len().max()} caractères.")
    print(f"Classeur à relire : {sortie}")
    return sortie


# --------------------------------------------------------------------------- exécution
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


def executer(fichier: Path, limite: int | None, verifier: bool = False, cles: list[str] | None = None) -> None:
    """Rejette les entretiens marqués OUI. Avec verifier=True, lit seulement leur statut réel (aucune écriture)."""
    import ssaw
    from ssaw import InterviewsApi

    df = pd.read_excel(fichier, sheet_name="rejets", dtype=str).fillna("")
    a_faire = df[df["rejeter"].str.strip().str.upper() == "OUI"]
    if cles:
        absentes = [c for c in cles if c not in set(a_faire["interview__key"])]
        if absentes:
            sys.exit(f"Entretiens absents du classeur ou marqués NON : {absentes}")
        a_faire = a_faire[a_faire["interview__key"].isin(cles)]
    if limite:
        a_faire = a_faire.head(limite)
    env = lire_env()
    client = ssaw.Client(env["SUSO_URL"], api_user=env["SUSO_API_USER"], api_password=env["SUSO_API_PASSWORD"], workspace=env["SUSO_WORKSPACE"])
    api = InterviewsApi(client)
    journal = fichier.with_name(f"journal_{'verification' if verifier else 'rejets'}_{datetime.now():%Y%m%dT%H%M%S}.csv")
    bilan: dict[str, int] = {}
    print(f"{len(a_faire)} entretien(s) à {'vérifier (lecture seule)' if verifier else 'rejeter'} sur {env['SUSO_URL']} (espace {env['SUSO_WORKSPACE']}).")
    with open(journal, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["interview__key", "agent", "statut_avant", "action", "resultat", "message", "horodatage"])
        for r in a_faire.itertuples():
            statut, action, resultat, message = "", "", "", ""
            try:
                trouves = list(api.get_list(fields=["id", "key", "status", "responsible_name"], key=r.interview__key, take=1))
                if not trouves:
                    resultat, message = "INTROUVABLE", "clé absente de l'espace de travail"
                else:
                    statut = str(trouves[0].status).upper().split(".")[-1]
                    etapes = ACTIONS.get(statut, [])
                    action = " + ".join(etapes)
                    if not etapes:
                        resultat, message = "LAISSE", "statut qui ne se rejette pas (déjà rejeté par le superviseur, ou entretien encore sur la tablette)"
                    elif verifier:
                        resultat, message = "A_REJETER", f"serait rejeté par « {action} » ; responsable actuel : {trouves[0].responsible_name}"
                    else:
                        for etape in etapes:
                            getattr(api, etape)(trouves[0].id, r.commentaire)
                        resultat = "REJETE"
            except Exception as e:  # une erreur sur un entretien n'arrête pas les autres
                resultat, message = "ERREUR", f"{type(e).__name__} : {str(e)[:300]}"
            bilan[resultat] = bilan.get(resultat, 0) + 1
            w.writerow([r.interview__key, r.agent, statut, action, resultat, message, f"{datetime.now():%Y-%m-%d %H:%M:%S}"])
            f.flush()
            print(f"  {r.interview__key}  {statut or '?':<22} {resultat}  {message}")
            time.sleep(0.5)
    print("Bilan :", ", ".join(f"{k} = {v}" for k, v in bilan.items()) or "rien à faire")
    print(f"Journal : {journal}")


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--executer", action="store_true", help="rejeter réellement les entretiens marqués OUI dans --fichier")
    ap.add_argument("--fichier", type=Path, help="classeur des rejets (produit par la préparation, relu)")
    ap.add_argument("--verifier", action="store_true", help="lire le statut réel des entretiens marqués OUI, sans rien rejeter")
    ap.add_argument("--cles", nargs="+", help="ne traiter que ces entretiens (clés XX-XX-XX-XX)")
    ap.add_argument("--limite", type=int, help="ne traiter que les N premiers entretiens (essai)")
    a = ap.parse_args()
    if a.executer or a.verifier:
        if not a.fichier or not a.fichier.is_file():
            sys.exit("--executer et --verifier demandent --fichier <classeur des rejets relu>.")
        executer(a.fichier, a.limite, verifier=a.verifier and not a.executer, cles=a.cles)
    else:
        preparer(a.fichier)


if __name__ == "__main__":
    main()
