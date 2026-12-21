"""Liste de rappel des entretiens réalisés avec les versions 1 et 2 du questionnaire.

Ces versions ne posaient pas trois informations (défauts corrigés dans la version 4) :
  - commerce : périodicité, nombre de périodes et quantité des achats de marchandises (D2b, D2c, D2d) ;
  - agriculture : montant payé pour les intrants achetés (D1A8_montant) ;
  - recrutement : nombre de primo-demandeurs parmi les personnes recrutées (B20).
Un entretien reste attaché à sa version : le rejeter ne fait pas apparaître ces questions. Les réponses
se recueillent par rappel, dans le classeur produit ici (colonnes « reponse_ »).

    python 02_apurement/tools/liste_rappels.py      # après 02_apurement/program/run.do

Sortie : data/sorties/rappels/UPI_a_completer_<horodatage de l'export>.xlsx
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parent))
from rapport_erreurs import RACINE, Sources  # noqa: E402

SORTIE = RACINE / "data/sorties/rappels"
VERSIONS_A_RATTRAPER = {1, 2}
MANQUANT = -999999999
BLOC_COMMERCE = "Commerce : achats de marchandises (D2)"
BLOC_INTRANTS = "Agriculture : intrants achetés (D1A8)"
BLOC_PRIMO = "Recrutement : primo-demandeurs (B20)"
COLONNES = ["interview__key", "equipe", "agent", "repondant", "chef_upi", "accepte_rappel", "contact_1", "contact_2", "statut",
            "version", "bloc", "produit", "unite", "valeur_saisie", "a_demander",
            "reponse_periodicite", "reponse_nb_periodes", "reponse_quantite", "reponse_valeur_FCFA", "reponse_nombre"]


def texte(v) -> str:
    return "" if pd.isna(v) or str(v).strip() in ("", "##N/A##") else str(v).strip()


def nombre(v):
    return None if pd.isna(v) or v == MANQUANT else (int(v) if float(v).is_integer() else float(v))


def premier(*valeurs) -> str:
    return next((texte(v) for v in valeurs if texte(v)), "")


def main() -> None:
    s = Sources()
    f, statuts = s.final, {}
    with pd.read_stata(next((RACINE / "data/sorties/apurement").glob("ENE_UPI_*_apure.dta")), iterator=True) as lecteur:
        statuts = lecteur.value_labels().get("statut_upi", {})
    concernes = f[f["version_questionnaire"].isin(VERSIONS_A_RATTRAPER)]

    def identite(cle: str) -> dict:
        r = f.loc[cle]
        return {"interview__key": cle, "equipe": s.equipe(cle), "agent": s.agent(cle), "repondant": texte(r["R6"]),
                "chef_upi": premier(r["R8"], r["nom_upi"]),
                "accepte_rappel": {1: "Oui", 2: "Non"}.get(nombre(r["DI1"]), "Non demandé"),
                "contact_1": premier(r["DI2A"], r["R9a2_R1"], r["R10"], r["contact_upi"]),
                "contact_2": premier(r["DI2B"], r["R9a2_R2"], r["R10A"]),
                "statut": statuts.get(nombre(r["statut_upi"]), ""), "version": nombre(r["version_questionnaire"])}

    lignes: list[dict] = []
    commerce, lib = s.roster("Dep_produits_commerce")
    for r in commerce[commerce["interview__key"].isin(concernes.index)].itertuples():
        if nombre(r.D2f) is not None:
            continue
        lignes.append({**identite(r.interview__key), "bloc": BLOC_COMMERCE, "produit": texte(r.D2A_liste),
                       "unite": lib.get("D2d_unite", {}).get(nombre(r.D2d_unite), ""), "valeur_saisie": nombre(r.D2e),
                       "a_demander": "Périodicité d'achat (jour, semaine, quinzaine, mois), nombre de périodes d'achat sur le dernier "
                                     "mois, quantité achetée par période. La colonne « valeur_saisie » est le prix unitaire déjà saisi."})
    intrants, lib = s.roster("Intrant_agricole")
    for r in intrants[intrants["interview__key"].isin(concernes.index) & (intrants["D1A7"] == 1)].itertuples():
        lignes.append({**identite(r.interview__key), "bloc": BLOC_INTRANTS,
                       "produit": lib.get("Intrant_agricole__id", {}).get(r.Intrant_agricole__id, str(r.Intrant_agricole__id)),
                       "unite": premier(r.D1A8x, lib.get("D1A8_unite", {}).get(nombre(r.D1A8_unite), "")),
                       "valeur_saisie": nombre(r.D1A8_quantite),
                       "a_demander": "Montant total payé pour cet intrant sur les 12 derniers mois, en FCFA. La colonne "
                                     "« valeur_saisie » est la quantité achetée déjà saisie."})
    for cle, r in concernes.iterrows():
        recrutes = nombre(r["B19"])
        if recrutes and recrutes > 0 and nombre(r["B20"]) is None:
            lignes.append({**identite(cle), "bloc": BLOC_PRIMO, "valeur_saisie": recrutes,
                           "a_demander": f"Parmi les {recrutes} personne(s) recrutée(s) au cours des 12 derniers mois, combien "
                                         "étaient à la recherche d'un emploi pour la première fois ?"})

    liste = pd.DataFrame(lignes).reindex(columns=COLONNES).sort_values(["equipe", "agent", "interview__key", "bloc", "produit"])
    par_bloc = liste.groupby("bloc").agg(upi=("interview__key", "nunique"), lignes=("interview__key", "size")).reset_index()
    par_equipe = liste.pivot_table(index="equipe", columns="bloc", values="interview__key", aggfunc="nunique", fill_value=0)
    par_equipe.insert(0, "upi_a_rappeler", liste.groupby("equipe")["interview__key"].nunique())
    par_equipe["lignes"] = liste.groupby("equipe").size()
    par_equipe = par_equipe.reset_index()
    upi = liste.drop_duplicates("interview__key")
    sans_achat = int(((concernes["Activites__7"] == 1) & (concernes["D2A"] == 2)).sum())
    lisez_moi = pd.DataFrame([
        ("Export Survey Solutions", s.export),
        ("Entretiens des versions 1 et 2", len(concernes)),
        ("Entretiens à rappeler", upi.shape[0]),
        ("dont ayant accepté d'être rappelés", int((upi["accepte_rappel"] == "Oui").sum())),
        ("dont sans aucun numéro", int((upi["contact_1"] == "").sum())),
        ("Lignes à compléter", len(liste)),
        ("Commerçants déclarant n'avoir rien dépensé en marchandises (D2A = Non), hors liste", sans_achat),
        ("Saisie", "Une ligne par information manquante. Remplir seulement les colonnes « reponse_ » de la ligne."),
        (BLOC_COMMERCE, "reponse_periodicite, reponse_nb_periodes (1 à 30), reponse_quantite ; reponse_valeur_FCFA si le répondant ne "
                        "sait donner que le montant total du mois."),
        (BLOC_INTRANTS, "reponse_valeur_FCFA."),
        (BLOC_PRIMO, "reponse_nombre, entre 0 et le nombre de personnes recrutées (colonne valeur_saisie)."),
        ("Secteur de l'UPI (A1a)", "Pas de rappel : se déduit de l'activité décrite en A1 une fois codée."),
    ], columns=["rubrique", "valeur"])

    SORTIE.mkdir(parents=True, exist_ok=True)
    horodatage = (re.search(r"\d{8}T\d{4}Z$", s.export) or [s.export])[0]
    sortie = SORTIE / f"UPI_a_completer_{horodatage}.xlsx"
    with pd.ExcelWriter(sortie, engine="openpyxl") as classeur:
        for nom, table in (("lisez-moi", lisez_moi), ("a_completer", liste), ("par_equipe", par_equipe), ("par_bloc", par_bloc)):
            table.to_excel(classeur, sheet_name=nom, index=False)
            feuille = classeur.sheets[nom]
            for cellule in feuille[1]:
                cellule.font, cellule.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3864")
                cellule.alignment = Alignment(wrap_text=True, vertical="top")
            feuille.freeze_panes = "A2"
            for i, colonne in enumerate(table.columns, 1):
                largeur = max([len(str(colonne))] + [len(str(v)) for v in table[colonne].head(300)])
                feuille.column_dimensions[get_column_letter(i)].width = min(max(largeur + 2, 10), 60)
        saisie = PatternFill("solid", fgColor="FFF2CC")
        feuille = classeur.sheets["a_completer"]
        for i, colonne in enumerate(liste.columns, 1):
            if colonne.startswith("reponse_"):
                for cellule in feuille[get_column_letter(i)][1:]:
                    cellule.fill = saisie

    print(f"{upi.shape[0]} entretiens à rappeler, {len(liste)} lignes : {sortie}")
    print(par_bloc.to_string(index=False))
    print(par_equipe.to_string(index=False))
    print(lisez_moi.head(7).to_string(index=False))


if __name__ == "__main__":
    main()
