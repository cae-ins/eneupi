"""Qualité des interrogations de l'ENE-UPI à partir des données et des paradonnées.

Produit un classeur Excel (un onglet par angle d'analyse) et affiche un résumé.
À relancer à chaque nouvel export Survey Solutions pendant la collecte.

Usage (depuis la racine du dépôt) :
    python 02_apurement/tools/qualite_interrogations.py
    python 02_apurement/tools/qualite_interrogations.py --donnees <dossier export STATA> \
        --paradonnees <dossier export Paradata> --tirage <Base_UPI_tiree.dta> --sortie <fichier.xlsx>

Sans argument, le script prend le dernier lot d'exports de data/entrees/survey_data et de
data/entrees/para_data, toutes versions du questionnaire réunies (voir exports.py). Les seuils d'alerte sont regroupés dans SEUILS : ce sont des
propositions (metier_propose), à ajuster avec l'équipe de supervision.
"""
from __future__ import annotations

import argparse
import math
import re
import sys
import warnings
from pathlib import Path

import numpy as np
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from exports import lot_donnees, lot_paradonnees, version  # noqa: E402

warnings.filterwarnings("ignore")

RACINE = Path(__file__).resolve().parents[2]

SEUILS = {
    "pause_max_s": 300,          # au-delà, l'écart entre deux événements n'est pas du temps d'entretien
    "duree_min_complet_min": 20,  # entretien complet (sections A à K) jugé trop court en dessous
    "reponse_rapide_s": 2,       # réponse saisie moins de 2 s après la précédente
    "part_rapide_max": 0.35,     # part de réponses rapides jugée anormale
    "heure_min": 6,              # entretien commencé avant 6 h
    "heure_max": 20,             # ou après 20 h
    "gps_precision_max_m": 50,   # précision GPS insuffisante au-delà
    "gps_distance_max_km": 5,    # distance au ménage de l'ENE-M jugée anormale (UPI à domicile surtout)
}

SECTIONS = ["A", "B", "C", "D", "E", "G", "H", "I", "J", "DI", "K"]
NSP = {8888, 9998}


def lire_dta(chemin: Path, **kw) -> pd.DataFrame:
    return pd.read_stata(chemin, convert_categoricals=False, **kw)


def lire_lot(dossiers: list[Path], fichier: str) -> pd.DataFrame:
    """Empile le même fichier de chaque version du questionnaire (un dossier d'export par version)."""
    tables = []
    for d in dossiers:
        if (d / fichier).is_file():
            t = lire_dta(d / fichier)
            if len(t):
                tables.append(t.assign(version_questionnaire=version(d)))
    if not tables:
        return lire_dta(dossiers[-1] / fichier).assign(version_questionnaire=version(dossiers[-1]))
    return pd.concat(tables, ignore_index=True)


def libelles(chemin: Path, variable: str) -> dict:
    """Libellés de valeurs d'une variable (Survey Solutions nomme le jeu de libellés comme la variable)."""
    with pd.read_stata(chemin, iterator=True) as lecteur:
        return lecteur.value_labels().get(variable, {})


def date(s: pd.Series) -> pd.Series:
    return pd.to_datetime(s.replace({"##N/A##": None, "": None}), errors="coerce")


def haversine_km(lat1, lon1, lat2, lon2):
    if any(pd.isna(v) for v in (lat1, lon1, lat2, lon2)):
        return np.nan
    p1, p2 = math.radians(lat1), math.radians(lat2)
    a = math.sin((p2 - p1) / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(math.radians(lon2 - lon1) / 2) ** 2
    return 2 * 6371 * math.asin(math.sqrt(a))


def nettoie_nom(s) -> str:
    s = "" if pd.isna(s) else str(s).upper()
    return re.sub(r"\s+", " ", re.sub(r"[^A-Z ]", " ", s)).strip()


def similarite_nom(a: str, b: str) -> float:
    """Part des mots du nom le plus court retrouvés dans l'autre (0 à 1)."""
    ta, tb = set(nettoie_nom(a).split()), set(nettoie_nom(b).split())
    if not ta or not tb:
        return 0.0
    return len(ta & tb) / min(len(ta), len(tb))


# --------------------------------------------------------------------------- paradonnées
def analyse_paradonnees(dossiers: list[Path]) -> tuple[pd.DataFrame, pd.DataFrame]:
    p = pd.concat([pd.read_csv(d / "paradata.tab", sep="\t", dtype=str, encoding="utf-8-sig") for d in dossiers],
                  ignore_index=True).fillna("")
    p["t"] = pd.to_datetime(p["timestamp_utc"], errors="coerce")
    decalage = pd.to_timedelta(p["tz_offset"].where(p["tz_offset"] != "", "00:00:00"))
    p["t_local"] = p["t"] + decalage
    p["order"] = p["order"].astype(int)
    p = p.sort_values(["interview__id", "order"])
    p["variable"] = p["parameters"].str.split("||", regex=False).str[0]
    lignes = []
    for iid, g in p.groupby("interview__id"):
        agent = g.loc[g["role"] == "1", "responsible"]
        saisie = g[(g["role"] == "1") & g["event"].isin(["AnswerSet", "AnswerRemoved"])]
        # les réponses préchargées à la création portent toutes l'horodatage de création : on les écarte
        creation = g.loc[g["event"] == "InterviewCreated", "t"].min()
        saisie = saisie[saisie["t"] > creation]
        ecarts = saisie["t"].diff().dt.total_seconds().dropna()
        actifs = ecarts[(ecarts >= 0) & (ecarts <= SEUILS["pause_max_s"])]
        rep = saisie[saisie["event"] == "AnswerSet"]
        # question (et ligne de roster) saisie plusieurs fois = réponse modifiée
        cle_q = rep["variable"] + "|" + rep["parameters"].str.split("||", regex=False).str[2].fillna("")
        lignes.append({
            "interview__id": iid,
            "agent": agent.iloc[0] if len(agent) else "",
            "n_agents": agent[agent != ""].nunique(),
            "creation_utc": creation,
            "premiere_saisie": saisie["t"].min(),
            "derniere_saisie": saisie["t"].max(),
            "n_jours_saisie": saisie["t"].dt.date.nunique(),
            "n_reponses": len(rep),
            "n_reponses_supprimees": int((saisie["event"] == "AnswerRemoved").sum()),
            "n_questions_modifiees": int(cle_q.duplicated().sum()),
            "duree_active_min": round(actifs.sum() / 60, 1),
            "n_pauses_longues": int((ecarts > SEUILS["pause_max_s"]).sum()),
            "mediane_s_par_reponse": round(float(actifs.median()), 1) if len(actifs) else np.nan,
            "part_reponses_rapides": round(float((actifs < SEUILS["reponse_rapide_s"]).mean()), 3) if len(actifs) else np.nan,
            "n_sessions": int((g["event"] == "Resumed").sum()),
            "n_completed": int((g["event"] == "Completed").sum()),
            # réponses saisies après la première clôture de l'entretien : retouches après coup
            "n_reponses_apres_cloture": int((rep["t"] > g.loc[g["event"] == "Completed", "t"].min()).sum()) if (g["event"] == "Completed").any() else 0,
            "n_rejets_superviseur": int((g["event"] == "RejectedBySupervisor").sum()),
            "fuseau_tablette": "|".join(sorted(set(g.loc[g["role"] == "1", "tz_offset"]))),
            "heure_debut_locale": saisie["t_local"].min().hour if len(saisie) else np.nan,
        })
    return pd.DataFrame(lignes), p


# --------------------------------------------------------------------------- données
def analyse(donnees: list[Path], paradonnees: list[Path], tirage: Path | None) -> dict[str, pd.DataFrame]:
    principal = max((f for f in donnees[-1].glob("*.dta") if "__" not in f.name), key=lambda f: f.stat().st_size).name
    m = lire_lot(donnees, principal)
    diag = lire_lot(donnees, "interview__diagnostics.dta")
    par, evenements = analyse_paradonnees(paradonnees)
    m = m.merge(par, on="interview__id", how="left").merge(
        diag[["interview__id", "n_questions_unanswered", "entities__errors", "questions__comments"]], on="interview__id", how="left")
    par = par.merge(m[["interview__id", "interview__key"]], on="interview__id", how="left")

    for c in m.select_dtypes("object"):
        m[c] = m[c].replace("##N/A##", "")

    # ---- résultat de la visite
    m["resultat"] = np.select(
        [m["R3"].eq(""), m["UPI_1"].eq(3), m["R5"].eq(2), m["UPI_2"].eq(2), m["UPI_2"].eq(3),
         m["permission"].eq(1) & m["K1"].eq(1), m["permission"].eq(1)],
        ["0 non commencé", "5 injoignable", "4 refus", "3 UPI n'existe plus", "3 UPI : ne sait pas",
         "1 complet", "2 partiel"], default="9 indéterminé")
    # K1 déclaré par l'agent contre le parcours réel
    m["k1_incoherent"] = (
        (m["K1"].isin([1, 2]) & m["permission"].ne(1))            # « rempli » sans questionnaire administré
        | (m["K1"].isin([6, 8, 9, 10]) & m["permission"].eq(1))   # refus / disparue alors que questionnaire administré
        | (m["K1"].eq(8) & m["R5"].ne(2)) | (m["K1"].eq(9) & m["UPI_2"].ne(2) & m["R5"].ne(2))
    )

    # ---- formalité de l'unité (règle du 05/11/2026, secteur seul) : voir 00-formalite_upi.do
    # A4a0_7 : choix unique en version 1 du questionnaire, choix multiple (A4a0_7__1, A4a0_7__2) ensuite
    compta = m["A4a0_7"].isin([1, 2]) if "A4a0_7" in m else False
    for c in ("A4a0_7__1", "A4a0_7__2"):
        if c in m:
            compta = compta | m[c].eq(1)
    m["upi_formelle"] = m["permission"].eq(1) & (m["A4a0_1"].eq(1) | m["A4a0_3"].eq(1) | m["A4a0_4"].eq(1) | compta)

    # ---- durées
    for s in SECTIONS:
        d, f = date(m[f"HH{s}_debut"]), date(m[f"HH{s}_fin"])
        m[f"duree_{s}_min"] = ((f - d).dt.total_seconds() / 60).round(1)
    m["duree_declaree_min"] = ((date(m["HHK_fin"]) - date(m["R3"])).dt.total_seconds() / 60).round(1)
    m["complet"] = m["resultat"].eq("1 complet")
    m["trop_court"] = m["complet"] & (m["duree_active_min"] < SEUILS["duree_min_complet_min"])
    m["hors_horaires"] = m["heure_debut_locale"].lt(SEUILS["heure_min"]) | m["heure_debut_locale"].ge(SEUILS["heure_max"])
    m["trop_rapide"] = m["complet"] & (m["part_reponses_rapides"] > SEUILS["part_rapide_max"])
    m["fuseau_decale"] = m["fuseau_tablette"].fillna("").str.contains("01:00:00")

    # ---- contenu
    num = m.select_dtypes("number")
    questions = [c for c in num.columns if re.match(r"^[A-K][0-9A-Za-z_]*$", c) and "__" not in c]
    m["n_ne_sait_pas"] = num[questions].isin(NSP).sum(axis=1)
    rosters = {"n_employes_listes": "mainoeuvre", "n_produits_commerce": "Prod_commerce", "n_services": "Prod_services",
               "n_produits_industrie": "Prod_industrie", "n_charges": "charges_fixes", "n_achats_commerce": "Dep_produits_commerce"}
    tailles = {}
    for nom, fichier in rosters.items():
        r = lire_lot(donnees, f"{fichier}.dta")
        tailles[fichier] = r
        m[nom] = m["interview__key"].map(r.groupby("interview__key").size()).fillna(0).astype(int)
    m["effectif_incoherent"] = m["permission"].eq(1) & m["A8b"].notna() & (m["A8b"] != m["n_employes_listes"])
    # chiffre d'affaires du mois : déclaré globalement (C1) contre la somme des rosters de production
    ca = sum(tailles[f].groupby("interview__key")[v].sum().reindex(m["interview__key"]).fillna(0).to_numpy()
             for f, v in [("Prod_commerce", "C5f"), ("Prod_services", "C6f"), ("Prod_industrie", "C4f")])
    m["ca_rosters"] = ca
    m["ratio_ca_rosters_sur_C1"] = np.where(m["C1"] > 0, (m["ca_rosters"] / m["C1"]).round(2), np.nan)
    m["ca_incoherent"] = m["permission"].eq(1) & (m["ca_rosters"] > 0) & ((m["ratio_ca_rosters_sur_C1"] > 3) | (m["ratio_ca_rosters_sur_C1"] < 1 / 3))
    m["effectif_depart_aberrant"] = m["A8a"] > 200
    m["montant_rond_C1"] = m["C1"].notna() & (m["C1"] % 10000 == 0)

    # ---- GPS
    m["gps_lat"] = m["R11a__Latitude"].fillna(m["R11b__Latitude"])
    m["gps_lon"] = m["R11a__Longitude"].fillna(m["R11b__Longitude"])
    m["gps_precision_m"] = m["R11a__Accuracy"].fillna(m["R11b__Accuracy"]).round(0)
    m["gps_absent"] = m["permission"].eq(1) & m["gps_lat"].isna()
    m["gps_imprecis"] = m["gps_precision_m"] > SEUILS["gps_precision_max_m"]

    # ---- rattachement à la liste tirée (cle_UPI = clé du ménage de l'ENE-M : plusieurs UPI possibles)
    m["n_entretiens_meme_cle"] = m.groupby("cle_UPI")["interview__key"].transform("size")
    m["n_upi_tirees_menage"], m["id_upi_propose"], m["similarite_nom"], m["distance_menage_km"] = np.nan, np.nan, np.nan, np.nan
    if tirage is not None and tirage.exists():
        t = lire_dta(tirage, columns=["id_upi", "interview_key", "membres_id", "m0", "gps_lat", "gps_long"])
        for i, ligne in m.iterrows():
            cand = t[t["interview_key"] == ligne["cle_UPI"]]
            m.at[i, "n_upi_tirees_menage"] = len(cand)
            if cand.empty:
                continue
            scores = cand["m0"].map(lambda n: similarite_nom(n, ligne["nom_upi"]))
            meilleur = scores.idxmax()
            m.at[i, "similarite_nom"] = round(scores.max(), 2)
            if len(cand) == 1 or scores.max() >= 0.5:
                m.at[i, "id_upi_propose"] = cand.at[meilleur, "id_upi"]
            m.at[i, "distance_menage_km"] = round(haversine_km(ligne["gps_lat"], ligne["gps_lon"],
                                                              cand.at[meilleur, "gps_lat"], cand.at[meilleur, "gps_long"]), 2)
    m["hors_liste"] = m["n_upi_tirees_menage"].fillna(0).eq(0)
    m["rattachement_incertain"] = m["id_upi_propose"].isna() & ~m["hors_liste"]
    m["doublon_upi"] = m["id_upi_propose"].notna() & m.duplicated("id_upi_propose", keep=False)
    m["gps_loin_menage"] = m["R11_0"].eq(1) & (m["distance_menage_km"] > SEUILS["gps_distance_max_km"])

    m["duree_negative"] = m["duree_declaree_min"] < 0
    alertes = ["upi_formelle", "k1_incoherent", "duree_negative", "trop_court", "trop_rapide", "hors_horaires", "fuseau_decale", "effectif_incoherent",
               "ca_incoherent", "effectif_depart_aberrant", "gps_absent", "gps_imprecis", "gps_loin_menage",
               "hors_liste", "rattachement_incertain", "doublon_upi"]
    m["n_alertes"] = m[alertes].sum(axis=1)

    equipes = libelles(donnees[-1] / principal, "R2b")
    m["equipe"] = m["R2b"].map(equipes).fillna(m["R2b"].astype("string"))

    # ---- tableaux
    identite = ["interview__key", "cle_UPI", "version_questionnaire", "equipe", "agent", "nom_upi", "resultat", "K1", "interview__status"]
    entretiens = m[identite + ["R3", "heure_debut_locale", "duree_declaree_min", "duree_active_min", "n_pauses_longues",
                               "n_jours_saisie", "n_reponses", "n_reponses_supprimees", "n_reponses_apres_cloture", "n_questions_modifiees",
                               "mediane_s_par_reponse", "part_reponses_rapides", "n_questions_unanswered", "entities__errors",
                               "n_ne_sait_pas", "A8b", "n_employes_listes", "C1", "ca_rosters", "ratio_ca_rosters_sur_C1",
                               "gps_precision_m", "distance_menage_km", "n_upi_tirees_menage", "id_upi_propose",
                               "similarite_nom", "fuseau_tablette"] + alertes + ["n_alertes"]
                   ].sort_values(["n_alertes", "interview__key"], ascending=[False, True])
    sections = m.loc[m["permission"].eq(1), ["interview__key", "agent", "resultat"] + [f"duree_{s}_min" for s in SECTIONS]]

    def synthese(cle):
        g = m.groupby(cle)
        c = m[m["complet"]].groupby(cle)
        return pd.DataFrame({
            "entretiens": g.size(),
            "complets": g["complet"].sum(),
            "partiels": g["resultat"].apply(lambda s: s.eq("2 partiel").sum()),
            "upi_disparues": g["resultat"].apply(lambda s: s.str.startswith("3").sum()),
            "refus": g["resultat"].apply(lambda s: s.eq("4 refus").sum()),
            "duree_active_mediane_min": c["duree_active_min"].median().round(1),
            "duree_active_min_min": c["duree_active_min"].min(),
            "part_reponses_rapides_moy": c["part_reponses_rapides"].mean().round(2),
            "produits_commerce_moy": m[m["Activites__7"].eq(1)].groupby(cle)["n_produits_commerce"].mean().round(1),
            "employes_listes_moy": c["n_employes_listes"].mean().round(1),
            "ne_sait_pas_moy": c["n_ne_sait_pas"].mean().round(1),
            "questions_sans_reponse_moy": c["n_questions_unanswered"].mean().round(1),
            "upi_formelles": g["upi_formelle"].sum(),
            "reponses_apres_cloture_moy": c["n_reponses_apres_cloture"].mean().round(1),
            "rejets_superviseur": g["n_rejets_superviseur"].sum(),
            "alertes_total": g["n_alertes"].sum(),
        }).reset_index()

    resultat = pd.crosstab(m["resultat"], m["K1"].fillna(-1).astype(int), margins=True).reset_index()
    alertes_tab = pd.DataFrame({"alerte": alertes, "entretiens": [int(m[a].sum()) for a in alertes]})
    alertes_tab["part"] = (alertes_tab["entretiens"] / len(m)).round(2)
    nsp = (num.loc[m["permission"].eq(1), questions].isin(NSP).sum().loc[lambda s: s > 0].sort_values(ascending=False)
           .rename("n_ne_sait_pas").reset_index().rename(columns={"index": "variable"}))
    nsp["part_des_repondants"] = (nsp["n_ne_sait_pas"] / num.loc[m["permission"].eq(1), nsp["variable"]].notna().sum().to_numpy()).round(2)
    return {
        "resume_alertes": alertes_tab,
        "resultat_x_K1": resultat,
        "par_equipe": synthese("equipe"),
        "par_agent": synthese("agent"),
        "entretiens": entretiens,
        "durees_sections": sections,
        "ne_sait_pas": nsp,
        "doublons_cle": m.loc[m["n_entretiens_meme_cle"] > 1, identite + ["nom_cm_upi", "R6", "n_upi_tirees_menage", "id_upi_propose", "similarite_nom", "doublon_upi"]].sort_values("cle_UPI"),
        "seuils": pd.DataFrame({"seuil": list(SEUILS), "valeur": list(SEUILS.values())}),
    }


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--donnees", type=Path, nargs="+", help="dossier(s) d'export, un par version du questionnaire")
    ap.add_argument("--paradonnees", type=Path, nargs="+")
    ap.add_argument("--tirage", type=Path, default=RACINE / "data/sorties/tirage/2026/Base_UPI_tiree.dta")
    ap.add_argument("--sortie", type=Path)
    a = ap.parse_args()
    donnees = a.donnees or lot_donnees()
    paradonnees = a.paradonnees or lot_paradonnees()
    sortie = a.sortie or RACINE / "data/sorties/qualite" / f"qualite_interrogations_{donnees[-1].name[-14:]}.xlsx"
    tables = analyse(donnees, paradonnees, a.tirage)
    sortie.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(sortie) as xl:
        for nom, table in tables.items():
            table.to_excel(xl, sheet_name=nom[:31], index=False)
    pd.set_option("display.width", 250, "display.max_columns", 40, "display.max_rows", 200)
    for nom in ["resume_alertes", "resultat_x_K1", "par_equipe", "par_agent"]:
        print(f"\n=== {nom}\n{tables[nom].to_string(index=False)}")
    print(f"\nClasseur écrit : {sortie}")


if __name__ == "__main__":
    main()
