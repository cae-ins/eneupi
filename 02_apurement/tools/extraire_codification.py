"""Extrait les textes de l'ENE-UPI à coder, un classeur par type de codification, comme à l'ENE-M.

À lancer après run.do (lit la copie de travail data/apurement/brute, toutes versions réunies) :

    python 02_apurement/tools/extraire_codification.py

Quatre classeurs dans data/sorties/codification/<horodatage de l'export>/ :

    codification_activite_UPI      activité de l'UPI (A1)                  -> code CIAP
    codification_professions_UPI   postes de la main-d'œuvre (B1A) et
                                   postes vacants (H1b)                    -> code CITP
    codification_produits_UPI      produit principal (A1_1) et produits,
                                   services, matières des tableaux         -> code de la nomenclature des produits
    recodage_autres_UPI            champs « Autre à préciser »             -> modalité de la question fermée

Chaque feuille porte les clés de l'entretien (et de la ligne du tableau), le texte saisi, le contexte
utile au codeur et des colonnes vides à remplir. Aucun code n'est proposé à la place des codeurs ; pour
l'activité, le code CIAP et les libellés déclarés par le même chef d'UPI à l'ENE-M sont donnés à titre
de repère.

Reprise d'un travail déjà fait : les classeurs rendus par les codeurs se déposent dans
data/entrees/codification/ sous leur nom sans horodatage (codification_activite_UPI.xlsx, etc.).
À l'extraction suivante, les codes déjà saisis sont reportés sur les mêmes clés et la colonne « statut »
distingue « déjà codé » de « à coder » : les codeurs ne refont pas ce qui est fait.

Les noms des travailleurs (B1) ne sont pas extraits : ils ne servent pas à la codification.
"""
from __future__ import annotations

import io
import json
import re
import sys
import warnings
import zipfile
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from exports import lot_donnees  # noqa: E402

warnings.filterwarnings("ignore")

RACINE = Path(__file__).resolve().parents[2]
BRUTE = RACINE / "data/apurement/brute"
STANDARD = RACINE / "data/apurement/standard"
SORTIES = RACINE / "data/sorties"
RENDUS = RACINE / "data/entrees/codification"
TIRAGE = SORTIES / "tirage/2026/Base_UPI_tiree.dta"
REFERENTIEL_CITP = Path.home() / "Desktop/ENE_APUREMENT/document/codification/referentiel_citp_codes.xlsx"

# Tableaux dont le nom de ligne est un produit, un service ou une matière saisi en clair :
# feuille -> (fichier, colonne du texte, colonnes de contexte)
TABLEAUX_PRODUITS = {
    "Produits_transformes": ("Prod_industrie", "C4a1", ["C4d_unite", "C4d_unite_Aut", "C4e"]),
    "Produits_commerce": ("Prod_commerce", "C5a", ["C5d_unite", "C5d_unite_Aut", "C5e"]),
    "Services": ("Prod_services", "C6a", ["C6d_unite", "C6d_unite_Aut", "C6e"]),
    "Cultures": ("Prod_agricole", "C1A7", ["C1A9"]),
    "Matieres_premieres": ("matieres_premires_industrie", "D1a_liste", ["D1d_unite", "D1e_1"]),
    "Achats_commerce": ("Dep_produits_commerce", "D2A_liste", ["D2d_unite", "D2e"]),
    "Achats_services": ("Dep_produits_services", "D3a_liste", ["D3d_unite", "D3e"]),
}


def lire(nom: str) -> tuple[pd.DataFrame, dict]:
    with pd.read_stata(BRUTE / f"{nom}.dta", iterator=True, convert_categoricals=False) as lecteur:
        return lecteur.read(), lecteur.value_labels()


def texte(s: pd.Series) -> pd.Series:
    return s.fillna("").astype(str).str.strip().replace("##N/A##", "")


def libelle(s: pd.Series, etiquettes: dict) -> pd.Series:
    """Code suivi de son libellé (« 3 - Mois »), vide si non renseigné."""
    return s.map(lambda v: "" if pd.isna(v) else f"{int(v)} - {etiquettes.get(int(v), '')}".rstrip(" -"))


def questionnaire() -> dict:
    with zipfile.ZipFile(lot_donnees()[-1] / "Questionnaire" / "content.zip") as z:
        doc = json.loads(z.read("document.json").decode("utf-8-sig"))
        categories = {n.split("/")[-1][:-5]: pd.read_excel(io.BytesIO(z.read(n))) for n in z.namelist() if n.startswith("Categories/")}
    questions = {}

    def descendre(n):
        nom = n.get("StataExportCaption") or n.get("VariableName")
        if nom and "Question" in n.get("$type", ""):
            questions[nom] = n
        for e in n.get("Children") or []:
            descendre(e)
    descendre(doc)
    return {"questions": questions, "categories": categories}


def propre(s) -> str:
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", str(s or ""))).strip()


def reporter(df: pd.DataFrame, classeur: str, feuille: str, cles: list[str], a_remplir: list[str]) -> pd.DataFrame:
    """Reporte les codes déjà saisis dans un classeur rendu (data/entrees/codification/<classeur>.xlsx)."""
    for c in a_remplir:
        df[c] = ""
    rendu = RENDUS / f"{classeur}.xlsx"
    if rendu.is_file():
        try:
            ancien = pd.read_excel(rendu, sheet_name=feuille, dtype=str).fillna("")
            ancien = ancien[[c for c in cles + a_remplir if c in ancien.columns]].drop_duplicates(cles)
            fusion = df.drop(columns=a_remplir).astype({c: str for c in cles}).merge(ancien, on=cles, how="left").fillna("")
            for c in a_remplir:
                df[c] = fusion[c].to_numpy() if c in fusion else ""
        except ValueError:
            pass  # feuille absente du classeur rendu
    df.insert(len(cles), "statut", (df[a_remplir[0]].astype(str).str.strip() != "").map({True: "déjà codé", False: "à coder"}))
    return df.sort_values(["statut"] + cles, ascending=[True] + [True] * len(cles), key=lambda s: s if s.name != "statut" else s.map({"à coder": 0, "déjà codé": 1}))


def ecrire(chemin: Path, feuilles: dict[str, pd.DataFrame], notice: list[str]) -> None:
    with pd.ExcelWriter(chemin, engine="openpyxl") as xl:
        pd.DataFrame({"Lisez-moi": notice}).to_excel(xl, sheet_name="Lisez-moi", index=False)
        xl.sheets["Lisez-moi"].column_dimensions["A"].width = 140
        for nom, df in feuilles.items():
            df.to_excel(xl, sheet_name=nom[:31], index=False)
            feuille = xl.sheets[nom[:31]]
            feuille.freeze_panes = "A2"
            for i, colonne in enumerate(df.columns):
                largeur = max(len(str(colonne)), int(df[colonne].astype(str).str.len().quantile(0.9)) if len(df) else 0)
                feuille.column_dimensions[feuille.cell(row=1, column=i + 1).column_letter].width = min(max(largeur + 2, 10), 60)


def main() -> None:
    m, lib = lire(next(f for f in BRUTE.glob("ENE_UPI_*.dta")).stem)
    m = m[m["permission"] == 1].copy()  # questionnaires administrés
    horodatage = (SORTIES / "apurement/apurement_export.txt").read_text(encoding="utf-8").strip()[-14:]
    dossier = SORTIES / "codification" / horodatage
    dossier.mkdir(parents=True, exist_ok=True)
    q = questionnaire()
    derivees = pd.read_stata(STANDARD / "UPI_derivees.dta", convert_categoricals=False)[["interview__key", "id_upi"]]
    m = m.merge(derivees, on="interview__key", how="left")
    if TIRAGE.is_file():
        tirage = pd.read_stata(TIRAGE, convert_categoricals=False, columns=["id_upi", "ep2a", "ep2b", "ciap"])
        m = m.merge(tirage.rename(columns={"ep2a": "enem_activite_declaree", "ep2b": "enem_produits_declares", "ciap": "enem_code_ciap"}),
                    on="id_upi", how="left")
    for c in ("enem_activite_declaree", "enem_produits_declares", "enem_code_ciap"):
        m[c] = texte(m[c]) if c in m else ""
    m["activite_UPI"], m["produits_UPI"] = texte(m["A1"]), texte(m["A1_1"])
    m["equipe"] = m["R2b"].map(lambda v: "" if pd.isna(v) else lib.get("R2b", {}).get(int(v), str(int(v))))
    contexte = m[["interview__key", "activite_UPI", "produits_UPI"]]
    secteurs = {1: "agriculture", 2: "élevage", 3: "aquaculture", 4: "pêche", 5: "sylviculture", 6: "transformation", 7: "commerce", 8: "services"}
    m["types_activite"] = m.apply(lambda r: ", ".join(nom for k, nom in secteurs.items() if r.get(f"Activites__{k}") == 1), axis=1)
    bilan = []

    # ---- 1. Activité de l'UPI -> CIAP
    activite = pd.DataFrame({
        "interview__key": m["interview__key"], "interview__id": m["interview__id"], "id_upi": m["id_upi"].astype("Int64").astype(str).replace("<NA>", ""),
        "equipe": m["equipe"], "A1_activite_decrite": m["activite_UPI"],
        "A1_codif_choix_agent": libelle(m["A1_codif"], lib.get("A1_codif", {})),
        "A1_1_produits_decrits": m["produits_UPI"], "types_activite_coches": m["types_activite"],
        "enem_activite_declaree": m["enem_activite_declaree"], "enem_produits_declares": m["enem_produits_declares"],
        "enem_code_ciap": m["enem_code_ciap"],
    })
    activite = reporter(activite, "codification_activite_UPI", "Activite", ["interview__key"], ["code_ciap_activite", "observation"])
    ecrire(dossier / f"codification_activite_UPI_{horodatage}.xlsx", {"Activite": activite}, [
        "ENE-UPI 2026 - Codification de l'activité de l'unité de production (CIAP).",
        "Une ligne par UPI enquêtée. Texte à coder : A1_activite_decrite, à lire avec A1_1_produits_decrits.",
        "À remplir : code_ciap_activite (code CIAP complet, comme pour l'activité principale de l'ENE-M) ; observation si le texte ne permet pas de coder.",
        "A1_codif_choix_agent : activité choisie par l'agent dans la liste du questionnaire. C'est une indication, pas un code CIAP.",
        "enem_* : ce que le même chef d'UPI a déclaré à l'ENE-M (T1 2026) et le code CIAP retenu alors. Repère seulement : l'activité a pu changer.",
        "Ne pas modifier interview__key ni l'ordre des colonnes : ces clés servent à réintégrer les codes.",
        "statut : « déjà codé » = code repris d'un classeur rendu ; « à coder » = à traiter.",
    ])
    bilan.append(("Activité de l'UPI (CIAP)", "Activite", len(activite), int((activite["statut"] == "à coder").sum())))

    # ---- 2. Professions -> CITP
    mo, lib_mo = lire("mainoeuvre")
    mo = mo.merge(contexte, on="interview__key", how="inner")
    mo["poste"] = texte(mo["B1A"])
    main_oeuvre = pd.DataFrame({
        "interview__key": mo["interview__key"], "mainoeuvre__id": mo["mainoeuvre__id"].astype(int), "B1A_poste_occupe": mo["poste"],
        "B4_lien_avec_le_chef": libelle(mo["B4"], lib_mo.get("B4", {})), "B5_niveau_etudes": libelle(mo["B5"], lib_mo.get("B5", {})),
        "B8_nature_paiement": libelle(mo["B8"], lib_mo.get("B8", {})), "activite_UPI": mo["activite_UPI"],
    })[lambda d: d["B1A_poste_occupe"] != ""]
    main_oeuvre = reporter(main_oeuvre, "codification_professions_UPI", "Main_oeuvre", ["interview__key", "mainoeuvre__id"], ["code_citp_poste", "observation"])
    pv, lib_pv = lire("Poste_New")
    pv = pv.merge(contexte, on="interview__key", how="inner")
    postes = pd.DataFrame({
        "interview__key": pv["interview__key"], "Poste_New__id": pv["Poste_New__id"].astype(int), "H1b_intitule_poste": texte(pv["H1b"]),
        "H1c_type_poste": libelle(pv["H1c"], lib_pv.get("H1c", {})), "H1d_niveau_requis": libelle(pv["H1d"], lib_pv.get("H1d", {})),
        "activite_UPI": pv["activite_UPI"],
    })[lambda d: d["H1b_intitule_poste"] != ""]
    postes = reporter(postes, "codification_professions_UPI", "Postes_vacants", ["interview__key", "Poste_New__id"], ["code_citp_poste", "observation"])
    feuilles = {"Main_oeuvre": main_oeuvre, "Postes_vacants": postes}
    if REFERENTIEL_CITP.is_file():
        feuilles["Referentiel_CITP"] = pd.read_excel(REFERENTIEL_CITP, dtype=str)
    ecrire(dossier / f"codification_professions_UPI_{horodatage}.xlsx", feuilles, [
        "ENE-UPI 2026 - Codification des professions (CITP).",
        "Main_oeuvre : une ligne par personne qui travaille dans l'UPI. Texte à coder : B1A_poste_occupe, à lire avec l'activité de l'UPI.",
        "Postes_vacants : une ligne par poste nouvellement créé, à libérer ou inoccupé. Texte à coder : H1b_intitule_poste.",
        "À remplir : code_citp_poste (même référentiel CITP que l'emploi principal de l'ENE-M, feuille Referentiel_CITP) ; observation si le texte ne permet pas de coder.",
        "B4 = 1 désigne le chef de l'UPI : son poste est souvent décrit comme « propriétaire » ou « gérant » ; coder le métier exercé, d'après l'activité de l'UPI.",
        "Ne pas modifier interview__key, mainoeuvre__id, Poste_New__id ni l'ordre des colonnes.",
    ])
    bilan += [("Postes de la main-d'œuvre (CITP)", "Main_oeuvre", len(main_oeuvre), int((main_oeuvre["statut"] == "à coder").sum())),
              ("Postes vacants (CITP)", "Postes_vacants", len(postes), int((postes["statut"] == "à coder").sum()))]

    # ---- 3. Produits, services, matières -> nomenclature des produits
    feuilles = {}
    principal = pd.DataFrame({
        "interview__key": m["interview__key"], "A1_1_produits_decrits": m["produits_UPI"],
        "A1_1_codif_choix_agent": libelle(m["A1_1_codif"], lib.get("A1_1_codif", {})), "activite_UPI": m["activite_UPI"],
    })
    feuilles["Produit_principal"] = reporter(principal, "codification_produits_UPI", "Produit_principal", ["interview__key"], ["code_produit", "observation"])
    bilan.append(("Produit principal de l'UPI", "Produit_principal", len(principal), int((feuilles["Produit_principal"]["statut"] == "à coder").sum())))
    for feuille, (fichier, colonne, ctx) in TABLEAUX_PRODUITS.items():
        t, lib_t = lire(fichier)
        t = t.merge(contexte, on="interview__key", how="inner")
        ids = [c for c in t.columns if c.endswith("__id") and c != "interview__id"]
        d = pd.DataFrame({"interview__key": t["interview__key"]})
        for i in ids:
            d[i] = t[i].astype(int)
        d[f"{colonne}_texte"] = texte(t[colonne])
        for c in ctx:
            if c in t:
                d[c] = libelle(t[c], lib_t[c]) if c in lib_t else (texte(t[c]) if t[c].dtype == object else t[c])
        d["activite_UPI"] = t["activite_UPI"]
        d = d[d[f"{colonne}_texte"] != ""]
        feuilles[feuille] = reporter(d, "codification_produits_UPI", feuille, ["interview__key"] + ids, ["code_produit", "observation"])
        bilan.append((f"{feuille.replace('_', ' ')} ({colonne})", feuille, len(d), int((feuilles[feuille]["statut"] == "à coder").sum())))
    cle = (q["questions"].get("A1_1_codif", {}).get("CategoriesId") or "").replace("-", "")
    if cle in q["categories"]:
        feuilles["Nomenclature_produits"] = q["categories"][cle][["id", "text"]].rename(columns={"id": "code_produit", "text": "libelle"})
    ecrire(dossier / f"codification_produits_UPI_{horodatage}.xlsx", feuilles, [
        "ENE-UPI 2026 - Codification des produits, services et matières premières.",
        "Produit_principal : une ligne par UPI (A1_1). Les autres feuilles : une ligne par produit, service ou matière saisi dans un tableau.",
        "À remplir : code_produit, pris dans la feuille Nomenclature_produits (celle du questionnaire) ; observation si aucun code ne convient.",
        "A1_1_codif_choix_agent : produit choisi par l'agent dans la liste. C'est une indication à confirmer ou à corriger.",
        "Les unités et prix sont donnés pour aider à comprendre de quel produit il s'agit ; ils ne sont pas à coder.",
        "Ne pas modifier interview__key, les colonnes terminées par __id ni l'ordre des colonnes.",
    ])

    # ---- 4. Autres à préciser -> modalité de la question fermée
    feuilles, modalites = {}, []
    for chemin in sorted((SORTIES / "apurement/document/autres").glob("*_Aut.xlsx")):
        variable = chemin.stem[:-4]
        d = pd.read_excel(chemin, dtype=str).fillna("")
        ids = ["interview__key"] + [c for c in d.columns if c.endswith("__id")]
        d = d.drop(columns=[c for c in ("cle_UPI", "R2b", "R2a") if c in d.columns]).rename(columns={"A1": "activite_UPI"})
        feuilles[variable] = reporter(d, "recodage_autres_UPI", variable, ids, ["code_valide", "observation"])
        condition = propre(q["questions"].get(variable, {}).get("ConditionExpression"))
        parent = re.match(r"\s*(\w+)", condition).group(1) if condition else ""
        for a in q["questions"].get(parent, {}).get("Answers") or []:
            modalites.append({"champ_autre": variable, "question_fermee": parent, "code": a.get("AnswerValue"), "modalite": propre(a.get("AnswerText"))})
        bilan.append((f"Autre à préciser : {variable}", variable, len(d), int((feuilles[variable]["statut"] == "à coder").sum())))
    if feuilles:
        feuilles["Modalites"] = pd.DataFrame(modalites)
        ecrire(dossier / f"recodage_autres_UPI_{horodatage}.xlsx", feuilles, [
            "ENE-UPI 2026 - Recodage des champs « Autre à préciser ».",
            "Une feuille par champ. Chaque ligne donne la réponse à la question fermée et le texte saisi en précision.",
            "À remplir : code_valide = code de la modalité existante qui correspond au texte (feuille Modalites). Laisser vide si le texte est bien un « autre ».",
            "observation : à utiliser si plusieurs réponses reviennent souvent et mériteraient une nouvelle modalité.",
            "Pour une unité « à préciser » (sac, boîte, bidon), indiquer dans observation la contenance en kg ou en litres si elle est connue.",
            "Ne pas modifier interview__key, les colonnes terminées par __id ni l'ordre des colonnes.",
        ])

    resume = pd.DataFrame(bilan, columns=["codification", "feuille", "lignes", "a_coder"])
    print(resume.to_string(index=False))
    print(f"\n{int((m['permission'] == 1).sum())} UPI enquêtées. Classeurs écrits dans : {dossier}")


if __name__ == "__main__":
    main()
