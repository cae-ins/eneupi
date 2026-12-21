"""Rapport d'erreurs de collecte de l'ENE-UPI au format Word, à remettre aux chefs d'équipe.

Reprend les rapports Excel produits par l'apurement (data/sorties/apurement/document) et les
présente par équipe : numéro d'entretien, agent, variable, valeur saisie, observation.
À lancer après run.do :

    python 02_apurement/tools/rapport_erreurs.py [--sortie <fichier.docx>] [--sans-equipes]

Deux sorties : le rapport d'ensemble, et un rapport par équipe (document/rapports_equipes/) qui reprend
le préambule et le seul tableau de l'équipe, à remettre à chaque chef d'équipe. Chaque rapport est aussi
converti en PDF avec Word (--sans-pdf pour s'en passer).

Les anomalies qui viennent du questionnaire (et non de l'agent) sont écartées : elles sont décrites
dans la note produite par docs/defauts_questionnaire/gen_defauts_questionnaire.py.
"""
from __future__ import annotations

import argparse
import re
import sys
import warnings
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

sys.path.insert(0, str(Path(__file__).resolve().parent))
warnings.filterwarnings("ignore")

RACINE = Path(__file__).resolve().parents[2]
DOCUMENT = RACINE / "data/sorties/apurement/document"
BRUTE = RACINE / "data/apurement/brute"
SORTIES = RACINE / "data/sorties/apurement"
CONTEXTE = {"interview__key", "cle_UPI", "version_questionnaire", "R2b", "R2a", "K1", "interview__status", "commentaire"}
QUESTIONNAIRE = "Questionnaire"  # « équipe » fictive des anomalies dues au CAPI


ETIQUETTES: dict[str, str] = {}  # libellés des variables, lus dans les fichiers Stata


def question(variable: str) -> str:
    """Libellé de la question, sans le code répété en tête."""
    brut = ETIQUETTES.get(variable, "")
    if not brut:  # choix multiple : le libellé est porté par les colonnes variable__code, suivi de « :modalité »
        brut = next((t.rsplit(":", 1)[0] for c, t in ETIQUETTES.items() if c.startswith(variable + "__")), "")
    texte = re.sub(rf"^{re.escape(variable)}\s*[.:]?\s*", "", brut, flags=re.I).strip()
    return f"« {texte} »" if texte else "Question"


def nombre(x) -> str:
    if pd.isna(x):
        return "vide"
    if isinstance(x, (int, float)) and float(x).is_integer():
        return f"{int(x):,}".replace(",", " ")
    return str(x).strip()


def lire(chemin: Path) -> tuple[pd.DataFrame, dict]:
    with pd.read_stata(chemin, iterator=True, convert_categoricals=False) as lecteur:
        ETIQUETTES.update(lecteur.variable_labels())
        return lecteur.read(), lecteur.value_labels()


class Sources:
    def __init__(self) -> None:
        principal = next(BRUTE.glob("ENE_UPI_*.dta"), None)
        if principal is None:
            sys.exit("Copie de travail absente : lancer d'abord 02_apurement/program/run.do")
        self.m, self.lib = lire(principal)
        self.m = self.m.set_index("interview__key")
        self.final = pd.read_stata(next(SORTIES.glob("ENE_UPI_*_apure.dta")), convert_categoricals=False).set_index("interview__key")
        self.export = (SORTIES / "apurement_export.txt").read_text(encoding="utf-8").strip()
        self.rosters: dict[str, tuple[pd.DataFrame, dict]] = {}
        # identifiant de connexion de l'agent, d'après les paradonnées
        self.login: dict[str, str] = {}
        from exports import lot_paradonnees
        paradonnees = [d / "paradata.tab" for d in lot_paradonnees() if (d / "paradata.tab").is_file()]
        if paradonnees:
            p = pd.concat([pd.read_csv(f, sep="\t", dtype=str, encoding="utf-8-sig") for f in paradonnees], ignore_index=True).fillna("")
            premier = p[p["role"] == "1"].drop_duplicates("interview__id").set_index("interview__id")["responsible"]
            self.login = self.m["interview__id"].map(premier).dropna().to_dict()

    def libelle(self, variable: str, valeur) -> str:
        if pd.isna(valeur):
            return "vide"
        return str(self.lib.get(variable, {}).get(int(valeur), nombre(valeur)))

    def valeur(self, cle: str, variable: str) -> str:
        v = self.m.at[cle, variable]
        if isinstance(v, str):
            return "vide" if v in ("", "##N/A##") else v
        return self.libelle(variable, v)

    def roster(self, nom: str) -> tuple[pd.DataFrame, dict]:
        if nom not in self.rosters:
            self.rosters[nom] = lire(BRUTE / f"{nom}.dta")
        return self.rosters[nom]

    def equipe(self, cle: str) -> str:
        code = self.m.at[cle, "R2b"]
        if pd.isna(code):  # entretien non commencé : équipe d'après l'identifiant de connexion (UPI_Eq_5_agt_2)
            m = re.search(r"Eq_(\d+)", self.login.get(cle, ""))
            code = int(m.group(1)) if m else None
        if code is None:
            return "Équipe inconnue"
        # numéro d'équipe (code R2b) puis nom du chef (libellé R2b) ; numéro cadré pour que le tri suive les numéros
        noms = self.lib.get("R2b", {})
        numero = str(int(code)).zfill(len(str(max(noms, default=0))))
        chef = str(noms.get(int(code), "")).strip()
        return f"Équipe {numero} — {chef}" if chef else f"Équipe {numero}"

    def agent(self, cle: str) -> str:
        code, login = self.m.at[cle, "R2a"], self.login.get(cle, "")
        nom = "" if pd.isna(code) else str(self.lib.get("R2a", {}).get(int(code), int(code)))
        return f"{nom} ({login})" if nom and login else nom or login or "inconnu"


# --------------------------------------------------------------------------- une ligne par erreur
def collecter(s: Sources) -> list[dict]:
    lignes: list[dict] = []

    def ajouter(cle, variable, valeur, observation, questionnaire=False):
        lignes.append({"equipe": QUESTIONNAIRE if questionnaire else s.equipe(cle), "equipe_reelle": s.equipe(cle),
                       "agent": s.agent(cle), "entretien": cle, "variable": variable, "valeur": valeur, "observation": observation})

    def rapport(nom: str) -> pd.DataFrame:
        chemin = DOCUMENT / f"{nom}.xlsx"
        return pd.read_excel(chemin) if chemin.exists() else pd.DataFrame()

    # ---- 1. Formalité de l'unité
    for _, r in rapport("formalite/UPI_formelles").iterrows():
        k = r["interview__key"]
        criteres = [f"{v} = {s.valeur(k, v)}" for v, ok in [("A4a0_1", [1]), ("A4a0_3", [1]), ("A4a0_4", [1]), ("A4a0_7", [1, 2]),
                                                                  ("A4a0_7__1", [1]), ("A4a0_7__2", [1])]
                    if v in s.m.columns and s.m.at[k, v] in ok]
        ajouter(k, ", ".join(c.split(" = ")[0] for c in criteres), " ; ".join(criteres),
                "L'unité ressort FORMELLE selon la règle du 05/11/2026, donc hors du champ de l'enquête. À l'ENE-M, le même chef d'UPI "
                "avait répondu Non à toutes ces questions. Reposer les questions au chef d'UPI : l'unité est-elle vraiment inscrite au "
                "registre du commerce (RCCM) ? tient-elle vraiment une comptabilité harmonisée ? Corriger si l'agent s'est trompé ; "
                "sinon signaler l'unité au superviseur.")
    for _, r in rapport("formalite/UPI_formalite_ne_sait_pas").iterrows():
        k = r["interview__key"]
        nsp = [v for v in ("A4a0_1", "A4a0_3", "A4a0_4", "A4a0_7") if s.m.at[k, v] == 9998] \
            + (["A4a0_7"] if "A4a0_7__9998" in s.m.columns and s.m.at[k, "A4a0_7__9998"] == 1 else [])
        ajouter(k, ", ".join(nsp), " ; ".join(f"{v} = Ne sait pas" for v in nsp),
                "Critère de formalité en « Ne sait pas » : l'unité est classée informelle par défaut, sans certitude. "
                "Relancer le chef d'UPI pour obtenir une réponse (Oui ou Non, ou le système comptable).")

    # ---- 2. Rattachement et doublons
    d = rapport("rattachement/Doublons_UPI")
    for _, r in d.iterrows():
        k = r["interview__key"]
        autres = d[(d["id_upi"] == r["id_upi"]) & (d["interview__key"] != k)]
        autre = " ; ".join(f"{a['interview__key']} ({s.agent(a['interview__key'])}, répondant {a['R6']})" for _, a in autres.iterrows())
        ajouter(k, "cle_UPI, nom_upi", f"cle_UPI = {r['cle_UPI']} ; nom_upi = {r['nom_upi']} ; répondant (R6) = {r['R6']}",
                f"La même UPI de la liste tirée (id_upi {nombre(r['id_upi'])}) est enquêtée deux fois. Autre entretien : {autre}. "
                "Le ménage compte deux UPI tirées : vérifier quelle UPI chaque entretien concerne réellement, corriger le nom du chef "
                "d'UPI si l'un des deux porte sur l'autre UPI du ménage, sinon supprimer l'entretien en double.")
    for _, r in rapport("rattachement/Rattachement_a_valider").iterrows():
        ajouter(r["interview__key"], "cle_UPI, nom_upi", f"cle_UPI = {r['cle_UPI']} ; nom_upi = {r['nom_upi']}",
                "Entretien impossible à rattacher à une UPI de la liste tirée (clé absente de la liste, ou nom du chef d'UPI non "
                "reconnu parmi les UPI du ménage). Indiquer l'identifiant de l'UPI enquêtée.")

    # ---- 3. Résultat de l'entretien
    for k in s.final.index[s.final["statut_upi"] == 0]:
        ajouter(k, "R3 et suivantes", "vide",
                "Entretien créé sur la tablette mais jamais commencé : aucune réponse saisie. À réaliser, ou à supprimer s'il a été créé par erreur.")
    for k in s.final.index[s.final["duree_declaree_min"] < 0]:
        ajouter(k, "R3, HHK_fin", f"R3 = {s.valeur(k, 'R3')} ; HHK_fin = {s.valeur(k, 'HHK_fin')}",
                "L'heure de fin de l'entretien est antérieure à l'heure de début : un horodatage a été réenregistré après coup. "
                "Ne pas retoucher les questions d'horodatage une fois la section commencée.")
    for _, r in rapport("SK/Erreur_K1_parcours_coh").iterrows():
        k = r["interview__key"]
        motif = "l'UPI n'existe plus (UPI_2 = Non)" if s.m.at[k, "UPI_2"] == 2 else "le répondant a refusé (R5 = Non)"
        ajouter(k, "K1", f"K1 = {s.valeur(k, 'K1')} ; UPI_2 = {s.valeur(k, 'UPI_2')}",
                f"Le questionnaire n'a pas été administré car {motif}, mais le résultat est codé « {s.valeur(k, 'K1')} ». "
                "Coder K1 = 9 (l'UPI n'existe plus), 6 (faillite) ou 8 (refus) selon le cas.")
    for _, r in rapport("SK/Erreur_K1_administre_coh").iterrows():
        k = r["interview__key"]
        ajouter(k, "K1", f"K1 = {s.valeur(k, 'K1')}", "Le questionnaire a été administré mais K1 indique un refus ou une UPI disparue. Corriger K1 (1 ou 2).")

    # ---- 4. Identification
    for _, r in rapport("S0/Erreur_GPS_precision").iterrows():
        k = r["interview__key"]
        precision = max(v for v in (r.get("R11a__Accuracy"), r.get("R11b__Accuracy")) if pd.notna(v))
        ajouter(k, "R11a / R11b", f"précision = {precision:.0f} m",
                f"Coordonnées GPS relevées avec une précision de {precision:.0f} m (seuil proposé : 50 m). Reprendre le point à l'extérieur, "
                "en attendant que la précision affichée descende sous 20 m.")
    for _, r in rapport("S0/Erreur_GPS_absent").iterrows():
        ajouter(r["interview__key"], "R11a / R11b", "vide", "Aucune coordonnée GPS relevée pour une UPI enquêtée. Relever le point GPS du local ou du ménage.")
    for _, r in rapport("S0/Erreur_R12_coh").iterrows():
        ajouter(r["interview__key"], "R12", f"R12 = {nombre(r['R12'])}",
                "Le répondant déclare disposer de 0 UPI alors qu'il dirige l'UPI enquêtée, en activité. R12 compte l'UPI enquêtée : la valeur minimale est 1.")
    for _, r in rapport("S0/Erreur_R7_coh").iterrows():
        k = r["interview__key"]
        ajouter(k, "R7, UPI_2_0", f"R7 = {s.valeur(k, 'R7')} ; UPI_2_0 = {s.valeur(k, 'UPI_2_0')}",
                "Contradiction sur la qualité du répondant : UPI_2_0 demande s'il est le propriétaire de l'UPI, R7 s'il en est le chef ou "
                "seulement le gérant. Vérifier laquelle des deux réponses est juste.")

    # ---- 5. Section A
    for _, r in rapport("SA/Erreur_A2a_coh").iterrows():
        ajouter(r["interview__key"], "A2a, R11_0", f"A2a = {r['A2a']} ; R11_0 = {r['R11_0']}",
                "Le type de local (A2a) contredit R11_0 : un poste improvisé ou une activité à domicile sans installation n'est pas un "
                "local fixe, et inversement. Corriger celle des deux réponses qui est fausse.")
    for _, r in rapport("SA/Erreur_A4a0_8_coh").iterrows():
        ajouter(r["interview__key"], "A4a0_8, C1", f"A4a0_8 = {r['A4a0_8']} ; C1 = {nombre(r['C1'])} FCFA",
                "La production est déclarée « pas à la vente » alors que des ventes sont déclarées pour le dernier mois (C1). "
                "Une UPI qui vend doit être codée 1 (entièrement à la vente) ou 2 (partiellement).")
    for _, r in rapport("SA/Erreur_A8a_vraisemblance").iterrows():
        ajouter(r["interview__key"], "A8a", f"A8a = {nombre(r['A8a'])} personnes",
                "Nombre de personnes au démarrage invraisemblable pour une UPI. Confusion probable avec un montant (le capital de "
                "départ se saisit en A9b). Saisir le nombre de personnes qui travaillaient dans l'UPI à son démarrage, chef compris.")

    # ---- 6. Section B
    for _, r in rapport("SB/Erreur_B1_A8b_coh").iterrows():
        ajouter(r["interview__key"], "A8b, B1", f"A8b = {nombre(r['A8b'])} ; personnes listées en B1 = {nombre(r['n_mainoeuvre'])}",
                "L'effectif actuel de l'UPI (A8b, chef compris) ne correspond pas au nombre de personnes listées en B1. Toutes les "
                "personnes qui travaillent dans l'UPI doivent être listées en B1, le chef d'UPI compris ; sinon corriger A8b.")
    for _, r in rapport("SB/Erreur_B4_chef").iterrows():
        n = int(r["n_chefs"])
        ajouter(r["interview__key"], "B4", f"{nombre(r['n_mainoeuvre'])} personne(s) listée(s), {n} avec B4 = Chef de l'UPI",
                ("Aucune des personnes listées n'est le chef de l'UPI (B4 = 1) : soit le chef n'a pas été listé en B1, soit son lien de "
                 "parenté est mal codé." if n == 0 else "Plusieurs personnes sont codées chef de l'UPI (B4 = 1) : une seule doit l'être.")
                + " Le chef d'UPI doit figurer dans la liste avec B4 = 1.")

    # ---- 7. Sections C et D
    for _, r in rapport("SC/Erreur_C1_rosters_coh").iterrows():
        c1, detail = r["C1"], r["ca_rosters"]
        rapport_x = max(c1, detail) / min(c1, detail)
        sens = "supérieure" if detail > c1 else "inférieure"
        ajouter(r["interview__key"], "C1, C4f, C5f, C6f", f"C1 = {nombre(c1)} FCFA ; somme des productions détaillées = {nombre(detail)} FCFA",
                f"Les ventes du dernier mois déclarées en C1 et la somme des montants détaillés par produit ou service (C4f + C5f + C6f) "
                f"ne concordent pas : la somme détaillée est {rapport_x:.0f} fois {sens}. Revoir avec le chef d'UPI la fréquence, le nombre "
                "de périodes, la quantité et le prix unitaire de chaque produit, ou le montant global C1.")
    for nom, fichier, titre, freq, nb in [("SC/Erreur_C5c_periodicite", "Prod_commerce", "C5a", "C5b", "C5c"),
                                         ("SC/Erreur_C6c_periodicite", "Prod_services", "C6a", "C6b", "C6c"),
                                         ("SC/Erreur_C4c_periodicite", "Prod_industrie", "C4a1", "C4b1", "C4c"),
                                         ("SD/Erreur_D2c_periodicite", "Dep_produits_commerce", "D2A_liste", "D2b", "D2c"),
                                         ("SD/Erreur_D3c_periodicite", "Dep_produits_services", "D3a_liste", "D3b", "D3c"),
                                         ("SD/Erreur_D1c_1_periodicite", "matieres_premires_industrie", "D1a_liste", "D1b_1", "D1c_1")]:
        base, lib = s.roster(fichier) if not rapport(nom).empty else (None, None)
        for _, r in rapport(nom).iterrows():
            ligne = base[(base["interview__key"] == r["interview__key"]) & (base[f"{fichier}__id"] == r[f"{fichier}__id"])].iloc[0]
            frequence = lib.get(freq, {}).get(int(ligne[freq]), nombre(ligne[freq])) if pd.notna(ligne[freq]) else "vide"
            periode = "les trois derniers mois" if nom.startswith("SD/Erreur_D3c") or "D1c" in nom else "le dernier mois"
            ajouter(r["interview__key"], f"{nb} (« {r[titre]} »)", f"{freq} = {frequence} ; {nb} = {nombre(r[nb])}",
                    f"Nombre de périodes impossible : {nombre(r[nb])} « {frequence.lower()} » sur {periode}. Sur un mois, le maximum est de "
                    "31 jours, 5 semaines, 2 quinzaines ou 1 mois (le triple sur trois mois). Confusion probable avec une quantité ou un montant.")
    if not rapport("SD/Erreur_D3f_1_coh").empty:
        _, lib = s.roster("charges_fixes")
        for _, r in rapport("SD/Erreur_D3f_1_coh").iterrows():
            code = r["charges_fixes__id"]
            charge = lib.get("charges_fixes__id", s.lib.get("D3", {})).get(int(code), code) if isinstance(code, (int, float)) else code
            if code == 19 or str(charge).strip().lower().startswith("aucune charge"):
                # ligne ouverte par « Aucune charge » : défaut du questionnaire, pas une erreur de l'agent
                ajouter(r["interview__key"], "D3f_1 (charge : Aucune charge)", f"D3f_1 = {nombre(r['D3f_1'])} FCFA",
                        "Ligne de charge ouverte par la modalité « Aucune charge » de D3 : le questionnaire demande une valeur "
                        "pour une charge qui n'existe pas.", questionnaire=True)
                continue
            ajouter(r["interview__key"], f"D3f_1 (charge : {charge})", f"D3f_1 = {nombre(r['D3f_1'])} FCFA",
                    "Charge cochée en D3 mais dont la valeur est nulle. Saisir le montant payé, ou décocher la charge si l'UPI ne la supporte pas "
                    "(cocher « Aucune charge » si elle n'en a aucune).")

    # ---- 8. Section H
    for _, r in rapport("SH/Erreur_H11b_H11a_coh").iterrows():
        k = r["interview__key"]
        cochees = [c.split("__")[1] for c in r.index if c.startswith("H11a__") and str(r[c]) in ("1", "1.0", "Oui", "Yes")]
        if not cochees:
            cochees = [c.split("__")[1] for c in s.m.columns if c.startswith("H11a__") and s.m.at[k, c] == 1]
        ajouter(k, "H11b, H11a", f"H11b = {int(s.m.at[k, 'H11b'])} ({r['H11b']}) ; modalités cochées en H11a : {', '.join(cochees)}",
                "La motivation principale (H11b) ne fait pas partie des motivations cochées en H11a. H11b doit être choisie parmi les "
                "réponses données en H11a : cocher aussi cette motivation en H11a, ou corriger H11b.")

    # ---- 9. Réponses manquantes
    manquants: dict[tuple, list[str]] = {}
    for chemin in sorted(DOCUMENT.glob("S*/*_Manquants.xlsx")):
        variable = chemin.stem[: -len("_Manquants")]
        x = pd.read_excel(chemin)
        ids = [c for c in x.columns if c.endswith("__id")]
        for _, r in x.iterrows():
            ligne = tuple(r[i] for i in ids)
            titre = next((str(r[c]) for c in x.columns if c not in CONTEXTE and c not in ids and c != variable and not c.startswith(variable + "__")), "")
            manquants.setdefault((r["interview__key"], ids[0][:-4] if ids else "", ligne, titre), []).append(variable)
    for (k, roster, _, titre), variables in manquants.items():
        if s.final.at[k, "statut_upi"] == 0:
            continue  # entretien non commencé : déjà signalé
        if roster == "mainoeuvre" and len(variables) >= 8:
            ajouter(k, f"B1A à B10 (« {titre} »)", "vide",
                    f"« {titre} » est listé(e) en B1 mais aucune de ses caractéristiques n'est renseignée ({len(variables)} questions vides). "
                    "Compléter la ligne, ou retirer cette personne de la liste si elle ne travaille pas dans l'UPI.")
            continue
        if not roster and len(variables) >= 4:
            ajouter(k, ", ".join(variables), "vide",
                    f"{len(variables)} questions affichées par le questionnaire sont restées sans réponse dans cet entretien "
                    "(entretien partiel ou rejeté par le superviseur). Les compléter avant de renvoyer l'entretien.")
            continue
        for v in variables:
            if roster:
                s.roster(roster)  # charge les libellés du tableau
            cible = f"{v} (« {titre} »)" if roster else v
            if v == "DI2B":
                ajouter(k, v, "vide", "Second numéro de rappel demandé alors que l'enquêté dit ne pas en avoir (DI2A_2 = Non) : la condition "
                                      "d'affichage est inversée dans le questionnaire (elle devrait être DI2A_2 = Oui).", questionnaire=True)
            elif v.startswith("HH"):
                ajouter(k, v, "vide", "Horodatage de début ou de fin de section non enregistré. Appuyer sur le bouton d'enregistrement de l'heure à l'entrée et à la sortie de chaque section.")
            elif v == "A1_1_codif":
                ajouter(k, v, f"vide (A1_1 = « {s.valeur(k, 'A1_1')[:60]} »)", "Le produit est décrit en A1_1 mais son code n'a pas été choisi dans la nomenclature. Sélectionner le code le plus proche.")
            else:
                ajouter(k, cible, "vide", f"{question(v)} : question affichée par le questionnaire mais laissée sans réponse. Compléter.")

    # ---- 10. Anomalies dues au questionnaire
    for _, r in rapport("SC/Erreur_C5f_non_calcule").iterrows():
        ajouter(r["interview__key"], f"C5f (« {r['C5a']} »)", "C5f = vide",
                "Montant des ventes du produit non calculé : quand la fréquence de vente est « Mois », C5c n'est pas posée et la variable "
                "calculée C5f = C5c × C5d × C5e reste vide. Formule à corriger dans le questionnaire (C5d × C5e si C5b = Mois).", questionnaire=True)
    return lignes


# --------------------------------------------------------------------------- mise en page Word
BLEU, GRIS = "1F3864", "E7EBF3"


def fond(cellule, couleur: str) -> None:
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), couleur)
    cellule._tc.get_or_add_tcPr().append(shd)


def ecrire(cellule, texte: str, gras: bool = False, couleur: RGBColor | None = None, taille: float = 8.5) -> None:
    p = cellule.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(str(texte))
    run.font.size, run.font.bold = Pt(taille), gras
    if couleur is not None:
        run.font.color.rgb = couleur


def tableau(doc: Document, entetes: list[str], largeurs: list[float], lignes: list[list[str]]) -> None:
    t = doc.add_table(rows=1, cols=len(entetes))
    t.style, t.alignment, t.autofit = "Table Grid", WD_TABLE_ALIGNMENT.CENTER, False
    for i, (titre, largeur) in enumerate(zip(entetes, largeurs)):
        c = t.rows[0].cells[i]
        c.width = Cm(largeur)
        fond(c, BLEU)
        ecrire(c, titre, gras=True, couleur=RGBColor(0xFF, 0xFF, 0xFF))
    rep = OxmlElement("w:tblHeader")  # ligne d'en-tête répétée en haut de chaque page
    rep.set(qn("w:val"), "true")
    t.rows[0]._tr.get_or_add_trPr().append(rep)
    for n, ligne in enumerate(lignes):
        cellules = t.add_row().cells
        for i, (texte, largeur) in enumerate(zip(ligne, largeurs)):
            cellules[i].width = Cm(largeur)
            if n % 2:
                fond(cellules[i], GRIS)
            ecrire(cellules[i], texte, gras=(i == 0))
    doc.add_paragraph()


def ecrire_rapport(lignes: list[dict], s: Sources, sortie: Path, equipe: str | None = None) -> None:
    """Rapport de toutes les équipes, ou d'une seule si equipe est donné (même préambule, tableau de l'équipe)."""
    doc = Document()
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = Cm(29.7), Cm(21.0)
    for marge in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(section, marge, Cm(1.8))
    style = doc.styles["Normal"]
    style.font.name, style.font.size = "Arial", Pt(10)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    for nom, taille in (("Title", 20), ("Heading 1", 14), ("Heading 2", 11.5)):
        st = doc.styles[nom]
        st.font.name, st.font.size, st.font.bold, st.font.color.rgb = "Arial", Pt(taille), True, RGBColor(0x1F, 0x38, 0x64)
        st.element.rPr.rFonts.set(qn("w:ascii"), "Arial")
        st.element.rPr.rFonts.set(qn("w:hAnsi"), "Arial")

    agents = [l for l in lignes if l["equipe"] != QUESTIONNAIRE and equipe in (None, l["equipe"])]
    capi = [l for l in lignes if l["equipe"] == QUESTIONNAIRE]
    entretiens_agent = pd.Series({k: (s.equipe(k), s.agent(k)) for k in s.m.index}).value_counts()
    horodatage = re.search(r"(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})Z$", s.export)
    date_export = f"{horodatage.group(3)}/{horodatage.group(2)}/{horodatage.group(1)} à {horodatage.group(4)} h {horodatage.group(5)} (UTC)" if horodatage else s.export

    doc.add_paragraph("ENE-UPI 2026 — Rapport d'erreurs de collecte", style="Title")
    if equipe is None:
        doc.add_paragraph(f"Export Survey Solutions du {date_export} : {len(s.m)} entretiens. "
                          f"{len(agents)} erreurs à traiter par les équipes, dans {len({l['entretien'] for l in agents})} entretiens. "
                          f"Les {len(capi)} cas qui viennent d'un défaut du questionnaire, et non de l'agent, sont écartés de ce rapport : "
                          "ils sont décrits dans la note « Défauts du questionnaire CAPI ».")
    else:
        realises = int(sum(n for (e, _), n in entretiens_agent.items() if e == equipe))
        p = doc.add_paragraph()
        p.add_run(equipe).bold = True
        doc.add_paragraph(f"Export Survey Solutions du {date_export}. Entretiens de l'équipe dans cet export : {realises}. "
                          f"Erreurs à traiter : {len(agents)}, dans {len({l['entretien'] for l in agents})} entretien(s).")
    doc.add_heading("Comment lire ce rapport", level=1)
    for texte in [
        "Une ligne par erreur. Les erreurs sont classées par " + ("équipe, puis par " if equipe is None else "") + "agent et par numéro d'entretien.",
        "« Agent » donne le nom saisi dans le questionnaire (R2a) et, entre parenthèses, le compte de connexion de la tablette.",
        "« Variable » est le code de la question dans le questionnaire ; pour une ligne de tableau (employé, produit, charge), "
        "le nom de la ligne est donné entre guillemets.",
        "« Valeur saisie » est la réponse enregistrée dans les données ; « Observation » explique pourquoi elle pose problème et ce qu'il faut vérifier.",
        "Les contrôles de vraisemblance (écart entre montants, précision GPS, effectifs) reposent sur des seuils proposés par la "
        "cellule d'analyse : une ligne signale un cas à vérifier auprès du chef d'UPI, pas forcément une faute de l'agent.",
    ]:
        doc.add_paragraph(texte, style="List Bullet")

    doc.add_heading("Synthèse par équipe et par agent" if equipe is None else "Synthèse par agent", level=1)
    df = pd.DataFrame(agents)
    synthese = (df.groupby(["equipe", "agent"]).agg(erreurs=("entretien", "size"), concernes=("entretien", "nunique")).reset_index()
                .sort_values(["equipe", "erreurs"], ascending=[True, False]))
    tableau(doc, ["Équipe (n° et chef)", "Agent", "Entretiens réalisés", "Entretiens avec erreur", "Erreurs"], [6.5, 9.0, 3.4, 3.6, 3.0],
            [[r.equipe, r.agent, str(entretiens_agent.get((r.equipe, r.agent), "")), str(r.concernes), str(r.erreurs)] for r in synthese.itertuples()])

    entetes = ["N° entretien", "Agent", "Variable", "Valeur saisie", "Observation"]
    largeurs = [2.3, 4.3, 3.4, 5.6, 10.4]
    doc.add_heading("Erreurs par équipe" if equipe is None else "Erreurs à corriger", level=1)
    for nom, g in df.sort_values(["equipe", "agent", "entretien"]).groupby("equipe", sort=True):
        doc.add_heading(f"{nom} : {len(g)} erreur(s), {g['entretien'].nunique()} entretien(s)", level=2)
        tableau(doc, entetes, largeurs, [[r.entretien, r.agent, r.variable, r.valeur, r.observation] for r in g.itertuples()])

    sortie.parent.mkdir(parents=True, exist_ok=True)
    doc.save(sortie)


def convertir_pdf(fichiers: list[Path]) -> list[Path]:
    """Convertit des .docx en .pdf à côté d'eux, avec Word installé sur le poste. Renvoie les PDF écrits."""
    try:
        import win32com.client
        word = win32com.client.DispatchEx("Word.Application")
    except Exception as e:  # Word ou pywin32 absent : les .docx restent utilisables
        print(f"Conversion PDF impossible (Word ou pywin32 indisponible : {type(e).__name__}). Les fichiers Word sont écrits.")
        return []
    pdfs = []
    try:
        word.Visible = False
        for f in fichiers:
            document = word.Documents.Open(str(f.resolve()), False, True)  # lecture seule
            cible = f.with_suffix(".pdf")
            document.SaveAs(str(cible.resolve()), 17)  # 17 = format PDF
            document.Close(False)
            pdfs.append(cible)
    finally:
        word.Quit()
    return pdfs


def nom_fichier(equipe: str) -> str:
    return re.sub(r"_+", "_", re.sub(r"[^A-Za-z0-9]+", "_", equipe)).strip("_")


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--sortie", type=Path, help="fichier du rapport d'ensemble")
    ap.add_argument("--sans-equipes", action="store_true", help="ne pas écrire les rapports par équipe")
    ap.add_argument("--sans-pdf", action="store_true", help="ne pas convertir les rapports en PDF")
    a = ap.parse_args()
    s = Sources()
    lignes = collecter(s)
    horodatage = s.export[-14:]
    sortie = a.sortie or DOCUMENT / f"Rapport_erreurs_ENE_UPI_{horodatage}.docx"
    ecrire_rapport(lignes, s, sortie)
    df = pd.DataFrame(lignes)
    print(df.groupby("equipe").size().to_string())
    print(f"{len(df)} lignes. Rapport d'ensemble : {sortie}")
    if a.sans_equipes:
        if not a.sans_pdf:
            print(f"{len(convertir_pdf([sortie]))} PDF écrit(s).")
        return
    # Un rapport par équipe : même préambule, tableau de la seule équipe. Les rapports d'un export
    # précédent sont retirés pour qu'un chef d'équipe ne reçoive pas un fichier périmé.
    dossier = DOCUMENT / "rapports_equipes"
    dossier.mkdir(parents=True, exist_ok=True)
    for ancien in list(dossier.glob("Rapport_erreurs_*.docx")) + list(dossier.glob("Rapport_erreurs_*.pdf")):
        ancien.unlink()
    equipes = sorted({l["equipe"] for l in lignes if l["equipe"] != QUESTIONNAIRE})
    fichiers = [dossier / f"Rapport_erreurs_{nom_fichier(equipe)}_{horodatage}.docx" for equipe in equipes]
    for equipe, fichier in zip(equipes, fichiers):
        ecrire_rapport(lignes, s, fichier, equipe=equipe)
    if not a.sans_pdf:
        print(f"{len(convertir_pdf([sortie] + fichiers))} PDF écrit(s), à côté des fichiers Word.")
    sans_erreur = sorted({s.equipe(k) for k in s.m.index} - set(equipes))
    print(f"{len(equipes)} rapports par équipe : {dossier}")
    if sans_erreur:
        print("Équipes sans erreur (pas de rapport) :", ", ".join(sans_erreur))


if __name__ == "__main__":
    main()
