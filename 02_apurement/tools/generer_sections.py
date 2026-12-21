"""Génère les do-files d'apurement par section de l'ENE-UPI à partir du questionnaire Survey Solutions.

Le questionnaire (Questionnaire/content.zip de l'export, fichier document.json) donne, pour chaque
question, sa condition d'activation, ses modalités et ses conditions de validation. Le générateur en
tire, dans le style des do-files de l'ENE-M, les quatre contrôles par question :

    Etape 1  valeurs manquantes  (ceux qui devaient répondre ont-ils répondu ?)
    Etape 2  cohérence des sauts (ceux qui ont répondu devaient-ils répondre ?)
    Etape 3  domaine             (les réponses sont-elles celles attendues ?)
    Etape 4  vraisemblance       (règles du dictionnaire REGLES ci-dessous)

Les étapes 1 à 3 viennent du questionnaire. L'étape 4 vient de REGLES, où chaque règle porte sa
source : « questionnaire » (condition de validation du CAPI) ou « metier_propose » (proposition à
valider). Aucune règle ne corrige les données : elles comptent et exportent.

Les do-files produits sont écrasés à chaque génération : toute règle durable doit être ajoutée dans
REGLES (ou dans un do-file écrit à la main, hors 01-UPI_S*.do), pas dans les fichiers générés.

Usage (depuis la racine du dépôt) :
    python 02_apurement/tools/generer_sections.py                 # questionnaire(s) du dernier lot d'exports
    python 02_apurement/tools/generer_sections.py --questionnaire <content.zip v1> [<content.zip v2> ...]

Si le lot contient plusieurs versions du questionnaire, l'univers de chaque question est établi version
par version (variable version_questionnaire).
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from pathlib import Path

RACINE = Path(__file__).resolve().parents[2]
PROGRAM = RACINE / "02_apurement" / "program"

SECTIONS = [  # (début du titre dans le questionnaire, code, nom de fichier, intitulé)
    ("Renseignements", "S0", "UPI_S0_identification", "IDENTIFICATION ET RENSEIGNEMENTS GENERAUX"),
    ("Section A", "SA", "UPI_SA_caracteristiques", "CARACTERISTIQUES DE L'UNITE DE PRODUCTION INFORMELLE"),
    ("Section B", "SB", "UPI_SB_main_oeuvre", "CARACTERISTIQUES DE LA MAIN D'OEUVRE"),
    ("Section C", "SC", "UPI_SC_production", "PRODUCTION ET VENTE"),
    ("Section D", "SD", "UPI_SD_depenses", "DEPENSES ET CHARGES"),
    ("Section E", "SE", "UPI_SE_financement", "FINANCEMENT ET ENDETTEMENT"),
    ("Section G", "SG", "UPI_SG_difficultes", "DIFFICULTES ET PERSPECTIVES"),
    ("Section H", "SH", "UPI_SH_conjoncture", "CONJONCTURES ET PERSPECTIVES"),
    ("Section I", "SI", "UPI_SI_securite_sociale", "SECURITE SOCIALE"),
    ("Section J", "SJ", "UPI_SJ_migrants", "MIGRANTS"),
    ("Accord", "SDI", "UPI_SDI_rappel", "ACCORD POUR UN RAPPEL DE VERIFICATION"),
    ("Section K", "SK", "UPI_SK_resultat", "RESULTAT DU QUESTIONNAIRE"),
]
# Rosters exportés dans le fichier d'un autre roster (même question déclencheuse)
FICHIER_ROSTER = {"Intrants_aquaculture": "Prod_aquaculture", "Intrants_peche": "Prod_peche_continentale"}
CONTEXTE = ["cle_UPI", "version_questionnaire", "R2b", "R2a", "K1", "interview__status"]
SEUIL_INLIST = 40  # au-delà, le domaine est contrôlé par les libellés de valeurs


def exclusif(var: str, code: int, libelle: str) -> dict:
    return {"pre": ["cap drop _nb", f"egen _nb = rowtotal({var}__*)"],
            "cond": f"{var}__{code}==1 & _nb>1",
            "msg": f"{var} : modalite exclusive ({libelle}) cochee avec une autre", "source": "questionnaire",
            "nom": f"Erreur_{var}_exclusif", "vars": []}


def borne(var: str, cond: str, msg: str, source: str = "questionnaire", vars_: list[str] | None = None, nom: str | None = None) -> dict:
    return {"pre": [], "cond": cond, "msg": msg, "source": source, "nom": nom or f"Erreur_{var}_coh", "vars": vars_ or []}


def periodicite(var_nb: str, var_freq: str, plafonds: dict[int, int], periode: str) -> dict:
    cond = " | ".join(f"({var_freq}=={k} & {var_nb}>{v})" for k, v in plafonds.items())
    return borne(var_nb, f"!missing({var_nb}) & ({cond})",
                 f"{var_nb} : nombre de periodes superieur au maximum possible sur {periode} selon {var_freq}",
                 "metier_propose", nom=f"Erreur_{var_nb}_periodicite")


MOIS = {1: 31, 2: 5, 3: 2, 4: 1}               # jour, semaine, quinzaine, mois sur un mois
TRIMESTRE = {1: 92, 2: 14, 3: 6, 4: 3, 5: 2, 6: 1}  # ... sur trois mois

COMPTE_MAINOEUVRE = [
    "cap drop n_mainoeuvre n_chefs",
    "preserve",
    '    use "$datain_standard/ROSTER_mainoeuvre.dta", clear',
    "    gen byte n_chefs = (B4==1)",
    "    gen byte n_mainoeuvre = 1",
    "    collapse (sum) n_mainoeuvre n_chefs, by(interview__key)",
    "    tempfile nb_mainoeuvre",
    "    save `nb_mainoeuvre'",
    "restore",
    "merge 1:1 interview__key using `nb_mainoeuvre', nogenerate keep(master match)",
    "replace n_mainoeuvre = 0 if missing(n_mainoeuvre)",
    "replace n_chefs = 0 if missing(n_chefs)",
]
CA_ROSTERS = [
    "cap drop ca_rosters",
    "gen double ca_rosters = 0",
    "foreach couple in Prod_industrie:C4f Prod_commerce:C5f Prod_services:C6f {",
    "    gettoken fichier montant : couple, parse(\":\")",
    "    local montant = subinstr(\"`montant'\", \":\", \"\", .)",
    "    preserve",
    "        use \"$datain_standard/ROSTER_`fichier'.dta\", clear",
    "        collapse (sum) ca_part = `montant', by(interview__key)",
    "        tempfile ca_`fichier'",
    "        save `ca_`fichier''",
    "    restore",
    "    merge 1:1 interview__key using `ca_`fichier'', nogenerate keep(master match)",
    "    replace ca_rosters = ca_rosters + ca_part if !missing(ca_part)",
    "    drop ca_part",
    "}",
]

# Etape 4. Clé = variable du questionnaire ; valeur = liste de règles.
REGLES: dict[str, list[dict]] = {
    # ---------------- S0
    "R12": [borne("R12", "R12==0 & permission==1", "R12 : zero UPI declaree alors que le repondant dirige une UPI en activite", "metier_propose")],
    "R11a": [
        borne("R11a", "permission==1 & missing(R11a__Latitude) & missing(R11b__Latitude)", "Aucune coordonnee GPS (ni R11a ni R11b)", "metier_propose", ["R11b__Latitude"], "Erreur_GPS_absent"),
        borne("R11a", "(R11a__Accuracy>50 & !missing(R11a__Accuracy)) | (R11b__Accuracy>50 & !missing(R11b__Accuracy))", "GPS : precision superieure a 50 m", "metier_propose", ["R11b__Accuracy"], "Erreur_GPS_precision"),
    ],
    "R7": [borne("R7", "(UPI_2_0==1 & R7==2) | (UPI_2_0==2 & inlist(R7,1,3))", "R7 incoherent avec UPI_2_0 (le repondant est-il le proprietaire ?)", "metier_propose")],
    # ---------------- SA
    "A3c": [
        borne("A3c", "!missing(A3c) & !missing(A3b) & A3c<A3b", "A3c : total d'UPI inferieur au nombre d'UPI de meme type (A3b)"),
        borne("A3c", "(A3a==2 & R12>1 & !missing(R12)) | (A3a==1 & !missing(A3c) & !missing(R12) & A3c!=R12)", "Nombre d'UPI incoherent entre R12 et A3a/A3c", "metier_propose", ["R12"], "Erreur_A3c_R12_coh"),
    ],
    "A5a1": [borne("A5a1", "!missing(A5a1) & !(inrange(A5a1,1900,2026) | A5a1==8888)", "A5a1 : annee de creation hors 1900-2026")],
    "A6a1": [
        borne("A6a1", "!missing(A6a1) & !inrange(A6a1,1900,2027)", "A6a1 : annee de prise de direction hors 1900-2027"),
        borne("A6a1", "inrange(A6a1,1900,2027) & inrange(A5a1,1900,2026) & A6a1<A5a1", "A6a1 : direction de l'UPI anterieure a sa creation (A5a1)", "metier_propose", nom="Erreur_A6a1_A5a1_coh"),
    ],
    "A8a": [
        borne("A8a", "!missing(A8a) & A8a<1", "A8a : effectif au demarrage inferieur a 1"),
        borne("A8a", "A8a>200 & !missing(A8a)", "A8a : effectif au demarrage invraisemblable (plus de 200)", "metier_propose", nom="Erreur_A8a_vraisemblance"),
    ],
    "A8b": [borne("A8b", "!missing(A8b) & A8b<1", "A8b : effectif actuel inferieur a 1")],
    "A2a": [borne("A2a", "(R11_0==2 & inlist(A2a,1,2,4,5,6,8,9)) | (R11_0==1 & inlist(A2a,10,11,12,13))", "A2a : type de local incoherent avec R11_0 (a domicile ou ambulant / local fixe)", "metier_propose", ["R11_0"])],
    "A4a0_8": [borne("A4a0_8", "A4a0_8==3 & C1>0 & !missing(C1)", "A4a0_8 : production declaree non destinee a la vente alors que des ventes sont declarees (C1)", "metier_propose", ["C1"])],
    # ---------------- SB
    "B1": [
        {"pre": COMPTE_MAINOEUVRE, "cond": "permission==1 & !missing(A8b) & n_mainoeuvre!=A8b",
         "msg": "Nombre de personnes listees en B1 different de l'effectif actuel A8b (y compris le chef)",
         "source": "metier_propose", "nom": "Erreur_B1_A8b_coh", "vars": ["A8b"], "extra": ["A8b", "n_mainoeuvre"]},
        {"pre": [], "cond": "permission==1 & n_mainoeuvre>0 & n_chefs!=1",
         "msg": "Main d'oeuvre : aucun ou plusieurs chefs d'UPI (B4==1) parmi les personnes listees",
         "source": "metier_propose", "nom": "Erreur_B4_chef", "vars": [], "extra": ["n_mainoeuvre", "n_chefs"]},
    ],
    "B3bJ": [borne("B3bJ", "!missing(B3bJ) & !(inrange(B3bJ,1,31) | B3bJ==8888)", "B3bJ : jour de naissance hors 1-31")],
    "B3bM": [borne("B3bM", "!missing(B3bM) & !(inrange(B3bM,1,12) | B3bM==8888)", "B3bM : mois de naissance hors 1-12")],
    "B3bA": [borne("B3bA", "!missing(B3bA) & !(inrange(B3bA,1925,2010) | B3bA==8888)", "B3bA : annee de naissance hors 1925-2010")],
    "B3a": [borne("B3a", "!missing(B3a) & !inrange(B3a,15,100)", "B3a : age hors 15-100 ans")],
    "B6": [borne("B6", "!missing(B6) & B6<=0", "B6 : anciennete nulle ou negative")],
    "B9": [
        borne("B9", "!missing(B9) & B9<0", "B9 : remuneration negative"),
        borne("B9", "B9==0 & B8!=7 & !missing(B8)", "B9 : remuneration nulle alors que la personne est remuneree (B8)", "metier_propose", nom="Erreur_B9_B8_coh"),
    ],
    **{v: [borne(v, f"!missing({v}) & {v}<0", f"{v} : montant negatif")] for v in ["B18a", "B18b", "B18c", "B18d", "B18e", "B18f"]},
    "B19": [borne("B19", "!missing(B19) & B19<0", "B19 : nombre de recrutements negatif")],
    "B20": [borne("B20", "!missing(B20) & !missing(B19) & (B20<0 | B20>B19)", "B20 : primo-demandeurs hors de l'intervalle 0 - recrutements (B19). Le CAPI compare a B12 (entraide) : a corriger dans le questionnaire", "metier_propose")],
    "B21": [borne("B21", "!missing(B21) & B21<0", "B21 : nombre de departs negatif")],
    # ---------------- SC
    "Activites": [
        {"pre": ["cap drop _nb", "egen _nb = rowtotal(Activites__*)"], "cond": "permission==1 & !missing(Activites__1) & _nb==0",
         "msg": "Activites : aucune activite cochee", "source": "metier_propose", "nom": "Erreur_Activites_aucune", "vars": []},
    ],
    "C1": [
        borne("C1", "!missing(C1) & C1<=0", "C1 : ventes du dernier mois nulles ou negatives", "metier_propose"),
        {"pre": CA_ROSTERS, "cond": "!missing(C1) & C1>0 & ca_rosters>0 & (ca_rosters/C1>3 | ca_rosters/C1<1/3)",
         "msg": "C1 : ventes du mois sans rapport avec la somme des productions detaillees (C4f + C5f + C6f) : ecart de plus de 1 a 3",
         "source": "metier_propose", "nom": "Erreur_C1_rosters_coh", "vars": [], "extra": ["ca_rosters"]},
    ],
    "C1A8": [borne("C1A8", "!missing(C1A8) & !inrange(C1A8,0,100)", "C1A8 : pourcentage hors 0-100")],
    "C1A10": [borne("C1A10", "!missing(C1A10) & C1A10<=0", "C1A10 : nombre de recoltes nul ou negatif")],
    "C1A13": [borne("C1A13", "!missing(C1A13) & !inrange(C1A13,0,100)", "C1A13 : pourcentage hors 0-100", "metier_propose")],
    "C1B8": [borne("C1B8", "!missing(C1B8) & !inrange(C1B8,0,100)", "C1B8 : pourcentage hors 0-100")],
    "C4c": [periodicite("C4c", "C4b1", MOIS, "un mois")],
    "C5c": [periodicite("C5c", "C5b", MOIS, "un mois")],
    "C6c": [periodicite("C6c", "C6b", MOIS, "un mois")],
    "C5e": [borne("C5e", "C5b==4 & !missing(C5d) & !missing(C5e) & missing(C5f)", "C5f non calcule quand la frequence est le mois (C5c n'est pas pose) : montant a recalculer C5d x C5e, variable calculee a corriger dans le questionnaire", "metier_propose", ["C5f"], "Erreur_C5f_non_calcule")],
    **{v: [borne(v, f"!missing({v}) & {v}<=0", f"{v} : prix unitaire nul ou negatif", "metier_propose")] for v in ["C4e", "C6e"]},
    # ---------------- SD
    "D3": [exclusif("D3", 19, "Aucune charge") | {"source": "metier_propose"}],
    "D3f_1": [borne("D3f_1", "!missing(D3f_1) & D3f_1<=0", "D3f_1 : charge de valeur nulle ou negative", "metier_propose")],
    "D1c_1": [periodicite("D1c_1", "D1b_1", TRIMESTRE, "trois mois")],
    "D2c": [periodicite("D2c", "D2b", MOIS, "un mois")],
    "D3c": [periodicite("D3c", "D3b", TRIMESTRE, "trois mois")],
    # ---------------- SE
    "E2a": [borne("E2a", "inlist(E1a,3,4) & (E2a__5==1 | E2a__6==1)", "E2a : pret d'une banque ou microfinance alors que E1a indique rien recu ou jamais demande. Attention : dans les versions 1 a 4 du questionnaire, la validation du CAPI sur E2a est mal ecrite et signale a tort des reponses correctes ; une erreur Survey Solutions sur E2a dans ces versions n'est pas une erreur grave et ne justifie pas un rejet. Validation corrigee dans la Vers 11", "questionnaire", ["E1a"])],
    "E2g": [
        borne("E2g", "!missing(E2g) & E2g<0", "E2g : montant a rembourser negatif"),
        borne("E2g", "!missing(E2g) & !missing(E2b) & E2g<E2b & E2e!=3", "E2g : montant a rembourser inferieur au montant emprunte (E2b)", "metier_propose", nom="Erreur_E2g_E2b_coh"),
    ],
    "E2h": [borne("E2h", "!missing(E2h) & !missing(E2g) & E2h>E2g", "E2h : montant deja rembourse superieur au montant a rembourser (E2g)", "metier_propose")],
    "E2i": [exclusif("E2i", 1, "Aucune difficulte")],
    "E2j": [exclusif("E2j", 9, "Aucun veritable changement")],
    # ---------------- SG, SH, SI, SJ
    "G1a": [exclusif("G1a", 22, "Aucun probleme")],
    "G2": [exclusif("G2", 10, "Pas besoin d'appui")],
    "G4": [exclusif("G4", 12, "Aucun probleme")],
    "H3b": [borne("H3b", "!missing(H3b) & !missing(A8b) & H3b>A8b", "H3b : salaries a licencier plus nombreux que l'effectif actuel (A8b)", "metier_propose", ["A8b"])],
    "H11b": [
        {"pre": ["cap drop _coche", "gen byte _coche = 0",
                 "foreach v of varlist H11a__* {",
                 "    local code = substr(\"`v'\", strpos(\"`v'\", \"__\") + 2, .)",
                 "    replace _coche = 1 if H11b==`code' & `v'==1",
                 "}"],
         "cond": "!missing(H11b) & _coche==0", "msg": "H11b : motivation principale non cochee en H11a",
         "source": "metier_propose", "nom": "Erreur_H11b_H11a_coh", "vars": [f"H11a__{k}" for k in list(range(1, 21)) + [99]]},
    ],
    "I6b": [borne("I6b", "!missing(I6b) & I6b<1", "I6b : nombre d'organisations inferieur a 1 alors que I6a = Oui", "metier_propose")],
    "I6c": [borne("I6c", "I6c==8 & I6c_AUT==\"\"", "I6c : Autre (code 8) sans precision. I6c_AUT est conditionne a I6c==9 dans le CAPI : a corriger dans le questionnaire", "metier_propose", ["I6c_AUT"])],
    "I7b": [borne("I7b", "!missing(I7b) & I7b<=0", "I7b : montant nul ou negatif alors que I7a = Oui")],
    "J0A": [exclusif("J0A", 4, "Aucune demande recue")],
    "J1": [exclusif("J1", 3, "Aucun travailleur")],
    # ---------------- SK
    "K1": [
        borne("K1", "inlist(K1,1,2) & permission!=1", "K1 : questionnaire declare rempli alors qu'il n'a pas ete administre (refus, UPI disparue)", "metier_propose", nom="Erreur_K1_parcours_coh"),
        borne("K1", "inlist(K1,6,8,9,10) & permission==1", "K1 : refus ou UPI disparue declare alors que le questionnaire a ete administre", "metier_propose", nom="Erreur_K1_administre_coh"),
    ],
}


# --------------------------------------------------------------------------- lecture du questionnaire
def propre(s) -> str:
    s = re.sub(r"<[^>]+>", "", str(s or ""))
    s = re.sub(r"\s+", " ", s).strip()
    return s.replace("*/", "* /").replace("`", "'").replace('"', "'")


class Question:
    def __init__(self, noeud: dict, conditions: list[str], section: str, fichier: str | None, rosters: list[str]):
        self.nom = noeud.get("StataExportCaption") or noeud.get("VariableName")
        self.texte = propre(noeud.get("QuestionText"))
        self.conditions = [c for c in conditions if c]
        self.condition_propre = propre(noeud.get("ConditionExpression"))
        self.section, self.fichier, self.rosters = section, fichier, rosters
        t = noeud.get("$type", "")
        self.type = ("multi" if "Multy" in t else "simple" if "Single" in t else "liste" if "TextList" in t
                     else "texte" if "Text" in t else "date" if "DateTime" in t else "gps" if "Gps" in t
                     else "entier" if noeud.get("IsInteger") else "reel" if "Numeric" in t else "autre")
        self.modalites = [int(float(a["AnswerValue"])) for a in noeud.get("Answers") or [] if a.get("AnswerValue") not in (None, "")]
        self.categories = bool(noeud.get("CategoriesId") or noeud.get("CascadeFromQuestionId") or noeud.get("LinkedToQuestionId") or noeud.get("LinkedToRosterId"))
        self.ordonne = bool(noeud.get("AreAnswersOrdered") or noeud.get("YesNoView"))
        self.cache = noeud.get("QuestionScope") in (1, 2, 3) or bool(noeud.get("Featured"))
        self.jamais = any(re.fullmatch(r"\s*1\s*==\s*2\s*", c) for c in self.conditions)

    # colonnes de l'export Stata
    def colonnes(self) -> list[str]:
        if self.type == "multi":
            return [f"{self.nom}__{m}" for m in self.modalites]
        if self.type == "liste":
            return [f"{self.nom}__0"]
        if self.type == "gps":
            return [f"{self.nom}__{s}" for s in ("Latitude", "Longitude", "Accuracy")]
        return [self.nom]

    def temoin(self) -> str:
        return self.colonnes()[0]

    def vide(self) -> str:
        return f'{self.temoin()}==""' if self.type in ("texte", "date", "liste") else f"missing({self.temoin()})"

    def rempli(self) -> str:
        return f'{self.temoin()}!=""' if self.type in ("texte", "date", "liste") else f"!missing({self.temoin()})"

    def liste_export(self) -> str:
        return f"{self.nom}__*" if self.type == "multi" else " ".join(self.colonnes())


def lire_questionnaire(chemin: Path) -> dict:
    if chemin.suffix == ".zip":
        with zipfile.ZipFile(chemin) as z:
            return json.loads(z.read("document.json").decode("utf-8-sig"))
    return json.loads(chemin.read_text(encoding="utf-8-sig"))


def parcourir(doc: dict) -> tuple[list[Question], dict[str, str], dict[str, list[str]], dict[str | None, set[str]]]:
    questions: list[Question] = []
    calculees: dict[str | None, set[str]] = {}  # variables calculées du questionnaire, par fichier
    types: dict[str, str] = {}
    identifiants: dict[str, list[str]] = {}  # fichier de roster -> variables d'identification
    titre_par_id = {}

    def titres(n):
        if n.get("PublicKey") and n.get("VariableName"):
            titre_par_id[n["PublicKey"]] = n.get("StataExportCaption") or n["VariableName"]
        for e in n.get("Children") or []:
            titres(e)
    titres(doc)

    def descendre(n, conds, section, fichier, rosters):
        t = n.get("$type", "")
        if t == "Group":
            conds = conds + [propre(n.get("ConditionExpression"))]
            if n.get("IsRoster"):
                nom = n.get("VariableName")
                fichier = FICHIER_ROSTER.get(nom, nom)
                rosters = rosters + [fichier] if fichier not in rosters else rosters
                ids = [f"{r}__id" for r in rosters]
                declencheur = titre_par_id.get(n.get("RosterSizeQuestionId"))
                identifiants.setdefault(fichier, ids + ([declencheur] if declencheur and types.get(declencheur) == "liste" else []))
            for e in n.get("Children") or []:
                descendre(e, conds, section, fichier, rosters)
        elif t == "Variable":
            types[n.get("Name")] = "entier"
            calculees.setdefault(fichier, set()).add(n.get("Name"))
        elif t != "StaticText" and (n.get("VariableName") or n.get("StataExportCaption")):
            q = Question(n, conds + [propre(n.get("ConditionExpression"))], section, fichier, rosters)
            types[q.nom] = q.type
            questions.append(q)

    for groupe in doc.get("Children") or []:
        titre = propre(groupe.get("Title"))
        code = next((c for debut, c, *_ in SECTIONS if titre.startswith(debut)), None)
        if code is None:
            for e in groupe.get("Children") or []:  # page de couverture : types seulement
                if e.get("VariableName"):
                    types[e.get("StataExportCaption") or e["VariableName"]] = "texte" if "Text" in e.get("$type", "") else "entier"
            continue
        descendre(groupe, [], code, None, [])
    return questions, types, identifiants, calculees


# --------------------------------------------------------------------------- C# -> Stata
class Traducteur:
    def __init__(self, types: dict[str, str], modalites: dict[str, list[int]]):
        self.types, self.modalites = types, modalites
        self.defauts: list[str] = []  # conditions du questionnaire qui citent une modalité inexistante

    def _temoin(self, v: str) -> tuple[str, bool]:
        t = self.types.get(v, "entier")
        if t == "multi":
            return f"{v}__{self.modalites[v][0]}", False
        if t == "liste":
            return f"{v}__0", True
        if t == "gps":
            return f"{v}__Latitude", False
        return v, t in ("texte", "date")

    def traduire(self, expr: str) -> tuple[str, set[str]]:
        refs: set[str] = set()
        e = expr

        def contient(m):
            var, codes = m.group(1), [k.strip() for k in m.group(3).split(",")]
            absents = [k for k in codes if int(k) not in self.modalites.get(var, [])]
            if absents:
                self.defauts.append(f"{expr} : la modalite {', '.join(absents)} n'existe pas dans {var}")
            cols = [f"{var}__{k}" for k in codes if k not in absents]
            refs.update(cols)
            return "(" + " | ".join(f"{c}==1" for c in cols) + ")" if cols else "(0)"

        def nul(m):
            col, chaine = self._temoin(m.group(1))
            refs.add(col)
            non = m.group(2) == "!="
            return (f'{col}{"!=" if non else "=="}""' if chaine else f'{"!" if non else ""}missing({col})')

        def superieur(m):
            refs.add(m.group(1))
            return f"({m.group(1)}{m.group(2)}{m.group(3)} & !missing({m.group(1)}))"

        e = re.sub(r"(\w+)\.Contains(Any)?\(([^)]*)\)", contient, e)
        e = re.sub(r"(\w+)\.InList\(([^)]*)\)", lambda m: (refs.add(m.group(1)) or f"inlist({m.group(1)},{m.group(2).replace(' ', '')})"), e)
        e = re.sub(r"(\w+)\s*(!=|==)\s*null", nul, e)
        e = re.sub(r"\b1\s*==\s*2\b", "0", e)
        e = re.sub(r"\b([A-Za-z_]\w*)\s*(>=|>)\s*(\d+)", superieur, e)
        e = e.replace("&&", "&").replace("||", "|")
        for v in re.findall(r"\b[A-Za-z_]\w*\b", e):
            if v in self.types and v not in ("inlist", "missing"):
                refs.add(v)
        reste = re.sub(r"\b(inlist|missing)\b", "", e)
        if re.search(r"\.\w+\(|null|self", reste):
            raise ValueError(f"Condition non traduite : {expr}  ->  {e}")
        return re.sub(r"\s+", " ", e).strip(), refs

    def univers(self, conditions: list[str]) -> tuple[str, set[str]]:
        morceaux, refs = [], set()
        for c in conditions:
            s, r = self.traduire(c)
            morceaux.append(f"({s})")
            refs |= r
        return " & ".join(morceaux) if morceaux else "1", refs


# --------------------------------------------------------------------------- écriture
ENTETE_ETAPES = """*Etape1: Valeurs manquantes: Est ce que ceux qui devaient repondre ont veritablement repondu?
*Etape2: Coherence des sauts: Est ce que ceux qui ont repondu devaient repondre?
*Etape3: Est ce que les reponses donnees sont celles qu'on attendait?
*Etape4: Les reponses donnees sont elles coherentes au regard des precedentes?
* Source de chaque controle : questionnaire (conditions du CAPI) ou metier_propose (a valider).
* Aucun controle ne modifie les donnees : les cas sont comptes, exportes et notes au bilan."""

NETTOYAGE = """**# Supprimer les espaces autour des variables textes et convertir ##N/A## en ""
ds, has(type string)
foreach var of varlist `r(varlist)' {
    replace `var' = ustrregexra(`var', "\\s+$", "")
    replace `var' = strltrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}"""


def export_garde(section: str, variable: str, etape: int, source: str, anomalie: str, message: str, colonnes: str, rapport: str) -> list[str]:
    colonnes = " ".join(c for c in dict.fromkeys(colonnes.split()) if c not in CONTEXTE and c != "interview__key")
    return [
        f"local anomalie {anomalie}",
        "count if `anomalie'",
        "local n = r(N)",
        "if r(N)>0 {",
        f'    replace commentaire = "{message}" if `anomalie\'',
        f'    export excel `contexte\' {colonnes} commentaire using "$document/{section}/{rapport}.xlsx" if `anomalie\', firstrow(variables) replace',
        '    replace commentaire = ""',
        "}",
        f"bilan_ajout {section} {variable} {etape} {source} `n'",
    ]


def bloc_question(q: Question, tr: Traducteur, section: str, univers_fn, forme_fn) -> tuple[list[str], set[str]]:
    texte = re.sub(rf"^{re.escape(q.nom)}\s*[.:]?\s*", "", q.texte, flags=re.I)
    L = [f"*********{q.nom}. {texte[:150]}"]
    refs: set[str] = set()
    if q.cache:
        L += ["* Question prechargee ou masquee (non posee par l'agent) : pas de controle de remplissage.", ""]
        return L, refs
    univers, r, notes = univers_fn(q)
    refs |= r
    vide, rempli, colonnes_q, r = forme_fn(q)
    refs |= r
    if r:
        notes = notes + ["* La forme de la reponse differe selon la version (colonnes differentes) : test etabli version par version."]
    conds = " && ".join(c for c in q.conditions) or "aucune (question toujours posee)"
    L.append(f"* Univers (questionnaire) : {conds}")
    L += notes
    if univers == "0":
        L += ["* Question desactivee dans le questionnaire (condition 1==2) : toute reponse est hors univers.",
              "*Etape2: Coherence des sauts"]
        L += export_garde(section, q.nom, 2, "questionnaire", rempli, f"{q.nom} : reponse a une question desactivee", colonnes_q, f"{q.nom}_saut")
        return L + [""], refs
    L.append(f"local univers {univers}")
    L.append("*Etape1: Valeurs manquantes")
    L += export_garde(section, q.nom, 1, "questionnaire", f"{vide} & (`univers')", f"{q.nom} : reponse manquante", colonnes_q, f"{q.nom}_Manquants")
    L.append("*Etape2: Coherence des sauts")
    if univers == "1":
        L.append("* RAS : question posee a tous.")
    else:
        L += export_garde(section, q.nom, 2, "questionnaire", f"{rempli} & !(`univers')", f"{q.nom} : reponse hors univers", colonnes_q, f"{q.nom}_saut")
    L.append("*Etape3: Domaine")
    if q.type == "simple" and (q.categories or len(q.modalites) > SEUIL_INLIST or not q.modalites):
        L += ["cap drop _lib", f"capture decode {q.nom}, gen(_lib)", "if _rc gen _lib = \"sans libelle\""]
        L += export_garde(section, q.nom, 3, "questionnaire", f'!missing({q.nom}) & _lib==""', f"{q.nom} : code absent de la nomenclature", q.nom, f"{q.nom}_domaine")
        L.append("cap drop _lib")
    elif q.type == "simple":
        L += export_garde(section, q.nom, 3, "questionnaire", f"!missing({q.nom}) & !inlist({q.nom},{','.join(map(str, q.modalites))})", f"{q.nom} : modalite hors domaine", q.nom, f"{q.nom}_domaine")
    elif q.type == "multi":
        test = "`v'<0" if q.ordonne else "!inlist(`v',0,1)"
        L += ["local n = 0", f"foreach v of varlist {q.nom}__* {{", f"    count if !missing(`v') & {test}", "    local n = `n' + r(N)", "}",
              f"bilan_ajout {section} {q.nom} 3 questionnaire `n'"]
    elif q.type in ("entier", "reel"):
        speciaux = f" & !inlist({q.nom},{','.join(map(str, q.modalites))})" if q.modalites else ""
        L += export_garde(section, q.nom, 3, "questionnaire", f"!missing({q.nom}) & {q.nom}<0{speciaux}", f"{q.nom} : valeur negative", q.nom, f"{q.nom}_domaine")
    else:
        L.append("* RAS : reponse libre.")
    L.append("*Etape4: Vraisemblance")
    regles = REGLES.get(q.nom, [])
    if not regles:
        L.append("* RAS")
    for regle in regles:
        L += regle["pre"]
        refs |= set(regle.get("vars", []))
        refs |= {v for v in re.findall(r"[A-Za-z_]\w*", regle["cond"]) if v in tr.colonnes}
        colonnes = " ".join(dict.fromkeys(q.liste_export().split() + regle.get("extra", []) + regle.get("vars", [])))
        L += export_garde(section, q.nom, 4, regle["source"], regle["cond"], regle["msg"], colonnes, regle["nom"])
    return L + [""], refs


def autre_a_preciser(q: Question) -> str | None:
    """Variable fermée dont q est le champ « Autre à préciser »."""
    if q.type != "texte" or not q.condition_propre or not re.search(r"(?i)(_aut$|aut_unite$|[0-9a-z]x$)", q.nom):
        return None
    m = re.fullmatch(r"\s*(\w+)\s*(==\s*\d+|\.Contains(Any)?\([^)]*\)|\.InList\([^)]*\))\s*", q.condition_propre)
    return m.group(1) if m else None


def generer(docs: dict[int, dict]) -> None:
    """docs : questionnaire de chaque version présente dans les données (numéro de version -> document.json).

    Les sections, les modalités et l'ordre des variables suivent la version la plus récente. L'univers de
    chaque question est en revanche établi version par version : un entretien n'est contrôlé qu'avec les
    conditions du questionnaire qui l'a produit (variable version_questionnaire, créée à l'initialisation).
    """
    par_version = {}
    for v, doc in sorted(docs.items()):
        qs, types_v, identifiants_v, calculees_v = parcourir(doc)
        tr_v = Traducteur(types_v, {q.nom: q.modalites for q in qs})
        par_version[v] = {"questions": {q.nom: q for q in qs}, "tr": tr_v, "liste": qs, "identifiants": identifiants_v,
                          "calculees": calculees_v, "types": types_v}
    reference = max(par_version)
    questions, types = par_version[reference]["liste"], par_version[reference]["types"]
    identifiants, calculees, tr = par_version[reference]["identifiants"], par_version[reference]["calculees"], par_version[reference]["tr"]
    colonnes_fichier: dict[str | None, set[str]] = {f: set(v) for f, v in calculees.items()}
    for d in par_version.values():  # toutes versions : les fichiers des versions sont empilés
        for q in d["liste"]:
            colonnes_fichier.setdefault(q.fichier, set()).update(q.colonnes())
        for f, vs in d["calculees"].items():
            colonnes_fichier.setdefault(f, set()).update(vs)
    # colonnes du fichier principal, toutes versions confondues (les fichiers des versions sont empilés)
    colonnes_principal = {"permission", "cle_UPI", "interview__status", "version_questionnaire"}
    for d in par_version.values():
        colonnes_principal |= {c for q in d["liste"] if q.fichier is None for c in q.colonnes()} | d["calculees"].get(None, set())
    tr.colonnes = colonnes_principal | {c for d in par_version.values() for q in d["liste"] for c in q.colonnes()} \
        | {v for d in par_version.values() for vs in d["calculees"].values() for v in vs}

    def univers_fn(q: Question) -> tuple[str, set[str], list[str]]:
        """Univers de la question, par morceaux quand la condition change d'une version à l'autre."""
        morceaux, refs = {}, set()
        for v, d in par_version.items():
            qv = d["questions"].get(q.nom)
            if qv is None or qv.cache:
                continue  # question absente (ou masquée) dans cette version : personne ne devait y répondre
            if qv.jamais:
                morceaux[v] = "0"
                continue
            morceaux[v], r = d["tr"].univers(qv.conditions)
            refs |= r
        if len(morceaux) == len(par_version) and len(set(morceaux.values())) == 1:
            return morceaux[reference], refs, []
        groupes: dict[str, list[int]] = {}
        for v, e in morceaux.items():
            groupes.setdefault(e, []).append(v)
        univers = " | ".join(f"(inlist(version_questionnaire,{','.join(map(str, vs))}) & ({e}))" for e, vs in groupes.items() if e != "0") or "0"
        absentes = [v for v in par_version if v not in morceaux]
        notes = ["* La condition differe selon la version du questionnaire : univers etabli version par version."
                 + (f" Question absente des versions {absentes}." if absentes else "")]
        return univers, refs | {"version_questionnaire"}, notes

    def forme_fn(q: Question) -> tuple[str, str, str, set[str]]:
        """Tests « vide » et « rempli » et colonnes à exporter, quand la forme de la question change d'une version
        à l'autre (choix unique devenu choix multiple, par exemple : la réponse n'est plus dans la même colonne)."""
        formes: dict[str, tuple[Question, list[int]]] = {}
        for v, d in par_version.items():
            qv = d["questions"].get(q.nom)
            if qv is not None and not qv.cache:
                formes.setdefault(qv.temoin(), (qv, []))[1].append(v)
        if len(formes) <= 1:
            return q.vide(), q.rempli(), q.liste_export(), set()
        dans = {t: f"inlist(version_questionnaire,{','.join(map(str, vs))})" for t, (_, vs) in formes.items()}
        vide = "(" + " | ".join(f"({dans[t]} & {qv.vide()})" for t, (qv, _) in formes.items()) + ")"
        rempli = "(" + " | ".join(f"({dans[t]} & {qv.rempli()})" for t, (qv, _) in formes.items()) + ")"
        colonnes = " ".join(dict.fromkeys(c for qv, _ in formes.values() for c in qv.liste_export().split()))
        return vide, rempli, colonnes, {"version_questionnaire"} | {c for qv, _ in formes.values() for c in qv.colonnes()}

    if len(par_version) > 1:
        print(f"Versions du questionnaire : {sorted(par_version)} (référence : {reference})")
        for v, d in par_version.items():
            if v == reference:
                continue
            ref_q, anc_q = par_version[reference]["questions"], d["questions"]
            print(f"  Version {v} -> {reference} : ajoutées {sorted(set(ref_q) - set(anc_q))}")
            print(f"  Version {v} -> {reference} : supprimées {sorted(set(anc_q) - set(ref_q))}")
            changees = sorted(n for n in set(ref_q) & set(anc_q) if ref_q[n].conditions != anc_q[n].conditions)
            print(f"  Version {v} -> {reference} : condition modifiée {changees}")
            modalites = sorted(n for n in set(ref_q) & set(anc_q) if ref_q[n].modalites != anc_q[n].modalites)
            print(f"  Version {v} -> {reference} : modalités modifiées {modalites}")
            formes = sorted(f"{n} ({anc_q[n].type} -> {ref_q[n].type})" for n in set(ref_q) & set(anc_q) if ref_q[n].type != anc_q[n].type)
            print(f"  Version {v} -> {reference} : type de réponse modifié {formes}")
    connues = set(REGLES)
    inconnues = connues - {q.nom for q in questions}
    if inconnues:
        sys.exit(f"REGLES cite des variables absentes du questionnaire : {sorted(inconnues)}")

    standard = ["///////////////////////////////////////////////***Standardiser les bases de l'ENE-UPI***//////////////////////",
                "* Genere par tools/generer_sections.py : ne pas modifier a la main.",
                "* Une base par section du questionnaire (fichier principal) et une copie de chaque roster.", "",
                'use "$brute_upi_work", clear', ""]
    orchestre = []
    for debut, code, fichier, intitule in SECTIONS:
        qs = [q for q in questions if q.section == code]
        principales = [q for q in qs if q.fichier is None]
        premiere, derniere = principales[0].colonnes()[0], principales[-1].colonnes()[-1]
        if principales[-1].type == "multi":
            derniere = f"{principales[-1].nom}__{principales[-1].modalites[-1]}"
        if code == "S0":
            garder = f"interview__key - {derniere} sssys_irnd has__errors interview__status assignment__id version_questionnaire"
        else:
            garder = f"interview__key interview__id {premiere} - {derniere}"
        standard += [f"***{code} : {intitule}", "preserve", f"    keep {garder}", f'    save "$datain_standard/{fichier}.dta", replace', "restore", ""]

        L = ["", f"*********{intitule}", "", "****Genere par tools/generer_sections.py a partir du questionnaire Survey Solutions.",
             "****Ne pas modifier a la main : ajouter les regles dans REGLES (generer_sections.py) puis regenerer.",
             "*=============================================", "", f'capture mkdir "$document/{code}"', "",
             f'use "$datain_standard/{fichier}.dta", clear', ""]
        corps, refs = [], set()
        for q in principales:
            b, r = bloc_question(q, tr, code, univers_fn, forme_fn)
            corps += b
            refs |= r
        propres = {c for q in principales for c in q.colonnes()} | ({"interview__status", "cle_UPI", "version_questionnaire"} | calculees.get(None, set()) if code == "S0" else set())
        appel = sorted((refs | set(CONTEXTE)) - propres)
        hors = [v for v in appel if v not in colonnes_principal and v != "K1"]
        if hors:
            sys.exit(f"{code} : variables référencées introuvables dans le fichier principal : {hors}")
        L += ["*****Appel des autres variables (contexte des rapports et conditions d'activation)", "cap drop _merge",
              f'merge 1:1 interview__key using "$brute_upi_work", keepusing({" ".join(appel)})', "drop if _merge!=3", "cap drop _merge", "",
              NETTOYAGE, "", "cap drop commentaire", 'gen commentaire = ""', f'local contexte interview__key {" ".join(CONTEXTE)}', "",
              f"***********|||{intitule}******************", "", ENTETE_ETAPES, ""]
        L += corps
        L += [f"cap drop commentaire _nb _lib _coche n_mainoeuvre n_chefs ca_rosters", f"cap drop {' '.join(appel)}" if appel else "",
              f'save "$standard_upi/{fichier}.dta", replace', ""]

        for roster in dict.fromkeys(q.fichier for q in qs if q.fichier):
            rqs = [q for q in qs if q.fichier == roster]
            ids = identifiants[roster]
            corps, refs = [], set()
            for q in rqs:
                b, r = bloc_question(q, tr, code, univers_fn, forme_fn)
                corps += b
                refs |= r
            appel = sorted(((refs - colonnes_fichier[roster]) | set(CONTEXTE)))
            hors = [v for v in appel if v not in colonnes_principal and v != "K1"]
            if hors:
                sys.exit(f"{code}/{roster} : variables référencées introuvables : {hors}")
            L += ["", f"///////////////////////// ROSTER {roster} /////////////////////////", "",
                  f'capture confirm file "$standard_annexe/ROSTER_{roster}.dta"',
                  f'if _rc use "$datain_standard/ROSTER_{roster}.dta", clear',
                  f'else use "$standard_annexe/ROSTER_{roster}.dta", clear', "",
                  "* Cle du roster", f"isid interview__key {' '.join(i for i in ids if i.endswith('__id'))}", "",
                  "cap drop _merge", f'merge m:1 interview__key using "$brute_upi_work", keepusing({" ".join(appel)})',
                  "count if _merge==1", f"bilan_ajout {code} {roster} 0 donnees `r(N)'   // lignes de roster sans entretien",
                  "drop if _merge!=3", "cap drop _merge", "", NETTOYAGE, "", "cap drop commentaire", 'gen commentaire = ""',
                  f'local contexte interview__key {" ".join(ids)} {" ".join(CONTEXTE)}', ""]
            L += corps
            L += ["cap drop commentaire _nb _lib _coche", f"cap drop {' '.join(appel)}", f'save "$standard_annexe/ROSTER_{roster}.dta", replace', ""]
        (PROGRAM / f"01-{fichier}.do").write_text("\n".join(L), encoding="utf-8")
        orchestre.append((code, intitule, f"01-{fichier}.do"))

    standard += ["///////////////////////////////////////////////***Rosters***//////////////////////", ""]
    for roster in identifiants:
        standard += [f'use "$datain_brute/{roster}.dta", clear', f'save "$datain_standard/ROSTER_{roster}.dta", replace', ""]
    (PROGRAM / "standard_db.do").write_text("\n".join(standard), encoding="utf-8")

    # ---- Autres à préciser
    A = ["************TRAITEMENT DES « AUTRE A PRECISER »********************",
         "* Genere par tools/generer_sections.py : ne pas modifier a la main.",
         "* Etape 1 : un classeur par champ « Autre a preciser » non vide, avec la question fermee de rattachement.",
         "* Etape 2 : integration des recodages rendus par les agents de codification, si le fichier existe :",
         "*           $codification/autres/<variable>_recode.xlsx, colonnes interview__key et code_valide",
         "*           (fichier principal seulement ; les rosters sont exportes mais recodes a la main).",
         "* Aucun code n'est invente : sans fichier rendu, la reponse reste « Autre ».", "",
         'capture mkdir "$document/autres"', 'capture mkdir "$codification"', 'capture mkdir "$codification/autres"', ""]
    par_fichier: dict[str | None, list[tuple[Question, str]]] = {}
    for q in questions:
        parent = autre_a_preciser(q)
        if parent and types.get(parent) in ("simple", "multi") and any(p.nom == parent and p.fichier == q.fichier for p in questions):
            par_fichier.setdefault(q.fichier, []).append((q, parent))
    for fichier, couples in par_fichier.items():
        if fichier is None:
            A += ["///////////////////////// FICHIER PRINCIPAL /////////////////////////", 'use "$brute_upi_work", clear', ""]
            ids = "interview__key cle_UPI R2b R2a A1"
        else:
            A += [f"///////////////////////// ROSTER {fichier} /////////////////////////", f'use "$datain_brute/{fichier}.dta", clear',
                  'merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate', ""]
            ids = f"interview__key {' '.join(i for i in identifiants[fichier])} cle_UPI R2b R2a A1"
        A += ['foreach var of varlist ' + " ".join(q.nom for q, _ in couples) + ' {',
              '    replace `var\' = strtrim(`var\')', '    replace `var\' = "" if `var\' == "##N/A##"', "}", ""]
        for q, parent in couples:
            cols = f"{parent}__*" if types[parent] == "multi" else parent
            A += [f"* {q.nom} : precision de {parent}", f'count if {q.nom} != ""', "local n = r(N)", "if r(N)>0 {",
                  f'    export excel {ids} {cols} {q.nom} using "$document/autres/{q.nom}_Aut.xlsx" if {q.nom} != "", firstrow(variables) replace',
                  "}", f"bilan_ajout AUT {q.nom} 0 donnees `n'"]
            if fichier is None and types[parent] == "simple":
                A += [f'capture confirm file "$codification/autres/{q.nom}_recode.xlsx"', "if !_rc {",
                      f'    integrer_recodage_autre {q.nom} {parent}', "}"]
            A.append("")
        if fichier is None:
            A += ["save_brute_upi_safe", ""]
    (PROGRAM / "01-traitement_autres.do").write_text("\n".join(A), encoding="utf-8")

    S = ["* Genere par tools/generer_sections.py : liste des do-files de section, incluse par apurement.do.", ""]
    for code, intitule, nom in orchestre:
        S += [f"***{code} : {intitule}", f'include "$dofiles/{nom}"', ""]
    (PROGRAM / "sections.do").write_text("\n".join(S), encoding="utf-8")
    for v, d in par_version.items():
        for defaut in dict.fromkeys(d["tr"].defauts):
            print(f"Défaut du questionnaire (version {v}) :", defaut)
    n_regles = sum(len(v) for v in REGLES.values())
    print(f"{len(questions)} questions, {len(orchestre)} sections, {len(identifiants)} rosters, {n_regles} règles de vraisemblance.")


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--questionnaire", type=Path, nargs="+",
                    help="content.zip ou document.json, un par version, dans l'ordre des versions (sinon : dernier lot d'exports)")
    a = ap.parse_args()
    if a.questionnaire:
        docs = {i: lire_questionnaire(c) for i, c in enumerate(a.questionnaire, 1)}
    else:
        from exports import lot_donnees, version
        docs = {version(d) or i: lire_questionnaire(d / "Questionnaire" / "content.zip") for i, d in enumerate(lot_donnees(), 1)}
    PROGRAM.mkdir(parents=True, exist_ok=True)
    generer(docs)


if __name__ == "__main__":
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    main()
