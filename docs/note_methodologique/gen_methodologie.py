# -*- coding: utf-8 -*-
"""Note méthodologique ENE-UPI alignée sur le dispositif décidé (TDR global du 30/11/2026).

Part de Methodologie_UPI_V8.docx (page de garde, styles, intro, population cible, annexe),
réécrit les sections 3 à 8 et corrige l'annexe.
Sortie : Methodologie_UPI_2026-12-08.docx (même dossier). Le sommaire est mis à jour ensuite dans Word.
"""
import copy
import os
from pathlib import Path
import docx
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

ROOT_DEPOT = Path(__file__).resolve().parents[2]
# Note V8 de départ (document Word non versionné) ; la note produite est écrite dans le même dossier
DIR = Path(os.environ.get("ENEUPI_NOTE_DIR", r"C:\Users\f.migone\Desktop\ENE_UPI"))
SRC = DIR / "Methodologie_UPI_V8.docx"
OUT = DIR / "Methodologie_UPI_2026-12-08.docx"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
NBSP = "\u00a0"   # espace insécable
NNBSP = "\u202f"  # espace fine insécable (milliers)

d = docx.Document(SRC)
body = d.element.body
B = list(body.iterchildren())


def txt(e):
    return "".join(t.text or "" for t in e.iter(W + "t"))


def set_text(p_el, text, bold=None):
    """Garde le pPr et le rPr du premier run, remplace tout le contenu par `text`."""
    runs = p_el.findall(W + "r")
    rpr = None
    for r in runs:
        if r.find(W + "t") is not None:
            rpr = r.find(W + "rPr")
            break
    for child in list(p_el):
        if child.tag != W + "pPr":
            p_el.remove(child)
    r = p_el.makeelement(W + "r", {})
    if rpr is not None:
        rpr = copy.deepcopy(rpr)
        r.append(rpr)
    if bold is not None:
        if rpr is None:
            rpr = r.makeelement(W + "rPr", {}); r.append(rpr)
        for tag in ("b", "bCs"):
            x = rpr.find(W + tag)
            if x is not None:
                rpr.remove(x)
        if bold:
            rpr.insert(0, rpr.makeelement(W + "b", {}))
    t = r.makeelement(W + "t", {"{http://www.w3.org/XML/1998/namespace}space": "preserve"})
    t.text = text
    r.append(t)
    p_el.append(r)
    return p_el


def drop_num(p_el):
    ppr = p_el.find(W + "pPr")
    if ppr is not None:
        n = ppr.find(W + "numPr")
        if n is not None:
            ppr.remove(n)


# ---- modèles ----------------------------------------------------------------
T_H1 = copy.deepcopy(B[53]); drop_num(T_H1)          # Titre 1 (numéro écrit en clair)
T_BODY = copy.deepcopy(B[54])                         # texte courant
T_BULLET = copy.deepcopy(B[30])                       # puce (liste à puces des indicateurs)
T_CAPTION = copy.deepcopy(B[72])                      # légende de tableau
T_SOURCE = copy.deepcopy(B[74])                       # source
T_SUB = copy.deepcopy(B[54])                          # sous-titre : texte courant en gras

annexe_title, annexe_tbl = B[118], B[119]
# garde-fous : la V8 doit avoir la structure attendue
assert txt(B[8]).strip() == "Introduction" or txt(B[8]).startswith("1."), txt(B[8])
assert "Population cible" in txt(B[36]), txt(B[36])
assert txt(B[53]).strip() == "Plan de sondage", txt(B[53])
assert txt(B[118]).strip().startswith("Annexe"), txt(B[118])
assert annexe_tbl.tag == W + "tbl"


def H1(t): return set_text(copy.deepcopy(T_H1), t)
def P(t): return set_text(copy.deepcopy(T_BODY), t)
def SUB(t):
    el = set_text(copy.deepcopy(T_SUB), t, bold=True)
    ppr = el.find(W + "pPr")
    if ppr is None:
        ppr = el.makeelement(W + "pPr", {}); el.insert(0, ppr)
    pos = 1 if ppr.find(W + "pStyle") is not None else 0    # ordre du schéma : pStyle puis keepNext
    ppr.insert(pos, ppr.makeelement(W + "keepNext", {}))     # pas de sous-titre seul en bas de page
    return el
def BUL(t): return set_text(copy.deepcopy(T_BULLET), t)
def CAP(t): return set_text(copy.deepcopy(T_CAPTION), t)
def SRCP(t): return set_text(copy.deepcopy(T_SOURCE), t)


def TABLE(rows, widths_cm, header=True):
    """Tableau « Plain Table 2 » centré, Times New Roman 11."""
    t = d.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = d.tables[0].style
    t.alignment = 1
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            c = t.cell(i, j)
            c.width = docx.shared.Cm(widths_cm[j])
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(val)
            run.font.name = "Times New Roman"; run.font.size = Pt(11)
            run.bold = (header and i == 0)
    el = t._tbl
    el.getparent().remove(el)
    return el


def n(x):  # 6050 -> « 6 050 »
    return f"{x:,}".replace(",", NNBSP)


# ---- 1. Page de garde : date ------------------------------------------------
for t in body.iter(W + "t"):
    if t.text and "Juillet 2026" in t.text:
        t.text = t.text.replace("Juillet 2026", "Décembre 2026")
    elif t.text and t.text.strip() == "Juillet":      # date découpée en plusieurs segments
        t.text = t.text.replace("Juillet", "Décembre")

# ---- 2. Introduction et population cible : corrections ----------------------
set_text(B[8], "1. Introduction"); drop_num(B[8])
set_text(B[36], "2. Population cible")
set_text(B[13],
    "Ainsi, le présent document décrit la méthodologie de collecte des données auprès des Unités de "
    "Production Informelle (UPI), agricoles comprises, en application de la résolution concernant les "
    "statistiques de l’économie informelle adoptée par la 21e CIST en octobre 2023, qui n’exclut pas de "
    "l’économie informelle les unités de production agricoles. Il présente les choix méthodologiques "
    "retenus pour le premier cycle de l’enquête : la base de sondage, l’échantillonnage, le déroulement "
    "de la collecte, le questionnaire et la pondération. Ces choix tiennent compte des enseignements de "
    "l’opération pilote de janvier 2025 et du test cognitif du questionnaire. L’enquête permettra de "
    "mesurer chaque année les principaux indicateurs sur les UPI et d’analyser certaines thématiques liées "
    "à l’emploi : coût du travail, rémunération, recrutements, vacance de postes, anticipations de "
    "recrutement ou de suppression d’emplois, profil des UPI.")
set_text(B[52],
    "En application de ces recommandations, l’enquête retient comme Unité de Production Informelle toute "
    "unité de production marchande dirigée par un employeur ou un travailleur à son compte, qui n’est ni "
    "érigée en société ni dotée d’une existence légale déclarée, qui n’est pas enregistrée (registre du "
    "commerce et du crédit mobilier, déclaration fiscale d’existence ou numéro de compte contribuable) et "
    "qui ne tient pas de comptabilité formelle (OHADA ou comptabilité harmonisée). Une unité dont les "
    "salariés sont déclarés à la CNPS est formelle. Les unités agricoles "
    "(agriculture, élevage, sylviculture, pêche et aquaculture) qui remplissent ces conditions en font "
    "partie. La règle de repérage correspondante est présentée à la section 7.1.")

# ---- 3. Nouvelles sections 3 à 8 --------------------------------------------
new = []
a = new.append

# ---- paramètres du tirage : lus dans la base produite par UPI_SELECTION_T1_2026_2026-12-08.do ----
import pandas as pd
CADRE = ROOT_DEPOT / "data" / "sorties" / "tirage" / "2026" / "Base_UPI_cadre.dta"   # produit par 01_tirage
_c = pd.read_stata(CADRE, columns=["agri", "tire", "ciap_groupe", "pmencor_ind"], convert_categoricals=False)
N_NA = int((_c.agri == 0).sum()); N_AG = int((_c.agri == 1).sum())
n_AG = int(((_c.agri == 1) & (_c.tire == 1)).sum())
assert int(((_c.agri == 0) & (_c.tire == 1)).sum()) == N_NA      # toutes les non agricoles retenues
N_TOT, n_TOT = N_NA + N_AG, N_NA + n_AG
f_AG = n_AG / N_AG                  # taux de sondage agricole
pas = N_AG / n_AG
_ag = _c[_c.agri == 1]
_kish = lambda w: len(w) * (w ** 2).sum() / w.sum() ** 2
DEFF_BASE, DEFF_ECH = _kish(_ag.pmencor_ind), _kish(_ag[_ag.tire == 1].pmencor_ind)
N_PPS_SUP1 = int((n_AG * _ag.pmencor_ind / _ag.pmencor_ind.sum() > 1).sum())
LIB_GRP = {   # libellés officiels : CIAP, INS, novembre 2014 (niveau groupe, 5 caractères)
    "A0101": "Agriculture vivrière",
    "A0102": "Agriculture destinée à l’industrie ou à l’exportation",
    "A0103": "Élevage et chasse",
    "A0104": "Activités annexes à l’agriculture, l’élevage et la chasse",
    "A0201": "Sylviculture et exploitation forestière",
    "A0202": "Cueillette, récolte de produits forestiers non ligneux",
    "A0203": "Activités de soutien à la sylviculture",
    "A0301": "Pêche",
    "A0302": "Aquaculture, pisciculture"}
_g = _ag.groupby("ciap_groupe").tire.agg(["size", "sum"])
grp = [(k, LIB_GRP.get(k, k), int(r["size"]), int(r["sum"])) for k, r in _g.iterrows()]


def dec(x, k=2):
    return f"{x:.{k}f}".replace(".", ",")


def att(nr):                        # entretiens attendus pour un taux de non-réponse nr
    return round(n_TOT * (1 - nr)), round(N_NA * (1 - nr)), round(n_AG * (1 - nr))


a(H1("3. Plan de sondage"))
a(P("L’unité statistique d’observation est l’UPI telle que définie précédemment. Le questionnaire est "
    "adressé au chef de l’UPI (propriétaire) ou, à défaut, à son gérant."))
a(P("L’enquête suit le schéma en deux phases dit « 1-2 ». La première phase est l’Enquête Nationale sur "
    "l’Emploi auprès des Ménages (ENE-M) : son module Emploi permet de repérer, dans les ménages "
    "enquêtés, les personnes qui dirigent une UPI. La liste de ces chefs d’UPI constitue la base de "
    "sondage de la seconde phase, qui est une enquête de type « entreprise » réalisée auprès des UPI "
    "elles-mêmes. Les deux phases forment une enquête intégrée : l’effectif et la structure des chefs "
    "d’UPI estimés par le module Emploi servent de référence à la pondération de la seconde phase."))
a(P("Pour le premier cycle, la base de sondage est constituée des chefs d’UPI repérés dans les ménages "
    f"enquêtés par l’ENE-M au premier trimestre 2026, au titre de leur emploi principal. Elle compte "
    f"{n(N_TOT)} UPI, dont {n(N_NA)} non agricoles et {n(N_AG)} agricoles. Les activités exercées en plus "
    "de l’activité principale sont recensées lors de l’entretien à l’aide du bloc sur la pluriactivité "
    "repris dans le questionnaire UPI."))
a(P("L’ENE-UPI n’est pas une enquête par panel. Chaque UPI retenue fait l’objet d’une visite unique, au "
    "cours de laquelle son chef ou son gérant est interrogé en face-à-face. L’enquête est annuelle : "
    "l’opération sera reconduite chaque année à partir des ménages enquêtés par l’ENE-M au premier "
    "trimestre, ce qui garantit la comparabilité des résultats d’une année à l’autre. Chaque cycle est "
    "indépendant du précédent et intègre ainsi les évolutions du tissu productif informel."))
a(P("La collecte est ponctuelle et se déroule sur une fenêtre courte. Pour le premier cycle, elle a lieu "
    f"du 15{NBSP}décembre 2026 au 16{NBSP}janvier 2027 et mobilise 17 équipes de quatre agents sur "
    "l’ensemble du territoire."))

a(H1("4. Échantillonnage"))
a(SUB("4.1. Échantillon de la première phase : l’ENE-M"))
a(P("L’échantillon des UPI découle de celui de l’ENE-M. Celui-ci est stratifié par région administrative, "
    "de sorte que les résultats soient représentatifs au sein de chaque région. Les zones de dénombrement "
    "(ZD) sont tirées avec des probabilités proportionnelles à leur taille en ménages, selon les étapes "
    "suivantes :"))
for t in [
    "au sein d’une strate, cinq (5) sous-préfectures sont tirées avec une probabilité proportionnelle à "
    "leur taille en ménages ;",
    "les zones de dénombrement des cinq sous-préfectures tirées sont réunies ;",
    "dans cet ensemble, cinquante-six (56) zones de dénombrement sont tirées par région, et cent quatre "
    "(104) dans le district d’Abidjan, en tenant compte du milieu de résidence (urbain ou rural) ;",
    "chaque zone de dénombrement est divisée en six (6) segments, rangés dans un ordre aléatoire.",
]:
    a(BUL(t))
a(P("Les 56 zones de dénombrement d’une région sont réparties en huit (8) sous-échantillons de sept (7) "
    "ZD, chacun représentatif de la région. Chaque trimestre, un sous-échantillon entre dans l’échantillon "
    "rotatif. À l’entrée d’un segment, tous ses ménages sont dénombrés, puis douze (12) ménages sont tirés "
    f"de façon systématique. En régime de croisière, l’ENE-M interroge {n(11376)} ménages par trimestre "
    f"en nominal ; en pratique, environ {n(7800)} ménages sont effectivement enquêtés, en raison de "
    "l’attrition en réinterrogation."))
a(SUB("4.2. Échantillon de la seconde phase : les UPI"))
a(P(f"Toutes les UPI non agricoles de la base de sondage sont retenues, soit {n(N_NA)} unités. Les UPI "
    f"agricoles, plus nombreuses ({n(N_AG)}), font l’objet d’un tirage : {n(n_AG)} sont retenues, soit un "
    f"taux de sondage de {dec(f_AG, 3)}. Est agricole une UPI dont l’activité principale relève de la "
    "section A de la Classification Ivoirienne des Activités et des Produits (CIAP) : agriculture, "
    "élevage, sylviculture, pêche et aquaculture. L’activité est repérée par le code CIAP corrigé de "
    f"l’emploi principal. L’échantillon attribué compte ainsi {n(n_TOT)} UPI."))
a(P(f"Le tirage des UPI agricoles est systématique, à probabilités égales, avec un pas de {dec(pas, 3)} et "
    "un point de départ aléatoire. Avant le tirage, la liste est triée par région, puis par classe de la "
    "CIAP (sept caractères, code qui contient celui du groupe), puis par milieu de résidence et par ZD. Ce tri assure une stratification "
    "implicite : chaque région, et dans chaque région chaque groupe d’activité, est représenté en "
    "proportion de son poids dans la base de sondage. Le tirage n’utilise pas de variable de taille : un "
    f"tirage proportionnel au poids de l’ENE-M donnerait à {n(N_PPS_SUP1)} UPI une probabilité "
    "supérieure à 1, alors que le tirage à probabilités égales ne détériore presque pas la précision "
    f"(effet de plan dû aux poids de {dec(DEFF_BASE)} dans la base et de {dec(DEFF_ECH)} dans "
    "l’échantillon)."))
a(CAP("Tableau 1 : Base de sondage, échantillon attribué et entretiens attendus"))
e10 = att(0.10)
a(TABLE([
    ["", "Base de sondage", "Échantillon attribué", "Taux de sondage", "Entretiens attendus*"],
    ["UPI non agricoles", n(N_NA), n(N_NA), "1", n(e10[1])],
    ["UPI agricoles", n(N_AG), n(n_AG), dec(f_AG, 3), n(e10[2])],
    ["Ensemble", n(N_TOT), n(n_TOT), dec(n_TOT / N_TOT, 3), n(e10[0])],
], [4.0, 2.8, 3.0, 2.6, 3.0]))
a(SRCP("Source : CAE-ANStat, ENE-M T1 2026 ; tirage du 8 décembre 2026. * Pour une non-réponse de 10 %."))
a(CAP("Tableau 2 : UPI agricoles par groupe de la CIAP"))
assert sum(g[2] for g in grp) == N_AG and sum(g[3] for g in grp) == n_AG
a(TABLE([["Groupe CIAP", "Base de sondage", "UPI tirées"]] +
        [[f"{c} {lib}", n(b), n(t)] for c, lib, b, t in grp] +
        [["Ensemble", n(N_AG), n(n_AG)]], [7.5, 3.0, 3.0]))
a(SRCP("Source : CAE-ANStat, ENE-M T1 2026 ; tirage du 8 décembre 2026 ; libellés : CIAP (INS, 2014)."))
a(P("Les UPI non répondantes ne sont pas remplacées. Le tableau suivant présente le nombre d’entretiens "
    "attendus selon le niveau de non-réponse ; l’objectif d’environ 5 500 entretiens est atteint si la "
    "non-réponse ne dépasse pas 9 %."))
a(CAP("Tableau 3 : Entretiens réalisés selon le taux de non-réponse"))
rates = [(0.074, "7,4 % (ERI-ESI 2017)"), (0.10, "10 %"), (0.15, "15 %")]
a(TABLE([["Taux de non-réponse"] + [l for _, l in rates],
          ["Entretiens réalisés"] + [n(att(r)[0]) for r, _ in rates],
          ["dont non agricoles / agricoles"] + [f"{n(att(r)[1])} / {n(att(r)[2])}" for r, _ in rates]],
         [5.0, 3.6, 3.0, 3.0]))
a(SRCP("Source : CAE-ANStat ; taux de réponse des chefs d’UPI de l’ERI-ESI 2017."))
a(SUB("4.3. Précision attendue"))
a(P(f"Avec plus de {n(2000)} entretiens agricoles, la précision attendue est au moins égale à celle obtenue "
    f"par simulation sur l’ENE-M du premier trimestre 2026 pour {n(1550)} entretiens : le nombre d’UPI "
    "agricoles est estimé avec un coefficient de variation inférieur à 5 %, la part des femmes parmi les "
    "chefs d’UPI agricoles (31 %) à ±2,8 points près et la part des UPI agricoles qui vendent toute leur "
    "production (75 %) à ±3,4 points près. Les proportions rares (moins de 8 % des UPI agricoles) sont "
    "estimées avec une précision faible. Les résultats régionaux, moins précis, seront publiés avec les "
    "réserves qu’impose leur niveau de significativité."))

a(H1("5. Processus de sélection des UPI"))
a(P("La sélection des UPI se fait au bureau, avant la collecte, en quatre étapes :"))
for t in [
    "application de la règle de repérage des chefs d’UPI (section 7.1) à la base de l’ENE-M du premier "
    "trimestre 2026, au titre de l’emploi principal ;",
    "tirage systématique des UPI agricoles, après le tri décrit à la section 4.2 ; toutes les UPI non "
    "agricoles sont retenues ;",
    "rattachement, pour chaque UPI retenue, des informations utiles au terrain, reprises des données "
    "brutes de l’ENE-M : nom et téléphones du chef de ménage et du répondant, coordonnées GPS du ménage, "
    "adresse du lieu de travail, activité déclarée ;",
    f"répartition des {n(n_TOT)} UPI retenues entre les 17 équipes et chargement des listes dans "
    "l’application de collecte (CAPI).",
]:
    a(BUL(t))
a(P("Le tirage est reproductible : il est réalisé par un programme Stata avec une graine fixée, qui n’est "
    "plus modifiée une fois la liste diffusée. Sur le terrain, l’agent retrouve le chef de l’UPI grâce à "
    "ces informations et vérifie, à l’aide des questions filtres, que l’unité remplit toujours les "
    "conditions d’une UPI. Une UPI non retrouvée, disparue ou dont le chef refuse l’entretien est "
    "enregistrée comme non répondante ; elle n’est pas remplacée."))

a(H1("6. Déroulement de l’enquête"))
a(P("Chaque UPI est interrogée une seule fois, en face-à-face, sur tablette (CAPI). L’entretien se déroule "
    "sur le lieu d’activité de l’UPI, qu’il s’agisse d’un local professionnel ou non, ou, à défaut, au "
    "domicile du chef ou du gérant. Il n’y a ni réinterrogation ni entretien par téléphone."))
a(P(f"Les 85 agents présélectionnés sont formés à Abidjan du 7 au 13{NBSP}décembre 2026 : quatre jours en "
    "salle, deux jours de sortie de terrain et un jour de débriefing. À l’issue de la formation, 68 agents "
    "sont retenus, dont 17 chefs d’équipe, et 17 sont inscrits sur une liste de réserve."))
a(P(f"Les 17 équipes, de quatre agents chacune et dotées d’un véhicule de location, collectent les données "
    f"du 15{NBSP}décembre 2026 au 16{NBSP}janvier 2027 (30 jours effectifs et 3 jours de déplacement, sans "
    "interruption). Chaque enquêteur réalise en moyenne 3,2 entretiens par jour et chaque chef d’équipe "
    "1, soit environ 11 entretiens par équipe et par jour. Le chef d’équipe consacre l’essentiel de son "
    "temps à l’organisation du travail et au contrôle des questionnaires."))
a(P("Les données sont synchronisées chaque jour et validées par les chefs d’équipe dans un délai de 24 "
    "heures. La supervision de terrain est commune à l’ENE-M et à l’ENE-UPI : les superviseurs observent "
    "des entretiens, suivent le rendement des équipes et réalisent des contre-enquêtes auprès de 10 % des "
    "UPI. Une cellule centrale produit chaque jour un tableau de bord et des contrôles à haute fréquence."))

a(H1("7. Présentation du questionnaire"))
a(SUB("7.1. Repérage des chefs d’UPI dans l’ENE-M"))
a(P("Les chefs d’UPI sont repérés dans le module Emploi de l’ENE-M. Est chef d’UPI toute personne en "
    "emploi qui, dans son emploi principal, est employeur ou travaille à son compte (groupes 1 et 2 de la "
    "CISE-18) et dont l’unité de production est classée dans le secteur informel."))
a(P("La formalité de l’unité est déterminée par les règles suivantes, qui sont celles utilisées pour "
    "mesurer la formalité du secteur dans l’ENE-M :"))
for t in [
    "l’unité est formelle si elle est érigée en société ou dispose d’une existence légale déclarée "
    "(EP14b), si elle est immatriculée au registre du commerce et du crédit mobilier (EP20) ou dispose "
    "d’une déclaration fiscale d’existence ou d’un numéro de compte contribuable (EP22), ou si elle tient "
    "une comptabilité OHADA ou une comptabilité harmonisée (EP24) ;",
    "l’unité qui emploie un salarié est formelle si elle est publique (EP11) ou si ce salarié est "
    "déclaré à la CNPS ou bénéficie de congés payés (EP37 à EP39) ;",
    "les autres unités sont classées dans le secteur informel.",
]:
    a(BUL(t))
a(P("Le critère des salariés déclarés à la CNPS est appliqué à partir des réponses des salariés eux-mêmes : "
    "l’ENE-M ne relie pas un salarié à l’employeur qui dirige son unité. Pour un employeur ou un "
    "travailleur à son compte, ce sont donc les critères de la première règle qui décident du classement. "
    "La règle est appliquée par le programme de tirage."))
a(SUB("7.2. Vérification du champ en début d’entretien"))
a(P("Le questionnaire UPI s’ouvre sur un bloc de questions filtres (A0), posé à toutes les UPI avant la "
    "section A. Ses questions reprennent mot pour mot celles du module Emploi de l’ENE-M, ce qui rend les "
    "réponses des deux phases directement comparables :"))
for t in [
    "A0_1 : érigée en société ou existence légale (EP14b), et A0_2 : statut juridique si oui (EP15) ;",
    "A0_3 : immatriculation au registre du commerce (EP20) ;",
    "A0_4 : déclaration fiscale d’existence ou numéro de la DGI (EP22) ;",
    "A0_5 : numéro de compte contribuable (EP19) ;",
    "A0_6 : immatriculation de l’unité à la CNPS (EP21) ;",
    "A0_7 : système de comptabilité, à réponses multiples (EP24) ;",
    "A0_8 : destination de la production (EP17).",
]:
    a(BUL(t))
a(P("La question A10 sur la fiscalité est alignée sur la question EP18 de l’ENE-M : régime normal, régime "
    "simplifié, impôt synthétique ou taxe d’État de l’entreprenant, patente seule, taxe forfaitaire perçue "
    "par la mairie, taxe forfaitaire perçue par les syndicats, aucun impôt ni taxe. La question A4a sur la "
    "tenue d’une note personnelle n’est plus posée qu’aux unités sans comptabilité OHADA ni harmonisée."))
a(P("L’application de collecte calcule trois indicateurs à partir de ces réponses :"))
for t in [
    "UPI_HORS_CHAMP, qui applique la règle de repérage de la section 7.1 : l’unité est formelle si elle "
    "a une existence légale (A0_1), est immatriculée au registre du commerce (A0_3), dispose d’une DFE "
    "ou d’un numéro de la DGI (A0_4) ou tient une comptabilité OHADA ou harmonisée (A0_7) ;",
    "UPI_FORMELLE_OIT, qui applique la règle de l’OIT : elle ajoute aux critères précédents le régime "
    "fiscal (A10 : régimes normal, simplifié ou synthétique, ou taxe forfaitaire), le numéro de compte "
    "contribuable (A0_5) et l’immatriculation à la CNPS (A0_6), et ne retient l’existence légale que si "
    "l’unité vend sa production ; la patente seule n’est pas un critère de formalité ;",
    "CONTRADICTION_ENEM, qui signale une réponse contraire à celle donnée dans l’ENE-M. Les réponses du "
    "module Emploi (EP14b, EP20, EP22, EP24, EP18) sont préchargées dans l’application ; en cas de "
    "contradiction, l’enquêteur la fait confirmer par le répondant et le chef d’équipe la contrôle.",
]:
    a(BUL(t))
a(P("Une unité qui paraît formelle n’interrompt pas l’entretien. Le questionnaire est rempli en entier et "
    "le cas est tranché lors de l’apurement : l’unité est soit déclarée hors champ, soit maintenue dans "
    "l’échantillon si l’écart relève d’une erreur de déclaration, que le calage sur le module Emploi "
    "corrige ensuite (section 8). Les deux indicateurs permettent de publier la formalité des UPI selon la "
    "règle nationale et selon la règle de l’OIT à partir des mêmes données."))
a(SUB("7.3. Questionnaire UPI"))
a(P("Le questionnaire UPI reprend les identifiants du ménage et de la personne dans l’ENE-M, afin de "
    "rattacher chaque UPI à son ménage et de lui attribuer son poids. Il comprend les sections suivantes :"))
for t in [
    "A0. Vérification du champ (questions filtres) ;",
    "A. Caractéristiques de l’unité de production informelle ;",
    "B. Caractéristiques de la main-d’œuvre ;",
    "C. Production et vente ;",
    "D. Dépenses et charges ;",
    "E. Financement et endettement ;",
    "G. Difficultés et perspectives ;",
    "H. Conjoncture et perspectives ;",
    "I. Sécurité sociale, santé et sécurité au travail ;",
    "J. Migrants.",
]:
    a(BUL(t))
a(P("Le bloc sur la pluriactivité permet de recenser les autres activités du chef d’UPI. Le questionnaire "
    "est administré en une seule fois : il ne distingue plus de questions de premier passage, de grand "
    "passage ou de passages intermédiaires."))

a(H1("8. Pondération"))
a(P("L’enquête n’étant pas un panel, seule une pondération transversale est calculée. Les comparaisons "
    "d’une année à l’autre portent sur des échantillons indépendants, tirés chaque année à partir du "
    "même trimestre de l’ENE-M. La pondération se fait en trois étapes."))
a(P("Étape 1 – Poids de base. Le poids de base d’une UPI est le produit du poids final de son chef dans "
    "l’ENE-M du premier trimestre 2026, qui intègre les probabilités d’inclusion et les corrections de la "
    "première phase, et de l’inverse du taux de sondage de la seconde phase : 1 pour les UPI non "
    f"agricoles, {dec(pas)} pour les UPI agricoles."))
a(P("Étape 2 – Correction de la non-réponse. Le poids des UPI non répondantes est reporté sur les UPI "
    "enquêtées de la même classe, définie par la branche d’activité et le statut du chef (employeur ou à "
    "son compte)."))
a(P("Étape 3 – Calage sur le module Emploi. Les deux phases forment une enquête intégrée : l’effectif "
    "des chefs d’UPI estimé à partir de la seconde phase doit correspondre à celui du module Emploi. Des "
    "écarts apparaissent pourtant, du fait de la non-réponse des UPI et des erreurs de déclaration dans le "
    "module Emploi, par exemple entre employeur et travailleur à son compte. Les poids sont donc calés sur "
    "l’effectif total des chefs d’UPI estimé par l’ENE-M du premier trimestre 2026 et sur sa structure par "
    "branche d’activité et par statut dans l’emploi. Le calage est fait au niveau national : la branche "
    "est retenue au niveau de la section de la CIAP, et de la division pour l’agriculture ; la région "
    "n’est pas croisée avec ces variables, car certaines cases, comme les employeurs agricoles (une "
    "trentaine de répondants attendus), seraient presque vides."))
a(CAP("Tableau 4 : Construction du poids d’une UPI"))
a(TABLE([
    ["Étape", "UPI non agricole", "UPI agricole"],
    ["Poids du chef dans l’ENE-M", "w(ENE-M)", "w(ENE-M)"],
    ["Inverse du taux de sondage", "1", dec(pas)],
    ["Correction de la non-réponse", "classe branche × statut", "classe branche × statut"],
    ["Calage", "effectifs ENE-M par branche et statut", "effectifs ENE-M par branche et statut"],
], [5.0, 4.8, 4.8]))
a(SRCP("Source : CAE-ANStat."))
a(P("Les variances sont estimées en tenant compte du plan de sondage de l’ENE-M (strates régionales, ZD "
    "comme unités primaires) et du tirage de la seconde phase."))
a(P("Remarque : la probabilité d’inclusion d’une sous-préfecture dans les districts d’Abidjan et de "
    "Yamoussoukro vaut 1 : ces districts comptant moins de cinq sous-préfectures, toutes sont retenues."))

# remplacer B[53..117] par le nouveau contenu
for e in B[53:118]:
    body.remove(e)
for e in new:
    annexe_title.addprevious(e)

# ---- 4. Annexe : corrections ------------------------------------------------
set_text(annexe_title, "Annexe : liste des indicateurs", bold=True)
_ppr = annexe_title.find(W + "pPr")
if _ppr is None:
    _ppr = annexe_title.makeelement(W + "pPr", {}); annexe_title.insert(0, _ppr)
_ppr.insert(0, _ppr.makeelement(W + "pageBreakBefore", {}))
tbl = docx.table.Table(annexe_tbl, d)
fix = {
    "Pourcentage des travailleurs payés en nature":
        "Rapport entre l'effectif des travailleurs payés en nature et l'effectif total des travailleurs",
    "Pourcentage des travailleurs non rémunérés":
        "Rapport entre l'effectif des travailleurs non rémunérés et l'effectif total des travailleurs",
    "Taux de travailleurs juvéniles":
        "Rapport entre l'effectif des travailleurs de moins de 15 ans (respectivement de moins de 25 ans) "
        "et l'effectif total des travailleurs",
}
for row in tbl.rows:
    cells = row.cells
    first = cells[0].text.strip()
    for c in cells:
        if c.text.strip() == "Tous les passages":
            set_text(c.paragraphs[0]._p, "Annuelle")
        if c.text.strip() == "Périodicité":
            pass
    for k, v in fix.items():
        if first.startswith(k) and len(cells) >= 3:
            set_text(cells[2].paragraphs[0]._p, v)

d.save(OUT)
print("écrit :", OUT)
