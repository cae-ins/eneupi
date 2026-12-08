# -*- coding: utf-8 -*-
"""Classeur des questions filtres a ajouter au questionnaire CAPI ENE-UPI (version 01/12/2026)."""
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from pathlib import Path
OUT = Path(__file__).resolve().parents[1] / "data" / "sorties" / "questionnaire" / "Questions_filtres_UPI.xlsx"
OUT.parent.mkdir(parents=True, exist_ok=True)

F = "Arial"
H_FILL = PatternFill("solid", fgColor="1F4E78")
NEW_FILL = PatternFill("solid", fgColor="E2EFDA")     # question nouvelle
MOD_FILL = PatternFill("solid", fgColor="FFF2CC")     # question existante modifiee
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")

YN = [("1", "Oui"), ("2", "Non"), ("9998", "Ne sais pas")]
Q = [
    # n, statut, libelle, type, modalites, condition, consigne, var ENE-M, usage, controle
    ("A0_1", "Nouvelle",
     "L’unité de production que vous dirigez est-elle érigée en société ou a-t-elle une existence légale ?",
     "Choix unique", YN, "Toutes les UPI",
     "Lire la question. Une entreprise individuelle déclarée (EPI) compte comme existence légale.",
     "EP14B", "Règle du 5/11 (critère de formalité) ; série OIT (si A0_8 ≠ 3)",
     "Si EP14B préchargée = 2 et A0_1 = 1 : demander confirmation."),
    ("A0_2", "Nouvelle", "Quel est son statut juridique ?", "Choix unique",
     [("1", "Société Anonyme (SA) à participation publique"), ("2", "Société Anonyme (SA)"),
      ("3", "Société par Actions Simplifiées (SAS)"), ("4", "Société par Actions Simplifiées unipersonnelle (SASU)"),
      ("5", "Société à Responsabilité Limitée (SARL)"), ("6", "Société en Commandite Simple (SCS)"),
      ("7", "Société en Nom Collectif (SNC)"), ("8", "Société en Participation (SP)"),
      ("9", "Groupement d'Intérêt Economique (GIE)"), ("10", "Association"),
      ("11", "Entreprise individuelle (EPI)"), ("12", "Entreprise individuelle à responsabilité limitée (EPIRL)"),
      ("13", "Entreprise unipersonnelle à responsabilité limitée (EPURL)"), ("14", "Autre forme juridique (à préciser)"),
      ("9998", "Ne sais pas")],
     "Si A0_1 = 1", "Si 14, préciser dans A0_2_AUT.", "EP15",
     "Description ; distingue les sociétés des entreprises individuelles déclarées", ""),
    ("A0_3", "Nouvelle",
     "L’unité de production que vous dirigez est-elle immatriculée au registre de commerce ?",
     "Choix unique", YN, "Toutes les UPI", "Registre du commerce et du crédit mobilier (RCCM).", "EP20",
     "Règle du 5/11 ; série OIT", "Si EP20 préchargée = 2 et A0_3 = 1 : demander confirmation."),
    ("A0_4", "Nouvelle",
     "Votre unité de production dispose-t-elle d’une déclaration fiscale d’existence (DFE) ou d’un numéro de la DGI ?",
     "Choix unique", YN, "Toutes les UPI", "", "EP22", "Règle du 5/11 ; série OIT",
     "Si EP22 préchargée = 2 et A0_4 = 1 : demander confirmation."),
    ("A0_5", "Nouvelle",
     "L’unité de production que vous dirigez a-t-elle un numéro de compte contribuable (DGI – Direction générale des impôts) ?",
     "Choix unique", YN, "Toutes les UPI", "", "EP19", "Série OIT", ""),
    ("A0_6", "Nouvelle",
     "L’unité de production que vous dirigez est-elle immatriculée à la CNPS ?",
     "Choix unique", YN, "Toutes les UPI", "", "EP21", "Série OIT ; déclaration des salariés côté employeur", ""),
    ("A0_7", "Nouvelle", "Sous quel système votre comptabilité est-elle tenue ?", "Choix multiple",
     [("1", "Comptabilité formelle (OHADA)"), ("2", "Comptabilité harmonisée"), ("3", "Comptabilité non formalisée"),
      ("4", "Autre système comptable (à préciser)"), ("5", "Aucune comptabilité"), ("9998", "Ne sais pas")],
     "Toutes les UPI",
     "Plusieurs réponses possibles. 5 et 9998 sont exclusives des autres modalités. Si 4, préciser dans A0_7_AUT.",
     "EP24", "Règle du 5/11 (modalités 1 et 2) ; série OIT", "Si EP24 préchargée sans 1 ni 2 et A0_7 contient 1 ou 2 : demander confirmation."),
    ("A0_8", "Nouvelle",
     "La production de biens ou services de votre unité est-elle destinée :",
     "Choix unique", [("1", "Entièrement à la vente"), ("2", "Partiellement à la vente"), ("3", "Pas à la vente")],
     "Toutes les UPI", "Lire les modalités.", "EP17",
     "Repérage de la production pour usage propre ; série OIT", ""),
    ("A4a", "Existante (condition modifiée)",
     "Tenez-vous une note personnelle ou comptabilité non détaillée pour votre activité ?",
     "Choix unique", [("1", "Oui"), ("2", "Non")], "Si A0_7 contient 3, 4 ou 5 (nouvelle condition)",
     "Inchangée.", "—", "Description de l’UPI (n’entre plus dans le jugement de formalité)", ""),
    ("A10", "Existante (libellé et modalités modifiés)",
     "À quel régime fiscal votre unité de production est-elle assujettie ?",
     "Choix unique",
     [("1", "Régime normal"), ("2", "Régime simplifié"), ("3", "Impôt synthétique / Taxe d’État de l’entreprenant"),
      ("4", "Patente seule"), ("5", "Taxe forfaitaire des petits commerçants et artisans perçue par la mairie"),
      ("6", "Taxe forfaitaire des petits commerçants et artisans perçue par les syndicats"),
      ("7", "Ne paie ni impôt ni taxe"), ("9998", "Ne sais pas")],
     "Toutes les UPI (position inchangée, fin de section A)",
     "Lire les modalités. Les sauts de la section D (charges 15, 16, 18 et 20 « poser si A10 = 1,2,3,4 ») deviennent « poser si A10 = 1 à 6 ».",
     "EP18", "Série OIT (A10 = 1, 2, 3, 5 ou 6 ; la patente seule n’est pas formelle) ; repérage d’unités formelles mal classées (1 à 3)",
     "Si EP18 préchargée = 5 et A10 = 1 à 3 : demander confirmation."),
]

wb = Workbook()

# ---------------- Feuille 1 : questions ----------------
ws = wb.active
ws.title = "Questions"
heads = ["N°", "Statut", "Libellé de la question", "Type", "Modalités (code = libellé)", "Condition d’affichage",
         "Consigne à l’enquêteur", "Question ENE-M correspondante", "Usage", "Contrôle de cohérence (préchargement ENE-M)"]
ws.append(["Questions filtres à ajouter au questionnaire CAPI ENE-UPI (version du 01/12/2026) — bloc A0 en tête de section A, avant A1"])
ws["A1"].font = Font(name=F, bold=True, size=12)
ws.append(["Libellés repris mot pour mot du questionnaire CAPI de l’ENE-M (ddi.xml), « dans laquelle vous exercez votre emploi principal » remplacé par « que vous dirigez ». Vert : question nouvelle. Jaune : question existante modifiée."])
ws["A2"].font = Font(name=F, italic=True, size=9)
ws.append([])
ws.append(heads)
for c in ws[4]:
    c.font = Font(name=F, bold=True, color="FFFFFF"); c.fill = H_FILL; c.alignment = WRAP; c.border = BORDER
for n, st, lib, typ, mods, cond, cons, ene, use, ctrl in Q:
    ws.append([n, st, lib, typ, "\n".join(f"{c} = {l}" for c, l in mods), cond, cons, ene, use, ctrl])
    r = ws.max_row
    fill = NEW_FILL if st == "Nouvelle" else MOD_FILL
    for c in ws[r]:
        c.font = Font(name=F, size=10, bold=(c.column == 1)); c.alignment = WRAP; c.border = BORDER; c.fill = fill
for col, w in zip("ABCDEFGHIJ", [8, 16, 45, 12, 48, 24, 38, 14, 34, 38]):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "C5"

# ---------------- Feuille 2 : modalites (format long) ----------------
wm = wb.create_sheet("Modalités")
wm.append(["N°", "Code", "Libellé"])
for c in wm[1]:
    c.font = Font(name=F, bold=True, color="FFFFFF"); c.fill = H_FILL; c.border = BORDER
for n, st, lib, typ, mods, *_ in Q:
    for code, l in mods:
        wm.append([n, int(code), l])
for row in wm.iter_rows(min_row=2):
    for c in row:
        c.font = Font(name=F, size=10); c.border = BORDER
for col, w in zip("ABC", [8, 8, 70]):
    wm.column_dimensions[col].width = w
wm.freeze_panes = "A2"

# ---------------- Feuille 3 : variables calculees et controles ----------------
wc = wb.create_sheet("Variables calculées")
wc.append(["Variable", "Définition (syntaxe Survey Solutions / C#)", "Usage"])
for c in wc[1]:
    c.font = Font(name=F, bold=True, color="FFFFFF"); c.fill = H_FILL; c.alignment = WRAP; c.border = BORDER
rows = [
    ("UPI_HORS_CHAMP",
     "A0_1 == 1 || A0_3 == 1 || A0_4 == 1 || A0_7.Contains(1) || A0_7.Contains(2)",
     "1 si l’unité est formelle selon la règle du 5/11 (critères de l’employeur et du travailleur à son compte). "
     "L’entretien continue ; le traitement (hors champ ou erreur de déclaration corrigée par le calage) est décidé à l’apurement."),
    ("UPI_FORMELLE_OIT",
     "(A0_1 == 1 && A0_8 != 3) || A10.InRange(1, 3) || A10 == 5 || A10 == 6 || A0_5 == 1 || A0_3 == 1 || A0_6 == 1 || A0_4 == 1 "
     "|| A0_7.Contains(1) || A0_7.Contains(2)",
     "1 si l’unité est formelle selon la règle OIT (formalite_oit.do : EP14b avec vente, EP18 = 1 à 4, EP19, EP20, EP21, EP22, EP24). "
     "La patente seule (A10 = 4) n’est pas un critère de formalité. Permet de publier la série comparable à l’OIT."),
    ("UPI_USAGE_PROPRE", "A0_8 == 3", "1 si l’unité ne vend rien de sa production (production pour usage propre)."),
    ("CONTRADICTION_ENEM",
     "(ENEM_EP14B == 2 && A0_1 == 1) || (ENEM_EP20 == 2 && A0_3 == 1) || (ENEM_EP22 == 2 && A0_4 == 1) "
     "|| (ENEM_EP24_FORMELLE == 0 && (A0_7.Contains(1) || A0_7.Contains(2))) || (ENEM_EP18 == 5 && A10.InRange(1, 3))",
     "1 si une réponse contredit celle de l’ENE-M ; message à l’enquêteur et signalement au chef d’équipe."),
]
for r in rows:
    wc.append(list(r))
for row in wc.iter_rows(min_row=2):
    for c in row:
        c.font = Font(name=F, size=10, bold=(c.column == 1)); c.alignment = WRAP; c.border = BORDER
wc.append([])
wc.append(["Variables à précharger (cachées) depuis la base tirée (Base_UPI_tiree_T1_2026.dta)"])
wc.cell(wc.max_row, 1).font = Font(name=F, bold=True)
wc.append(["Variable préchargée", "Source dans l’ENE-M T1 2026", "Remarque"])
for c in wc[wc.max_row]:
    c.font = Font(name=F, bold=True, color="FFFFFF"); c.fill = H_FILL; c.border = BORDER
pre = [
    ("ENEM_EP14B", "ep14b", "1 Oui, 2 Non, 9998 NSP"),
    ("ENEM_EP20", "ep20", "1 Oui, 2 Non, 9998 NSP"),
    ("ENEM_EP22", "ep22", "1 Oui, 2 Non, 9998 NSP"),
    ("ENEM_EP24_FORMELLE", "ep24_1 == 1 | ep24_2 == 1", "1 si comptabilité OHADA ou harmonisée déclarée, sinon 0"),
    ("ENEM_EP18", "ep18", "Posée seulement en première interrogation dans l’ENE-M : manquante pour les ménages réinterrogés"),
]
for r in pre:
    wc.append(list(r))
    for c in wc[wc.max_row]:
        c.font = Font(name=F, size=10); c.alignment = WRAP; c.border = BORDER
for col, w in zip("ABC", [24, 70, 70]):
    wc.column_dimensions[col].width = w

# ---------------- Feuille 4 : notes ----------------
wn = wb.create_sheet("Notes")
notes = [
    ("Objet", "Vérifier en début d’entretien que l’unité repérée dans l’ENE-M est bien une UPI, et recueillir les éléments "
              "nécessaires à la série de formalité selon l’OIT."),
    ("Règle de repérage", "Règle du 5/11/2026 (programme formalite_A1_production) : pour un employeur ou un travailleur à son compte, "
                          "unité formelle si EP14B, EP20, EP22 ou EP24 (OHADA ou harmonisée). EP19, EP21, EP17 et EP18 n’entrent pas dans cette règle."),
    ("A0_5, A0_6, A0_8", "Ne font pas partie de la règle du 5/11 ; ajoutées pour la série OIT et pour repérer l’usage propre (moins d’une minute)."),
    ("A10", "Libellé aligné sur EP18 (« assujettie » au lieu de « paye ») ; le manuel employait déjà « assujettie ». "
            "Ajout des régimes normal, simplifié et impôt synthétique / TEE ; patente gardée à part ; taxe forfaitaire mairie et syndicats gardées séparées "
            "(ensemble ≈ EP18 = 4). La patente seule (4) n’est pas un critère de formalité. Mettre à jour les sauts de la section D et le manuel (pages 12-13)."),
    ("A4a", "Ne sert plus à juger de la formalité ; posée seulement aux unités sans comptabilité OHADA ni harmonisée."),
    ("Unité qui paraît formelle", "Recommandation : ne pas arrêter l’entretien. UPI_HORS_CHAMP est calculée et le cas est tranché à l’apurement."),
    ("Codes NSP", "9998, comme dans l’ENE-M."),
    ("Sources", "Libellés : questionnaire CAPI ENE-M (ENE_APUREMENT\\datain\\source\\Questionnaire\\ddi.xml). "
                "Questionnaire UPI de référence : Questionnaire_UPI_01122026.pdf et Manuel_UPI_01122026.pdf. Proposition du 08/12/2026."),
]
wn.append(["Point", "Détail"])
for c in wn[1]:
    c.font = Font(name=F, bold=True, color="FFFFFF"); c.fill = H_FILL; c.border = BORDER
for r in notes:
    wn.append(list(r))
    for c in wn[wn.max_row]:
        c.font = Font(name=F, size=10, bold=(c.column == 1)); c.alignment = WRAP; c.border = BORDER
wn.column_dimensions["A"].width = 26
wn.column_dimensions["B"].width = 110

for s in wb.worksheets:
    s.sheet_view.zoomScale = 90
wb.save(OUT)
print("écrit :", OUT)
