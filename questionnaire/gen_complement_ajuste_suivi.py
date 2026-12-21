"""Section Complémentaire ENE-UPI : version ajustée à la matrice du dépôt, en suivi des modifications.

    python -I gen_word_ajuste.py <sortie.docx>

Texte de départ : questionnaire lu dans Designer le 21/12/2026 (modifié le 20/12 à 22 h 48).
"""
import sys
from copy import deepcopy

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

AUTEUR, DATE = "Claude", "2026-12-21T09:00:00Z"
_id = [100]


def marque(tag):
    e = OxmlElement(tag)
    _id[0] += 1
    e.set(qn("w:id"), str(_id[0]))
    e.set(qn("w:author"), AUTEUR)
    e.set(qn("w:date"), DATE)
    return e


def run_xml(texte, supprime=False, gras=False, taille=None):
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    if gras:
        rpr.append(OxmlElement("w:b"))
    if taille:
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(taille * 2))
        rpr.append(sz)
    if len(rpr):
        r.append(rpr)
    t = OxmlElement("w:delText" if supprime else "w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = texte
    r.append(t)
    return r


def ecrire(par, segments, etat=None, gras=False, taille=None):
    """segments : chaîne, ou liste de chaînes et de couples ('+'|'-', texte). etat : None, 'ins' ou 'del'."""
    if isinstance(segments, str):
        segments = [segments]
    for s in segments:
        mode, txt = (None, s) if isinstance(s, str) else s
        if not txt:
            continue
        mode = {"ins": "+", "del": "-"}.get(etat, mode)
        if mode == "+":
            m = marque("w:ins")
            m.append(run_xml(txt, gras=gras, taille=taille))
            par._p.append(m)
        elif mode == "-":
            m = marque("w:del")
            m.append(run_xml(txt, supprime=True, gras=gras, taille=taille))
            par._p.append(m)
        else:
            par._p.append(run_xml(txt, gras=gras, taille=taille))
    if etat:
        ppr = par._p.get_or_add_pPr()
        rpr = OxmlElement("w:rPr")
        rpr.append(marque("w:ins" if etat == "ins" else "w:del"))
        ppr.append(rpr)


doc = Document()
sec = doc.sections[0]
sec.orientation = WD_ORIENT.LANDSCAPE
sec.page_width, sec.page_height = Cm(29.7), Cm(21)
for cote in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
    setattr(sec, cote, Cm(1.8))
doc.styles["Normal"].font.name = "Calibri"
doc.styles["Normal"].font.size = Pt(10.5)
for nom in ("Title", "Heading 1", "Heading 2"):
    doc.styles[nom].font.name = "Calibri"
    doc.styles[nom].font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
doc.styles["Title"].font.size = Pt(20)
tr = OxmlElement("w:trackRevisions")
doc.settings.element.insert(0, tr)


def titre(texte, niveau=1, etat=None):
    p = doc.add_paragraph(style=f"Heading {niveau}")
    ecrire(p, texte, etat)
    return p


def para(segments, etat=None):
    p = doc.add_paragraph()
    ecrire(p, segments, etat)
    return p


ENTETE = ["N°", "Variable", "Question", "Type et modalités", "Condition d'affichage (E)", "Validation (V)"]
LARG = [Cm(1.2), Cm(3.2), Cm(8.3), Cm(6.0), Cm(3.6), Cm(3.8)]


def tableau(lignes, entete=ENTETE, larg=LARG, etat_entete=None):
    t = doc.add_table(rows=1, cols=len(entete))
    t.style = "Table Grid"
    t.autofit = False
    for i, h in enumerate(entete):
        c = t.rows[0].cells[i]
        c.width = larg[i]
        ecrire(c.paragraphs[0], h, etat_entete, gras=True, taille=9)
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:fill"), "D9E2F3")
        c._tc.get_or_add_tcPr().append(shd)
    if etat_entete:
        t.rows[0]._tr.get_or_add_trPr().append(marque("w:ins" if etat_entete == "ins" else "w:del"))
    for lig in lignes:
        etat = None
        if isinstance(lig, tuple):
            etat, lig = lig
        r = t.add_row()
        for i, seg in enumerate(lig):
            r.cells[i].width = larg[i]
            ecrire(r.cells[i].paragraphs[0], seg, etat, taille=9)
        if etat:
            r._tr.get_or_add_trPr().append(marque("w:ins" if etat == "ins" else "w:del"))
    doc.add_paragraph()
    return t


I, D = "+", "-"
ON = "SINGLE-SELECT : 1 Oui ; 2 Non"
TXT, NUM, HEURE = "TEXT", "NUMERIC: INTEGER", "DATE: CURRENT TIME"
A11 = "SINGLE-SELECT : 1 Oui ; 2 Non ; 3 N'a pas besoin pour son fonctionnement"
UNITE = "SINGLE-SELECT : 1 Gramme ; 2 Kilogramme ; 3 Tonne ; 4 Litre ; 5 Charretée ; 9 Autre à préciser"
MOIS = [(D, "du \"mois dernier\""), (I, "de « %mois_reference% »")]

# ---------------------------------------------------------------- en-tête
doc.add_paragraph(style="Title").add_run("Section Complémentaire ENE-UPI : version ajustée à la matrice des indicateurs")
para("Questionnaire de rappel des unités enquêtées avec les versions 1 et 2 du questionnaire ENE-UPI 2026. "
     "Cellule d'Analyses Économiques, ANStat, 21 décembre 2026.")

titre("Principe")
para("Le rappel ne collecte que ce qui manque pour calculer les indicateurs de la dernière matrice transmise "
     "(Matrice_Indicateurs_UPI.xlsx, feuille « Indicateurs informel »). Dans les entretiens des versions 1 et 2, "
     "deux informations manquent pour la valeur ajoutée :")
doc.add_paragraph("les achats de marchandises du commerce : la périodicité, le nombre de périodes et la quantité "
                  "(D2b, D2c, D2d) ne s'affichaient pas, donc le montant des achats ne peut pas être calculé. "
                  "97 UPI sont concernées ;", style="List Bullet")
doc.add_paragraph("le montant des intrants agricoles achetés (D1A8_montant), question absente de ces versions. "
                  "19 UPI sont concernées.", style="List Bullet")
para("Aucune UPI n'est dans les deux cas : le rappel porte sur 116 UPI (export du 20 décembre 2026, 312 entretiens "
     "administrés). Les sections A (A11a à A11e) et B (B19, B20) du questionnaire actuel ne servent aucun indicateur "
     "de la matrice ; la section A, posée sans filtre, obligerait à rappeler les 312 UPI. L'accès à l'électricité "
     "reste mesuré comme au pilote, par la charge d'électricité déclarée (D3).")

titre("Comment lire ce document")
para("Le texte de départ est celui du questionnaire dans Designer le 21 décembre 2026 (dernière modification le "
     "20 décembre à 22 h 48). Les ajustements proposés sont en suivi des modifications : ce qui est ajouté apparaît "
     "comme insertion, ce qui est retiré comme suppression. Chaque ajustement porte un numéro (colonne « N° ») qui "
     "renvoie au tableau ci-dessous. Ce document ne modifie pas le questionnaire : les ajustements acceptés sont à "
     "reporter dans Designer.")

titre("Les neuf ajustements")
tableau([
    ["C1", "Retirer la section A (A11a à A11e).",
     "Aucun indicateur de la matrice n'utilise ces questions. Elles sont posées à toutes les UPI, ce qui porterait "
     "le rappel de 116 à 312 UPI."],
    ["C2", "Retirer la section B (B19, B20).",
     "La matrice n'a pas d'indicateur sur les primo-demandeurs. B19 a déjà été collectée à l'entretien d'origine."],
    ["C3", "Ajouter en couverture la clé de l'entretien d'origine (cle_entretien).",
     "cle_UPI est la clé du ménage : plusieurs UPI d'un même ménage la partagent. Sans la clé de l'entretien, "
     "les réponses du rappel ne peuvent pas être rattachées de façon sûre à la bonne UPI."],
    ["C4", "Filtrer chaque bloc de la section D sur Activites : intrants agricoles si Activites vaut 1, "
           "produits du commerce si Activites vaut 7.",
     "Aujourd'hui la section s'ouvre pour 1, 7 ou 99, mais les deux blocs s'affichent ensemble : un commerçant se "
     "voit poser les intrants agricoles, et un « Non » ne distingue pas « pas concerné » de « n'a rien acheté ». "
     "Le code 99 est laissé comme aujourd'hui : il ouvre les deux blocs."],
    ["C5", "Ajouter en couverture le mois de référence (mois_reference) et l'afficher à la place de « mois dernier ».",
     "L'entretien d'origine porte sur un mois précis, celui des ventes déclarées (novembre 2026 pour les entretiens "
     "de décembre). Si le rappel a lieu en janvier, « mois dernier » désigne décembre et les achats ne correspondent "
     "plus aux ventes. La période des questions n'est pas changée, elle est seulement nommée."],
    ["C6", "Ajouter une section « Résultat du rappel » avant les questions.",
     "Sans elle, un questionnaire vide est ambigu : répondant injoignable, refus, ou rien à déclarer."],
    ["C7", "Poser D1A8_montant seulement si l'intrant a été acheté (D1A7==1).",
     "La question s'affiche aussi pour un intrant non acheté. La même condition a été mise dans la version 11 du "
     "questionnaire principal."],
    ["C8", "Passer contact_rep2 en texte.",
     "Le second contact du répondant est un numéro de téléphone ; il est aujourd'hui défini comme un choix parmi "
     "les douze mois et ne peut donc pas recevoir le numéro préchargé."],
    ["C9", "Retirer les questions déjà collectées à l'entretien d'origine.",
     "Quantités utilisées, lieu d'acquisition et dons d'intrants (D1A2 à D1A6), financement et origine des "
     "marchandises (D2g à D2i) sont déjà dans les données et ne servent pas au rattrapage. Les retirer raccourcit "
     "l'appel. Cet ajustement est facultatif."],
], entete=["N°", "Ajustement", "Motif"], larg=[Cm(1.2), Cm(9.5), Cm(15.4)])

titre("Préchargement")
para("Trois champs de couverture sont à remplir à la création des affectations, à partir de la liste des 116 UPI à "
     "rappeler : cle_entretien (C3), mois_reference (C5) et Activites (1 pour les 19 UPI agricoles, 7 pour les "
     "97 UPI du commerce). Le fichier de préchargement sera produit dès que les noms des champs seront fixés "
     "dans Designer.")

# ---------------------------------------------------------------- couverture
titre("COVER")
couv = [
    ("ins", ["C3", "cle_entretien", "Clé de l'entretien d'origine (ex. : 27-50-94-31)", TXT, "", ""]),
    ["", "cle_UPI", "Clé d'identification des UPI", TXT, "", ""],
    ["", "source_UPI", "Source de l'UPI", TXT, "", ""],
    ["", "V1district", "R1a. District", TXT, "", ""],
    ["", "V1Dr", "Direction régionale", TXT, "", ""],
    ["", "V1region", "R1b. Region", TXT, "", ""],
    ["", "V1departement", "R1c. Département", TXT, "", ""],
    ["", "V1sous_prefecture", "R1d. Sous préfecture /commune", TXT, "", ""],
    ["", "V1localite", "R1e. Localité/Village", TXT, "", ""],
    ["", "V1milieu", "R1f. milieu", TXT, "", ""],
    ["", "V1campement", "R1fa. Quartier/Campement", TXT, "", ""],
    ["", "V1zd", "R1g. N° ZD", TXT, "", ""],
    ["", "V1segment", "R1i. N° segment", TXT, "", ""],
    ["", "V1numero_porte", "R1j. Numéro sur la porte de l'enquêté", TXT, "", ""],
    ["", "nom_cupi", "Nom du chef de l'UPI", TXT, "", ""],
    ["", "contact_cupi1", "Premier Contact du Chef de l'UPI", TXT, "", ""],
    ["", "contact_cm2", "Deuxième contact du chef de ménage du responsable de l'UPI", TXT, "", ""],
    ["", "nom_rep", "Nom du repondant de l'UPI", TXT, "", ""],
    ["", "contact_rep1", "Contact-1 du repondant de l'UPI", TXT, "", ""],
    ["C8", "contact_rep2", "Contact-2 du repondant de l'UPI",
     [(D, "SINGLE-SELECT : 1 Janvier … 12 Décembre"), (I, TXT)], "", ""],
    ["", "activites_upi", "Activité de l'UPI", TXT, "", ""],
    ["", "produits_upi", "Produits de l'UPI", TXT, "", ""],
    ["", "emplacement_upi", "Emplacement de l'UPI", TXT, "", ""],
    ["C4", "Activites", ["Activites", (I, " (1 : UPI agricole, bloc intrants ; 7 : UPI du commerce, bloc marchandises)")],
     NUM, "", ""],
    ["", "A1", "A1. Description de l'activité", TXT, "", ""],
    ("ins", ["C5", "mois_reference", "Mois de référence de l'entretien d'origine (ex. : novembre 2026)", TXT, "", ""]),
]
tableau(couv)

# ---------------------------------------------------------------- résultat du rappel
titre("RÉSULTAT DU RAPPEL", etat="ins")
tableau([
    ("ins", ["C6", "RAT_debut", "Date et heure du rappel", HEURE, "", ""]),
    ("ins", ["C6", "RAT1", "Résultat du rappel",
             "SINGLE-SELECT : 1 Répondant joint, questions posées ; 2 Injoignable après plusieurs tentatives ; "
             "3 Refus de répondre ; 4 Numéro erroné ou hors service ; 9 Autre (à préciser)", "", ""]),
    ("ins", ["C6", "RAT1_AUT", "Préciser l'autre résultat", TXT, "RAT1==9", ""]),
    ("ins", ["C6", "RAT2", "Nom et prénoms de la personne qui a répondu (en majuscule)", TXT, "RAT1==1", ""]),
], etat_entete="ins")

# ---------------------------------------------------------------- section A
titre("SECTION A : CARACTÉRISTIQUES DE L'UNITÉ DE PRODUCTION INFORMELLE", etat="del")
tableau([
    ("del", ["C1", "A11a", "A11a. L'UPI dispose t-elle ou a t-elle accès à l'électricité pour son fonctionnement ?", A11, "", ""]),
    ("del", ["C1", "A11b", "A11b. L'UPI dispose t-elle ou a t-elle accès à l'eau potable pour son fonctionnement ?", A11, "", ""]),
    ("del", ["C1", "A11c", "A11c. L'UPI dispose t-elle ou a t-elle accès WC/Latrines pour son fonctionnement ?", A11, "", ""]),
    ("del", ["C1", "A11d", "A11d. L'UPI dispose t-elle ou a t-elle accès à un système d'évacuation d'eaux usées pour son fonctionnement ?", A11, "", ""]),
    ("del", ["C1", "A11e", "A11e. L'UPI dispose t-elle ou a t-elle accès à un système d'évacuation de déchets pour son fonctionnement ?", A11, "", ""]),
], etat_entete="del")

# ---------------------------------------------------------------- section B
titre("SECTION B : CARACTÉRISTIQUES DE LA MAIN D'ŒUVRE", etat="del")
tableau([
    ("del", ["C2", "B19", "B19. Combien des personnes avez-vous recruté au total au cours des 12 derniers mois ?",
             NUM, "", "self>=0 : La valeur doit être positive ou nulle"]),
    ("del", ["C2", "B20", "B20. Parmi les personnes que vous avez recrutées, combien étaient à la recherche d'un "
             "emploi pour la première fois ?", NUM, "B19>0",
             "self>=0 && self<=B19 : Le nombre de primo-demandeurs doit être compris entre zéro et le nombre de "
             "personnes recrutées"]),
], etat_entete="del")

# ---------------------------------------------------------------- section D
titre("SECTION D : DÉPENSES ET CHARGES")
para(["Condition d'affichage de la section : ", (I, "RAT1==1 && ("), "Activites==1 || Activites==7 || Activites==99",
      (I, ")"), (I, "   (C6)")])
tableau([["", "HHD_debut", "HHD_debut. Date et heure de début", HEURE, "", ""]])

titre("Intrants des activités agricoles", 2)
para(["Condition d'affichage de la sous-section : HHD_debut!=null", (I, " && (Activites==1 || Activites==99)   (C4)")])
tableau([
    ["", "D1A", "D1A. Pour les cultures pratiquées au cours des « 12 derniers mois », avez-vous dépensé pour "
     "l'acquisition des intrants ?", ON, "", ""],
    ["C5", "D1A1", ["D1A1. Quels sont les types d'intrants utilisés au cours "] + MOIS + [" ?"],
     "MULTI-SELECT : 1 Engrais organiques - déchets d'animaux ; 2 Engrais organiques - Ordures ménagères ; "
     "3 Engrais inorganiques - Urée ; 4 Engrais inorganiques - Phosphates ; 5 Engrais inorganiques - NPK/Formule "
     "unique ; 6 DAP et autres engrais inorganiques ; 7 Produits phytosanitaires - Pesticides ; 8 Produits "
     "phytosanitaires - Herbicides ; 9 Produits phytosanitaires - Fongicides ; 10 Autres produits phytosanitaires ; "
     "11 Semences ; 99 Autres intrants", "D1A==1", ""],
    ["", "D1A1x", "D1A1x. Préciser les autres intrants", TXT, "D1A1.Contains(99)", ""],
])
para("Roster : Intrants des activités agricoles - %rostertitle% (Intrant_agricole), généré par D1A1")
tableau([
    ("del", ["C9", "D1A2_quantite", "D1A2. Quelle est la quantité totale de %rostertitle% utilisée durant les "
             "« 12 derniers mois » ?", NUM, "", ""]),
    ("del", ["C9", "D1A2_unite", "D1A2_unite. Préciser l'unité",
             "SINGLE-SELECT : 1 Gramme ; 2 Kilogramme ; 3 Tonne ; 4 Litre ; 5 Charretée ; 9 Autre", "D1A2_quantite!=null", ""]),
    ("del", ["C9", "D1A2x", "D1A2x Préciser l'autre unité", TXT, "D1A2_unite==9", ""]),
    ("del", ["C9", "D1A3", "D1A3. Où avez-vous principalement acquis « %rostertitle% » ?",
             "SINGLE-SELECT : 1 Coopérative ; 2 Marché/Boutique ; 3 Autoproduction ; 4 Autre paysan ou ménage ; "
             "5 Animaux dans le champ ; 6 Structure Etatique ; 7 Banque céréalière ; 8 Ramassage ; 9 Autre (à préciser)", "", ""]),
    ("del", ["C9", "D1A4", "D1A4. Avez-vous obtenu des « %rostertitle% » sous forme de cadeau ou de don ?", ON, "", ""]),
    ("del", ["C9", "D1A5", "D1A5. Auprès de qui avez-vous principalement obtenu de cadeau/don ?",
             "SINGLE-SELECT : 1 Autre ménage ; 2 Etat ; 3 ONG ; 4 Association /Groupement de village ; 9 Autre à préciser",
             "D1A4==1", ""]),
    ("del", ["C9", "D1A6_quantite", "D1A6_quantite. Quelle est la quantité en « %rostertitle% » reçue sous forme "
             "de cadeau ou de don ?", NUM, "D1A4==1", ""]),
    ("del", ["C9", "D1A6_unite", "D1A6_unite. Préciser l'unité", UNITE, "D1A6_quantite!=null", ""]),
    ("del", ["C9", "D1A6x", "D1A6x Préciser l'autre unité", TXT, "D1A6_unite==9", ""]),
    ["", "D1A7", "D1A7. Avez-vous acheté des « %rostertitle% » ?", ON, "", ""],
    ["", "D1A8_quantite", "D1A8_quantite. Quelle est la quantité totale de %rostertitle% achetée ?", NUM, "D1A7==1", ""],
    ["C7", "D1A8_montant", "D1A8_montant. Quelle est le montant totale de %rostertitle% achetées ? (montant en FCFA)",
     NUM + " ; valeur spéciale 8888 NE SAIT PAS", [(I, "D1A7==1")], ""],
    ["", "D1A8_unite", "D1A8_unite. Préciser l'unité", UNITE, "D1A8_quantite!=null", ""],
    ["", "D1A8x", "D1A8x Préciser l'autre unité", TXT, "D1A8_unite==9", ""],
])

titre("Produits du commerce", 2)
para(["Condition d'affichage de la sous-section : HHD_debut!=null", (I, " && (Activites==7 || Activites==99)   (C4)")])
tableau([
    ["", "D2A", "D2A. Dans le cadre de votre activité de vente sans transformation au cours des « 12 derniers mois », "
     "avez-vous dépensé pour vous procurer des produits ?", ON, "", ""],
    ["C5", "D2A_liste", ["D2A_liste. Quels sont les produits que vous avez achetés au cours "] + MOIS + [" ?"],
     "LIST", "D2A==1", ""],
])
para("Roster : Produits du Commerce - %rostertitle% (Dep_produits_commerce), généré par D2A_liste")
tableau([
    ["", "D2b", "D2b. Périodicité", "SINGLE-SELECT : 1 Jour ; 2 Semaine ; 3 Quinzaine ; 4 Mois", "", ""],
    ["C5", "D2c", ["D2c. Pendant combien de « %D2b% » durant ", (D, "le dernier mois"), (I, "« %mois_reference% »")],
     NUM, "", ["self>=1 && self <=30 : La valeur doit être comprise entre 1 et 30, puisqu'on s'interesse au ",
               (D, "dernier mois"), (I, "mois de référence"), "."]],
    ["", "D2d", "D2d. Combien de « %rostertitle% »%rostertitle% par « %D2b% » ?", NUM, "", ""],
    ["", "D2d_unite", "D2d_unite. Précisez l'unité",
     "SINGLE-SELECT : 1 Tonne ; 2 Kilogramme ; 3 Litre ; 4 Sac (à préciser) ; … ; 29 Casier ; 99 Autre (à préciser) "
     "(liste de 30 unités, inchangée)", "", ""],
    ["", "D2e", "D2e. Prix unitaire (FCFA)", NUM, "", ""],
    ["", "D2f", "Variable calculée : D2c*D2d*D2e", "VARIABLE: LONG", "", ""],
    ("del", ["C9", "D2g", "D2g. Financement",
             "MULTI-SELECT : 1 Fonds propres de l'UPI ; 2 Epargne ; 3 Don ; 4 Crédits fournisseurs ; 5 Emprunt bancaire ; "
             "6 Emprunt auprès des institutions de microfinances ; 7 Emprunt auprès des amis, famille, etc ; 8 Autre", "", ""]),
    ("del", ["C9", "D2g_AUT", "D2g_AUT. Préciser l'autre source de financement", TXT, "D2g.Contains(8)", ""]),
    ("del", ["C9", "D2h", "D2h. Origine (indiquer l'origine du produit)",
             "SINGLE-SELECT : 1 Secteur public ; 2 Entreprise commerciale ; 3 Entreprise non commerciale ; "
             "4 Ménage / Particulier ; 5 Importation directe ; 6 UPI elle-même ; 9 Autre à préciser", "", ""]),
    ("del", ["C9", "D2h_AUT", "D2h_AUT. Préciser l'autre", TXT, "D2h==9", ""]),
    ("del", ["C9", "D2i", "D2i. si importé, préciser le pays",
             "SINGLE-SELECT : 1 Etat membre de l'UEMOA ; 2 Etat africain hors UEMOA membre de la CEDEAO ; "
             "3 Etat africain hors UEMOA non-membre de la CEDEAO ; 4 Europe ; 5 Asie ; 6 Amérique du Nord ; "
             "7 Amérique du Sud ; 8 Autre (à préciser) ; 88 Ne sait pas", "D2h==5", ""]),
    ("del", ["C9", "D2i_AUT", "D2i_AUT. Préciser l'autre", TXT, "D2i==8", ""]),
])
tableau([["", "HHD_fin", "HHD_fin. Date et heure de fin", HEURE, "", ""]])

doc.core_properties.author = "Cellule d'Analyses Économiques, ANStat"
doc.core_properties.title = "Section Complémentaire ENE-UPI, version ajustée à la matrice des indicateurs"
doc.save(sys.argv[1])
print("écrit :", sys.argv[1])
