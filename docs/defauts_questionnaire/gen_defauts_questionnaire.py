"""Génère la note Word des défauts du questionnaire CAPI de l'ENE-UPI (version 8).

Les constats ont été établis sur l'export Survey Solutions du 18/12/2026 (49 entretiens, dont 37
questionnaires administrés). Les libellés des questions sont relus dans le questionnaire de l'export
(Questionnaire/content.zip) : ils restent exacts si le questionnaire change, mais les constats et les
chiffres sont ceux du 18/12/2026 et doivent être revus à la main pour un autre export.

    python docs/defauts_questionnaire/gen_defauts_questionnaire.py [--sortie <fichier.docx>]
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

RACINE = Path(__file__).resolve().parents[2]
EXPORT = "ENE_UPI_2026_1_STATA_All_20261218T2123Z"
BLEU = RGBColor(0x1F, 0x38, 0x64)

# (titre du groupe, phrase d'introduction)
GROUPES = {
    "A": ("Défauts qui font perdre ou faussent des données", "Ces défauts empêchent de collecter une information, ou la recueillent "
          "auprès des mauvaises personnes. Ils sont à corriger en priorité : chaque jour de collecte ajoute des entretiens incomplets."),
    "B": ("Conditions et contrôles mal écrits", "Ces défauts ne font pas perdre de données, mais affichent des messages d'erreur à tort, "
          "laissent passer des incohérences ou posent une question inutile."),
    "C": ("Libellés, types de réponse et modalités", "Ces défauts rendent une question ambiguë pour l'agent ou compliquent l'exploitation."),
    "D": ("Préchargement des affectations", "Ces défauts ne viennent pas du questionnaire lui-même mais du fichier préchargé dans les "
          "tablettes (page de couverture). Ils se corrigent en régénérant le fichier d'affectation."),
}

DEFAUTS = [
    # ------------------------------------------------------------------ A
    dict(g="A", gravite="Élevée", titre="Les primes et avantages versés aux employés ne sont jamais demandés",
         questions=["B11", "B18", "B18a", "B18b", "B18c", "B18d", "B18e", "B18f"],
         constat="La question B18 ne s'affiche que si B11 = 1, c'est-à-dire si l'UPI a bénéficié de l'entraide villageoise pour une "
                 "activité agricole. Or B18 porte sur les primes et avantages versés aux employés, sans rapport avec l'entraide. Les "
                 "montants B18a à B18f dépendent de B18 et ne s'affichent donc pas non plus.",
         consequence="Aucune des 37 UPI enquêtées n'a déclaré d'entraide : B18 et B18a à B18f sont vides pour les 37. Les primes, congés "
                     "payés, partages de bénéfices et avantages en nature, qui entrent dans la rémunération du travail, ne sont pas collectés.",
         correction="Remplacer la condition de B18 (B11==1) par la condition déjà utilisée pour les montants : B1!=null (au moins une "
                    "personne listée dans la main-d'œuvre)."),
    dict(g="A", gravite="Élevée", titre="Le nombre de primo-demandeurs recrutés n'est jamais demandé",
         questions=["B19", "B20", "B12"],
         constat="B20 s'affiche si B12>0 et B19!=0. B12 est le nombre de personnes venues en entraide villageoise ; il n'a aucun lien "
                 "avec les recrutements. Le contrôle de B20 compare lui aussi la réponse à B12 (« compris entre zéro et le nombre de "
                 "personnes recrutées ») au lieu de B19.",
         consequence="4 UPI ont recruté au cours des 12 derniers mois (B19>0) et aucune n'a été interrogée sur B20.",
         correction="Condition d'affichage de B20 : B19>0. Contrôle de B20 : self>=0 && self<=B19."),
    dict(g="A", gravite="Élevée", titre="Le montant des ventes d'un produit n'est pas calculé quand la fréquence est le mois",
         questions=["C5b", "C5c", "C5d", "C5e", "C5f"],
         constat="C5c (nombre de périodes dans le mois) ne s'affiche que si C5b<4, donc pas quand la fréquence de vente est « Mois ». "
                 "La variable calculée C5f = C5c × C5d × C5e est alors vide, puisque l'un de ses facteurs est vide. Dans les tableaux "
                 "équivalents de la transformation (C4c) et des services (C6c), le nombre de périodes est demandé dans tous les cas.",
         consequence="2 produits sur 37 (dans 2 UPI) ont une fréquence mensuelle et un montant C5f vide. Le chiffre d'affaires du commerce "
                     "de ces UPI est sous-estimé d'autant.",
         correction="Calculer C5f = (C5b==4 ? 1 : C5c) × C5d × C5e, ou poser C5c dans tous les cas comme pour C4c et C6c."),
    dict(g="A", gravite="Élevée", titre="La vente des résidus de culture n'est jamais demandée",
         questions=["C1A", "C1A21", "C1A22"],
         constat="C1A21 s'affiche si C1A = 1. Or C1A est désactivée dans cette version du questionnaire (condition 1==2) : elle n'est "
                 "jamais posée, donc jamais égale à 1. C1A22 dépend de C1A21.",
         consequence="Les 4 cultures décrites (2 UPI agricoles) n'ont ni C1A21 ni C1A22. Le revenu tiré des résidus n'est pas collecté. "
                     "L'effet grandira avec la collecte des UPI agricoles.",
         correction="Remplacer la condition de C1A21 (C1A==1) par C1A11==1 (la culture a été récoltée au cours des 12 derniers mois)."),
    dict(g="A", gravite="Élevée", titre="La cotisation au RSTI est demandée à ceux qui ne le connaissent pas",
         questions=["I5a", "I5b", "I5c"],
         constat="I5c n'a aucune condition d'affichage : elle est posée à tous, y compris aux chefs d'UPI qui ne connaissent pas le RSTI "
                 "(I5a = Non) ou n'y sont pas inscrits (I5b = Non).",
         consequence="35 des 37 chefs d'UPI ne connaissent pas le RSTI ; 34 d'entre eux ont pourtant une réponse en I5c : 22 « Ne veut pas "
                     "dire » (999999), 11 zéros, 1 montant de 500 FCFA. Ces réponses n'ont pas de sens et gonflent le taux de refus. "
                     "Un agent l'a signalé en commentaire.",
         correction="Condition d'affichage de I5c : I5b==1 (inscrit au RSTI)."),
    dict(g="A", gravite="Élevée", titre="Les questions sur l'embauche d'un travailleur étranger visent la mauvaise modalité",
         questions=["J1", "J2", "J3"],
         constat="Dans J1, la modalité 1 est « un travailleur étranger » et la modalité 2 « un travailleur né hors Côte d'Ivoire ». "
                 "J2 (pourquoi pas de travailleur étranger) s'affiche si la modalité 2 n'est pas cochée, et J3 (pourquoi un travailleur "
                 "étranger) si la modalité 2 est cochée. Les deux questions parlent du travailleur étranger mais testent la modalité "
                 "« né hors Côte d'Ivoire ».",
         consequence="L'UPI qui a embauché un travailleur étranger (modalité 1) s'est vu demander pourquoi elle n'en avait pas embauché "
                     "(J2), et celle qui a embauché un travailleur né hors Côte d'Ivoire s'est vu demander J3.",
         correction="J2 : !J1.Contains(1) ; J3 : J1.Contains(1). Si les deux populations intéressent l'enquête, dédoubler les questions."),
    dict(g="A", gravite="Élevée", titre="« Aucune charge » ouvre une ligne de charge à renseigner",
         questions=["D3", "D3b_1", "D3f_1"],
         constat="Le tableau des charges fixes ouvre une ligne par modalité cochée en D3, y compris pour la modalité 19 « Aucune charge ». "
                 "L'agent doit alors saisir une périodicité et une valeur pour une charge qui n'existe pas. Aucun contrôle n'interdit par "
                 "ailleurs de cocher « Aucune charge » avec une autre charge.",
         consequence="5 UPI ont coché « Aucune charge » et ont une ligne correspondante : 3 avec une valeur de 0, 2 avec un montant "
                     "(2 000 et 5 000 FCFA), ce qui est contradictoire. Deux agents ont écrit « AUCUNE » dans le champ de précision.",
         correction="Exclure la modalité 19 du déclenchement du tableau (condition d'affichage du tableau ou filtre sur les lignes), et "
                    "ajouter le contrôle !(self.Contains(19) && self.Count()>1) sur D3."),
    dict(g="A", gravite="Moyenne", titre="Le second numéro de rappel est demandé à ceux qui n'en ont pas",
         questions=["DI2A_2", "DI2B"],
         constat="DI2B s'affiche si DI2A_2 = 2, c'est-à-dire quand l'enquêté répond Non à « Avez-vous un second contact ? ». "
                 "La condition est inversée.",
         consequence="Les 13 enquêtés sans second contact ont été interrogés sur ce second contact ; les 21 qui en ont un ne l'ont pas été. "
                     "Le second numéro, utile aux contre-enquêtes, n'est collecté pour personne.",
         correction="Condition d'affichage de DI2B : DI2A_2==1 && DI1==1."),
    dict(g="A", gravite="Moyenne", titre="« Ne sait pas » est refusé pour l'année de prise de direction",
         questions=["A6a1", "A6b", "A6b1", "A5a1"],
         constat="A6a1 propose le code 8888 « Ne sait pas », mais son contrôle n'accepte que les années 1900 à 2027 : saisir 8888 déclenche "
                 "une erreur. A6b et A6b1, qui recueillent la durée quand l'année est inconnue, ne s'affichent que si A6a1 = 8888. Pour "
                 "l'année de création (A5a1), le contrôle accepte bien 8888. Le message d'erreur de A6a1 parle de 2026 alors que la borne est 2027.",
         consequence="Aucun 8888 en A6a1 et aucune réponse en A6b sur 37 UPI, alors que 16 chefs d'UPI ne connaissent pas le mois de leur "
                     "prise de direction : certaines années ont probablement été estimées pour faire disparaître l'erreur.",
         correction="Contrôle de A6a1 : self.InRange(1900,2026) || self==8888, avec un message cohérent."),
    # ------------------------------------------------------------------ B
    dict(g="B", gravite="Moyenne", titre="Le contrôle sur l'origine des prêts signale tous ceux qui ne citent pas la banque",
         questions=["E1a", "E2a"],
         constat="Le contrôle de E2a est écrit !(E1a==3 || E1a==4) && E2a.Contains(5). Il n'est satisfait que si la banque est cochée. "
                 "Toute réponse sans la banque est donc signalée en erreur, alors que le message vise le cas inverse : une banque ou une "
                 "microfinance citée par quelqu'un qui dit n'avoir rien reçu ou jamais demandé. La microfinance (modalité 6) n'est pas testée.",
         consequence="1 entretien porte cette erreur dans Survey Solutions alors que sa réponse (prêt de la famille) est correcte.",
         correction="Contrôle de E2a : !((E1a==3 || E1a==4) && self.ContainsAny(5,6))."),
    dict(g="B", gravite="Moyenne", titre="Les précisions « Autre » de la section I ne s'affichent jamais",
         questions=["I6c", "I6c_AUT", "I6d", "I6d_AUT"],
         constat="Dans I6c, « Autre (préciser) » porte le code 8, mais I6c_AUT s'affiche si I6c = 9, code qui n'existe pas. Dans I6d, "
                 "« Autre à préciser » porte le code 9, mais I6d_AUT s'affiche si le code 8 est coché, code qui n'existe pas.",
         consequence="1 chef d'UPI a coché « Autre » en I6d sans pouvoir préciser.",
         correction="I6c_AUT : I6c==8 ; I6d_AUT : I6d.Contains(9). Mieux : donner le même code à « Autre » dans les deux questions."),
    dict(g="B", gravite="Moyenne", titre="Les précisions sur la parcelle sont demandées à tous",
         questions=["C1A4", "C1A4x", "C1A5", "C1A5x", "C1A6", "C1A6x"],
         constat="C1A4x, C1A5x et C1A6x n'ont pas de condition d'affichage. Elles sont posées pour chaque parcelle, que la modalité "
                 "« Autre à préciser » (code 9) soit choisie ou non.",
         consequence="Sur les 3 parcelles décrites, aucune n'a de réponse « Autre », et les trois champs sont pourtant remplis "
                     "(« MARIGOT », « AUCUN »…). Ces textes devront être écartés à l'apurement.",
         correction="Conditions : C1A4==9, C1A5==9 et C1A6==9."),
    dict(g="B", gravite="Moyenne", titre="La motivation principale peut être choisie hors des motivations cochées",
         questions=["H11a", "H11b"],
         constat="H11b reprend toute la liste de H11a, sans la limiter aux modalités cochées en H11a.",
         consequence="7 des 37 chefs d'UPI ont une motivation principale qu'ils n'ont pas citée en H11a.",
         correction="Filtrer les modalités de H11b sur les réponses de H11a (question liée), ou ajouter le contrôle H11a.Contains(self)."),
    dict(g="B", gravite="Moyenne", titre="Le résultat de l'entretien n'est pas contrôlé par le parcours suivi",
         questions=["UPI_2", "R5", "K1"],
         constat="K1 est saisi librement par l'agent. Rien ne le rapproche des réponses qui ont déterminé le parcours : l'UPI existe-t-elle "
                 "encore (UPI_2), le répondant accepte-t-il (R5).",
         consequence="5 entretiens d'UPI qui n'existent plus sont codés « Entièrement rempli » ; 1 refus est codé « L'UPI n'existe plus ».",
         correction="Ajouter des contrôles sur K1 : codes 1 et 2 réservés aux entretiens administrés (permission==1), code 8 si R5==2, "
                    "codes 6 ou 9 si UPI_2==2."),
    dict(g="B", gravite="Moyenne", titre="Les raisons de l'insatisfaction ne sont demandées qu'à une partie des insatisfaits",
         questions=["E5d1", "E5d2"],
         constat="E5d2 s'affiche si E5d1 = 3 (« c'était autre chose »). La modalité 4 (« cela ne répond pas à mes besoins »), qui est la "
                 "réponse la plus insatisfaite, n'ouvre pas la question.",
         consequence="Pas encore de cas dans les données (aucune UPI n'a sollicité de service).",
         correction="Condition de E5d2 : E5d1.InList(3,4)."),
    dict(g="B", gravite="Faible", titre="Aucune borne haute sur les effectifs et les nombres de périodes",
         questions=["A8a", "C4c", "C5c", "C6c", "D2c", "D1c_1", "D3c"],
         constat="A8a n'a qu'une borne basse (au moins 1). Les nombres de périodes ne sont pas rapprochés de la fréquence choisie : rien "
                 "n'empêche de saisir 1 500 jours de vente dans un mois.",
         consequence="1 UPI avec 100 000 personnes au démarrage ; 4 lignes avec un nombre de périodes impossible (1 500 et 20 « jours » ou "
                     "« semaines » dans un mois, par exemple). Ces valeurs faussent les montants calculés.",
         correction="Avertissement sur A8a au-delà de 50 personnes ; contrôle du nombre de périodes selon la fréquence (31 jours, "
                    "5 semaines, 2 quinzaines, 1 mois sur un mois ; le triple sur trois mois)."),
    dict(g="B", gravite="Faible", titre="L'année de naissance des employés exclut les jeunes de 15 ans",
         questions=["B3bA", "B3a"],
         constat="Le contrôle de B3bA accepte les années 1925 à 2010. Celui de l'âge déclaré (B3a) accepte 15 à 100 ans. Une personne née "
                 "en 2011 a 15 ans en 2026 : son âge est accepté mais pas son année de naissance. Les enfants de moins de 15 ans qui "
                 "travaillent dans l'UPI ne peuvent pas être enregistrés du tout.",
         consequence="Pas de cas bloquant observé (année la plus récente : 2008), mais le travail des enfants dans les UPI n'est pas mesurable.",
         correction="Aligner les deux contrôles (année jusqu'à 2011) et décider si les moins de 15 ans doivent être listés."),
    # ------------------------------------------------------------------ C
    dict(g="C", gravite="Élevée", titre="La consigne ne dit pas si le chef d'UPI doit être listé dans la main-d'œuvre",
         questions=["A8b", "B1", "B4"],
         constat="A8b compte les personnes qui travaillent dans l'UPI « y compris vous-même ». B1 demande le nom « de(s) employé(s) », "
                 "sans préciser si le chef doit y figurer, alors que B4 prévoit la modalité « Chef de l'unité de production ».",
         consequence="Sur 37 UPI, 7 n'ont aucun chef parmi les personnes listées et 7 ont un nombre de personnes listées différent de A8b. "
                     "Les agents n'appliquent pas la même règle, ce qui rend l'effectif et la masse salariale non comparables.",
         correction="Reformuler B1 (« toutes les personnes qui travaillent dans l'UPI, vous compris ») et ajouter un contrôle : nombre de "
                    "noms en B1 égal à A8b, et une seule personne avec B4 = 1."),
    dict(g="C", gravite="Moyenne", titre="Le système comptable est à choix unique alors que la consigne annonce plusieurs réponses",
         questions=["A4a0_7"],
         constat="La consigne de A4a0_7 indique « Plusieurs réponses possibles », mais la question n'accepte qu'une réponse. Dans l'ENE-M, "
                 "la question équivalente (EP24) est à choix multiple, et c'est elle qui sert à la règle de formalité.",
         consequence="La formalité de l'unité se décide en partie sur cette question (comptabilité OHADA ou harmonisée). 2 UPI sont classées "
                     "formelles sur cette base ; la comparaison avec l'ENE-M n'est pas faite sur la même question.",
         correction="Passer A4a0_7 en choix multiple avec 5 et 9998 exclusives, comme EP24, ou corriger la consigne."),
    dict(g="C", gravite="Moyenne", titre="Des montants et des effectifs sont saisis en texte",
         questions=["C1A19", "C1B14", "C1B19", "C1C4_montant", "C1E3", "C1E7"],
         constat="Ces questions recueillent un montant, un nombre de têtes ou un nombre de jours, mais elles sont de type texte. Aucun "
                 "contrôle numérique n'est possible et l'agent peut saisir des lettres ou des espaces. C1C4_montant porte de plus le même "
                 "libellé que C1C4_nombre (un nombre d'alevins) alors qu'elle devrait demander le montant de la vente.",
         consequence="Les 4 montants de vente de cultures sont des chaînes de caractères, à convertir à l'apurement ; les saisies non "
                     "numériques seront perdues.",
         correction="Passer ces questions en numérique entier et corriger le libellé de C1C4_montant."),
    dict(g="C", gravite="Moyenne", titre="Une unité est demandée pour un montant, et une unité de temps pour un montant mensuel",
         questions=["C1C10_quantite", "C1C10_unite", "I4", "I4_period", "A5b", "A5b1"],
         constat="C1C10_quantite demande le montant tiré de la vente, puis C1C10_unite une unité de mesure (kg, tonne…), ce qui n'a pas de "
                 "sens pour un montant. I4 demande un montant mensuel par tranche, puis I4_period une unité de temps. A5b demande "
                 "« depuis combien d'année(s) » puis A5b1 propose le jour, la semaine, le mois ou l'année.",
         consequence="Réponses difficiles à interpréter : on ne sait pas si le montant de I4 est mensuel ou rapporté à l'unité de I4_period.",
         correction="Supprimer C1C10_unite et I4_period, ou reformuler les questions ; libeller A5b « Depuis combien de temps »."),
    dict(g="C", gravite="Faible", titre="L'unité de superficie est à choix multiple",
         questions=["C1A3_nombre", "C1A3_unite"],
         constat="C1A3_unite (mètre carré ou hectare) accepte plusieurs réponses : les deux unités peuvent être cochées pour une même superficie.",
         consequence="Pas de double coche pour l'instant (3 parcelles).",
         correction="Passer C1A3_unite en choix unique."),
    dict(g="C", gravite="Faible", titre="Des modalités « Autre » sans champ de précision",
         questions=["C1DC1", "C1E1", "D1A3", "D1A5", "D1d_unite", "D2d_unite", "D3d_unite", "D3"],
         constat="Ces questions proposent « Autre (à préciser) » ou des unités « à préciser » (sac, boîte, bidon), mais aucune question de "
                 "précision ne les suit, contrairement aux questions équivalentes de la section C (C4d_unite_Aut, C5d_unite_Aut, C6d_unite_Aut).",
         consequence="3 UPI ont coché « Autres charges » en D3 sans pouvoir dire lesquelles. Les unités « sac » ou « bidon » des dépenses ne "
                     "pourront pas être converties.",
         correction="Ajouter les champs de précision manquants, conditionnés à la modalité « Autre »."),
    dict(g="C", gravite="Faible", titre="Libellés des coordonnées GPS croisés",
         questions=["R11_0", "R11a", "R11b"],
         constat="R11a (« GPS du local ») s'affiche quand l'UPI est à domicile ou ambulante, et R11b (« GPS du ménage ») quand elle dispose "
                 "d'un local fixe. Chaque libellé annonce un lieu et la parenthèse demande l'autre.",
         consequence="13 points en R11a et 24 en R11b : chaque UPI a bien un point, mais il faut savoir que R11b contient le local des UPI "
                     "à local fixe. Risque d'erreur à l'exploitation.",
         correction="Une seule question GPS, ou des libellés cohérents avec les conditions (R11a : local si local fixe ; R11b : domicile sinon)."),
    dict(g="C", gravite="Faible", titre="Deux questions sur le nombre d'UPI, dont une accepte zéro",
         questions=["R12", "A3a", "A3b", "A3c"],
         constat="R12 et A3c demandent toutes deux le nombre total d'UPI du répondant. R12 n'a pas de borne basse.",
         consequence="2 chefs d'UPI ont 0 en R12 alors qu'ils dirigent l'UPI enquêtée.",
         correction="Supprimer R12, ou lui imposer self>=1 et la rapprocher de A3c."),
    dict(g="C", gravite="Faible", titre="Codes de modalités irréguliers et questions mortes",
         questions=["G1a", "D1B1", "A1a", "C1A", "C1B", "C1C", "C1D", "C1E", "C2", "C5", "C6"],
         constat="Dans G1a, « Sécurité » porte le code 189 au lieu de 19. D1B1 demande « quels sont les intrants utilisés » mais propose "
                 "une liste d'espèces animales, avec deux modalités presque identiques (« Poulets locaux », « Poulet local (bicyclette) »). "
                 "A1a (secteur de l'UPI) est une question masquée, jamais renseignée. C1A, C1B, C1C, C1D, C1E, C2, C5 et C6 sont "
                 "désactivées par la condition 1==2 mais restent dans le questionnaire et dans l'export.",
         consequence="Variables vides dans l'export (A1a et les huit questions désactivées) ; variable G1a__189 à renommer.",
         correction="Corriger le code de G1a et le libellé de D1B1 ; supprimer les questions désactivées ; calculer A1a ou la supprimer."),
    dict(g="C", gravite="Faible", titre="Les horodatages de section peuvent être réenregistrés",
         questions=["R3", "HHA_debut", "HHK_debut", "HHK_fin"],
         constat="Les heures de début et de fin de section sont des questions que l'agent valide à la main et qu'il peut revalider plus tard.",
         consequence="1 entretien a une heure de fin antérieure à l'heure de début ; une section K dure −95 minutes, une autre +151 minutes. "
                     "Les durées déclarées ne sont pas fiables ; l'analyse de qualité utilise les paradonnées à la place.",
         correction="Sans objet si les paradonnées sont exportées à chaque fois ; sinon verrouiller ces questions après la première saisie."),
    # ------------------------------------------------------------------ D
    dict(g="D", gravite="Élevée", titre="La clé préchargée identifie le ménage, pas l'UPI",
         questions=["cle_UPI", "nom_upi"],
         constat="cle_UPI contient la clé du ménage de l'ENE-M (T1 2026). Un ménage peut compter plusieurs chefs d'UPI tirés : leurs "
                 "entretiens portent alors la même cle_UPI, et seul le nom du chef (nom_upi) les distingue.",
         consequence="23 des 49 entretiens viennent de ménages à 2 UPI tirées. Le rattachement à la liste tirée doit se faire par "
                     "ressemblance de noms. Un cas pose déjà problème : deux entretiens du même ménage portent le même nom_upi, avec deux "
                     "répondants différents.",
         correction="Précharger l'identifiant de l'UPI (id_upi de la liste tirée) et le rang de la personne dans le ménage (membres_id)."),
    dict(g="D", gravite="Moyenne", titre="Colonnes décalées ou mal remplies dans le fichier préchargé",
         questions=["source_UPI", "V1departement", "V1region", "V1Dr", "V1numero_porte", "mois_en_cours", "TRIM", "annee"],
         constat="Plusieurs champs de la page de couverture ne contiennent pas ce que leur libellé annonce.",
         consequence="V1departement contient le nom de la région pour les 49 entretiens. source_UPI contient un district (« COMOE », 12 cas) "
                     "ou une activité (« SAVON ET DETERGENT », « VENTE D IGNAME »). La direction régionale est vide pour 17 entretiens et le "
                     "numéro de ménage pour 26. Le mois, le trimestre et l'année sont vides pour 14 ou 15 entretiens et incohérents pour "
                     "d'autres (mois 8 ou 9, trimestre 1 ou 3, année 2025) alors que la collecte a lieu en décembre 2026. Le libellé de la "
                     "variable annee est « Num d'ordre de l'UPI ».",
         correction="Régénérer le fichier d'affectation en vérifiant l'ordre des colonnes ; calculer le mois, le trimestre et l'année à "
                    "partir de la date de l'entretien (R3) plutôt que de les précharger."),
]


# --------------------------------------------------------------------------- libellés
def propre(s) -> str:
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", str(s or ""))).strip()


def libelles(chemin: Path) -> dict[str, str]:
    with zipfile.ZipFile(chemin) as z:
        doc = json.loads(z.read("document.json").decode("utf-8-sig"))
    lib: dict[str, str] = {}

    def descendre(n):
        nom = n.get("StataExportCaption") or n.get("VariableName") or n.get("Name")
        if nom and "Group" not in n.get("$type", ""):
            if n.get("$type") == "Variable":
                lib[nom] = f"variable calculée par le questionnaire : {propre(n.get('Expression'))}"
            else:
                texte = propre(n.get("QuestionText")) or propre(n.get("VariableLabel"))
                lib[nom] = re.sub(rf"^{re.escape(nom)}\s*[.:]?\s*", "", texte, flags=re.I)
                # textes substitués par le CAPI : nom de la ligne du tableau, mois de référence, réponse d'une autre question
                lib[nom] = lib[nom].replace("%rostertitle%", "[nom de la ligne]").replace("%MoisDerniers%", "[mois dernier]")
                lib[nom] = re.sub(r"%(\w+)%", lambda m: f"[réponse à {m.group(1)}]", lib[nom])
        for e in n.get("Children") or []:
            descendre(e)
    descendre(doc)
    return lib


# --------------------------------------------------------------------------- Word
def fond(cellule, couleur: str) -> None:
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), couleur)
    cellule._tc.get_or_add_tcPr().append(shd)


def cellule(c, texte: str, largeur: float, gras=False, blanc=False, taille=9) -> None:
    c.width = Cm(largeur)
    p = c.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(texte)
    r.font.size, r.font.bold = Pt(taille), gras
    if blanc:
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)


def rubrique(doc, titre: str, texte: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.add_run(titre + " ").bold = True
    p.add_run(texte)


def generer(sortie: Path, questionnaire: Path) -> None:
    lib = libelles(questionnaire)
    inconnus = sorted({q for d in DEFAUTS for q in d["questions"] if q not in lib})
    if inconnus:
        sys.exit(f"Codes absents du questionnaire : {inconnus}")
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21.0), Cm(29.7)
    for m in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(s, m, Cm(2.2))
    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = "Arial", Pt(10.5)
    for nom, taille in (("Title", 20), ("Heading 1", 14), ("Heading 2", 11.5)):
        st = doc.styles[nom]
        st.font.name, st.font.size, st.font.bold, st.font.color.rgb = "Arial", Pt(taille), True, BLEU
        st.element.rPr.rFonts.set(qn("w:ascii"), "Arial")
        st.element.rPr.rFonts.set(qn("w:hAnsi"), "Arial")
        st.paragraph_format.keep_with_next = True

    for i, d in enumerate(DEFAUTS, 1):
        d["n"] = i
    doc.add_paragraph("ENE-UPI 2026 — Défauts du questionnaire CAPI", style="Title")
    doc.add_paragraph("Questionnaire « ENE - Unités de Production Informelle (UPI) Vers 8 ». Constats établis sur l'export Survey "
                      "Solutions du 18/12/2026 : 49 entretiens, dont 37 questionnaires administrés. La collecte se poursuit jusqu'au "
                      "16 janvier 2027.")
    eleves = sum(d["gravite"] == "Élevée" for d in DEFAUTS)
    doc.add_paragraph(f"Cette note recense {len(DEFAUTS)} défauts, dont {eleves} de gravité élevée : une information n'y est pas "
                      "collectée, ou l'est mal, à chaque entretien. Ceux-là méritent une nouvelle version du questionnaire sans attendre la fin "
                      "de la collecte. Les entretiens déjà réalisés ne pourront être complétés que par un rappel des chefs d'UPI.")
    doc.add_heading("Comment lire cette note", level=1)
    for t in ["Chaque défaut est décrit en quatre points : les questions concernées, avec leur code et leur libellé ; ce que fait le "
              "questionnaire ; la conséquence observée dans les données ; la correction proposée.",
              "Les conditions sont écrites comme dans Survey Solutions Designer : « B11==1 » signifie « la réponse à B11 est 1 », "
              "« X.Contains(5) » que la modalité 5 de la question à choix multiple X est cochée, « self » la réponse à la question elle-même.",
              "Gravité élevée : une information n'est pas collectée, ou l'est auprès des mauvaises personnes. Moyenne : message d'erreur à "
              "tort, incohérence non détectée ou question ambiguë. Faible : gêne pour l'exploitation.",
              "Les corrections sont des propositions de la cellule d'analyse, à valider avec l'équipe qui maintient le questionnaire."]:
        doc.add_paragraph(t, style="List Bullet")

    doc.add_heading("Liste des défauts", level=1)
    largeurs = [1.0, 9.6, 4.0, 2.0]
    t = doc.add_table(rows=1, cols=4)
    t.style, t.alignment, t.autofit = "Table Grid", WD_TABLE_ALIGNMENT.CENTER, False
    for c, (titre, l) in zip(t.rows[0].cells, zip(["N°", "Défaut", "Questions", "Gravité"], largeurs)):
        fond(c, "1F3864")
        cellule(c, titre, l, gras=True, blanc=True)
    rep = OxmlElement("w:tblHeader")
    rep.set(qn("w:val"), "true")
    t.rows[0]._tr.get_or_add_trPr().append(rep)
    for d in DEFAUTS:
        ligne = t.add_row().cells
        codes = ", ".join(d["questions"][:5]) + ("…" if len(d["questions"]) > 5 else "")
        for c, (texte, l) in zip(ligne, zip([str(d["n"]), d["titre"], codes, d["gravite"]], largeurs)):
            if d["gravite"] == "Élevée":
                fond(c, "FBE5D6")
            cellule(c, texte, l, gras=(texte == d["gravite"] and d["gravite"] == "Élevée"))

    for g, (titre, intro) in GROUPES.items():
        doc.add_heading(titre, level=1)
        doc.add_paragraph(intro)
        for d in (x for x in DEFAUTS if x["g"] == g):
            doc.add_heading(f"{d['n']}. {d['titre']}", level=2)
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            p.add_run("Questions concernées").bold = True
            p.add_run(f" (gravité : {d['gravite'].lower()})")
            for q in d["questions"]:
                b = doc.add_paragraph(style="List Bullet")
                b.paragraph_format.space_after = Pt(0)
                b.add_run(q).bold = True
                b.add_run(f" — {lib[q]}")
            rubrique(doc, "Ce que fait le questionnaire.", d["constat"])
            rubrique(doc, "Conséquence dans les données.", d["consequence"])
            rubrique(doc, "Correction proposée.", d["correction"])
    sortie.parent.mkdir(parents=True, exist_ok=True)
    doc.save(sortie)
    print(f"{len(DEFAUTS)} défauts ({eleves} de gravité élevée). Note écrite : {sortie}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--sortie", type=Path, default=RACINE / "data/sorties/apurement/document/Defauts_questionnaire_ENE_UPI_V8_20261218.docx")
    ap.add_argument("--questionnaire", type=Path, default=RACINE / "data/entrees/survey_data" / EXPORT / "Questionnaire/content.zip")
    a = ap.parse_args()
    generer(a.sortie, a.questionnaire)
