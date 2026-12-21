
*********DEPENSES ET CHARGES

****Genere par tools/generer_sections.py a partir du questionnaire Survey Solutions.
****Ne pas modifier a la main : ajouter les regles dans REGLES (generer_sections.py) puis regenerer.
*=============================================

capture mkdir "$document/SD"

use "$datain_standard/UPI_SD_depenses.dta", clear

*****Appel des autres variables (contexte des rapports et conditions d'activation)
cap drop _merge
merge 1:1 interview__key using "$brute_upi_work", keepusing(Activites__1 Activites__2 Activites__3 Activites__4 Activites__5 Activites__6 Activites__7 Activites__8 K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
drop if _merge!=3
cap drop _merge

**# Supprimer les espaces autour des variables textes et convertir ##N/A## en ""
ds, has(type string)
foreach var of varlist `r(varlist)' {
    replace `var' = ustrregexra(`var', "\s+$", "")
    replace `var' = strltrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

cap drop commentaire
gen commentaire = ""
local contexte interview__key cle_UPI version_questionnaire R2b R2a K1 interview__status

***********|||DEPENSES ET CHARGES******************

*Etape1: Valeurs manquantes: Est ce que ceux qui devaient repondre ont veritablement repondu?
*Etape2: Coherence des sauts: Est ce que ceux qui ont repondu devaient repondre?
*Etape3: Est ce que les reponses donnees sont celles qu'on attendait?
*Etape4: Les reponses donnees sont elles coherentes au regard des precedentes?
* Source de chaque controle : questionnaire (conditions du CAPI) ou metier_propose (a valider).
* Aucun controle ne modifie les donnees : les cas sont comptes, exportes et notes au bilan.

*********HHD_debut. Date et heure de début
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie HHD_debut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHD_debut : reponse manquante" if `anomalie'
    export excel `contexte' HHD_debut commentaire using "$document/SD/HHD_debut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD HHD_debut 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHD_debut!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHD_debut : reponse hors univers" if `anomalie'
    export excel `contexte' HHD_debut commentaire using "$document/SD/HHD_debut_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD HHD_debut 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D1A. Pour les cultures pratiquées au cours des « 12 derniers mois », avez-vous dépensé pour l’acquisition des intrants ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1)
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1A) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A : reponse manquante" if `anomalie'
    export excel `contexte' D1A commentaire using "$document/SD/D1A_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1A) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A : reponse hors univers" if `anomalie'
    export excel `contexte' D1A commentaire using "$document/SD/D1A_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1A) & !inlist(D1A,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A : modalite hors domaine" if `anomalie'
    export excel `contexte' D1A commentaire using "$document/SD/D1A_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1A1. Quels sont les types d'intrants utilisés au cours de « %MoisDerniers% »
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1) && D1A==1
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1)) & (D1A==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1A1__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A1 : reponse manquante" if `anomalie'
    export excel `contexte' D1A1__* commentaire using "$document/SD/D1A1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1A1__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A1 : reponse hors univers" if `anomalie'
    export excel `contexte' D1A1__* commentaire using "$document/SD/D1A1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A1 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist D1A1__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SD D1A1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1A1x. Préciser les autres intrants
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1) && D1A1.Contains(99)
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1)) & ((D1A1__99==1))
*Etape1: Valeurs manquantes
local anomalie D1A1x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A1x : reponse manquante" if `anomalie'
    export excel `contexte' D1A1x commentaire using "$document/SD/D1A1x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A1x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D1A1x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A1x : reponse hors univers" if `anomalie'
    export excel `contexte' D1A1x commentaire using "$document/SD/D1A1x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A1x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D1B. Pour l’activité d’élevage, avez-vous effectué des dépenses pour l'acquisition d'intrants et charges variables au cours « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(2)
local univers (permission==1) & (HHD_debut!="" & (Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1B) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B : reponse manquante" if `anomalie'
    export excel `contexte' D1B commentaire using "$document/SD/D1B_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1B) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B : reponse hors univers" if `anomalie'
    export excel `contexte' D1B commentaire using "$document/SD/D1B_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1B) & !inlist(D1B,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B : modalite hors domaine" if `anomalie'
    export excel `contexte' D1B commentaire using "$document/SD/D1B_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1B1. Quels sont les intrants utilisés ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(2) && D1B==1
local univers (permission==1) & (HHD_debut!="" & (Activites__2==1)) & (D1B==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1B1__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B1 : reponse manquante" if `anomalie'
    export excel `contexte' D1B1__* commentaire using "$document/SD/D1B1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1B1__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B1 : reponse hors univers" if `anomalie'
    export excel `contexte' D1B1__* commentaire using "$document/SD/D1B1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B1 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist D1B1__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SD D1B1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1B1x. Préciser l'autre espèce
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(2) && D1B1.Contains(99)
local univers (permission==1) & (HHD_debut!="" & (Activites__2==1)) & ((D1B1__99==1))
*Etape1: Valeurs manquantes
local anomalie D1B1x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B1x : reponse manquante" if `anomalie'
    export excel `contexte' D1B1x commentaire using "$document/SD/D1B1x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B1x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D1B1x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B1x : reponse hors univers" if `anomalie'
    export excel `contexte' D1B1x commentaire using "$document/SD/D1B1x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B1x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D1C. Pour l’activité d’aquaculture, avez-vous effectué des dépenses pour l'acquisition d'intrants et charges variables au cours de « %MoisDerniers% » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(3)
local univers (permission==1) & (HHD_debut!="" & (Activites__3==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1C) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C : reponse manquante" if `anomalie'
    export excel `contexte' D1C commentaire using "$document/SD/D1C_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1C) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C : reponse hors univers" if `anomalie'
    export excel `contexte' D1C commentaire using "$document/SD/D1C_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1C) & !inlist(D1C,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C : modalite hors domaine" if `anomalie'
    export excel `contexte' D1C commentaire using "$document/SD/D1C_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1D1. Pour l’activité de pêche, avez-vous dépensé pour l’acquisition d’intrants et charges variables au cours de « %MoisDerniers% » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(4)
local univers (permission==1) & (HHD_debut!="" & (Activites__4==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1D1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D1 : reponse manquante" if `anomalie'
    export excel `contexte' D1D1 commentaire using "$document/SD/D1D1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1D1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D1 : reponse hors univers" if `anomalie'
    export excel `contexte' D1D1 commentaire using "$document/SD/D1D1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1D1) & !inlist(D1D1,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D1 : modalite hors domaine" if `anomalie'
    export excel `contexte' D1D1 commentaire using "$document/SD/D1D1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1E. Pour l’activité de sylviculture, avez-vous dépensé pour l’acquisition des intrants au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5)
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1E) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E : reponse manquante" if `anomalie'
    export excel `contexte' D1E commentaire using "$document/SD/D1E_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1E) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E : reponse hors univers" if `anomalie'
    export excel `contexte' D1E commentaire using "$document/SD/D1E_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1E) & !inlist(D1E,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E : modalite hors domaine" if `anomalie'
    export excel `contexte' D1E commentaire using "$document/SD/D1E_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1E1. Quels sont les types d'intrants utilisés au cours de « %MoisDerniers% »
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5) && D1E==1
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1)) & (D1E==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1E1__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E1 : reponse manquante" if `anomalie'
    export excel `contexte' D1E1__* commentaire using "$document/SD/D1E1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1E1__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E1 : reponse hors univers" if `anomalie'
    export excel `contexte' D1E1__* commentaire using "$document/SD/D1E1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E1 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist D1E1__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SD D1E1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1E1x. Préciser l'autre intrant
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5) && D1E1.Contains(9)
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1)) & ((D1E1__9==1))
*Etape1: Valeurs manquantes
local anomalie D1E1x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E1x : reponse manquante" if `anomalie'
    export excel `contexte' D1E1x commentaire using "$document/SD/D1E1x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E1x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D1E1x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E1x : reponse hors univers" if `anomalie'
    export excel `contexte' D1E1x commentaire using "$document/SD/D1E1x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E1x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D1. Pour la quantité de produits que vous avez vendus après transformation au cours de ' %MoisDerniers% ', avez-vous dépensé pour l’acquisition des matièr
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(6)
local univers (permission==1) & (HHD_debut!="" & (Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1 : reponse manquante" if `anomalie'
    export excel `contexte' D1 commentaire using "$document/SD/D1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1 : reponse hors univers" if `anomalie'
    export excel `contexte' D1 commentaire using "$document/SD/D1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1) & !inlist(D1,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1 : modalite hors domaine" if `anomalie'
    export excel `contexte' D1 commentaire using "$document/SD/D1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1a_liste. D1A1. Quels sont les matières premières utilisées dans votre activité de transformation au cours de ' %MoisDerniers% ' ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(6) && D1==1
local univers (permission==1) & (HHD_debut!="" & (Activites__6==1)) & (D1==1)
*Etape1: Valeurs manquantes
local anomalie D1a_liste__0=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1a_liste : reponse manquante" if `anomalie'
    export excel `contexte' D1a_liste__0 commentaire using "$document/SD/D1a_liste_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1a_liste 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D1a_liste__0!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1a_liste : reponse hors univers" if `anomalie'
    export excel `contexte' D1a_liste__0 commentaire using "$document/SD/D1a_liste_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1a_liste 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D2A. Dans le cadre de votre activité de vente sans transformation au cours des « 12 derniers mois », avez-vous dépensé pour vous procurer des produits ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(7)
local univers (permission==1) & (HHD_debut!="" & (Activites__7==1))
*Etape1: Valeurs manquantes
local anomalie missing(D2A) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2A : reponse manquante" if `anomalie'
    export excel `contexte' D2A commentaire using "$document/SD/D2A_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2A 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D2A) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2A : reponse hors univers" if `anomalie'
    export excel `contexte' D2A commentaire using "$document/SD/D2A_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2A 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D2A) & !inlist(D2A,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2A : modalite hors domaine" if `anomalie'
    export excel `contexte' D2A commentaire using "$document/SD/D2A_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2A 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D2A_liste. Quels sont les produits que vous avez achetés au cours du mois du ' %MoisDerniers% ' ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(7) && D2A==1
local univers (permission==1) & (HHD_debut!="" & (Activites__7==1)) & (D2A==1)
*Etape1: Valeurs manquantes
local anomalie D2A_liste__0=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2A_liste : reponse manquante" if `anomalie'
    export excel `contexte' D2A_liste__0 commentaire using "$document/SD/D2A_liste_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2A_liste 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D2A_liste__0!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2A_liste : reponse hors univers" if `anomalie'
    export excel `contexte' D2A_liste__0 commentaire using "$document/SD/D2A_liste_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2A_liste 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D3A. Pour les services fournis au cours des « 12 derniers mois », avez-vous dépensé pour l’acquisition de produits ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(8)
local univers (permission==1) & (HHD_debut!="" & (Activites__8==1))
*Etape1: Valeurs manquantes
local anomalie missing(D3A) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3A : reponse manquante" if `anomalie'
    export excel `contexte' D3A commentaire using "$document/SD/D3A_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3A 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D3A) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3A : reponse hors univers" if `anomalie'
    export excel `contexte' D3A commentaire using "$document/SD/D3A_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3A 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D3A) & !inlist(D3A,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3A : modalite hors domaine" if `anomalie'
    export excel `contexte' D3A commentaire using "$document/SD/D3A_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3A 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D3a_liste. Quels sont les produits que vous avez achetés cours de « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(8) && D3A==1
local univers (permission==1) & (HHD_debut!="" & (Activites__8==1)) & (D3A==1)
*Etape1: Valeurs manquantes
local anomalie D3a_liste__0=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3a_liste : reponse manquante" if `anomalie'
    export excel `contexte' D3a_liste__0 commentaire using "$document/SD/D3a_liste_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3a_liste 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D3a_liste__0!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3a_liste : reponse hors univers" if `anomalie'
    export excel `contexte' D3a_liste__0 commentaire using "$document/SD/D3a_liste_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3a_liste 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D3. Quelles sont, au total, les charges de votre unité de production au cours des « 12 derniers mois »?
* Univers (questionnaire) : permission==1 && HHD_debut!=null
local univers (permission==1) & (HHD_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(D3__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3 : reponse manquante" if `anomalie'
    export excel `contexte' D3__* commentaire using "$document/SD/D3_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D3__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3 : reponse hors univers" if `anomalie'
    export excel `contexte' D3__* commentaire using "$document/SD/D3_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist D3__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SD D3 3 questionnaire `n'
*Etape4: Vraisemblance
cap drop _nb
egen _nb = rowtotal(D3__*)
local anomalie D3__19==1 & _nb>1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3 : modalite exclusive (Aucune charge) cochee avec une autre" if `anomalie'
    export excel `contexte' D3__* commentaire using "$document/SD/Erreur_D3_exclusif.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3 4 metier_propose `n'

*********HHD_fin. Date et heure de fin
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie HHD_fin=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHD_fin : reponse manquante" if `anomalie'
    export excel `contexte' HHD_fin commentaire using "$document/SD/HHD_fin_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD HHD_fin 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHD_fin!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHD_fin : reponse hors univers" if `anomalie'
    export excel `contexte' HHD_fin commentaire using "$document/SD/HHD_fin_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD HHD_fin 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche n_mainoeuvre n_chefs ca_rosters
cap drop Activites__1 Activites__2 Activites__3 Activites__4 Activites__5 Activites__6 Activites__7 Activites__8 K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_upi/UPI_SD_depenses.dta", replace


///////////////////////// ROSTER Intrant_agricole /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Intrant_agricole.dta"
if _rc use "$datain_standard/ROSTER_Intrant_agricole.dta", clear
else use "$standard_annexe/ROSTER_Intrant_agricole.dta", clear

* Cle du roster
isid interview__key Intrant_agricole__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__1 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SD Intrant_agricole 0 donnees `r(N)'   // lignes de roster sans entretien
drop if _merge!=3
cap drop _merge

**# Supprimer les espaces autour des variables textes et convertir ##N/A## en ""
ds, has(type string)
foreach var of varlist `r(varlist)' {
    replace `var' = ustrregexra(`var', "\s+$", "")
    replace `var' = strltrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

cap drop commentaire
gen commentaire = ""
local contexte interview__key Intrant_agricole__id cle_UPI version_questionnaire R2b R2a K1 interview__status

*********D1A2_quantite. D1A2. Quelle est la quantité totale de %rostertitle% utilisée durant les « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1)
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1A2_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A2_quantite : reponse manquante" if `anomalie'
    export excel `contexte' D1A2_quantite commentaire using "$document/SD/D1A2_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A2_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1A2_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A2_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' D1A2_quantite commentaire using "$document/SD/D1A2_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A2_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1A2_quantite) & D1A2_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A2_quantite : valeur negative" if `anomalie'
    export excel `contexte' D1A2_quantite commentaire using "$document/SD/D1A2_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A2_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1A2_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1) && D1A2_quantite!=null
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1)) & (!missing(D1A2_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(D1A2_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A2_unite : reponse manquante" if `anomalie'
    export excel `contexte' D1A2_unite commentaire using "$document/SD/D1A2_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A2_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1A2_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A2_unite : reponse hors univers" if `anomalie'
    export excel `contexte' D1A2_unite commentaire using "$document/SD/D1A2_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A2_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1A2_unite) & !inlist(D1A2_unite,1,2,3,4,5,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A2_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' D1A2_unite commentaire using "$document/SD/D1A2_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A2_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1A2x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1) && D1A2_unite==9
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1)) & (D1A2_unite==9)
*Etape1: Valeurs manquantes
local anomalie D1A2x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A2x : reponse manquante" if `anomalie'
    export excel `contexte' D1A2x commentaire using "$document/SD/D1A2x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A2x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D1A2x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A2x : reponse hors univers" if `anomalie'
    export excel `contexte' D1A2x commentaire using "$document/SD/D1A2x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A2x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D1A3. Où avez-vous principalement acquis « « %rostertitle% » » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1)
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1A3) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A3 : reponse manquante" if `anomalie'
    export excel `contexte' D1A3 commentaire using "$document/SD/D1A3_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A3 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1A3) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A3 : reponse hors univers" if `anomalie'
    export excel `contexte' D1A3 commentaire using "$document/SD/D1A3_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A3 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1A3) & !inlist(D1A3,1,2,3,4,5,6,7,8,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A3 : modalite hors domaine" if `anomalie'
    export excel `contexte' D1A3 commentaire using "$document/SD/D1A3_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A3 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1A4. Avez-vous obtenu des « %rostertitle% » sous forme de cadeau ou de don ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1)
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1A4) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A4 : reponse manquante" if `anomalie'
    export excel `contexte' D1A4 commentaire using "$document/SD/D1A4_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A4 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1A4) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A4 : reponse hors univers" if `anomalie'
    export excel `contexte' D1A4 commentaire using "$document/SD/D1A4_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A4 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1A4) & !inlist(D1A4,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A4 : modalite hors domaine" if `anomalie'
    export excel `contexte' D1A4 commentaire using "$document/SD/D1A4_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A4 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1A5. Auprès de qui avez-vous principalement obtenu de cadeau/don ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1) && D1A4==1
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1)) & (D1A4==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1A5) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A5 : reponse manquante" if `anomalie'
    export excel `contexte' D1A5 commentaire using "$document/SD/D1A5_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A5 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1A5) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A5 : reponse hors univers" if `anomalie'
    export excel `contexte' D1A5 commentaire using "$document/SD/D1A5_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A5 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1A5) & !inlist(D1A5,1,2,3,4,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A5 : modalite hors domaine" if `anomalie'
    export excel `contexte' D1A5 commentaire using "$document/SD/D1A5_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A5 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1A6_quantite. Quelle est la quantité en « %rostertitle% » reçue sous forme de cadeau ou de don ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1) && D1A4==1
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1)) & (D1A4==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1A6_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A6_quantite : reponse manquante" if `anomalie'
    export excel `contexte' D1A6_quantite commentaire using "$document/SD/D1A6_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A6_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1A6_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A6_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' D1A6_quantite commentaire using "$document/SD/D1A6_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A6_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1A6_quantite) & D1A6_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A6_quantite : valeur negative" if `anomalie'
    export excel `contexte' D1A6_quantite commentaire using "$document/SD/D1A6_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A6_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1A6_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1) && D1A6_quantite!=null
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1)) & (!missing(D1A6_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(D1A6_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A6_unite : reponse manquante" if `anomalie'
    export excel `contexte' D1A6_unite commentaire using "$document/SD/D1A6_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A6_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1A6_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A6_unite : reponse hors univers" if `anomalie'
    export excel `contexte' D1A6_unite commentaire using "$document/SD/D1A6_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A6_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1A6_unite) & !inlist(D1A6_unite,1,2,3,4,5,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A6_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' D1A6_unite commentaire using "$document/SD/D1A6_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A6_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1A6x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1) && D1A6_unite==9
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1)) & (D1A6_unite==9)
*Etape1: Valeurs manquantes
local anomalie D1A6x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A6x : reponse manquante" if `anomalie'
    export excel `contexte' D1A6x commentaire using "$document/SD/D1A6x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A6x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D1A6x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A6x : reponse hors univers" if `anomalie'
    export excel `contexte' D1A6x commentaire using "$document/SD/D1A6x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A6x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D1A7. Avez-vous acheté des « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1)
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1A7) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A7 : reponse manquante" if `anomalie'
    export excel `contexte' D1A7 commentaire using "$document/SD/D1A7_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A7 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1A7) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A7 : reponse hors univers" if `anomalie'
    export excel `contexte' D1A7 commentaire using "$document/SD/D1A7_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A7 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1A7) & !inlist(D1A7,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A7 : modalite hors domaine" if `anomalie'
    export excel `contexte' D1A7 commentaire using "$document/SD/D1A7_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A7 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1A8_quantite. Quelle est la quantité totale de %rostertitle% achetée ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1) && D1A7==1
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1)) & (D1A7==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1A8_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A8_quantite : reponse manquante" if `anomalie'
    export excel `contexte' D1A8_quantite commentaire using "$document/SD/D1A8_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A8_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1A8_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A8_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' D1A8_quantite commentaire using "$document/SD/D1A8_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A8_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1A8_quantite) & D1A8_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A8_quantite : valeur negative" if `anomalie'
    export excel `contexte' D1A8_quantite commentaire using "$document/SD/D1A8_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A8_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1A8_montant. Quelle est le montant totale de %rostertitle% achetées ? (montant en FCFA)
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1)
* La condition differe selon la version du questionnaire : univers etabli version par version. Question absente des versions [1, 2].
local univers (inlist(version_questionnaire,4) & ((permission==1) & (HHD_debut!="" & (Activites__1==1))))
*Etape1: Valeurs manquantes
local anomalie missing(D1A8_montant) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A8_montant : reponse manquante" if `anomalie'
    export excel `contexte' D1A8_montant commentaire using "$document/SD/D1A8_montant_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A8_montant 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1A8_montant) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A8_montant : reponse hors univers" if `anomalie'
    export excel `contexte' D1A8_montant commentaire using "$document/SD/D1A8_montant_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A8_montant 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1A8_montant) & D1A8_montant<0 & !inlist(D1A8_montant,8888)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A8_montant : valeur negative" if `anomalie'
    export excel `contexte' D1A8_montant commentaire using "$document/SD/D1A8_montant_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A8_montant 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1A8_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1) && D1A8_quantite!=null
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1)) & (!missing(D1A8_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(D1A8_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A8_unite : reponse manquante" if `anomalie'
    export excel `contexte' D1A8_unite commentaire using "$document/SD/D1A8_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A8_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1A8_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A8_unite : reponse hors univers" if `anomalie'
    export excel `contexte' D1A8_unite commentaire using "$document/SD/D1A8_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A8_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1A8_unite) & !inlist(D1A8_unite,1,2,3,4,5,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A8_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' D1A8_unite commentaire using "$document/SD/D1A8_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A8_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1A8x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(1) && D1A8_unite==9
local univers (permission==1) & (HHD_debut!="" & (Activites__1==1)) & (D1A8_unite==9)
*Etape1: Valeurs manquantes
local anomalie D1A8x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A8x : reponse manquante" if `anomalie'
    export excel `contexte' D1A8x commentaire using "$document/SD/D1A8x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A8x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D1A8x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1A8x : reponse hors univers" if `anomalie'
    export excel `contexte' D1A8x commentaire using "$document/SD/D1A8x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1A8x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__1 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Intrant_agricole.dta", replace


///////////////////////// ROSTER Intrants_elevage /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Intrants_elevage.dta"
if _rc use "$datain_standard/ROSTER_Intrants_elevage.dta", clear
else use "$standard_annexe/ROSTER_Intrants_elevage.dta", clear

* Cle du roster
isid interview__key Intrants_elevage__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__2 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SD Intrants_elevage 0 donnees `r(N)'   // lignes de roster sans entretien
drop if _merge!=3
cap drop _merge

**# Supprimer les espaces autour des variables textes et convertir ##N/A## en ""
ds, has(type string)
foreach var of varlist `r(varlist)' {
    replace `var' = ustrregexra(`var', "\s+$", "")
    replace `var' = strltrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

cap drop commentaire
gen commentaire = ""
local contexte interview__key Intrants_elevage__id cle_UPI version_questionnaire R2b R2a K1 interview__status

*********D1B2. Combien avez-vous dépensé pour l’alimentation de « %rostertitle% » au cours de « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(2)
local univers (permission==1) & (HHD_debut!="" & (Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1B2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B2 : reponse manquante" if `anomalie'
    export excel `contexte' D1B2 commentaire using "$document/SD/D1B2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1B2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B2 : reponse hors univers" if `anomalie'
    export excel `contexte' D1B2 commentaire using "$document/SD/D1B2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1B2) & D1B2<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B2 : valeur negative" if `anomalie'
    export excel `contexte' D1B2 commentaire using "$document/SD/D1B2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1B3. Combien avez-vous dépensé pour la vaccination de « %rostertitle% » au cours de « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(2)
local univers (permission==1) & (HHD_debut!="" & (Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1B3) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B3 : reponse manquante" if `anomalie'
    export excel `contexte' D1B3 commentaire using "$document/SD/D1B3_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B3 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1B3) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B3 : reponse hors univers" if `anomalie'
    export excel `contexte' D1B3 commentaire using "$document/SD/D1B3_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B3 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1B3) & D1B3<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B3 : valeur negative" if `anomalie'
    export excel `contexte' D1B3 commentaire using "$document/SD/D1B3_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B3 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1B4. Combien avez-vous dépensé pour le déparasitage de « %rostertitle% » au cours de « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(2)
local univers (permission==1) & (HHD_debut!="" & (Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1B4) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B4 : reponse manquante" if `anomalie'
    export excel `contexte' D1B4 commentaire using "$document/SD/D1B4_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B4 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1B4) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B4 : reponse hors univers" if `anomalie'
    export excel `contexte' D1B4 commentaire using "$document/SD/D1B4_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B4 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1B4) & D1B4<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B4 : valeur negative" if `anomalie'
    export excel `contexte' D1B4 commentaire using "$document/SD/D1B4_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B4 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1B5. Combien avez-vous dépensé pour les soins médicaux (en dehors du vaccin et du déparasitage) de « %rostertitle% » au cours de « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(2)
local univers (permission==1) & (HHD_debut!="" & (Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1B5) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B5 : reponse manquante" if `anomalie'
    export excel `contexte' D1B5 commentaire using "$document/SD/D1B5_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B5 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1B5) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B5 : reponse hors univers" if `anomalie'
    export excel `contexte' D1B5 commentaire using "$document/SD/D1B5_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B5 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1B5) & D1B5<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B5 : valeur negative" if `anomalie'
    export excel `contexte' D1B5 commentaire using "$document/SD/D1B5_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B5 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1B6. Avez-vous effectué d’autres dépenses pour les intrants de l’élevage de « %rostertitle% » au cours de « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(2)
local univers (permission==1) & (HHD_debut!="" & (Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1B6) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B6 : reponse manquante" if `anomalie'
    export excel `contexte' D1B6 commentaire using "$document/SD/D1B6_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B6 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1B6) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B6 : reponse hors univers" if `anomalie'
    export excel `contexte' D1B6 commentaire using "$document/SD/D1B6_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B6 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1B6) & !inlist(D1B6,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B6 : modalite hors domaine" if `anomalie'
    export excel `contexte' D1B6 commentaire using "$document/SD/D1B6_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B6 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1B7. Combien avez-vous dépensé pour ces autres intrants de l’élevage de « %rostertitle% » au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(2) && D1B6==1
local univers (permission==1) & (HHD_debut!="" & (Activites__2==1)) & (D1B6==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1B7) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B7 : reponse manquante" if `anomalie'
    export excel `contexte' D1B7 commentaire using "$document/SD/D1B7_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B7 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1B7) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B7 : reponse hors univers" if `anomalie'
    export excel `contexte' D1B7 commentaire using "$document/SD/D1B7_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B7 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1B7) & D1B7<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1B7 : valeur negative" if `anomalie'
    export excel `contexte' D1B7 commentaire using "$document/SD/D1B7_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1B7 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__2 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Intrants_elevage.dta", replace


///////////////////////// ROSTER Prod_aquaculture /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Prod_aquaculture.dta"
if _rc use "$datain_standard/ROSTER_Prod_aquaculture.dta", clear
else use "$standard_annexe/ROSTER_Prod_aquaculture.dta", clear

* Cle du roster
isid interview__key Prod_aquaculture__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__3 D1C HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SD Prod_aquaculture 0 donnees `r(N)'   // lignes de roster sans entretien
drop if _merge!=3
cap drop _merge

**# Supprimer les espaces autour des variables textes et convertir ##N/A## en ""
ds, has(type string)
foreach var of varlist `r(varlist)' {
    replace `var' = ustrregexra(`var', "\s+$", "")
    replace `var' = strltrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

cap drop commentaire
gen commentaire = ""
local contexte interview__key Prod_aquaculture__id cle_UPI version_questionnaire R2b R2a K1 interview__status

*********D1C2. Combien avez-vous dépensé pour l’acquisition d'alevin de « %rostertitle% » au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(3) && D1C==1
local univers (permission==1) & (HHD_debut!="" & (Activites__3==1)) & (D1C==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1C2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C2 : reponse manquante" if `anomalie'
    export excel `contexte' D1C2 commentaire using "$document/SD/D1C2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1C2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C2 : reponse hors univers" if `anomalie'
    export excel `contexte' D1C2 commentaire using "$document/SD/D1C2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1C2) & D1C2<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C2 : valeur negative" if `anomalie'
    export excel `contexte' D1C2 commentaire using "$document/SD/D1C2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1C3. Combien avez-vous dépensé pour l’alimentation de « %rostertitle% » au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(3) && D1C==1
local univers (permission==1) & (HHD_debut!="" & (Activites__3==1)) & (D1C==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1C3) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C3 : reponse manquante" if `anomalie'
    export excel `contexte' D1C3 commentaire using "$document/SD/D1C3_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C3 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1C3) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C3 : reponse hors univers" if `anomalie'
    export excel `contexte' D1C3 commentaire using "$document/SD/D1C3_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C3 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1C3) & D1C3<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C3 : valeur negative" if `anomalie'
    export excel `contexte' D1C3 commentaire using "$document/SD/D1C3_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C3 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1C4. Combien avez-vous dépensé pour la gestion de l’eau (sel, engrais, désinfectants, etc.) de « %rostertitle% » au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(3) && D1C==1
local univers (permission==1) & (HHD_debut!="" & (Activites__3==1)) & (D1C==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1C4) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C4 : reponse manquante" if `anomalie'
    export excel `contexte' D1C4 commentaire using "$document/SD/D1C4_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C4 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1C4) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C4 : reponse hors univers" if `anomalie'
    export excel `contexte' D1C4 commentaire using "$document/SD/D1C4_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C4 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1C4) & D1C4<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C4 : valeur negative" if `anomalie'
    export excel `contexte' D1C4 commentaire using "$document/SD/D1C4_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C4 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1C5. Combien avez-vous dépensé pour les produits vétérinaires et sanitaires de « %rostertitle% » au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(3) && D1C==1
local univers (permission==1) & (HHD_debut!="" & (Activites__3==1)) & (D1C==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1C5) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C5 : reponse manquante" if `anomalie'
    export excel `contexte' D1C5 commentaire using "$document/SD/D1C5_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C5 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1C5) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C5 : reponse hors univers" if `anomalie'
    export excel `contexte' D1C5 commentaire using "$document/SD/D1C5_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C5 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1C5) & D1C5<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C5 : valeur negative" if `anomalie'
    export excel `contexte' D1C5 commentaire using "$document/SD/D1C5_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C5 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1C6. Combien avez-vous dépensé pour les équipements (balance, kit de test de l’eau, épuisette, etc) de « %rostertitle% » au cours des « 12 derniers mois » 
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(3) && D1C==1
local univers (permission==1) & (HHD_debut!="" & (Activites__3==1)) & (D1C==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1C6) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C6 : reponse manquante" if `anomalie'
    export excel `contexte' D1C6 commentaire using "$document/SD/D1C6_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C6 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1C6) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C6 : reponse hors univers" if `anomalie'
    export excel `contexte' D1C6 commentaire using "$document/SD/D1C6_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C6 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1C6) & D1C6<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C6 : valeur negative" if `anomalie'
    export excel `contexte' D1C6 commentaire using "$document/SD/D1C6_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C6 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1C7. Avez-vous effectué d’autres dépenses pour les intrants de l’élevage de « %rostertitle% » au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(3) && D1C==1
local univers (permission==1) & (HHD_debut!="" & (Activites__3==1)) & (D1C==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1C7) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C7 : reponse manquante" if `anomalie'
    export excel `contexte' D1C7 commentaire using "$document/SD/D1C7_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C7 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1C7) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C7 : reponse hors univers" if `anomalie'
    export excel `contexte' D1C7 commentaire using "$document/SD/D1C7_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C7 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1C7) & !inlist(D1C7,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C7 : modalite hors domaine" if `anomalie'
    export excel `contexte' D1C7 commentaire using "$document/SD/D1C7_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C7 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1C8. Combien avez-vous dépensé pour ces autres intrants de l’élevage de « %rostertitle% » au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(3) && D1C==1 && D1C7==1
local univers (permission==1) & (HHD_debut!="" & (Activites__3==1)) & (D1C==1) & (D1C7==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1C8) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C8 : reponse manquante" if `anomalie'
    export excel `contexte' D1C8 commentaire using "$document/SD/D1C8_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C8 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1C8) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C8 : reponse hors univers" if `anomalie'
    export excel `contexte' D1C8 commentaire using "$document/SD/D1C8_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C8 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1C8) & D1C8<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1C8 : valeur negative" if `anomalie'
    export excel `contexte' D1C8 commentaire using "$document/SD/D1C8_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1C8 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__3 D1C HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Prod_aquaculture.dta", replace


///////////////////////// ROSTER Prod_peche_continentale /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Prod_peche_continentale.dta"
if _rc use "$datain_standard/ROSTER_Prod_peche_continentale.dta", clear
else use "$standard_annexe/ROSTER_Prod_peche_continentale.dta", clear

* Cle du roster
isid interview__key Prod_peche_continentale__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__4 D1D1 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SD Prod_peche_continentale 0 donnees `r(N)'   // lignes de roster sans entretien
drop if _merge!=3
cap drop _merge

**# Supprimer les espaces autour des variables textes et convertir ##N/A## en ""
ds, has(type string)
foreach var of varlist `r(varlist)' {
    replace `var' = ustrregexra(`var', "\s+$", "")
    replace `var' = strltrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

cap drop commentaire
gen commentaire = ""
local contexte interview__key Prod_peche_continentale__id cle_UPI version_questionnaire R2b R2a K1 interview__status

*********D1D2. Combien dépensez-vous en CARBURANT lors d'une sortie de pêche normale de « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(4) && D1D1==1
local univers (permission==1) & (HHD_debut!="" & (Activites__4==1)) & (D1D1==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1D2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D2 : reponse manquante" if `anomalie'
    export excel `contexte' D1D2 commentaire using "$document/SD/D1D2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1D2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D2 : reponse hors univers" if `anomalie'
    export excel `contexte' D1D2 commentaire using "$document/SD/D1D2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1D2) & D1D2<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D2 : valeur negative" if `anomalie'
    export excel `contexte' D1D2 commentaire using "$document/SD/D1D2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1D3. Combien dépensez-vous en GLACE lors d'une sortie de pêche typique
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(4) && D1D1==1
local univers (permission==1) & (HHD_debut!="" & (Activites__4==1)) & (D1D1==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1D3) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D3 : reponse manquante" if `anomalie'
    export excel `contexte' D1D3 commentaire using "$document/SD/D1D3_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D3 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1D3) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D3 : reponse hors univers" if `anomalie'
    export excel `contexte' D1D3 commentaire using "$document/SD/D1D3_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D3 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1D3) & D1D3<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D3 : valeur negative" if `anomalie'
    export excel `contexte' D1D3 commentaire using "$document/SD/D1D3_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D3 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1D4. Combien dépensez-vous en SEL lors d'une sortie de pêche normale de %rostertitle% ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(4) && D1D1==1
local univers (permission==1) & (HHD_debut!="" & (Activites__4==1)) & (D1D1==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1D4) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D4 : reponse manquante" if `anomalie'
    export excel `contexte' D1D4 commentaire using "$document/SD/D1D4_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D4 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1D4) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D4 : reponse hors univers" if `anomalie'
    export excel `contexte' D1D4 commentaire using "$document/SD/D1D4_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D4 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1D4) & D1D4<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D4 : valeur negative" if `anomalie'
    export excel `contexte' D1D4 commentaire using "$document/SD/D1D4_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D4 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1D5. Combien dépensez-vous en APPATS lors d'une sortie de pêche normale de %rostertitle% ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(4) && D1D1==1
local univers (permission==1) & (HHD_debut!="" & (Activites__4==1)) & (D1D1==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1D5) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D5 : reponse manquante" if `anomalie'
    export excel `contexte' D1D5 commentaire using "$document/SD/D1D5_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D5 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1D5) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D5 : reponse hors univers" if `anomalie'
    export excel `contexte' D1D5 commentaire using "$document/SD/D1D5_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D5 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1D5) & D1D5<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D5 : valeur negative" if `anomalie'
    export excel `contexte' D1D5 commentaire using "$document/SD/D1D5_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D5 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1D6. Combien dépensez-vous pour d’autres intrants lors d'une sortie de pêche normale de %rostertitle% ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(4) && D1D1==1
local univers (permission==1) & (HHD_debut!="" & (Activites__4==1)) & (D1D1==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1D6) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D6 : reponse manquante" if `anomalie'
    export excel `contexte' D1D6 commentaire using "$document/SD/D1D6_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D6 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1D6) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D6 : reponse hors univers" if `anomalie'
    export excel `contexte' D1D6 commentaire using "$document/SD/D1D6_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D6 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1D6) & D1D6<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1D6 : valeur negative" if `anomalie'
    export excel `contexte' D1D6 commentaire using "$document/SD/D1D6_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1D6 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__4 D1D1 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Prod_peche_continentale.dta", replace


///////////////////////// ROSTER Intrants_sylviculture /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Intrants_sylviculture.dta"
if _rc use "$datain_standard/ROSTER_Intrants_sylviculture.dta", clear
else use "$standard_annexe/ROSTER_Intrants_sylviculture.dta", clear

* Cle du roster
isid interview__key Intrants_sylviculture__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__5 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SD Intrants_sylviculture 0 donnees `r(N)'   // lignes de roster sans entretien
drop if _merge!=3
cap drop _merge

**# Supprimer les espaces autour des variables textes et convertir ##N/A## en ""
ds, has(type string)
foreach var of varlist `r(varlist)' {
    replace `var' = ustrregexra(`var', "\s+$", "")
    replace `var' = strltrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

cap drop commentaire
gen commentaire = ""
local contexte interview__key Intrants_sylviculture__id cle_UPI version_questionnaire R2b R2a K1 interview__status

*********D1E2_quantite. D1E2_quantité. Quelle est la quantité totale de « %rostertitle% » utilisée durant les « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5)
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1E2_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E2_quantite : reponse manquante" if `anomalie'
    export excel `contexte' D1E2_quantite commentaire using "$document/SD/D1E2_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E2_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1E2_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E2_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' D1E2_quantite commentaire using "$document/SD/D1E2_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E2_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1E2_quantite) & D1E2_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E2_quantite : valeur negative" if `anomalie'
    export excel `contexte' D1E2_quantite commentaire using "$document/SD/D1E2_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E2_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1E2_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5) && D1E2_quantite!=null
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1)) & (!missing(D1E2_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(D1E2_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E2_unite : reponse manquante" if `anomalie'
    export excel `contexte' D1E2_unite commentaire using "$document/SD/D1E2_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E2_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1E2_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E2_unite : reponse hors univers" if `anomalie'
    export excel `contexte' D1E2_unite commentaire using "$document/SD/D1E2_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E2_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1E2_unite) & !inlist(D1E2_unite,1,2,3,4,5,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E2_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' D1E2_unite commentaire using "$document/SD/D1E2_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E2_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1E2x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5) && D1E2_unite==9
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1)) & (D1E2_unite==9)
*Etape1: Valeurs manquantes
local anomalie D1E2x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E2x : reponse manquante" if `anomalie'
    export excel `contexte' D1E2x commentaire using "$document/SD/D1E2x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E2x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D1E2x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E2x : reponse hors univers" if `anomalie'
    export excel `contexte' D1E2x commentaire using "$document/SD/D1E2x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E2x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D1E3. Où avez-vous principalement acquis « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5)
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1E3) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E3 : reponse manquante" if `anomalie'
    export excel `contexte' D1E3 commentaire using "$document/SD/D1E3_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E3 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1E3) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E3 : reponse hors univers" if `anomalie'
    export excel `contexte' D1E3 commentaire using "$document/SD/D1E3_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E3 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1E3) & !inlist(D1E3,1,2,3,4,5,6,7,8,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E3 : modalite hors domaine" if `anomalie'
    export excel `contexte' D1E3 commentaire using "$document/SD/D1E3_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E3 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1E3x. Préciser l'autre
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5) && D1E3==9
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1)) & (D1E3==9)
*Etape1: Valeurs manquantes
local anomalie D1E3x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E3x : reponse manquante" if `anomalie'
    export excel `contexte' D1E3x commentaire using "$document/SD/D1E3x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E3x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D1E3x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E3x : reponse hors univers" if `anomalie'
    export excel `contexte' D1E3x commentaire using "$document/SD/D1E3x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E3x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D1E4. Avez-vous obtenu « %rostertitle% » sous forme de cadeau ou de don ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5)
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1E4) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E4 : reponse manquante" if `anomalie'
    export excel `contexte' D1E4 commentaire using "$document/SD/D1E4_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E4 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1E4) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E4 : reponse hors univers" if `anomalie'
    export excel `contexte' D1E4 commentaire using "$document/SD/D1E4_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E4 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1E4) & !inlist(D1E4,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E4 : modalite hors domaine" if `anomalie'
    export excel `contexte' D1E4 commentaire using "$document/SD/D1E4_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E4 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1E5. Auprès de qui avez-vous principalement obtenu de cadeau/don ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5) && D1E4==1
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1)) & (D1E4==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1E5) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E5 : reponse manquante" if `anomalie'
    export excel `contexte' D1E5 commentaire using "$document/SD/D1E5_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E5 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1E5) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E5 : reponse hors univers" if `anomalie'
    export excel `contexte' D1E5 commentaire using "$document/SD/D1E5_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E5 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1E5) & !inlist(D1E5,1,2,3,4,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E5 : modalite hors domaine" if `anomalie'
    export excel `contexte' D1E5 commentaire using "$document/SD/D1E5_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E5 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1E5x. Préciser l'autre
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5) && D1E5==9
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1)) & (D1E5==9)
*Etape1: Valeurs manquantes
local anomalie D1E5x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E5x : reponse manquante" if `anomalie'
    export excel `contexte' D1E5x commentaire using "$document/SD/D1E5x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E5x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D1E5x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E5x : reponse hors univers" if `anomalie'
    export excel `contexte' D1E5x commentaire using "$document/SD/D1E5x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E5x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D1E6_quantite. D1E6. Quelle est la quantité de « %rostertitle% » reçue sous forme de cadeau ou de don ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5) && D1E4==1
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1)) & (D1E4==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1E6_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E6_quantite : reponse manquante" if `anomalie'
    export excel `contexte' D1E6_quantite commentaire using "$document/SD/D1E6_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E6_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1E6_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E6_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' D1E6_quantite commentaire using "$document/SD/D1E6_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E6_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1E6_quantite) & D1E6_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E6_quantite : valeur negative" if `anomalie'
    export excel `contexte' D1E6_quantite commentaire using "$document/SD/D1E6_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E6_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1E6_unite. Préciser l'unite
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5) && D1E6_quantite!=null
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1)) & (!missing(D1E6_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(D1E6_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E6_unite : reponse manquante" if `anomalie'
    export excel `contexte' D1E6_unite commentaire using "$document/SD/D1E6_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E6_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1E6_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E6_unite : reponse hors univers" if `anomalie'
    export excel `contexte' D1E6_unite commentaire using "$document/SD/D1E6_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E6_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1E6_unite) & !inlist(D1E6_unite,1,2,3,4,5,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E6_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' D1E6_unite commentaire using "$document/SD/D1E6_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E6_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1E6x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5) && D1E6_unite==9
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1)) & (D1E6_unite==9)
*Etape1: Valeurs manquantes
local anomalie D1E6x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E6x : reponse manquante" if `anomalie'
    export excel `contexte' D1E6x commentaire using "$document/SD/D1E6x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E6x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D1E6x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E6x : reponse hors univers" if `anomalie'
    export excel `contexte' D1E6x commentaire using "$document/SD/D1E6x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E6x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D1E7. Avez-vous acheté « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5)
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1E7) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E7 : reponse manquante" if `anomalie'
    export excel `contexte' D1E7 commentaire using "$document/SD/D1E7_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E7 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1E7) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E7 : reponse hors univers" if `anomalie'
    export excel `contexte' D1E7 commentaire using "$document/SD/D1E7_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E7 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1E7) & !inlist(D1E7,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E7 : modalite hors domaine" if `anomalie'
    export excel `contexte' D1E7 commentaire using "$document/SD/D1E7_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E7 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1E8_quantite. D1E8. Quelle est la quantité totale de %rostertitle% achetée ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5) && D1E7==1
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1)) & (D1E7==1)
*Etape1: Valeurs manquantes
local anomalie missing(D1E8_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E8_quantite : reponse manquante" if `anomalie'
    export excel `contexte' D1E8_quantite commentaire using "$document/SD/D1E8_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E8_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1E8_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E8_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' D1E8_quantite commentaire using "$document/SD/D1E8_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E8_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1E8_quantite) & D1E8_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E8_quantite : valeur negative" if `anomalie'
    export excel `contexte' D1E8_quantite commentaire using "$document/SD/D1E8_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E8_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1E8_unite. Préciser l'unite
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5) && D1E8_quantite!=null
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1)) & (!missing(D1E8_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(D1E8_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E8_unite : reponse manquante" if `anomalie'
    export excel `contexte' D1E8_unite commentaire using "$document/SD/D1E8_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E8_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1E8_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E8_unite : reponse hors univers" if `anomalie'
    export excel `contexte' D1E8_unite commentaire using "$document/SD/D1E8_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E8_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1E8_unite) & !inlist(D1E8_unite,1,2,3,4,5,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E8_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' D1E8_unite commentaire using "$document/SD/D1E8_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E8_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1E8x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(5) && D1E8_unite==9
local univers (permission==1) & (HHD_debut!="" & (Activites__5==1)) & (D1E8_unite==9)
*Etape1: Valeurs manquantes
local anomalie D1E8x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E8x : reponse manquante" if `anomalie'
    export excel `contexte' D1E8x commentaire using "$document/SD/D1E8x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E8x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D1E8x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1E8x : reponse hors univers" if `anomalie'
    export excel `contexte' D1E8x commentaire using "$document/SD/D1E8x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1E8x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__5 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Intrants_sylviculture.dta", replace


///////////////////////// ROSTER matieres_premires_industrie /////////////////////////

capture confirm file "$standard_annexe/ROSTER_matieres_premires_industrie.dta"
if _rc use "$datain_standard/ROSTER_matieres_premires_industrie.dta", clear
else use "$standard_annexe/ROSTER_matieres_premires_industrie.dta", clear

* Cle du roster
isid interview__key matieres_premires_industrie__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__6 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SD matieres_premires_industrie 0 donnees `r(N)'   // lignes de roster sans entretien
drop if _merge!=3
cap drop _merge

**# Supprimer les espaces autour des variables textes et convertir ##N/A## en ""
ds, has(type string)
foreach var of varlist `r(varlist)' {
    replace `var' = ustrregexra(`var', "\s+$", "")
    replace `var' = strltrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

cap drop commentaire
gen commentaire = ""
local contexte interview__key matieres_premires_industrie__id D1a_liste cle_UPI version_questionnaire R2b R2a K1 interview__status

*********D1b_1. D1b. Périodicité de dépenses pour acquérir les matières premières de %rostertitle%
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(6)
local univers (permission==1) & (HHD_debut!="" & (Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1b_1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1b_1 : reponse manquante" if `anomalie'
    export excel `contexte' D1b_1 commentaire using "$document/SD/D1b_1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1b_1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1b_1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1b_1 : reponse hors univers" if `anomalie'
    export excel `contexte' D1b_1 commentaire using "$document/SD/D1b_1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1b_1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1b_1) & !inlist(D1b_1,1,2,3,4,5,6)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1b_1 : modalite hors domaine" if `anomalie'
    export excel `contexte' D1b_1 commentaire using "$document/SD/D1b_1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1b_1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1c_1. D1c. Pendant combien de (%D1b_1%) durant les 3 derniers mois
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(6)
local univers (permission==1) & (HHD_debut!="" & (Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1c_1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1c_1 : reponse manquante" if `anomalie'
    export excel `contexte' D1c_1 commentaire using "$document/SD/D1c_1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1c_1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1c_1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1c_1 : reponse hors univers" if `anomalie'
    export excel `contexte' D1c_1 commentaire using "$document/SD/D1c_1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1c_1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1c_1) & D1c_1<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1c_1 : valeur negative" if `anomalie'
    export excel `contexte' D1c_1 commentaire using "$document/SD/D1c_1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1c_1 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(D1c_1) & ((D1b_1==1 & D1c_1>92) | (D1b_1==2 & D1c_1>14) | (D1b_1==3 & D1c_1>6) | (D1b_1==4 & D1c_1>3) | (D1b_1==5 & D1c_1>2) | (D1b_1==6 & D1c_1>1))
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1c_1 : nombre de periodes superieur au maximum possible sur trois mois selon D1b_1" if `anomalie'
    export excel `contexte' D1c_1 commentaire using "$document/SD/Erreur_D1c_1_periodicite.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1c_1 4 metier_propose `n'

*********D1d_1. D1d. Combien de (%rostertitle%) par (%D1b_1%)
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(6)
local univers (permission==1) & (HHD_debut!="" & (Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1d_1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1d_1 : reponse manquante" if `anomalie'
    export excel `contexte' D1d_1 commentaire using "$document/SD/D1d_1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1d_1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1d_1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1d_1 : reponse hors univers" if `anomalie'
    export excel `contexte' D1d_1 commentaire using "$document/SD/D1d_1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1d_1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1d_1) & D1d_1<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1d_1 : valeur negative" if `anomalie'
    export excel `contexte' D1d_1 commentaire using "$document/SD/D1d_1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1d_1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1d_unite. Précisez l'unité
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(6)
local univers (permission==1) & (HHD_debut!="" & (Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1d_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1d_unite : reponse manquante" if `anomalie'
    export excel `contexte' D1d_unite commentaire using "$document/SD/D1d_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1d_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1d_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1d_unite : reponse hors univers" if `anomalie'
    export excel `contexte' D1d_unite commentaire using "$document/SD/D1d_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1d_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1d_unite) & !inlist(D1d_unite,1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,24,25,26,27,28,29,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1d_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' D1d_unite commentaire using "$document/SD/D1d_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1d_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1e_1. D1e. Prix unitaire (FCFA)
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(6)
local univers (permission==1) & (HHD_debut!="" & (Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1e_1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1e_1 : reponse manquante" if `anomalie'
    export excel `contexte' D1e_1 commentaire using "$document/SD/D1e_1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1e_1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1e_1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1e_1 : reponse hors univers" if `anomalie'
    export excel `contexte' D1e_1 commentaire using "$document/SD/D1e_1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1e_1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1e_1) & D1e_1<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1e_1 : valeur negative" if `anomalie'
    export excel `contexte' D1e_1 commentaire using "$document/SD/D1e_1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1e_1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1g_1. D1g. Financement
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(6)
local univers (permission==1) & (HHD_debut!="" & (Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1g_1__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1g_1 : reponse manquante" if `anomalie'
    export excel `contexte' D1g_1__* commentaire using "$document/SD/D1g_1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1g_1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1g_1__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1g_1 : reponse hors univers" if `anomalie'
    export excel `contexte' D1g_1__* commentaire using "$document/SD/D1g_1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1g_1 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist D1g_1__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SD D1g_1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1g_AUT. Préciser l'autre source de financement
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(6) && D1g_1.Contains(8)
local univers (permission==1) & (HHD_debut!="" & (Activites__6==1)) & ((D1g_1__8==1))
*Etape1: Valeurs manquantes
local anomalie D1g_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1g_AUT : reponse manquante" if `anomalie'
    export excel `contexte' D1g_AUT commentaire using "$document/SD/D1g_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1g_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D1g_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1g_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' D1g_AUT commentaire using "$document/SD/D1g_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1g_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D1h_1. D1h. Origine (indiquer l'origine du produit)
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(6)
local univers (permission==1) & (HHD_debut!="" & (Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(D1h_1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1h_1 : reponse manquante" if `anomalie'
    export excel `contexte' D1h_1 commentaire using "$document/SD/D1h_1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1h_1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1h_1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1h_1 : reponse hors univers" if `anomalie'
    export excel `contexte' D1h_1 commentaire using "$document/SD/D1h_1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1h_1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1h_1) & !inlist(D1h_1,1,2,3,4,5,6,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1h_1 : modalite hors domaine" if `anomalie'
    export excel `contexte' D1h_1 commentaire using "$document/SD/D1h_1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1h_1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1h_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(6) && D1h_1==9
local univers (permission==1) & (HHD_debut!="" & (Activites__6==1)) & (D1h_1==9)
*Etape1: Valeurs manquantes
local anomalie D1h_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1h_AUT : reponse manquante" if `anomalie'
    export excel `contexte' D1h_AUT commentaire using "$document/SD/D1h_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1h_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D1h_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1h_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' D1h_AUT commentaire using "$document/SD/D1h_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1h_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D1i_1. D1i. Si importé, préciser le pays
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(6) && D1h_1==5
local univers (permission==1) & (HHD_debut!="" & (Activites__6==1)) & (D1h_1==5)
*Etape1: Valeurs manquantes
local anomalie missing(D1i_1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1i_1 : reponse manquante" if `anomalie'
    export excel `contexte' D1i_1 commentaire using "$document/SD/D1i_1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1i_1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D1i_1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1i_1 : reponse hors univers" if `anomalie'
    export excel `contexte' D1i_1 commentaire using "$document/SD/D1i_1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1i_1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D1i_1) & !inlist(D1i_1,1,2,3,4,5,6,7,8,88)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1i_1 : modalite hors domaine" if `anomalie'
    export excel `contexte' D1i_1 commentaire using "$document/SD/D1i_1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1i_1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D1i_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(6) && D1i_1==8
local univers (permission==1) & (HHD_debut!="" & (Activites__6==1)) & (D1i_1==8)
*Etape1: Valeurs manquantes
local anomalie D1i_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1i_AUT : reponse manquante" if `anomalie'
    export excel `contexte' D1i_AUT commentaire using "$document/SD/D1i_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1i_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D1i_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D1i_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' D1i_AUT commentaire using "$document/SD/D1i_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D1i_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__6 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_matieres_premires_industrie.dta", replace


///////////////////////// ROSTER Dep_produits_commerce /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Dep_produits_commerce.dta"
if _rc use "$datain_standard/ROSTER_Dep_produits_commerce.dta", clear
else use "$standard_annexe/ROSTER_Dep_produits_commerce.dta", clear

* Cle du roster
isid interview__key Dep_produits_commerce__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__7 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SD Dep_produits_commerce 0 donnees `r(N)'   // lignes de roster sans entretien
drop if _merge!=3
cap drop _merge

**# Supprimer les espaces autour des variables textes et convertir ##N/A## en ""
ds, has(type string)
foreach var of varlist `r(varlist)' {
    replace `var' = ustrregexra(`var', "\s+$", "")
    replace `var' = strltrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

cap drop commentaire
gen commentaire = ""
local contexte interview__key Dep_produits_commerce__id D2A_liste cle_UPI version_questionnaire R2b R2a K1 interview__status

*********D2b. Périodicité
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(7)
* La condition differe selon la version du questionnaire : univers etabli version par version. Question absente des versions [1, 2].
local univers (inlist(version_questionnaire,4) & ((permission==1) & (HHD_debut!="" & (Activites__7==1))))
*Etape1: Valeurs manquantes
local anomalie missing(D2b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2b : reponse manquante" if `anomalie'
    export excel `contexte' D2b commentaire using "$document/SD/D2b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D2b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2b : reponse hors univers" if `anomalie'
    export excel `contexte' D2b commentaire using "$document/SD/D2b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D2b) & !inlist(D2b,1,2,3,4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2b : modalite hors domaine" if `anomalie'
    export excel `contexte' D2b commentaire using "$document/SD/D2b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D2c. Pendant combien de « %D2b% » durant le dernier mois
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(7)
* La condition differe selon la version du questionnaire : univers etabli version par version. Question absente des versions [1, 2].
local univers (inlist(version_questionnaire,4) & ((permission==1) & (HHD_debut!="" & (Activites__7==1))))
*Etape1: Valeurs manquantes
local anomalie missing(D2c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2c : reponse manquante" if `anomalie'
    export excel `contexte' D2c commentaire using "$document/SD/D2c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D2c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2c : reponse hors univers" if `anomalie'
    export excel `contexte' D2c commentaire using "$document/SD/D2c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2c 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D2c) & D2c<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2c : valeur negative" if `anomalie'
    export excel `contexte' D2c commentaire using "$document/SD/D2c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2c 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(D2c) & ((D2b==1 & D2c>31) | (D2b==2 & D2c>5) | (D2b==3 & D2c>2) | (D2b==4 & D2c>1))
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2c : nombre de periodes superieur au maximum possible sur un mois selon D2b" if `anomalie'
    export excel `contexte' D2c commentaire using "$document/SD/Erreur_D2c_periodicite.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2c 4 metier_propose `n'

*********D2d. Combien de « %rostertitle% »%rostertitle% par « %D2b% » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(7)
* La condition differe selon la version du questionnaire : univers etabli version par version. Question absente des versions [1, 2].
local univers (inlist(version_questionnaire,4) & ((permission==1) & (HHD_debut!="" & (Activites__7==1))))
*Etape1: Valeurs manquantes
local anomalie missing(D2d) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2d : reponse manquante" if `anomalie'
    export excel `contexte' D2d commentaire using "$document/SD/D2d_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2d 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D2d) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2d : reponse hors univers" if `anomalie'
    export excel `contexte' D2d commentaire using "$document/SD/D2d_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2d 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D2d) & D2d<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2d : valeur negative" if `anomalie'
    export excel `contexte' D2d commentaire using "$document/SD/D2d_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2d 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D2d_unite. Précisez l'unité
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(7)
local univers (permission==1) & (HHD_debut!="" & (Activites__7==1))
*Etape1: Valeurs manquantes
local anomalie missing(D2d_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2d_unite : reponse manquante" if `anomalie'
    export excel `contexte' D2d_unite commentaire using "$document/SD/D2d_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2d_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D2d_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2d_unite : reponse hors univers" if `anomalie'
    export excel `contexte' D2d_unite commentaire using "$document/SD/D2d_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2d_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D2d_unite) & !inlist(D2d_unite,1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,24,25,26,27,28,29,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2d_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' D2d_unite commentaire using "$document/SD/D2d_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2d_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D2e. Prix unitaire (FCFA)
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(7)
local univers (permission==1) & (HHD_debut!="" & (Activites__7==1))
*Etape1: Valeurs manquantes
local anomalie missing(D2e) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2e : reponse manquante" if `anomalie'
    export excel `contexte' D2e commentaire using "$document/SD/D2e_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2e 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D2e) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2e : reponse hors univers" if `anomalie'
    export excel `contexte' D2e commentaire using "$document/SD/D2e_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2e 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D2e) & D2e<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2e : valeur negative" if `anomalie'
    export excel `contexte' D2e commentaire using "$document/SD/D2e_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2e 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D2g. Financement
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(7)
local univers (permission==1) & (HHD_debut!="" & (Activites__7==1))
*Etape1: Valeurs manquantes
local anomalie missing(D2g__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2g : reponse manquante" if `anomalie'
    export excel `contexte' D2g__* commentaire using "$document/SD/D2g_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2g 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D2g__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2g : reponse hors univers" if `anomalie'
    export excel `contexte' D2g__* commentaire using "$document/SD/D2g_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2g 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist D2g__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SD D2g 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D2g_AUT. Préciser l'autre source de financement
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(7) && D2g.Contains(8)
local univers (permission==1) & (HHD_debut!="" & (Activites__7==1)) & ((D2g__8==1))
*Etape1: Valeurs manquantes
local anomalie D2g_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2g_AUT : reponse manquante" if `anomalie'
    export excel `contexte' D2g_AUT commentaire using "$document/SD/D2g_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2g_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D2g_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2g_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' D2g_AUT commentaire using "$document/SD/D2g_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2g_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D2h. Origine (indiquer l'origine du produit)
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(7)
local univers (permission==1) & (HHD_debut!="" & (Activites__7==1))
*Etape1: Valeurs manquantes
local anomalie missing(D2h) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2h : reponse manquante" if `anomalie'
    export excel `contexte' D2h commentaire using "$document/SD/D2h_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2h 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D2h) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2h : reponse hors univers" if `anomalie'
    export excel `contexte' D2h commentaire using "$document/SD/D2h_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2h 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D2h) & !inlist(D2h,1,2,3,4,5,6,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2h : modalite hors domaine" if `anomalie'
    export excel `contexte' D2h commentaire using "$document/SD/D2h_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2h 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D2h_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(7) && D2h==9
local univers (permission==1) & (HHD_debut!="" & (Activites__7==1)) & (D2h==9)
*Etape1: Valeurs manquantes
local anomalie D2h_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2h_AUT : reponse manquante" if `anomalie'
    export excel `contexte' D2h_AUT commentaire using "$document/SD/D2h_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2h_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D2h_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2h_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' D2h_AUT commentaire using "$document/SD/D2h_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2h_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D2i. si importé, préciser le pays
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(7) && D2h==5
local univers (permission==1) & (HHD_debut!="" & (Activites__7==1)) & (D2h==5)
*Etape1: Valeurs manquantes
local anomalie missing(D2i) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2i : reponse manquante" if `anomalie'
    export excel `contexte' D2i commentaire using "$document/SD/D2i_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2i 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D2i) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2i : reponse hors univers" if `anomalie'
    export excel `contexte' D2i commentaire using "$document/SD/D2i_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2i 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D2i) & !inlist(D2i,1,2,3,4,5,6,7,8,88)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2i : modalite hors domaine" if `anomalie'
    export excel `contexte' D2i commentaire using "$document/SD/D2i_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2i 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D2i_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(7) && D2i==8
local univers (permission==1) & (HHD_debut!="" & (Activites__7==1)) & (D2i==8)
*Etape1: Valeurs manquantes
local anomalie D2i_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2i_AUT : reponse manquante" if `anomalie'
    export excel `contexte' D2i_AUT commentaire using "$document/SD/D2i_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2i_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D2i_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D2i_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' D2i_AUT commentaire using "$document/SD/D2i_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D2i_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__7 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Dep_produits_commerce.dta", replace


///////////////////////// ROSTER Dep_produits_services /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Dep_produits_services.dta"
if _rc use "$datain_standard/ROSTER_Dep_produits_services.dta", clear
else use "$standard_annexe/ROSTER_Dep_produits_services.dta", clear

* Cle du roster
isid interview__key Dep_produits_services__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__8 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SD Dep_produits_services 0 donnees `r(N)'   // lignes de roster sans entretien
drop if _merge!=3
cap drop _merge

**# Supprimer les espaces autour des variables textes et convertir ##N/A## en ""
ds, has(type string)
foreach var of varlist `r(varlist)' {
    replace `var' = ustrregexra(`var', "\s+$", "")
    replace `var' = strltrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

cap drop commentaire
gen commentaire = ""
local contexte interview__key Dep_produits_services__id D3a_liste cle_UPI version_questionnaire R2b R2a K1 interview__status

*********D3b. Périodicité de dépenses pour acquérir les matières premiières de %rostertitle%
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(8)
local univers (permission==1) & (HHD_debut!="" & (Activites__8==1))
*Etape1: Valeurs manquantes
local anomalie missing(D3b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3b : reponse manquante" if `anomalie'
    export excel `contexte' D3b commentaire using "$document/SD/D3b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D3b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3b : reponse hors univers" if `anomalie'
    export excel `contexte' D3b commentaire using "$document/SD/D3b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D3b) & !inlist(D3b,1,2,3,4,5,6)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3b : modalite hors domaine" if `anomalie'
    export excel `contexte' D3b commentaire using "$document/SD/D3b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D3c. Pendant combien de « %D3b% » durant les 3 derniers mois ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(8)
local univers (permission==1) & (HHD_debut!="" & (Activites__8==1))
*Etape1: Valeurs manquantes
local anomalie missing(D3c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3c : reponse manquante" if `anomalie'
    export excel `contexte' D3c commentaire using "$document/SD/D3c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D3c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3c : reponse hors univers" if `anomalie'
    export excel `contexte' D3c commentaire using "$document/SD/D3c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3c 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D3c) & D3c<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3c : valeur negative" if `anomalie'
    export excel `contexte' D3c commentaire using "$document/SD/D3c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3c 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(D3c) & ((D3b==1 & D3c>92) | (D3b==2 & D3c>14) | (D3b==3 & D3c>6) | (D3b==4 & D3c>3) | (D3b==5 & D3c>2) | (D3b==6 & D3c>1))
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3c : nombre de periodes superieur au maximum possible sur trois mois selon D3b" if `anomalie'
    export excel `contexte' D3c commentaire using "$document/SD/Erreur_D3c_periodicite.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3c 4 metier_propose `n'

*********D3d. Combien de « %rostertitle% » par « %D3b% » ?
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(8)
local univers (permission==1) & (HHD_debut!="" & (Activites__8==1))
*Etape1: Valeurs manquantes
local anomalie missing(D3d) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3d : reponse manquante" if `anomalie'
    export excel `contexte' D3d commentaire using "$document/SD/D3d_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3d 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D3d) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3d : reponse hors univers" if `anomalie'
    export excel `contexte' D3d commentaire using "$document/SD/D3d_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3d 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D3d) & D3d<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3d : valeur negative" if `anomalie'
    export excel `contexte' D3d commentaire using "$document/SD/D3d_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3d 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D3d_unite. Précisez l'unité
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(8)
local univers (permission==1) & (HHD_debut!="" & (Activites__8==1))
*Etape1: Valeurs manquantes
local anomalie missing(D3d_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3d_unite : reponse manquante" if `anomalie'
    export excel `contexte' D3d_unite commentaire using "$document/SD/D3d_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3d_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D3d_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3d_unite : reponse hors univers" if `anomalie'
    export excel `contexte' D3d_unite commentaire using "$document/SD/D3d_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3d_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D3d_unite) & !inlist(D3d_unite,1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,24,25,26,27,28,29,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3d_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' D3d_unite commentaire using "$document/SD/D3d_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3d_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D3e. Prix unitaire (FCFA)
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(8)
local univers (permission==1) & (HHD_debut!="" & (Activites__8==1))
*Etape1: Valeurs manquantes
local anomalie missing(D3e) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3e : reponse manquante" if `anomalie'
    export excel `contexte' D3e commentaire using "$document/SD/D3e_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3e 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D3e) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3e : reponse hors univers" if `anomalie'
    export excel `contexte' D3e commentaire using "$document/SD/D3e_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3e 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D3e) & D3e<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3e : valeur negative" if `anomalie'
    export excel `contexte' D3e commentaire using "$document/SD/D3e_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3e 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D3g. Financement
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(8)
local univers (permission==1) & (HHD_debut!="" & (Activites__8==1))
*Etape1: Valeurs manquantes
local anomalie missing(D3g__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3g : reponse manquante" if `anomalie'
    export excel `contexte' D3g__* commentaire using "$document/SD/D3g_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3g 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D3g__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3g : reponse hors univers" if `anomalie'
    export excel `contexte' D3g__* commentaire using "$document/SD/D3g_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3g 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist D3g__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SD D3g 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D3g_AUT. Préciser l'autre source de financement
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(8) && D3g.Contains(9)
local univers (permission==1) & (HHD_debut!="" & (Activites__8==1)) & ((D3g__9==1))
*Etape1: Valeurs manquantes
local anomalie D3g_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3g_AUT : reponse manquante" if `anomalie'
    export excel `contexte' D3g_AUT commentaire using "$document/SD/D3g_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3g_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D3g_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3g_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' D3g_AUT commentaire using "$document/SD/D3g_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3g_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D3h. Origine (indiquer l'origine du produit)
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(8)
local univers (permission==1) & (HHD_debut!="" & (Activites__8==1))
*Etape1: Valeurs manquantes
local anomalie missing(D3h) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3h : reponse manquante" if `anomalie'
    export excel `contexte' D3h commentaire using "$document/SD/D3h_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3h 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D3h) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3h : reponse hors univers" if `anomalie'
    export excel `contexte' D3h commentaire using "$document/SD/D3h_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3h 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D3h) & !inlist(D3h,1,2,3,4,5,6,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3h : modalite hors domaine" if `anomalie'
    export excel `contexte' D3h commentaire using "$document/SD/D3h_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3h 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D3h_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(8) && D3h==9
local univers (permission==1) & (HHD_debut!="" & (Activites__8==1)) & (D3h==9)
*Etape1: Valeurs manquantes
local anomalie D3h_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3h_AUT : reponse manquante" if `anomalie'
    export excel `contexte' D3h_AUT commentaire using "$document/SD/D3h_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3h_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D3h_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3h_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' D3h_AUT commentaire using "$document/SD/D3h_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3h_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D3i. Si importé, préciser le pays
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(8) && D3h==5
local univers (permission==1) & (HHD_debut!="" & (Activites__8==1)) & (D3h==5)
*Etape1: Valeurs manquantes
local anomalie missing(D3i) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3i : reponse manquante" if `anomalie'
    export excel `contexte' D3i commentaire using "$document/SD/D3i_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3i 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D3i) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3i : reponse hors univers" if `anomalie'
    export excel `contexte' D3i commentaire using "$document/SD/D3i_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3i 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D3i) & !inlist(D3i,1,2,3,4,5,6,7,8,88)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3i : modalite hors domaine" if `anomalie'
    export excel `contexte' D3i commentaire using "$document/SD/D3i_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3i 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D3i_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && HHD_debut!=null & Activites.Contains(8) && D3i==8
local univers (permission==1) & (HHD_debut!="" & (Activites__8==1)) & (D3i==8)
*Etape1: Valeurs manquantes
local anomalie D3i_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3i_AUT : reponse manquante" if `anomalie'
    export excel `contexte' D3i_AUT commentaire using "$document/SD/D3i_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3i_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D3i_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3i_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' D3i_AUT commentaire using "$document/SD/D3i_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3i_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__8 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Dep_produits_services.dta", replace


///////////////////////// ROSTER charges_fixes /////////////////////////

capture confirm file "$standard_annexe/ROSTER_charges_fixes.dta"
if _rc use "$datain_standard/ROSTER_charges_fixes.dta", clear
else use "$standard_annexe/ROSTER_charges_fixes.dta", clear

* Cle du roster
isid interview__key charges_fixes__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(D3__19 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SD charges_fixes 0 donnees `r(N)'   // lignes de roster sans entretien
drop if _merge!=3
cap drop _merge

**# Supprimer les espaces autour des variables textes et convertir ##N/A## en ""
ds, has(type string)
foreach var of varlist `r(varlist)' {
    replace `var' = ustrregexra(`var', "\s+$", "")
    replace `var' = strltrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

cap drop commentaire
gen commentaire = ""
local contexte interview__key charges_fixes__id cle_UPI version_questionnaire R2b R2a K1 interview__status

*********D3b_1. D3b. Périodicité
* Univers (questionnaire) : permission==1 && HHD_debut!=null && !D3.Contains(19)
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (HHD_debut!=""))) | (inlist(version_questionnaire,2,4) & ((permission==1) & (HHD_debut!="") & (!(D3__19==1))))
*Etape1: Valeurs manquantes
local anomalie missing(D3b_1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3b_1 : reponse manquante" if `anomalie'
    export excel `contexte' D3b_1 commentaire using "$document/SD/D3b_1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3b_1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D3b_1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3b_1 : reponse hors univers" if `anomalie'
    export excel `contexte' D3b_1 commentaire using "$document/SD/D3b_1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3b_1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D3b_1) & !inlist(D3b_1,1,2,3,4,5,6,7,8,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3b_1 : modalite hors domaine" if `anomalie'
    export excel `contexte' D3b_1 commentaire using "$document/SD/D3b_1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3b_1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********D3b_Aut. ? Précisez l'autre périodicité
* Univers (questionnaire) : permission==1 && HHD_debut!=null && !D3.Contains(19) && D3b_1==9
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (HHD_debut!="") & (D3b_1==9))) | (inlist(version_questionnaire,2,4) & ((permission==1) & (HHD_debut!="") & (!(D3__19==1)) & (D3b_1==9)))
*Etape1: Valeurs manquantes
local anomalie D3b_Aut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3b_Aut : reponse manquante" if `anomalie'
    export excel `contexte' D3b_Aut commentaire using "$document/SD/D3b_Aut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3b_Aut 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie D3b_Aut!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3b_Aut : reponse hors univers" if `anomalie'
    export excel `contexte' D3b_Aut commentaire using "$document/SD/D3b_Aut_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3b_Aut 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********D3f_1. Valeur (FCFA)
* Univers (questionnaire) : permission==1 && HHD_debut!=null && !D3.Contains(19)
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (HHD_debut!=""))) | (inlist(version_questionnaire,2,4) & ((permission==1) & (HHD_debut!="") & (!(D3__19==1))))
*Etape1: Valeurs manquantes
local anomalie missing(D3f_1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3f_1 : reponse manquante" if `anomalie'
    export excel `contexte' D3f_1 commentaire using "$document/SD/D3f_1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3f_1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(D3f_1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3f_1 : reponse hors univers" if `anomalie'
    export excel `contexte' D3f_1 commentaire using "$document/SD/D3f_1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3f_1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(D3f_1) & D3f_1<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3f_1 : valeur negative" if `anomalie'
    export excel `contexte' D3f_1 commentaire using "$document/SD/D3f_1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3f_1 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(D3f_1) & D3f_1<=0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "D3f_1 : charge de valeur nulle ou negative" if `anomalie'
    export excel `contexte' D3f_1 commentaire using "$document/SD/Erreur_D3f_1_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SD D3f_1 4 metier_propose `n'

cap drop commentaire _nb _lib _coche
cap drop D3__19 HHD_debut K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_charges_fixes.dta", replace
