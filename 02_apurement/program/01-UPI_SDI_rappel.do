
*********ACCORD POUR UN RAPPEL DE VERIFICATION

****Genere par tools/generer_sections.py a partir du questionnaire Survey Solutions.
****Ne pas modifier a la main : ajouter les regles dans REGLES (generer_sections.py) puis regenerer.
*=============================================

capture mkdir "$document/SDI"

use "$datain_standard/UPI_SDI_rappel.dta", clear

*****Appel des autres variables (contexte des rapports et conditions d'activation)
cap drop _merge
merge 1:1 interview__key using "$brute_upi_work", keepusing(K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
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

***********|||ACCORD POUR UN RAPPEL DE VERIFICATION******************

*Etape1: Valeurs manquantes: Est ce que ceux qui devaient repondre ont veritablement repondu?
*Etape2: Coherence des sauts: Est ce que ceux qui ont repondu devaient repondre?
*Etape3: Est ce que les reponses donnees sont celles qu'on attendait?
*Etape4: Les reponses donnees sont elles coherentes au regard des precedentes?
* Source de chaque controle : questionnaire (conditions du CAPI) ou metier_propose (a valider).
* Aucun controle ne modifie les donnees : les cas sont comptes, exportes et notes au bilan.

*********HHDI_debut. Date et heure de début
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie HHDI_debut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHDI_debut : reponse manquante" if `anomalie'
    export excel `contexte' HHDI_debut commentaire using "$document/SDI/HHDI_debut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SDI HHDI_debut 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHDI_debut!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHDI_debut : reponse hors univers" if `anomalie'
    export excel `contexte' HHDI_debut commentaire using "$document/SDI/HHDI_debut_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SDI HHDI_debut 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********DI1. Un superviseur de l’ANStat peut vous rappeler pour vérifier quelques réponses. Acceptez-vous d’être rappelé(e) ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(DI1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "DI1 : reponse manquante" if `anomalie'
    export excel `contexte' DI1 commentaire using "$document/SDI/DI1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SDI DI1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(DI1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "DI1 : reponse hors univers" if `anomalie'
    export excel `contexte' DI1 commentaire using "$document/SDI/DI1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SDI DI1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(DI1) & !inlist(DI1,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "DI1 : modalite hors domaine" if `anomalie'
    export excel `contexte' DI1 commentaire using "$document/SDI/DI1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SDI DI1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********DI2A. À quel numéro pouvons-nous vous joindre ? CONTACT 1
* Univers (questionnaire) : permission==1 && DI1==1
local univers (permission==1) & (DI1==1)
*Etape1: Valeurs manquantes
local anomalie DI2A=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "DI2A : reponse manquante" if `anomalie'
    export excel `contexte' DI2A commentaire using "$document/SDI/DI2A_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SDI DI2A 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie DI2A!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "DI2A : reponse hors univers" if `anomalie'
    export excel `contexte' DI2A commentaire using "$document/SDI/DI2A_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SDI DI2A 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********DI2A_2. Avez-vous un second contact sur lequel nous pouvons vous joindre ?
* Univers (questionnaire) : permission==1 && DI1==1 && DI2A!=null
local univers (permission==1) & (DI1==1 & DI2A!="")
*Etape1: Valeurs manquantes
local anomalie missing(DI2A_2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "DI2A_2 : reponse manquante" if `anomalie'
    export excel `contexte' DI2A_2 commentaire using "$document/SDI/DI2A_2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SDI DI2A_2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(DI2A_2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "DI2A_2 : reponse hors univers" if `anomalie'
    export excel `contexte' DI2A_2 commentaire using "$document/SDI/DI2A_2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SDI DI2A_2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(DI2A_2) & !inlist(DI2A_2,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "DI2A_2 : modalite hors domaine" if `anomalie'
    export excel `contexte' DI2A_2 commentaire using "$document/SDI/DI2A_2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SDI DI2A_2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********DI2B. À quel numéro pouvons-nous vous joindre ? CONTACT 2
* Univers (questionnaire) : permission==1 && DI2A_2==1 && DI1==1
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (DI2A_2==2 & DI1==1))) | (inlist(version_questionnaire,2,4) & ((permission==1) & (DI2A_2==1 & DI1==1)))
*Etape1: Valeurs manquantes
local anomalie DI2B=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "DI2B : reponse manquante" if `anomalie'
    export excel `contexte' DI2B commentaire using "$document/SDI/DI2B_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SDI DI2B 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie DI2B!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "DI2B : reponse hors univers" if `anomalie'
    export excel `contexte' DI2B commentaire using "$document/SDI/DI2B_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SDI DI2B 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********HHDI_fin. Date et heure de fin
* Univers (questionnaire) : permission==1 && HHDI_debut!=null
local univers (permission==1) & (HHDI_debut!="")
*Etape1: Valeurs manquantes
local anomalie HHDI_fin=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHDI_fin : reponse manquante" if `anomalie'
    export excel `contexte' HHDI_fin commentaire using "$document/SDI/HHDI_fin_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SDI HHDI_fin 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHDI_fin!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHDI_fin : reponse hors univers" if `anomalie'
    export excel `contexte' HHDI_fin commentaire using "$document/SDI/HHDI_fin_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SDI HHDI_fin 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche n_mainoeuvre n_chefs ca_rosters
cap drop K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_upi/UPI_SDI_rappel.dta", replace
