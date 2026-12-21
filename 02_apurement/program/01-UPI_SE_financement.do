
*********FINANCEMENT ET ENDETTEMENT

****Genere par tools/generer_sections.py a partir du questionnaire Survey Solutions.
****Ne pas modifier a la main : ajouter les regles dans REGLES (generer_sections.py) puis regenerer.
*=============================================

capture mkdir "$document/SE"

use "$datain_standard/UPI_SE_financement.dta", clear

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

***********|||FINANCEMENT ET ENDETTEMENT******************

*Etape1: Valeurs manquantes: Est ce que ceux qui devaient repondre ont veritablement repondu?
*Etape2: Coherence des sauts: Est ce que ceux qui ont repondu devaient repondre?
*Etape3: Est ce que les reponses donnees sont celles qu'on attendait?
*Etape4: Les reponses donnees sont elles coherentes au regard des precedentes?
* Source de chaque controle : questionnaire (conditions du CAPI) ou metier_propose (a valider).
* Aucun controle ne modifie les donnees : les cas sont comptes, exportes et notes au bilan.

*********HHE_debut. Date et heure de début
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie HHE_debut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHE_debut : reponse manquante" if `anomalie'
    export excel `contexte' HHE_debut commentaire using "$document/SE/HHE_debut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE HHE_debut 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHE_debut!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHE_debut : reponse hors univers" if `anomalie'
    export excel `contexte' HHE_debut commentaire using "$document/SE/HHE_debut_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE HHE_debut 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********E1a. Avez-vous déjà demandé et reçu un prêt auprès d’une banque ou une institution de microfinance ?
* Univers (questionnaire) : permission==1 && HHE_debut!=null
local univers (permission==1) & (HHE_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(E1a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1a : reponse manquante" if `anomalie'
    export excel `contexte' E1a commentaire using "$document/SE/E1a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E1a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1a : reponse hors univers" if `anomalie'
    export excel `contexte' E1a commentaire using "$document/SE/E1a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E1a) & !inlist(E1a,1,2,3,4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1a : modalite hors domaine" if `anomalie'
    export excel `contexte' E1a commentaire using "$document/SE/E1a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********E1b. Pour quelle raison principale, n'avez-vous pas demandé de prêts ?
* Univers (questionnaire) : permission==1 && E1a==4
local univers (permission==1) & (E1a==4)
*Etape1: Valeurs manquantes
local anomalie missing(E1b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1b : reponse manquante" if `anomalie'
    export excel `contexte' E1b commentaire using "$document/SE/E1b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E1b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1b : reponse hors univers" if `anomalie'
    export excel `contexte' E1b commentaire using "$document/SE/E1b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E1b) & !inlist(E1b,1,2,3,4,5,6,7,8,9,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1b : modalite hors domaine" if `anomalie'
    export excel `contexte' E1b commentaire using "$document/SE/E1b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********E1b_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && E1b==99
local univers (permission==1) & (E1b==99)
*Etape1: Valeurs manquantes
local anomalie E1b_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1b_AUT : reponse manquante" if `anomalie'
    export excel `contexte' E1b_AUT commentaire using "$document/SE/E1b_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1b_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie E1b_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1b_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' E1b_AUT commentaire using "$document/SE/E1b_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1b_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********E1c. Pourquoi la demande de crédit a été refusée ? (raison principale)
* Univers (questionnaire) : permission==1 && E1a==3
local univers (permission==1) & (E1a==3)
*Etape1: Valeurs manquantes
local anomalie missing(E1c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1c : reponse manquante" if `anomalie'
    export excel `contexte' E1c commentaire using "$document/SE/E1c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E1c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1c : reponse hors univers" if `anomalie'
    export excel `contexte' E1c commentaire using "$document/SE/E1c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1c 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E1c) & !inlist(E1c,1,2,3,4,5,8,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1c : modalite hors domaine" if `anomalie'
    export excel `contexte' E1c commentaire using "$document/SE/E1c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1c 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********E1c_Aut. Préciser l'autre raison
* Univers (questionnaire) : permission==1 && E1c==9
local univers (permission==1) & (E1c==9)
*Etape1: Valeurs manquantes
local anomalie E1c_Aut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1c_Aut : reponse manquante" if `anomalie'
    export excel `contexte' E1c_Aut commentaire using "$document/SE/E1c_Aut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1c_Aut 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie E1c_Aut!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1c_Aut : reponse hors univers" if `anomalie'
    export excel `contexte' E1c_Aut commentaire using "$document/SE/E1c_Aut_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1c_Aut 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********E1d. Connaissez-vous les types de services/crédits proposés par ces institutions de crédits ?
* Univers (questionnaire) : permission==1 && HHE_debut!=null
local univers (permission==1) & (HHE_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(E1d) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1d : reponse manquante" if `anomalie'
    export excel `contexte' E1d commentaire using "$document/SE/E1d_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1d 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E1d) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1d : reponse hors univers" if `anomalie'
    export excel `contexte' E1d commentaire using "$document/SE/E1d_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1d 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E1d) & !inlist(E1d,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E1d : modalite hors domaine" if `anomalie'
    export excel `contexte' E1d commentaire using "$document/SE/E1d_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E1d 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********E2. Au cours des « 12 derniers mois », avez-vous emprunté de l'argent pour faire fonctionner votre établissement ?
* Univers (questionnaire) : permission==1 && HHE_debut!=null
local univers (permission==1) & (HHE_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(E2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2 : reponse manquante" if `anomalie'
    export excel `contexte' E2 commentaire using "$document/SE/E2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2 : reponse hors univers" if `anomalie'
    export excel `contexte' E2 commentaire using "$document/SE/E2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E2) & !inlist(E2,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2 : modalite hors domaine" if `anomalie'
    export excel `contexte' E2 commentaire using "$document/SE/E2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********E2a. Quel est l'origine des fonds ?
* Univers (questionnaire) : permission==1 && E2==1
local univers (permission==1) & (E2==1)
*Etape1: Valeurs manquantes
local anomalie missing(E2a__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2a : reponse manquante" if `anomalie'
    export excel `contexte' E2a__* commentaire using "$document/SE/E2a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E2a__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2a : reponse hors univers" if `anomalie'
    export excel `contexte' E2a__* commentaire using "$document/SE/E2a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2a 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist E2a__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SE E2a 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie inlist(E1a,3,4) & (E2a__5==1 | E2a__6==1)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2a : pret d'une banque ou microfinance alors que E1a indique rien recu ou jamais demande. Attention : dans les versions 1 a 4 du questionnaire, la validation du CAPI sur E2a est mal ecrite et signale a tort des reponses correctes ; une erreur Survey Solutions sur E2a dans ces versions n'est pas une erreur grave et ne justifie pas un rejet. Validation corrigee dans la Vers 11" if `anomalie'
    export excel `contexte' E2a__* E1a commentaire using "$document/SE/Erreur_E2a_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2a 4 questionnaire `n'

*********E2a_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && E2a.ContainsAny(9)
local univers (permission==1) & ((E2a__9==1))
*Etape1: Valeurs manquantes
local anomalie E2a_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2a_AUT : reponse manquante" if `anomalie'
    export excel `contexte' E2a_AUT commentaire using "$document/SE/E2a_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2a_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie E2a_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2a_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' E2a_AUT commentaire using "$document/SE/E2a_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2a_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********E5a. En dehors des institutions précédemment évoquées (banques, institutions de micro-crédits), connaissez-vous d'autres structures d'appui aux petites ent
* Univers (questionnaire) : permission==1 && HHE_debut!=null
local univers (permission==1) & (HHE_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(E5a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5a : reponse manquante" if `anomalie'
    export excel `contexte' E5a commentaire using "$document/SE/E5a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E5a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5a : reponse hors univers" if `anomalie'
    export excel `contexte' E5a commentaire using "$document/SE/E5a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E5a) & !inlist(E5a,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5a : modalite hors domaine" if `anomalie'
    export excel `contexte' E5a commentaire using "$document/SE/E5a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********E5b. Quelles sont les institutions / structures d'appui que vous connaissez
* Univers (questionnaire) : permission==1 && E5a==1
local univers (permission==1) & (E5a==1)
*Etape1: Valeurs manquantes
local anomalie E5b__0=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5b : reponse manquante" if `anomalie'
    export excel `contexte' E5b__0 commentaire using "$document/SE/E5b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie E5b__0!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5b : reponse hors univers" if `anomalie'
    export excel `contexte' E5b__0 commentaire using "$document/SE/E5b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5b 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********E5b1. Avez-vous solliciter des services auprès de ces institutions au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && E5a==1
local univers (permission==1) & (E5a==1)
*Etape1: Valeurs manquantes
local anomalie missing(E5b1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5b1 : reponse manquante" if `anomalie'
    export excel `contexte' E5b1 commentaire using "$document/SE/E5b1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5b1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E5b1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5b1 : reponse hors univers" if `anomalie'
    export excel `contexte' E5b1 commentaire using "$document/SE/E5b1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5b1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E5b1) & !inlist(E5b1,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5b1 : modalite hors domaine" if `anomalie'
    export excel `contexte' E5b1 commentaire using "$document/SE/E5b1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5b1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********HHE_fin. Date et heure de fin
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie HHE_fin=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHE_fin : reponse manquante" if `anomalie'
    export excel `contexte' HHE_fin commentaire using "$document/SE/HHE_fin_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE HHE_fin 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHE_fin!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHE_fin : reponse hors univers" if `anomalie'
    export excel `contexte' HHE_fin commentaire using "$document/SE/HHE_fin_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE HHE_fin 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche n_mainoeuvre n_chefs ca_rosters
cap drop K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_upi/UPI_SE_financement.dta", replace


///////////////////////// ROSTER Origine_fin /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Origine_fin.dta"
if _rc use "$datain_standard/ROSTER_Origine_fin.dta", clear
else use "$standard_annexe/ROSTER_Origine_fin.dta", clear

* Cle du roster
isid interview__key Origine_fin__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(E2 K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SE Origine_fin 0 donnees `r(N)'   // lignes de roster sans entretien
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
local contexte interview__key Origine_fin__id cle_UPI version_questionnaire R2b R2a K1 interview__status

*********E2b. Montant total (FCFA)
* Univers (questionnaire) : permission==1 && E2==1
local univers (permission==1) & (E2==1)
*Etape1: Valeurs manquantes
local anomalie missing(E2b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2b : reponse manquante" if `anomalie'
    export excel `contexte' E2b commentaire using "$document/SE/E2b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E2b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2b : reponse hors univers" if `anomalie'
    export excel `contexte' E2b commentaire using "$document/SE/E2b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E2b) & E2b<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2b : valeur negative" if `anomalie'
    export excel `contexte' E2b commentaire using "$document/SE/E2b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********E2c. Usage du crédit
* Univers (questionnaire) : permission==1 && E2==1
local univers (permission==1) & (E2==1)
*Etape1: Valeurs manquantes
local anomalie missing(E2c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2c : reponse manquante" if `anomalie'
    export excel `contexte' E2c commentaire using "$document/SE/E2c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E2c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2c : reponse hors univers" if `anomalie'
    export excel `contexte' E2c commentaire using "$document/SE/E2c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2c 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E2c) & !inlist(E2c,1,2,3,4,5,6,7,8,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2c : modalite hors domaine" if `anomalie'
    export excel `contexte' E2c commentaire using "$document/SE/E2c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2c 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********E2c_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && E2==1 && E2c==9
local univers (permission==1) & (E2==1) & (E2c==9)
*Etape1: Valeurs manquantes
local anomalie E2c_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2c_AUT : reponse manquante" if `anomalie'
    export excel `contexte' E2c_AUT commentaire using "$document/SE/E2c_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2c_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie E2c_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2c_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' E2c_AUT commentaire using "$document/SE/E2c_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2c_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********E2d. Quel est le type de contrat/accord conclut pour le crédit
* Univers (questionnaire) : permission==1 && E2==1
local univers (permission==1) & (E2==1)
*Etape1: Valeurs manquantes
local anomalie missing(E2d) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2d : reponse manquante" if `anomalie'
    export excel `contexte' E2d commentaire using "$document/SE/E2d_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2d 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E2d) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2d : reponse hors univers" if `anomalie'
    export excel `contexte' E2d commentaire using "$document/SE/E2d_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2d 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E2d) & !inlist(E2d,1,2,3,4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2d : modalite hors domaine" if `anomalie'
    export excel `contexte' E2d commentaire using "$document/SE/E2d_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2d 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********E2e. Quel est le mode de remboursement du crédit - « %rostertitle% »
* Univers (questionnaire) : permission==1 && E2==1
local univers (permission==1) & (E2==1)
*Etape1: Valeurs manquantes
local anomalie missing(E2e) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2e : reponse manquante" if `anomalie'
    export excel `contexte' E2e commentaire using "$document/SE/E2e_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2e 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E2e) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2e : reponse hors univers" if `anomalie'
    export excel `contexte' E2e commentaire using "$document/SE/E2e_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2e 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E2e) & !inlist(E2e,1,2,3,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2e : modalite hors domaine" if `anomalie'
    export excel `contexte' E2e commentaire using "$document/SE/E2e_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2e 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********E2e_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && E2==1 && E2e==9
local univers (permission==1) & (E2==1) & (E2e==9)
*Etape1: Valeurs manquantes
local anomalie E2e_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2e_AUT : reponse manquante" if `anomalie'
    export excel `contexte' E2e_AUT commentaire using "$document/SE/E2e_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2e_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie E2e_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2e_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' E2e_AUT commentaire using "$document/SE/E2e_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2e_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********E2f. Pendant combien de temps le crédit doit-il être remboursé ?
* Univers (questionnaire) : permission==1 && E2==1
local univers (permission==1) & (E2==1)
*Etape1: Valeurs manquantes
local anomalie missing(E2f) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2f : reponse manquante" if `anomalie'
    export excel `contexte' E2f commentaire using "$document/SE/E2f_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2f 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E2f) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2f : reponse hors univers" if `anomalie'
    export excel `contexte' E2f commentaire using "$document/SE/E2f_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2f 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E2f) & E2f<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2f : valeur negative" if `anomalie'
    export excel `contexte' E2f commentaire using "$document/SE/E2f_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2f 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********E2fa. Veuillez indiquer l'unité de temps
* Univers (questionnaire) : permission==1 && E2==1
local univers (permission==1) & (E2==1)
*Etape1: Valeurs manquantes
local anomalie missing(E2fa) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2fa : reponse manquante" if `anomalie'
    export excel `contexte' E2fa commentaire using "$document/SE/E2fa_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2fa 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E2fa) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2fa : reponse hors univers" if `anomalie'
    export excel `contexte' E2fa commentaire using "$document/SE/E2fa_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2fa 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E2fa) & !inlist(E2fa,1,2,3,4,5,6,7,8)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2fa : modalite hors domaine" if `anomalie'
    export excel `contexte' E2fa commentaire using "$document/SE/E2fa_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2fa 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********E2g. Quel est le montant total à rembourser (FCFA) ?
* Univers (questionnaire) : permission==1 && E2==1
local univers (permission==1) & (E2==1)
*Etape1: Valeurs manquantes
local anomalie missing(E2g) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2g : reponse manquante" if `anomalie'
    export excel `contexte' E2g commentaire using "$document/SE/E2g_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2g 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E2g) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2g : reponse hors univers" if `anomalie'
    export excel `contexte' E2g commentaire using "$document/SE/E2g_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2g 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E2g) & E2g<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2g : valeur negative" if `anomalie'
    export excel `contexte' E2g commentaire using "$document/SE/E2g_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2g 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(E2g) & E2g<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2g : montant a rembourser negatif" if `anomalie'
    export excel `contexte' E2g commentaire using "$document/SE/Erreur_E2g_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2g 4 questionnaire `n'
local anomalie !missing(E2g) & !missing(E2b) & E2g<E2b & E2e!=3
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2g : montant a rembourser inferieur au montant emprunte (E2b)" if `anomalie'
    export excel `contexte' E2g commentaire using "$document/SE/Erreur_E2g_E2b_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2g 4 metier_propose `n'

*********E2h. Quel est le montant déjà remboursé depuis l'acquisition du crédit ?
* Univers (questionnaire) : permission==1 && E2==1
local univers (permission==1) & (E2==1)
*Etape1: Valeurs manquantes
local anomalie missing(E2h) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2h : reponse manquante" if `anomalie'
    export excel `contexte' E2h commentaire using "$document/SE/E2h_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2h 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E2h) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2h : reponse hors univers" if `anomalie'
    export excel `contexte' E2h commentaire using "$document/SE/E2h_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2h 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E2h) & E2h<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2h : valeur negative" if `anomalie'
    export excel `contexte' E2h commentaire using "$document/SE/E2h_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2h 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(E2h) & !missing(E2g) & E2h>E2g
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2h : montant deja rembourse superieur au montant a rembourser (E2g)" if `anomalie'
    export excel `contexte' E2h commentaire using "$document/SE/Erreur_E2h_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2h 4 metier_propose `n'

*********E2i. Quelles difficultés rencontrez-vous dans le remboursement du crédit ?
* Univers (questionnaire) : permission==1 && E2==1
local univers (permission==1) & (E2==1)
*Etape1: Valeurs manquantes
local anomalie missing(E2i__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2i : reponse manquante" if `anomalie'
    export excel `contexte' E2i__* commentaire using "$document/SE/E2i_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2i 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E2i__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2i : reponse hors univers" if `anomalie'
    export excel `contexte' E2i__* commentaire using "$document/SE/E2i_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2i 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist E2i__* {
    count if !missing(`v') & `v'<0
    local n = `n' + r(N)
}
bilan_ajout SE E2i 3 questionnaire `n'
*Etape4: Vraisemblance
cap drop _nb
egen _nb = rowtotal(E2i__*)
local anomalie E2i__1==1 & _nb>1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2i : modalite exclusive (Aucune difficulte) cochee avec une autre" if `anomalie'
    export excel `contexte' E2i__* commentaire using "$document/SE/Erreur_E2i_exclusif.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2i 4 questionnaire `n'

*********E2i_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && E2==1 && E2i.Contains(9)
local univers (permission==1) & (E2==1) & ((E2i__9==1))
*Etape1: Valeurs manquantes
local anomalie E2i_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2i_AUT : reponse manquante" if `anomalie'
    export excel `contexte' E2i_AUT commentaire using "$document/SE/E2i_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2i_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie E2i_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2i_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' E2i_AUT commentaire using "$document/SE/E2i_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2i_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********E2j. Comment pensez-vous que ce crédit a affecté votre activité ?
* Univers (questionnaire) : permission==1 && E2==1
local univers (permission==1) & (E2==1)
*Etape1: Valeurs manquantes
local anomalie missing(E2j__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2j : reponse manquante" if `anomalie'
    export excel `contexte' E2j__* commentaire using "$document/SE/E2j_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2j 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E2j__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2j : reponse hors univers" if `anomalie'
    export excel `contexte' E2j__* commentaire using "$document/SE/E2j_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2j 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist E2j__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SE E2j 3 questionnaire `n'
*Etape4: Vraisemblance
cap drop _nb
egen _nb = rowtotal(E2j__*)
local anomalie E2j__9==1 & _nb>1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2j : modalite exclusive (Aucun veritable changement) cochee avec une autre" if `anomalie'
    export excel `contexte' E2j__* commentaire using "$document/SE/Erreur_E2j_exclusif.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2j 4 questionnaire `n'

*********E2j_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && E2==1 && E2j.Contains(99)
local univers (permission==1) & (E2==1) & ((E2j__99==1))
*Etape1: Valeurs manquantes
local anomalie E2j_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2j_AUT : reponse manquante" if `anomalie'
    export excel `contexte' E2j_AUT commentaire using "$document/SE/E2j_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2j_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie E2j_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E2j_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' E2j_AUT commentaire using "$document/SE/E2j_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E2j_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop E2 K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Origine_fin.dta", replace


///////////////////////// ROSTER Service /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Service.dta"
if _rc use "$datain_standard/ROSTER_Service.dta", clear
else use "$standard_annexe/ROSTER_Service.dta", clear

* Cle du roster
isid interview__key Service__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(E5b1 K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SE Service 0 donnees `r(N)'   // lignes de roster sans entretien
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
local contexte interview__key Service__id E5b cle_UPI version_questionnaire R2b R2a K1 interview__status

*********E5ca. Quels services avez-vous solliciter auprès de ces intitutions ?
* Univers (questionnaire) : permission==1 && E5b1==1
local univers (permission==1) & (E5b1==1)
*Etape1: Valeurs manquantes
local anomalie E5ca__0=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5ca : reponse manquante" if `anomalie'
    export excel `contexte' E5ca__0 commentaire using "$document/SE/E5ca_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5ca 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie E5ca__0!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5ca : reponse hors univers" if `anomalie'
    export excel `contexte' E5ca__0 commentaire using "$document/SE/E5ca_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5ca 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop E5b1 K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Service.dta", replace


///////////////////////// ROSTER Servie_detail /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Servie_detail.dta"
if _rc use "$datain_standard/ROSTER_Servie_detail.dta", clear
else use "$standard_annexe/ROSTER_Servie_detail.dta", clear

* Cle du roster
isid interview__key Service__id Servie_detail__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(E5b1 K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SE Servie_detail 0 donnees `r(N)'   // lignes de roster sans entretien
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
local contexte interview__key Service__id Servie_detail__id E5ca cle_UPI version_questionnaire R2b R2a K1 interview__status

*********E5cb. Pour les services sollicités, avez-vous reçu une réponse favorable ?
* Univers (questionnaire) : permission==1 && E5b1==1
local univers (permission==1) & (E5b1==1)
*Etape1: Valeurs manquantes
local anomalie missing(E5cb) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5cb : reponse manquante" if `anomalie'
    export excel `contexte' E5cb commentaire using "$document/SE/E5cb_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5cb 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E5cb) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5cb : reponse hors univers" if `anomalie'
    export excel `contexte' E5cb commentaire using "$document/SE/E5cb_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5cb 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E5cb) & !inlist(E5cb,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5cb : modalite hors domaine" if `anomalie'
    export excel `contexte' E5cb commentaire using "$document/SE/E5cb_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5cb 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********E5d1. Dans quelle mesure êtes-vous satisfait(e) de la réponse obtenue à votre demande de service ?
* Univers (questionnaire) : permission==1 && E5b1==1
local univers (permission==1) & (E5b1==1)
*Etape1: Valeurs manquantes
local anomalie missing(E5d1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5d1 : reponse manquante" if `anomalie'
    export excel `contexte' E5d1 commentaire using "$document/SE/E5d1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5d1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E5d1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5d1 : reponse hors univers" if `anomalie'
    export excel `contexte' E5d1 commentaire using "$document/SE/E5d1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5d1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(E5d1) & !inlist(E5d1,1,2,3,4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5d1 : modalite hors domaine" if `anomalie'
    export excel `contexte' E5d1 commentaire using "$document/SE/E5d1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5d1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********E5d2. Quelles étaient les raisons de l’insatisfaction
* Univers (questionnaire) : permission==1 && E5b1==1 && E5d1!=1
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (E5b1==1) & (E5d1==3))) | (inlist(version_questionnaire,2,4) & ((permission==1) & (E5b1==1) & (E5d1!=1)))
*Etape1: Valeurs manquantes
local anomalie missing(E5d2__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5d2 : reponse manquante" if `anomalie'
    export excel `contexte' E5d2__* commentaire using "$document/SE/E5d2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5d2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(E5d2__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5d2 : reponse hors univers" if `anomalie'
    export excel `contexte' E5d2__* commentaire using "$document/SE/E5d2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5d2 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist E5d2__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SE E5d2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********E5d2_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && E5b1==1 && E5d2.ContainsAny(9)
local univers (permission==1) & (E5b1==1) & ((E5d2__9==1))
*Etape1: Valeurs manquantes
local anomalie E5d2_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5d2_AUT : reponse manquante" if `anomalie'
    export excel `contexte' E5d2_AUT commentaire using "$document/SE/E5d2_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5d2_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie E5d2_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "E5d2_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' E5d2_AUT commentaire using "$document/SE/E5d2_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SE E5d2_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop E5b1 K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Servie_detail.dta", replace
