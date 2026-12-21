
*********MIGRANTS

****Genere par tools/generer_sections.py a partir du questionnaire Survey Solutions.
****Ne pas modifier a la main : ajouter les regles dans REGLES (generer_sections.py) puis regenerer.
*=============================================

capture mkdir "$document/SJ"

use "$datain_standard/UPI_SJ_migrants.dta", clear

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

***********|||MIGRANTS******************

*Etape1: Valeurs manquantes: Est ce que ceux qui devaient repondre ont veritablement repondu?
*Etape2: Coherence des sauts: Est ce que ceux qui ont repondu devaient repondre?
*Etape3: Est ce que les reponses donnees sont celles qu'on attendait?
*Etape4: Les reponses donnees sont elles coherentes au regard des precedentes?
* Source de chaque controle : questionnaire (conditions du CAPI) ou metier_propose (a valider).
* Aucun controle ne modifie les donnees : les cas sont comptes, exportes et notes au bilan.

*********HHJ_debut. Date et heure de début
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie HHJ_debut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHJ_debut : reponse manquante" if `anomalie'
    export excel `contexte' HHJ_debut commentaire using "$document/SJ/HHJ_debut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ HHJ_debut 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHJ_debut!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHJ_debut : reponse hors univers" if `anomalie'
    export excel `contexte' HHJ_debut commentaire using "$document/SJ/HHJ_debut_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ HHJ_debut 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********J0A. L'UPI a t-elle reçu des demandes d'emploi au cours des douzes derniers mois ?
* Univers (questionnaire) : permission==1 && HHJ_debut!=null
local univers (permission==1) & (HHJ_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(J0A__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J0A : reponse manquante" if `anomalie'
    export excel `contexte' J0A__* commentaire using "$document/SJ/J0A_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J0A 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(J0A__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J0A : reponse hors univers" if `anomalie'
    export excel `contexte' J0A__* commentaire using "$document/SJ/J0A_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J0A 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist J0A__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SJ J0A 3 questionnaire `n'
*Etape4: Vraisemblance
cap drop _nb
egen _nb = rowtotal(J0A__*)
local anomalie J0A__4==1 & _nb>1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J0A : modalite exclusive (Aucune demande recue) cochee avec une autre" if `anomalie'
    export excel `contexte' J0A__* commentaire using "$document/SJ/Erreur_J0A_exclusif.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J0A 4 questionnaire `n'

*********J0B. Combien de demandes d'emploi l'UPI a t-elle reçu au cours des 12 derniers mois ?
* Univers (questionnaire) : permission==1 && !J0A.Contains(4)
local univers (permission==1) & (!(J0A__4==1))
*Etape1: Valeurs manquantes
local anomalie missing(J0B) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J0B : reponse manquante" if `anomalie'
    export excel `contexte' J0B commentaire using "$document/SJ/J0B_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J0B 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(J0B) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J0B : reponse hors univers" if `anomalie'
    export excel `contexte' J0B commentaire using "$document/SJ/J0B_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J0B 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(J0B) & J0B<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J0B : valeur negative" if `anomalie'
    export excel `contexte' J0B commentaire using "$document/SJ/J0B_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J0B 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********J1. Au cours des douze derniers mois, vous avez embauché un travailleur
* Univers (questionnaire) : permission==1 && HHJ_debut!=null
local univers (permission==1) & (HHJ_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(J1__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J1 : reponse manquante" if `anomalie'
    export excel `contexte' J1__* commentaire using "$document/SJ/J1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(J1__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J1 : reponse hors univers" if `anomalie'
    export excel `contexte' J1__* commentaire using "$document/SJ/J1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J1 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist J1__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SJ J1 3 questionnaire `n'
*Etape4: Vraisemblance
cap drop _nb
egen _nb = rowtotal(J1__*)
local anomalie J1__3==1 & _nb>1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J1 : modalite exclusive (Aucun travailleur) cochee avec une autre" if `anomalie'
    export excel `contexte' J1__* commentaire using "$document/SJ/Erreur_J1_exclusif.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J1 4 questionnaire `n'

*********J2. Pourquoi n’avez-vous pas embauché de travailleur étranger, au cours des douze derniers mois ?
* Univers (questionnaire) : permission==1 && !J1.Contains(1)
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (!(J1__2==1)))) | (inlist(version_questionnaire,2,4) & ((permission==1) & (!(J1__1==1))))
*Etape1: Valeurs manquantes
local anomalie missing(J2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J2 : reponse manquante" if `anomalie'
    export excel `contexte' J2 commentaire using "$document/SJ/J2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(J2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J2 : reponse hors univers" if `anomalie'
    export excel `contexte' J2 commentaire using "$document/SJ/J2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(J2) & !inlist(J2,1,2,3,4,5,6,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J2 : modalite hors domaine" if `anomalie'
    export excel `contexte' J2 commentaire using "$document/SJ/J2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********J2_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && J2==9
local univers (permission==1) & (J2==9)
*Etape1: Valeurs manquantes
local anomalie J2_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J2_AUT : reponse manquante" if `anomalie'
    export excel `contexte' J2_AUT commentaire using "$document/SJ/J2_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J2_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie J2_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J2_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' J2_AUT commentaire using "$document/SJ/J2_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J2_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********J3. Pourquoi avez-vous embauché un travailleur étranger, au cours des douze derniers mois ? (Raison principale)
* Univers (questionnaire) : permission==1 && J1.Contains(1)
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & ((J1__2==1)))) | (inlist(version_questionnaire,2,4) & ((permission==1) & ((J1__1==1))))
*Etape1: Valeurs manquantes
local anomalie missing(J3) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J3 : reponse manquante" if `anomalie'
    export excel `contexte' J3 commentaire using "$document/SJ/J3_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J3 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(J3) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J3 : reponse hors univers" if `anomalie'
    export excel `contexte' J3 commentaire using "$document/SJ/J3_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J3 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(J3) & !inlist(J3,1,2,3,4,5,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J3 : modalite hors domaine" if `anomalie'
    export excel `contexte' J3 commentaire using "$document/SJ/J3_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J3 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********J3_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && J3==9
local univers (permission==1) & (J3==9)
*Etape1: Valeurs manquantes
local anomalie J3_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J3_AUT : reponse manquante" if `anomalie'
    export excel `contexte' J3_AUT commentaire using "$document/SJ/J3_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J3_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie J3_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "J3_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' J3_AUT commentaire using "$document/SJ/J3_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ J3_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********HHJ_fin. Date et heure de fin
* Univers (questionnaire) : permission==1 && HHJ_debut!=null
local univers (permission==1) & (HHJ_debut!="")
*Etape1: Valeurs manquantes
local anomalie HHJ_fin=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHJ_fin : reponse manquante" if `anomalie'
    export excel `contexte' HHJ_fin commentaire using "$document/SJ/HHJ_fin_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ HHJ_fin 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHJ_fin!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHJ_fin : reponse hors univers" if `anomalie'
    export excel `contexte' HHJ_fin commentaire using "$document/SJ/HHJ_fin_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SJ HHJ_fin 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche n_mainoeuvre n_chefs ca_rosters
cap drop K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_upi/UPI_SJ_migrants.dta", replace
