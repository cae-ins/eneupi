
*********SECURITE SOCIALE

****Genere par tools/generer_sections.py a partir du questionnaire Survey Solutions.
****Ne pas modifier a la main : ajouter les regles dans REGLES (generer_sections.py) puis regenerer.
*=============================================

capture mkdir "$document/SI"

use "$datain_standard/UPI_SI_securite_sociale.dta", clear

*****Appel des autres variables (contexte des rapports et conditions d'activation)
cap drop _merge
merge 1:1 interview__key using "$brute_upi_work", keepusing(A8b K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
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

***********|||SECURITE SOCIALE******************

*Etape1: Valeurs manquantes: Est ce que ceux qui devaient repondre ont veritablement repondu?
*Etape2: Coherence des sauts: Est ce que ceux qui ont repondu devaient repondre?
*Etape3: Est ce que les reponses donnees sont celles qu'on attendait?
*Etape4: Les reponses donnees sont elles coherentes au regard des precedentes?
* Source de chaque controle : questionnaire (conditions du CAPI) ou metier_propose (a valider).
* Aucun controle ne modifie les donnees : les cas sont comptes, exportes et notes au bilan.

*********HHI_debut. Date et heure de début
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie HHI_debut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHI_debut : reponse manquante" if `anomalie'
    export excel `contexte' HHI_debut commentaire using "$document/SI/HHI_debut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI HHI_debut 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHI_debut!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHI_debut : reponse hors univers" if `anomalie'
    export excel `contexte' HHI_debut commentaire using "$document/SI/HHI_debut_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI HHI_debut 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********I1a. Etes-vous personnellement favorable à rejoindre un système de cotisation sociale existant pour ceux qui exercent des métiers comme vous ?
* Univers (questionnaire) : permission==1 && HHI_debut!=null
local univers (permission==1) & (HHI_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(I1a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I1a : reponse manquante" if `anomalie'
    export excel `contexte' I1a commentaire using "$document/SI/I1a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I1a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I1a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I1a : reponse hors univers" if `anomalie'
    export excel `contexte' I1a commentaire using "$document/SI/I1a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I1a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(I1a) & !inlist(I1a,1,2,3,4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I1a : modalite hors domaine" if `anomalie'
    export excel `contexte' I1a commentaire using "$document/SI/I1a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I1a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********I1. Etes-vous personnellement favorable à la création d'un système de cotisation sociale et de protection pour ceux qui exercent des métiers comme vous ?
* Univers (questionnaire) : permission==1 && HHI_debut!=null
local univers (permission==1) & (HHI_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(I1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I1 : reponse manquante" if `anomalie'
    export excel `contexte' I1 commentaire using "$document/SI/I1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I1 : reponse hors univers" if `anomalie'
    export excel `contexte' I1 commentaire using "$document/SI/I1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(I1) & !inlist(I1,1,2,3,4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I1 : modalite hors domaine" if `anomalie'
    export excel `contexte' I1 commentaire using "$document/SI/I1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********I2. Quel doit être selon vous le statut d'un tel système de cotisation sociale et de protection ?
* Univers (questionnaire) : permission==1 && I1.InList(1,2)
local univers (permission==1) & (inlist(I1,1,2))
*Etape1: Valeurs manquantes
local anomalie missing(I2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I2 : reponse manquante" if `anomalie'
    export excel `contexte' I2 commentaire using "$document/SI/I2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I2 : reponse hors univers" if `anomalie'
    export excel `contexte' I2 commentaire using "$document/SI/I2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(I2) & !inlist(I2,1,2,3,4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I2 : modalite hors domaine" if `anomalie'
    export excel `contexte' I2 commentaire using "$document/SI/I2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********I3. Quels seraient, selon vous, les atouts d'un tel système ?
* Univers (questionnaire) : permission==1 && I1.InList(1,2)
local univers (permission==1) & (inlist(I1,1,2))
*Etape1: Valeurs manquantes
local anomalie missing(I3) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I3 : reponse manquante" if `anomalie'
    export excel `contexte' I3 commentaire using "$document/SI/I3_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I3 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I3) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I3 : reponse hors univers" if `anomalie'
    export excel `contexte' I3 commentaire using "$document/SI/I3_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I3 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(I3) & !inlist(I3,1,2,3,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I3 : modalite hors domaine" if `anomalie'
    export excel `contexte' I3 commentaire using "$document/SI/I3_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I3 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********I3_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && I3==9
local univers (permission==1) & (I3==9)
*Etape1: Valeurs manquantes
local anomalie I3_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I3_AUT : reponse manquante" if `anomalie'
    export excel `contexte' I3_AUT commentaire using "$document/SI/I3_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I3_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie I3_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I3_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' I3_AUT commentaire using "$document/SI/I3_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I3_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********I4. Pour un tel système de cotisation sociale et de protection, quel montant maximal par personne souhaiteriez-vous cotiser ?
* Univers (questionnaire) : permission==1 && I1.InList(1,2)
local univers (permission==1) & (inlist(I1,1,2))
*Etape1: Valeurs manquantes
local anomalie missing(I4) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I4 : reponse manquante" if `anomalie'
    export excel `contexte' I4 commentaire using "$document/SI/I4_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I4 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I4) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I4 : reponse hors univers" if `anomalie'
    export excel `contexte' I4 commentaire using "$document/SI/I4_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I4 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(I4) & !inlist(I4,1,2,3,4,5,6)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I4 : modalite hors domaine" if `anomalie'
    export excel `contexte' I4 commentaire using "$document/SI/I4_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I4 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********I4_period. Unité de temps
* Univers (questionnaire) : permission==1 && I1.InList(1,2)
local univers (permission==1) & (inlist(I1,1,2))
*Etape1: Valeurs manquantes
local anomalie missing(I4_period) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I4_period : reponse manquante" if `anomalie'
    export excel `contexte' I4_period commentaire using "$document/SI/I4_period_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I4_period 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I4_period) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I4_period : reponse hors univers" if `anomalie'
    export excel `contexte' I4_period commentaire using "$document/SI/I4_period_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I4_period 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(I4_period) & !inlist(I4_period,1,2,3,4,5,6,7)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I4_period : modalite hors domaine" if `anomalie'
    export excel `contexte' I4_period commentaire using "$document/SI/I4_period_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I4_period 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********I5. Quels sont les risques que vous voudriez que ce système couvre en priorité ?
* Univers (questionnaire) : permission==1 && I1.InList(1,2)
local univers (permission==1) & (inlist(I1,1,2))
*Etape1: Valeurs manquantes
local anomalie missing(I5__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I5 : reponse manquante" if `anomalie'
    export excel `contexte' I5__* commentaire using "$document/SI/I5_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I5 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I5__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I5 : reponse hors univers" if `anomalie'
    export excel `contexte' I5__* commentaire using "$document/SI/I5_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I5 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist I5__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SI I5 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********I5_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && I5.ContainsAny(9)
local univers (permission==1) & ((I5__9==1))
*Etape1: Valeurs manquantes
local anomalie I5_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I5_AUT : reponse manquante" if `anomalie'
    export excel `contexte' I5_AUT commentaire using "$document/SI/I5_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I5_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie I5_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I5_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' I5_AUT commentaire using "$document/SI/I5_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I5_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********I5a. Connaissez-vous Le Régime Social des Travailleurs Indépendants (RSTI)
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(I5a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I5a : reponse manquante" if `anomalie'
    export excel `contexte' I5a commentaire using "$document/SI/I5a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I5a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I5a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I5a : reponse hors univers" if `anomalie'
    export excel `contexte' I5a commentaire using "$document/SI/I5a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I5a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(I5a) & !inlist(I5a,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I5a : modalite hors domaine" if `anomalie'
    export excel `contexte' I5a commentaire using "$document/SI/I5a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I5a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********I5b. Êtes-vous inscrits au RSTI ?
* Univers (questionnaire) : permission==1 && I5a==1
local univers (permission==1) & (I5a==1)
*Etape1: Valeurs manquantes
local anomalie missing(I5b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I5b : reponse manquante" if `anomalie'
    export excel `contexte' I5b commentaire using "$document/SI/I5b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I5b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I5b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I5b : reponse hors univers" if `anomalie'
    export excel `contexte' I5b commentaire using "$document/SI/I5b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I5b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(I5b) & !inlist(I5b,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I5b : modalite hors domaine" if `anomalie'
    export excel `contexte' I5b commentaire using "$document/SI/I5b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I5b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********I5c. Combien payez-vous par mois pour votre souscription au RSTI ?
* Univers (questionnaire) : permission==1 && I5b==1
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1))) | (inlist(version_questionnaire,2,4) & ((permission==1) & (I5b==1)))
*Etape1: Valeurs manquantes
local anomalie missing(I5c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I5c : reponse manquante" if `anomalie'
    export excel `contexte' I5c commentaire using "$document/SI/I5c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I5c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I5c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I5c : reponse hors univers" if `anomalie'
    export excel `contexte' I5c commentaire using "$document/SI/I5c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I5c 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(I5c) & I5c<0 & !inlist(I5c,999999)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I5c : valeur negative" if `anomalie'
    export excel `contexte' I5c commentaire using "$document/SI/I5c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I5c 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********I6a. Appartenez-vous à des associations, organisations syndicales (en dehors de domaine d’activité) ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(I6a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6a : reponse manquante" if `anomalie'
    export excel `contexte' I6a commentaire using "$document/SI/I6a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I6a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6a : reponse hors univers" if `anomalie'
    export excel `contexte' I6a commentaire using "$document/SI/I6a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(I6a) & !inlist(I6a,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6a : modalite hors domaine" if `anomalie'
    export excel `contexte' I6a commentaire using "$document/SI/I6a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********I6b. A Combien d’organisations, associations appartenez-vous ?
* Univers (questionnaire) : permission==1 && I6a==1
local univers (permission==1) & (I6a==1)
*Etape1: Valeurs manquantes
local anomalie missing(I6b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6b : reponse manquante" if `anomalie'
    export excel `contexte' I6b commentaire using "$document/SI/I6b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I6b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6b : reponse hors univers" if `anomalie'
    export excel `contexte' I6b commentaire using "$document/SI/I6b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(I6b) & I6b<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6b : valeur negative" if `anomalie'
    export excel `contexte' I6b commentaire using "$document/SI/I6b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6b 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(I6b) & I6b<1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6b : nombre d'organisations inferieur a 1 alors que I6a = Oui" if `anomalie'
    export excel `contexte' I6b commentaire using "$document/SI/Erreur_I6b_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6b 4 metier_propose `n'

*********I6c. Comment vous aident-elles principalement ?
* Univers (questionnaire) : permission==1 && I6a==1
local univers (permission==1) & (I6a==1)
*Etape1: Valeurs manquantes
local anomalie missing(I6c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6c : reponse manquante" if `anomalie'
    export excel `contexte' I6c commentaire using "$document/SI/I6c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I6c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6c : reponse hors univers" if `anomalie'
    export excel `contexte' I6c commentaire using "$document/SI/I6c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6c 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(I6c) & !inlist(I6c,1,2,3,4,5,6,7,8)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6c : modalite hors domaine" if `anomalie'
    export excel `contexte' I6c commentaire using "$document/SI/I6c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6c 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie I6c==8 & I6c_AUT==""
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6c : Autre (code 8) sans precision. I6c_AUT est conditionne a I6c==9 dans le CAPI : a corriger dans le questionnaire" if `anomalie'
    export excel `contexte' I6c I6c_AUT commentaire using "$document/SI/Erreur_I6c_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6c 4 metier_propose `n'

*********I6c_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && I6c==8
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (I6c==9))) | (inlist(version_questionnaire,2,4) & ((permission==1) & (I6c==8)))
*Etape1: Valeurs manquantes
local anomalie I6c_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6c_AUT : reponse manquante" if `anomalie'
    export excel `contexte' I6c_AUT commentaire using "$document/SI/I6c_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6c_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie I6c_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6c_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' I6c_AUT commentaire using "$document/SI/I6c_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6c_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********I6d. Pourquoi n’appartenez vous pas à des associations, organisations syndicales ?
* Univers (questionnaire) : permission==1 && I6a==2
local univers (permission==1) & (I6a==2)
*Etape1: Valeurs manquantes
local anomalie missing(I6d__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6d : reponse manquante" if `anomalie'
    export excel `contexte' I6d__* commentaire using "$document/SI/I6d_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6d 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I6d__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6d : reponse hors univers" if `anomalie'
    export excel `contexte' I6d__* commentaire using "$document/SI/I6d_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6d 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist I6d__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SI I6d 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********I6d_AUT. Préciser les autres raisons
* Univers (questionnaire) : permission==1 && I6d.ContainsAny(9)
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & ((0)))) | (inlist(version_questionnaire,2,4) & ((permission==1) & ((I6d__9==1))))
*Etape1: Valeurs manquantes
local anomalie I6d_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6d_AUT : reponse manquante" if `anomalie'
    export excel `contexte' I6d_AUT commentaire using "$document/SI/I6d_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6d_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie I6d_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I6d_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' I6d_AUT commentaire using "$document/SI/I6d_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I6d_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********I7a. Seriez-vous prêt à déclarer vos employés, à les affilier à la sécurité sociale et à payer des cotisations ?
* Univers (questionnaire) : permission==1 && A8b>1
local univers (permission==1) & ((A8b>1 & !missing(A8b)))
*Etape1: Valeurs manquantes
local anomalie missing(I7a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I7a : reponse manquante" if `anomalie'
    export excel `contexte' I7a commentaire using "$document/SI/I7a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I7a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I7a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I7a : reponse hors univers" if `anomalie'
    export excel `contexte' I7a commentaire using "$document/SI/I7a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I7a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(I7a) & !inlist(I7a,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I7a : modalite hors domaine" if `anomalie'
    export excel `contexte' I7a commentaire using "$document/SI/I7a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I7a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********I7b. Combien accepteriez-vous de payer par mois par employé ?
* Univers (questionnaire) : permission==1 && I7a==1
local univers (permission==1) & (I7a==1)
*Etape1: Valeurs manquantes
local anomalie missing(I7b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I7b : reponse manquante" if `anomalie'
    export excel `contexte' I7b commentaire using "$document/SI/I7b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I7b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(I7b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I7b : reponse hors univers" if `anomalie'
    export excel `contexte' I7b commentaire using "$document/SI/I7b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I7b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(I7b) & I7b<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I7b : valeur negative" if `anomalie'
    export excel `contexte' I7b commentaire using "$document/SI/I7b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I7b 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(I7b) & I7b<=0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "I7b : montant nul ou negatif alors que I7a = Oui" if `anomalie'
    export excel `contexte' I7b commentaire using "$document/SI/Erreur_I7b_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI I7b 4 questionnaire `n'

*********HHI_fin. Date et heure de fin
* Univers (questionnaire) : permission==1 && HHI_debut!=null
local univers (permission==1) & (HHI_debut!="")
*Etape1: Valeurs manquantes
local anomalie HHI_fin=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHI_fin : reponse manquante" if `anomalie'
    export excel `contexte' HHI_fin commentaire using "$document/SI/HHI_fin_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI HHI_fin 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHI_fin!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHI_fin : reponse hors univers" if `anomalie'
    export excel `contexte' HHI_fin commentaire using "$document/SI/HHI_fin_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SI HHI_fin 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche n_mainoeuvre n_chefs ca_rosters
cap drop A8b K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_upi/UPI_SI_securite_sociale.dta", replace
