
*********CARACTERISTIQUES DE L'UNITE DE PRODUCTION INFORMELLE

****Genere par tools/generer_sections.py a partir du questionnaire Survey Solutions.
****Ne pas modifier a la main : ajouter les regles dans REGLES (generer_sections.py) puis regenerer.
*=============================================

capture mkdir "$document/SA"

use "$datain_standard/UPI_SA_caracteristiques.dta", clear

*****Appel des autres variables (contexte des rapports et conditions d'activation)
cap drop _merge
merge 1:1 interview__key using "$brute_upi_work", keepusing(A4a0_7 C1 K1 R11_0 R12 R2a R2b cle_UPI interview__status permission version_questionnaire)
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

***********|||CARACTERISTIQUES DE L'UNITE DE PRODUCTION INFORMELLE******************

*Etape1: Valeurs manquantes: Est ce que ceux qui devaient repondre ont veritablement repondu?
*Etape2: Coherence des sauts: Est ce que ceux qui ont repondu devaient repondre?
*Etape3: Est ce que les reponses donnees sont celles qu'on attendait?
*Etape4: Les reponses donnees sont elles coherentes au regard des precedentes?
* Source de chaque controle : questionnaire (conditions du CAPI) ou metier_propose (a valider).
* Aucun controle ne modifie les donnees : les cas sont comptes, exportes et notes au bilan.

*********HHA_debut. Date et heure de début
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie HHA_debut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHA_debut : reponse manquante" if `anomalie'
    export excel `contexte' HHA_debut commentaire using "$document/SA/HHA_debut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA HHA_debut 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHA_debut!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHA_debut : reponse hors univers" if `anomalie'
    export excel `contexte' HHA_debut commentaire using "$document/SA/HHA_debut_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA HHA_debut 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********A1. Décrire l’activité (activité principale) réalisée dans l'unité de production informelle que vous dirigez :
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie A1=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A1 : reponse manquante" if `anomalie'
    export excel `contexte' A1 commentaire using "$document/SA/A1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie A1!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A1 : reponse hors univers" if `anomalie'
    export excel `contexte' A1 commentaire using "$document/SA/A1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A1 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********A1_codif. Choisissez le code correspondant à l'activité de l'UPI ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A1_codif) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A1_codif : reponse manquante" if `anomalie'
    export excel `contexte' A1_codif commentaire using "$document/SA/A1_codif_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A1_codif 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A1_codif) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A1_codif : reponse hors univers" if `anomalie'
    export excel `contexte' A1_codif commentaire using "$document/SA/A1_codif_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A1_codif 2 questionnaire `n'
*Etape3: Domaine
cap drop _lib
capture decode A1_codif, gen(_lib)
if _rc gen _lib = "sans libelle"
local anomalie !missing(A1_codif) & _lib==""
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A1_codif : code absent de la nomenclature" if `anomalie'
    export excel `contexte' A1_codif commentaire using "$document/SA/A1_codif_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A1_codif 3 questionnaire `n'
cap drop _lib
*Etape4: Vraisemblance
* RAS

*********A1_1. Décrire les principaux produits ou services réalisés dans l’UPI ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie A1_1=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A1_1 : reponse manquante" if `anomalie'
    export excel `contexte' A1_1 commentaire using "$document/SA/A1_1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A1_1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie A1_1!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A1_1 : reponse hors univers" if `anomalie'
    export excel `contexte' A1_1 commentaire using "$document/SA/A1_1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A1_1 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********A1_1_codif. Choisissez le code correspondant aux produits de l'UPI?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A1_1_codif) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A1_1_codif : reponse manquante" if `anomalie'
    export excel `contexte' A1_1_codif commentaire using "$document/SA/A1_1_codif_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A1_1_codif 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A1_1_codif) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A1_1_codif : reponse hors univers" if `anomalie'
    export excel `contexte' A1_1_codif commentaire using "$document/SA/A1_1_codif_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A1_1_codif 2 questionnaire `n'
*Etape3: Domaine
cap drop _lib
capture decode A1_1_codif, gen(_lib)
if _rc gen _lib = "sans libelle"
local anomalie !missing(A1_1_codif) & _lib==""
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A1_1_codif : code absent de la nomenclature" if `anomalie'
    export excel `contexte' A1_1_codif commentaire using "$document/SA/A1_1_codif_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A1_1_codif 3 questionnaire `n'
cap drop _lib
*Etape4: Vraisemblance
* RAS

*********A1a. Dans quel secteur l'UPI exerce t-elle ?
* Univers (questionnaire) : permission==1 && A1!=null
* La condition differe selon la version du questionnaire : univers etabli version par version. Question absente des versions [1, 2].
local univers (inlist(version_questionnaire,4) & ((permission==1) & (A1!="")))
*Etape1: Valeurs manquantes
local anomalie missing(A1a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A1a : reponse manquante" if `anomalie'
    export excel `contexte' A1a commentaire using "$document/SA/A1a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A1a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A1a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A1a : reponse hors univers" if `anomalie'
    export excel `contexte' A1a commentaire using "$document/SA/A1a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A1a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A1a) & !inlist(A1a,1,2,3,4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A1a : modalite hors domaine" if `anomalie'
    export excel `contexte' A1a commentaire using "$document/SA/A1a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A1a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A2a. Dans quel type de local (où) exercez-vous votre activité ?
* Univers (questionnaire) : permission==1 && HHA_debut!=null
local univers (permission==1) & (HHA_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(A2a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2a : reponse manquante" if `anomalie'
    export excel `contexte' A2a commentaire using "$document/SA/A2a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A2a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2a : reponse hors univers" if `anomalie'
    export excel `contexte' A2a commentaire using "$document/SA/A2a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A2a) & !inlist(A2a,1,2,3,4,5,6,7,8,9,89,10,11,12,13,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2a : modalite hors domaine" if `anomalie'
    export excel `contexte' A2a commentaire using "$document/SA/A2a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2a 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie (R11_0==2 & inlist(A2a,1,2,4,5,6,8,9)) | (R11_0==1 & inlist(A2a,10,11,12,13))
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2a : type de local incoherent avec R11_0 (a domicile ou ambulant / local fixe)" if `anomalie'
    export excel `contexte' A2a R11_0 commentaire using "$document/SA/Erreur_A2a_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2a 4 metier_propose `n'

*********A2a_AUT. Autre à préciser
* Univers (questionnaire) : permission==1 && A2a.InList(89,99)
local univers (permission==1) & (inlist(A2a,89,99))
*Etape1: Valeurs manquantes
local anomalie A2a_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2a_AUT : reponse manquante" if `anomalie'
    export excel `contexte' A2a_AUT commentaire using "$document/SA/A2a_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2a_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie A2a_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2a_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' A2a_AUT commentaire using "$document/SA/A2a_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2a_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********A2b1. Pourquoi exercez-vous votre activité hors d’un local professionnel ?
* Univers (questionnaire) : permission==1 && A2a.InList(1,2,3,4,5,6,7,8,9,89)
local univers (permission==1) & (inlist(A2a,1,2,3,4,5,6,7,8,9,89))
*Etape1: Valeurs manquantes
local anomalie missing(A2b1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2b1 : reponse manquante" if `anomalie'
    export excel `contexte' A2b1 commentaire using "$document/SA/A2b1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2b1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A2b1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2b1 : reponse hors univers" if `anomalie'
    export excel `contexte' A2b1 commentaire using "$document/SA/A2b1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2b1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A2b1) & !inlist(A2b1,1,2,3,4,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2b1 : modalite hors domaine" if `anomalie'
    export excel `contexte' A2b1 commentaire using "$document/SA/A2b1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2b1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A2b1_AUT. Autre à préciser
* Univers (questionnaire) : permission==1 && A2b1.InList(89,99)
local univers (permission==1) & (inlist(A2b1,89,99))
*Etape1: Valeurs manquantes
local anomalie A2b1_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2b1_AUT : reponse manquante" if `anomalie'
    export excel `contexte' A2b1_AUT commentaire using "$document/SA/A2b1_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2b1_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie A2b1_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2b1_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' A2b1_AUT commentaire using "$document/SA/A2b1_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2b1_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********A2b2. Le local où vous exercez votre activité est :
* Univers (questionnaire) : permission==1 && A2a.InList(3,7,10,11,12,13)
local univers (permission==1) & (inlist(A2a,3,7,10,11,12,13))
*Etape1: Valeurs manquantes
local anomalie missing(A2b2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2b2 : reponse manquante" if `anomalie'
    export excel `contexte' A2b2 commentaire using "$document/SA/A2b2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2b2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A2b2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2b2 : reponse hors univers" if `anomalie'
    export excel `contexte' A2b2 commentaire using "$document/SA/A2b2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2b2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A2b2) & !inlist(A2b2,1,2,3,4,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2b2 : modalite hors domaine" if `anomalie'
    export excel `contexte' A2b2 commentaire using "$document/SA/A2b2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2b2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A2b2_AUT. Autre à préciser
* Univers (questionnaire) : permission==1 && A2b2==9
local univers (permission==1) & (A2b2==9)
*Etape1: Valeurs manquantes
local anomalie A2b2_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2b2_AUT : reponse manquante" if `anomalie'
    export excel `contexte' A2b2_AUT commentaire using "$document/SA/A2b2_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2b2_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie A2b2_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A2b2_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' A2b2_AUT commentaire using "$document/SA/A2b2_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A2b2_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********A3a. Possédez-vous d’autres unités de production de même type ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A3a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A3a : reponse manquante" if `anomalie'
    export excel `contexte' A3a commentaire using "$document/SA/A3a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A3a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A3a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A3a : reponse hors univers" if `anomalie'
    export excel `contexte' A3a commentaire using "$document/SA/A3a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A3a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A3a) & !inlist(A3a,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A3a : modalite hors domaine" if `anomalie'
    export excel `contexte' A3a commentaire using "$document/SA/A3a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A3a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A3b. Combien d’unités de production de même type possédez-vous ?
* Univers (questionnaire) : permission==1 && A3a==1
local univers (permission==1) & (A3a==1)
*Etape1: Valeurs manquantes
local anomalie missing(A3b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A3b : reponse manquante" if `anomalie'
    export excel `contexte' A3b commentaire using "$document/SA/A3b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A3b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A3b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A3b : reponse hors univers" if `anomalie'
    export excel `contexte' A3b commentaire using "$document/SA/A3b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A3b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A3b) & A3b<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A3b : valeur negative" if `anomalie'
    export excel `contexte' A3b commentaire using "$document/SA/A3b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A3b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A3c. Au total, combien d’unité de production possédez-vous ?
* Univers (questionnaire) : permission==1 && A3a==1
local univers (permission==1) & (A3a==1)
*Etape1: Valeurs manquantes
local anomalie missing(A3c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A3c : reponse manquante" if `anomalie'
    export excel `contexte' A3c commentaire using "$document/SA/A3c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A3c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A3c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A3c : reponse hors univers" if `anomalie'
    export excel `contexte' A3c commentaire using "$document/SA/A3c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A3c 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A3c) & A3c<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A3c : valeur negative" if `anomalie'
    export excel `contexte' A3c commentaire using "$document/SA/A3c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A3c 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(A3c) & !missing(A3b) & A3c<A3b
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A3c : total d'UPI inferieur au nombre d'UPI de meme type (A3b)" if `anomalie'
    export excel `contexte' A3c commentaire using "$document/SA/Erreur_A3c_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A3c 4 questionnaire `n'
local anomalie (A3a==2 & R12>1 & !missing(R12)) | (A3a==1 & !missing(A3c) & !missing(R12) & A3c!=R12)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "Nombre d'UPI incoherent entre R12 et A3a/A3c" if `anomalie'
    export excel `contexte' A3c R12 commentaire using "$document/SA/Erreur_A3c_R12_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A3c 4 metier_propose `n'

*********A4a0_1. L’unité de production que vous dirigez est-elle érigée en société ou a-t-elle une existence légale ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A4a0_1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_1 : reponse manquante" if `anomalie'
    export excel `contexte' A4a0_1 commentaire using "$document/SA/A4a0_1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A4a0_1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_1 : reponse hors univers" if `anomalie'
    export excel `contexte' A4a0_1 commentaire using "$document/SA/A4a0_1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A4a0_1) & !inlist(A4a0_1,1,2,9998)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_1 : modalite hors domaine" if `anomalie'
    export excel `contexte' A4a0_1 commentaire using "$document/SA/A4a0_1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A4a0_2. Quel est son statut juridique ?
* Univers (questionnaire) : permission==1 && A4a0_1==1
local univers (permission==1) & (A4a0_1==1)
*Etape1: Valeurs manquantes
local anomalie missing(A4a0_2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_2 : reponse manquante" if `anomalie'
    export excel `contexte' A4a0_2 commentaire using "$document/SA/A4a0_2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A4a0_2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_2 : reponse hors univers" if `anomalie'
    export excel `contexte' A4a0_2 commentaire using "$document/SA/A4a0_2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A4a0_2) & !inlist(A4a0_2,1,2,3,4,5,6,7,8,9,10,11,12,13,8888,9998)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_2 : modalite hors domaine" if `anomalie'
    export excel `contexte' A4a0_2 commentaire using "$document/SA/A4a0_2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A4a0_2_AUT. Autre à préciser
* Univers (questionnaire) : permission==1 && A4a0_2==8888
local univers (permission==1) & (A4a0_2==8888)
*Etape1: Valeurs manquantes
local anomalie A4a0_2_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_2_AUT : reponse manquante" if `anomalie'
    export excel `contexte' A4a0_2_AUT commentaire using "$document/SA/A4a0_2_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_2_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie A4a0_2_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_2_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' A4a0_2_AUT commentaire using "$document/SA/A4a0_2_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_2_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********A4a0_3. L’unité de production que vous dirigez est-elle immatriculée au registre de commerce ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A4a0_3) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_3 : reponse manquante" if `anomalie'
    export excel `contexte' A4a0_3 commentaire using "$document/SA/A4a0_3_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_3 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A4a0_3) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_3 : reponse hors univers" if `anomalie'
    export excel `contexte' A4a0_3 commentaire using "$document/SA/A4a0_3_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_3 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A4a0_3) & !inlist(A4a0_3,1,2,9998)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_3 : modalite hors domaine" if `anomalie'
    export excel `contexte' A4a0_3 commentaire using "$document/SA/A4a0_3_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_3 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A4a0_4. Votre unité de production dispose-t-elle d'une déclaration fiscale d’existence (DFE) ou d’un numéro de la DGI ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A4a0_4) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_4 : reponse manquante" if `anomalie'
    export excel `contexte' A4a0_4 commentaire using "$document/SA/A4a0_4_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_4 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A4a0_4) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_4 : reponse hors univers" if `anomalie'
    export excel `contexte' A4a0_4 commentaire using "$document/SA/A4a0_4_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_4 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A4a0_4) & !inlist(A4a0_4,1,2,9998)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_4 : modalite hors domaine" if `anomalie'
    export excel `contexte' A4a0_4 commentaire using "$document/SA/A4a0_4_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_4 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A4a0_5. L’unité de production que vous dirigez a-t-elle un numéro de compte contribuable (DGI – Direction générale des impôts) ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A4a0_5) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_5 : reponse manquante" if `anomalie'
    export excel `contexte' A4a0_5 commentaire using "$document/SA/A4a0_5_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_5 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A4a0_5) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_5 : reponse hors univers" if `anomalie'
    export excel `contexte' A4a0_5 commentaire using "$document/SA/A4a0_5_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_5 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A4a0_5) & !inlist(A4a0_5,1,2,9998)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_5 : modalite hors domaine" if `anomalie'
    export excel `contexte' A4a0_5 commentaire using "$document/SA/A4a0_5_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_5 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A4a0_6. L’unité de production que vous dirigez est-elle immatriculée à la CNPS ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A4a0_6) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_6 : reponse manquante" if `anomalie'
    export excel `contexte' A4a0_6 commentaire using "$document/SA/A4a0_6_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_6 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A4a0_6) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_6 : reponse hors univers" if `anomalie'
    export excel `contexte' A4a0_6 commentaire using "$document/SA/A4a0_6_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_6 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A4a0_6) & !inlist(A4a0_6,1,2,9998)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_6 : modalite hors domaine" if `anomalie'
    export excel `contexte' A4a0_6 commentaire using "$document/SA/A4a0_6_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_6 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A4a0_7. Sous quel système votre comptabilité est-elle tenue ?
* Univers (questionnaire) : permission==1
* La forme de la reponse differe selon la version (colonnes differentes) : test etabli version par version.
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie ((inlist(version_questionnaire,1) & missing(A4a0_7)) | (inlist(version_questionnaire,2,4) & missing(A4a0_7__1))) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_7 : reponse manquante" if `anomalie'
    export excel `contexte' A4a0_7 A4a0_7__* commentaire using "$document/SA/A4a0_7_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_7 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie ((inlist(version_questionnaire,1) & !missing(A4a0_7)) | (inlist(version_questionnaire,2,4) & !missing(A4a0_7__1))) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_7 : reponse hors univers" if `anomalie'
    export excel `contexte' A4a0_7 A4a0_7__* commentaire using "$document/SA/A4a0_7_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_7 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist A4a0_7__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SA A4a0_7 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A4a0_7_AUT. Autre à préciser
* Univers (questionnaire) : permission==1 && A4a0_7.Contains(4)
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (A4a0_7==4))) | (inlist(version_questionnaire,2,4) & ((permission==1) & ((A4a0_7__4==1))))
*Etape1: Valeurs manquantes
local anomalie A4a0_7_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_7_AUT : reponse manquante" if `anomalie'
    export excel `contexte' A4a0_7_AUT commentaire using "$document/SA/A4a0_7_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_7_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie A4a0_7_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_7_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' A4a0_7_AUT commentaire using "$document/SA/A4a0_7_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_7_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********A4a0_8. La production de biens ou services de votre unité est-elle destinée :
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A4a0_8) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_8 : reponse manquante" if `anomalie'
    export excel `contexte' A4a0_8 commentaire using "$document/SA/A4a0_8_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_8 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A4a0_8) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_8 : reponse hors univers" if `anomalie'
    export excel `contexte' A4a0_8 commentaire using "$document/SA/A4a0_8_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_8 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A4a0_8) & !inlist(A4a0_8,1,2,3)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_8 : modalite hors domaine" if `anomalie'
    export excel `contexte' A4a0_8 commentaire using "$document/SA/A4a0_8_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_8 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie A4a0_8==3 & C1>0 & !missing(C1)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a0_8 : production declaree non destinee a la vente alors que des ventes sont declarees (C1)" if `anomalie'
    export excel `contexte' A4a0_8 C1 commentaire using "$document/SA/Erreur_A4a0_8_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a0_8 4 metier_propose `n'

*********A4a. Tenez-vous une note personnelle ou comptabilité non détaillée pour votre activité ?
* Univers (questionnaire) : permission==1 && A4a0_7.Contains(3) || A4a0_7.Contains(4) || A4a0_7.Contains(5)
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (A4a0_7==3 | A4a0_7==4 | A4a0_7==5))) | (inlist(version_questionnaire,2,4) & ((permission==1) & ((A4a0_7__3==1) | (A4a0_7__4==1) | (A4a0_7__5==1))))
*Etape1: Valeurs manquantes
local anomalie missing(A4a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a : reponse manquante" if `anomalie'
    export excel `contexte' A4a commentaire using "$document/SA/A4a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A4a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a : reponse hors univers" if `anomalie'
    export excel `contexte' A4a commentaire using "$document/SA/A4a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A4a) & !inlist(A4a,1,2,3)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4a : modalite hors domaine" if `anomalie'
    export excel `contexte' A4a commentaire using "$document/SA/A4a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A4b. Pourquoi ne tenez-vous pas de note personnelle ou une comptabilité non détaillée ?
* Univers (questionnaire) : permission==1 && A4a==2
local univers (permission==1) & (A4a==2)
*Etape1: Valeurs manquantes
local anomalie missing(A4b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4b : reponse manquante" if `anomalie'
    export excel `contexte' A4b commentaire using "$document/SA/A4b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A4b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4b : reponse hors univers" if `anomalie'
    export excel `contexte' A4b commentaire using "$document/SA/A4b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A4b) & !inlist(A4b,1,2,3,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4b : modalite hors domaine" if `anomalie'
    export excel `contexte' A4b commentaire using "$document/SA/A4b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A4b_AUT. Autre à préciser
* Univers (questionnaire) : permission==1 && A4b==9
local univers (permission==1) & (A4b==9)
*Etape1: Valeurs manquantes
local anomalie A4b_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4b_AUT : reponse manquante" if `anomalie'
    export excel `contexte' A4b_AUT commentaire using "$document/SA/A4b_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4b_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie A4b_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A4b_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' A4b_AUT commentaire using "$document/SA/A4b_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A4b_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********A5a. En quel mois cette unité de production a-t-elle été créée ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A5a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A5a : reponse manquante" if `anomalie'
    export excel `contexte' A5a commentaire using "$document/SA/A5a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A5a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A5a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A5a : reponse hors univers" if `anomalie'
    export excel `contexte' A5a commentaire using "$document/SA/A5a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A5a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A5a) & !inlist(A5a,1,2,3,4,5,6,7,8,9,10,11,12,8888)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A5a : modalite hors domaine" if `anomalie'
    export excel `contexte' A5a commentaire using "$document/SA/A5a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A5a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A5a1. En quelle année cette unité de production a-t-elle été créée ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A5a1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A5a1 : reponse manquante" if `anomalie'
    export excel `contexte' A5a1 commentaire using "$document/SA/A5a1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A5a1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A5a1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A5a1 : reponse hors univers" if `anomalie'
    export excel `contexte' A5a1 commentaire using "$document/SA/A5a1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A5a1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A5a1) & A5a1<0 & !inlist(A5a1,8888)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A5a1 : valeur negative" if `anomalie'
    export excel `contexte' A5a1 commentaire using "$document/SA/A5a1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A5a1 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(A5a1) & !(inrange(A5a1,1900,2026) | A5a1==8888)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A5a1 : annee de creation hors 1900-2026" if `anomalie'
    export excel `contexte' A5a1 commentaire using "$document/SA/Erreur_A5a1_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A5a1 4 questionnaire `n'

*********A5b. Depuis combien d'année(s) cette l'unité de production existe ?
* Univers (questionnaire) : permission==1 && A5a1==8888
local univers (permission==1) & (A5a1==8888)
*Etape1: Valeurs manquantes
local anomalie missing(A5b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A5b : reponse manquante" if `anomalie'
    export excel `contexte' A5b commentaire using "$document/SA/A5b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A5b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A5b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A5b : reponse hors univers" if `anomalie'
    export excel `contexte' A5b commentaire using "$document/SA/A5b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A5b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A5b) & A5b<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A5b : valeur negative" if `anomalie'
    export excel `contexte' A5b commentaire using "$document/SA/A5b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A5b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A5b1. Veuillez choisir l'unité de temps ?
* Univers (questionnaire) : permission==1 && A5a1==8888
local univers (permission==1) & (A5a1==8888)
*Etape1: Valeurs manquantes
local anomalie missing(A5b1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A5b1 : reponse manquante" if `anomalie'
    export excel `contexte' A5b1 commentaire using "$document/SA/A5b1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A5b1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A5b1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A5b1 : reponse hors univers" if `anomalie'
    export excel `contexte' A5b1 commentaire using "$document/SA/A5b1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A5b1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A5b1) & !inlist(A5b1,1,2,3,4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A5b1 : modalite hors domaine" if `anomalie'
    export excel `contexte' A5b1 commentaire using "$document/SA/A5b1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A5b1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A6a. En quel mois avez-vous commencé à diriger ou à exploiter cette unité de production ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A6a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A6a : reponse manquante" if `anomalie'
    export excel `contexte' A6a commentaire using "$document/SA/A6a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A6a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A6a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A6a : reponse hors univers" if `anomalie'
    export excel `contexte' A6a commentaire using "$document/SA/A6a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A6a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A6a) & !inlist(A6a,1,2,3,4,5,6,7,8,9,10,11,12,8888)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A6a : modalite hors domaine" if `anomalie'
    export excel `contexte' A6a commentaire using "$document/SA/A6a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A6a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A6a1. En quelle année avez-vous commencé à diriger ou à exploiter cette unité de production ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A6a1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A6a1 : reponse manquante" if `anomalie'
    export excel `contexte' A6a1 commentaire using "$document/SA/A6a1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A6a1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A6a1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A6a1 : reponse hors univers" if `anomalie'
    export excel `contexte' A6a1 commentaire using "$document/SA/A6a1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A6a1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A6a1) & A6a1<0 & !inlist(A6a1,8888)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A6a1 : valeur negative" if `anomalie'
    export excel `contexte' A6a1 commentaire using "$document/SA/A6a1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A6a1 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(A6a1) & !inrange(A6a1,1900,2027)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A6a1 : annee de prise de direction hors 1900-2027" if `anomalie'
    export excel `contexte' A6a1 commentaire using "$document/SA/Erreur_A6a1_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A6a1 4 questionnaire `n'
local anomalie inrange(A6a1,1900,2027) & inrange(A5a1,1900,2026) & A6a1<A5a1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A6a1 : direction de l'UPI anterieure a sa creation (A5a1)" if `anomalie'
    export excel `contexte' A6a1 commentaire using "$document/SA/Erreur_A6a1_A5a1_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A6a1 4 metier_propose `n'

*********A6b. Depuis quand (donnez la durée) avez-vous commencé à diriger ou exploiter cette unité de production ?
* Univers (questionnaire) : permission==1 && A6a1==8888
local univers (permission==1) & (A6a1==8888)
*Etape1: Valeurs manquantes
local anomalie missing(A6b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A6b : reponse manquante" if `anomalie'
    export excel `contexte' A6b commentaire using "$document/SA/A6b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A6b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A6b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A6b : reponse hors univers" if `anomalie'
    export excel `contexte' A6b commentaire using "$document/SA/A6b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A6b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A6b) & A6b<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A6b : valeur negative" if `anomalie'
    export excel `contexte' A6b commentaire using "$document/SA/A6b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A6b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A6b1. Veuillez choisir l'unité de temps
* Univers (questionnaire) : permission==1 && A6a1==8888
local univers (permission==1) & (A6a1==8888)
*Etape1: Valeurs manquantes
local anomalie missing(A6b1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A6b1 : reponse manquante" if `anomalie'
    export excel `contexte' A6b1 commentaire using "$document/SA/A6b1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A6b1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A6b1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A6b1 : reponse hors univers" if `anomalie'
    export excel `contexte' A6b1 commentaire using "$document/SA/A6b1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A6b1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A6b1) & !inlist(A6b1,1,2,3,4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A6b1 : modalite hors domaine" if `anomalie'
    export excel `contexte' A6b1 commentaire using "$document/SA/A6b1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A6b1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A7. Principalement, pourquoi avez-vous créé ou décidé de diriger (exploiter) cette unité de production ?
* Univers (questionnaire) : permission==1 && HHA_debut!=null
local univers (permission==1) & (HHA_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(A7) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A7 : reponse manquante" if `anomalie'
    export excel `contexte' A7 commentaire using "$document/SA/A7_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A7 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A7) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A7 : reponse hors univers" if `anomalie'
    export excel `contexte' A7 commentaire using "$document/SA/A7_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A7 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A7) & !inlist(A7,1,2,3,4,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A7 : modalite hors domaine" if `anomalie'
    export excel `contexte' A7 commentaire using "$document/SA/A7_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A7 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A7_AUT. Autre à préciser
* Univers (questionnaire) : permission==1 && A7==9
local univers (permission==1) & (A7==9)
*Etape1: Valeurs manquantes
local anomalie A7_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A7_AUT : reponse manquante" if `anomalie'
    export excel `contexte' A7_AUT commentaire using "$document/SA/A7_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A7_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie A7_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A7_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' A7_AUT commentaire using "$document/SA/A7_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A7_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********A8a. Au moment du démarrage de cette unité de production, combien de personnes y compris vous-même y travaillaient ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A8a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A8a : reponse manquante" if `anomalie'
    export excel `contexte' A8a commentaire using "$document/SA/A8a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A8a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A8a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A8a : reponse hors univers" if `anomalie'
    export excel `contexte' A8a commentaire using "$document/SA/A8a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A8a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A8a) & A8a<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A8a : valeur negative" if `anomalie'
    export excel `contexte' A8a commentaire using "$document/SA/A8a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A8a 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(A8a) & A8a<1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A8a : effectif au demarrage inferieur a 1" if `anomalie'
    export excel `contexte' A8a commentaire using "$document/SA/Erreur_A8a_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A8a 4 questionnaire `n'
local anomalie A8a>200 & !missing(A8a)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A8a : effectif au demarrage invraisemblable (plus de 200)" if `anomalie'
    export excel `contexte' A8a commentaire using "$document/SA/Erreur_A8a_vraisemblance.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A8a 4 metier_propose `n'

*********A8b. Combien de personnes travaillent actuellement dans cette unité de production (y compris vous-même)
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A8b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A8b : reponse manquante" if `anomalie'
    export excel `contexte' A8b commentaire using "$document/SA/A8b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A8b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A8b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A8b : reponse hors univers" if `anomalie'
    export excel `contexte' A8b commentaire using "$document/SA/A8b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A8b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A8b) & A8b<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A8b : valeur negative" if `anomalie'
    export excel `contexte' A8b commentaire using "$document/SA/A8b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A8b 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(A8b) & A8b<1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A8b : effectif actuel inferieur a 1" if `anomalie'
    export excel `contexte' A8b commentaire using "$document/SA/Erreur_A8b_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A8b 4 questionnaire `n'

*********A9a. Quelle a été la principale source de financement de votre activité au moment de sa création ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A9a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A9a : reponse manquante" if `anomalie'
    export excel `contexte' A9a commentaire using "$document/SA/A9a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A9a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A9a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A9a : reponse hors univers" if `anomalie'
    export excel `contexte' A9a commentaire using "$document/SA/A9a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A9a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A9a) & !inlist(A9a,1,2,3,4,5,6,7,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A9a : modalite hors domaine" if `anomalie'
    export excel `contexte' A9a commentaire using "$document/SA/A9a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A9a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A9a_AUT. Autre à préciser
* Univers (questionnaire) : permission==1 && A9a==9
local univers (permission==1) & (A9a==9)
*Etape1: Valeurs manquantes
local anomalie A9a_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A9a_AUT : reponse manquante" if `anomalie'
    export excel `contexte' A9a_AUT commentaire using "$document/SA/A9a_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A9a_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie A9a_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A9a_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' A9a_AUT commentaire using "$document/SA/A9a_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A9a_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********A9b. Quel montant d'argent avez-vous utilisé pour commencer cette activité (en FCFA) ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A9b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A9b : reponse manquante" if `anomalie'
    export excel `contexte' A9b commentaire using "$document/SA/A9b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A9b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A9b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A9b : reponse hors univers" if `anomalie'
    export excel `contexte' A9b commentaire using "$document/SA/A9b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A9b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A9b) & A9b<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A9b : valeur negative" if `anomalie'
    export excel `contexte' A9b commentaire using "$document/SA/A9b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A9b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********A10. Quel type de taxe/impôt cette unité de production paye-t-elle ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(A10) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A10 : reponse manquante" if `anomalie'
    export excel `contexte' A10 commentaire using "$document/SA/A10_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A10 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(A10) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A10 : reponse hors univers" if `anomalie'
    export excel `contexte' A10 commentaire using "$document/SA/A10_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A10 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(A10) & !inlist(A10,1,2,3,4,5,6,7,8,9998)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "A10 : modalite hors domaine" if `anomalie'
    export excel `contexte' A10 commentaire using "$document/SA/A10_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA A10 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********HHA_fin. Date et heure de fin
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie HHA_fin=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHA_fin : reponse manquante" if `anomalie'
    export excel `contexte' HHA_fin commentaire using "$document/SA/HHA_fin_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA HHA_fin 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHA_fin!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHA_fin : reponse hors univers" if `anomalie'
    export excel `contexte' HHA_fin commentaire using "$document/SA/HHA_fin_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SA HHA_fin 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche n_mainoeuvre n_chefs ca_rosters
cap drop A4a0_7 C1 K1 R11_0 R12 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_upi/UPI_SA_caracteristiques.dta", replace
