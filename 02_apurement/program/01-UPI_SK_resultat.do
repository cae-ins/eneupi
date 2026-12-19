
*********RESULTAT DU QUESTIONNAIRE

****Genere par tools/generer_sections.py a partir du questionnaire Survey Solutions.
****Ne pas modifier a la main : ajouter les regles dans REGLES (generer_sections.py) puis regenerer.
*=============================================

capture mkdir "$document/SK"

use "$datain_standard/UPI_SK_resultat.dta", clear

*****Appel des autres variables (contexte des rapports et conditions d'activation)
cap drop _merge
merge 1:1 interview__key using "$brute_upi_work", keepusing(R2a R2b cle_UPI interview__status permission version_questionnaire)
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

***********|||RESULTAT DU QUESTIONNAIRE******************

*Etape1: Valeurs manquantes: Est ce que ceux qui devaient repondre ont veritablement repondu?
*Etape2: Coherence des sauts: Est ce que ceux qui ont repondu devaient repondre?
*Etape3: Est ce que les reponses donnees sont celles qu'on attendait?
*Etape4: Les reponses donnees sont elles coherentes au regard des precedentes?
* Source de chaque controle : questionnaire (conditions du CAPI) ou metier_propose (a valider).
* Aucun controle ne modifie les donnees : les cas sont comptes, exportes et notes au bilan.

*********HHK_debut. Date et heure de début
* Univers (questionnaire) : aucune (question toujours posee)
local univers 1
*Etape1: Valeurs manquantes
local anomalie HHK_debut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHK_debut : reponse manquante" if `anomalie'
    export excel `contexte' HHK_debut commentaire using "$document/SK/HHK_debut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK HHK_debut 1 questionnaire `n'
*Etape2: Coherence des sauts
* RAS : question posee a tous.
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********K1. Résultat de l’enquête individuelle
* Univers (questionnaire) : HHK_debut!=null
local univers (HHK_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(K1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K1 : reponse manquante" if `anomalie'
    export excel `contexte'  commentaire using "$document/SK/K1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(K1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K1 : reponse hors univers" if `anomalie'
    export excel `contexte'  commentaire using "$document/SK/K1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(K1) & !inlist(K1,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K1 : modalite hors domaine" if `anomalie'
    export excel `contexte'  commentaire using "$document/SK/K1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K1 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie inlist(K1,1,2) & permission!=1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K1 : questionnaire declare rempli alors qu'il n'a pas ete administre (refus, UPI disparue)" if `anomalie'
    export excel `contexte'  commentaire using "$document/SK/Erreur_K1_parcours_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K1 4 metier_propose `n'
local anomalie inlist(K1,6,8,9,10) & permission==1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K1 : refus ou UPI disparue declare alors que le questionnaire a ete administre" if `anomalie'
    export excel `contexte'  commentaire using "$document/SK/Erreur_K1_administre_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K1 4 metier_propose `n'

*********K1_AUT. Préciser l'autre
* Univers (questionnaire) : K1==99
local univers (K1==99)
*Etape1: Valeurs manquantes
local anomalie K1_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K1_AUT : reponse manquante" if `anomalie'
    export excel `contexte' K1_AUT commentaire using "$document/SK/K1_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K1_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie K1_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K1_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' K1_AUT commentaire using "$document/SK/K1_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K1_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********K2a. Avez-vous utilisé un interprète ?
* Univers (questionnaire) : K1.InList(1,2)
local univers (inlist(K1,1,2))
*Etape1: Valeurs manquantes
local anomalie missing(K2a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K2a : reponse manquante" if `anomalie'
    export excel `contexte' K2a commentaire using "$document/SK/K2a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K2a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(K2a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K2a : reponse hors univers" if `anomalie'
    export excel `contexte' K2a commentaire using "$document/SK/K2a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K2a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(K2a) & !inlist(K2a,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K2a : modalite hors domaine" if `anomalie'
    export excel `contexte' K2a commentaire using "$document/SK/K2a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K2a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********K2b. Nom et prénoms de l’interprète ?
* Univers (questionnaire) : K2a==1
local univers (K2a==1)
*Etape1: Valeurs manquantes
local anomalie K2b=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K2b : reponse manquante" if `anomalie'
    export excel `contexte' K2b commentaire using "$document/SK/K2b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K2b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie K2b!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K2b : reponse hors univers" if `anomalie'
    export excel `contexte' K2b commentaire using "$document/SK/K2b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K2b 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********K2c. Langue utilisée par l’interprète ?
* Univers (questionnaire) : K2a==1
local univers (K2a==1)
*Etape1: Valeurs manquantes
local anomalie K2c=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K2c : reponse manquante" if `anomalie'
    export excel `contexte' K2c commentaire using "$document/SK/K2c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K2c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie K2c!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K2c : reponse hors univers" if `anomalie'
    export excel `contexte' K2c commentaire using "$document/SK/K2c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K2c 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********K2d. Donner le numéro sur lequel on peut joindre facilement l’interprète
* Univers (questionnaire) : K2a==1
local univers (K2a==1)
*Etape1: Valeurs manquantes
local anomalie K2d=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K2d : reponse manquante" if `anomalie'
    export excel `contexte' K2d commentaire using "$document/SK/K2d_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K2d 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie K2d!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K2d : reponse hors univers" if `anomalie'
    export excel `contexte' K2d commentaire using "$document/SK/K2d_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K2d 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********K2e. L’interprète est-il membre du ménage de l'enquêté ?
* Univers (questionnaire) : K2a==1
local univers (K2a==1)
*Etape1: Valeurs manquantes
local anomalie missing(K2e) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K2e : reponse manquante" if `anomalie'
    export excel `contexte' K2e commentaire using "$document/SK/K2e_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K2e 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(K2e) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K2e : reponse hors univers" if `anomalie'
    export excel `contexte' K2e commentaire using "$document/SK/K2e_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K2e 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(K2e) & !inlist(K2e,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "K2e : modalite hors domaine" if `anomalie'
    export excel `contexte' K2e commentaire using "$document/SK/K2e_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK K2e 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********Comment_0. K2a. Avez-vous un commentaire à ajouter a la fin de cet entretie ?
* Univers (questionnaire) : K1.InList(1,2)
local univers (inlist(K1,1,2))
*Etape1: Valeurs manquantes
local anomalie missing(Comment_0) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "Comment_0 : reponse manquante" if `anomalie'
    export excel `contexte' Comment_0 commentaire using "$document/SK/Comment_0_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK Comment_0 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(Comment_0) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "Comment_0 : reponse hors univers" if `anomalie'
    export excel `contexte' Comment_0 commentaire using "$document/SK/Comment_0_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK Comment_0 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(Comment_0) & !inlist(Comment_0,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "Comment_0 : modalite hors domaine" if `anomalie'
    export excel `contexte' Comment_0 commentaire using "$document/SK/Comment_0_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK Comment_0 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********comment. VEUILLEZ AJOUTER DES COMMENTAIRE
* Univers (questionnaire) : Comment_0==1
local univers (Comment_0==1)
*Etape1: Valeurs manquantes
local anomalie comment=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "comment : reponse manquante" if `anomalie'
    export excel `contexte' comment commentaire using "$document/SK/comment_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK comment 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie comment!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "comment : reponse hors univers" if `anomalie'
    export excel `contexte' comment commentaire using "$document/SK/comment_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK comment 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********HHK_fin. Date et heure de fin
* Univers (questionnaire) : aucune (question toujours posee)
local univers 1
*Etape1: Valeurs manquantes
local anomalie HHK_fin=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHK_fin : reponse manquante" if `anomalie'
    export excel `contexte' HHK_fin commentaire using "$document/SK/HHK_fin_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SK HHK_fin 1 questionnaire `n'
*Etape2: Coherence des sauts
* RAS : question posee a tous.
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche n_mainoeuvre n_chefs ca_rosters
cap drop R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_upi/UPI_SK_resultat.dta", replace
