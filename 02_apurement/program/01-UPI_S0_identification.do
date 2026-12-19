
*********IDENTIFICATION ET RENSEIGNEMENTS GENERAUX

****Genere par tools/generer_sections.py a partir du questionnaire Survey Solutions.
****Ne pas modifier a la main : ajouter les regles dans REGLES (generer_sections.py) puis regenerer.
*=============================================

capture mkdir "$document/S0"

use "$datain_standard/UPI_S0_identification.dta", clear

*****Appel des autres variables (contexte des rapports et conditions d'activation)
cap drop _merge
merge 1:1 interview__key using "$brute_upi_work", keepusing(K1)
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

***********|||IDENTIFICATION ET RENSEIGNEMENTS GENERAUX******************

*Etape1: Valeurs manquantes: Est ce que ceux qui devaient repondre ont veritablement repondu?
*Etape2: Coherence des sauts: Est ce que ceux qui ont repondu devaient repondre?
*Etape3: Est ce que les reponses donnees sont celles qu'on attendait?
*Etape4: Les reponses donnees sont elles coherentes au regard des precedentes?
* Source de chaque controle : questionnaire (conditions du CAPI) ou metier_propose (a valider).
* Aucun controle ne modifie les donnees : les cas sont comptes, exportes et notes au bilan.

*********R1a. DISTRICT
* Univers (questionnaire) : aucune (question toujours posee)
local univers 1
*Etape1: Valeurs manquantes
local anomalie missing(R1a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R1a : reponse manquante" if `anomalie'
    export excel `contexte' R1a commentaire using "$document/S0/R1a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R1a 1 questionnaire `n'
*Etape2: Coherence des sauts
* RAS : question posee a tous.
*Etape3: Domaine
cap drop _lib
capture decode R1a, gen(_lib)
if _rc gen _lib = "sans libelle"
local anomalie !missing(R1a) & _lib==""
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R1a : code absent de la nomenclature" if `anomalie'
    export excel `contexte' R1a commentaire using "$document/S0/R1a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R1a 3 questionnaire `n'
cap drop _lib
*Etape4: Vraisemblance
* RAS

*********Dr. DIRECTION REGIONALE (Anstat)
* Univers (questionnaire) : aucune (question toujours posee)
local univers 1
*Etape1: Valeurs manquantes
local anomalie Dr=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "Dr : reponse manquante" if `anomalie'
    export excel `contexte' Dr commentaire using "$document/S0/Dr_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 Dr 1 questionnaire `n'
*Etape2: Coherence des sauts
* RAS : question posee a tous.
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********R1b. REGION
* Univers (questionnaire) : aucune (question toujours posee)
local univers 1
*Etape1: Valeurs manquantes
local anomalie missing(R1b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R1b : reponse manquante" if `anomalie'
    export excel `contexte' R1b commentaire using "$document/S0/R1b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R1b 1 questionnaire `n'
*Etape2: Coherence des sauts
* RAS : question posee a tous.
*Etape3: Domaine
local anomalie !missing(R1b) & !inlist(R1b,10101,10207,10309,10325,10331,10405,10413,10510,10524,10615,10617,10702,10712,10811,10821,10829,10833,10916,10926,10930,11006,11018,11027,11103,11120,11132,11204,11228,11314,11319,11322,11408,11423)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R1b : modalite hors domaine" if `anomalie'
    export excel `contexte' R1b commentaire using "$document/S0/R1b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R1b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********R1c. DEPARTEMENT
* Univers (questionnaire) : aucune (question toujours posee)
local univers 1
*Etape1: Valeurs manquantes
local anomalie missing(R1c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R1c : reponse manquante" if `anomalie'
    export excel `contexte' R1c commentaire using "$document/S0/R1c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R1c 1 questionnaire `n'
*Etape2: Coherence des sauts
* RAS : question posee a tous.
*Etape3: Domaine
cap drop _lib
capture decode R1c, gen(_lib)
if _rc gen _lib = "sans libelle"
local anomalie !missing(R1c) & _lib==""
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R1c : code absent de la nomenclature" if `anomalie'
    export excel `contexte' R1c commentaire using "$document/S0/R1c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R1c 3 questionnaire `n'
cap drop _lib
*Etape4: Vraisemblance
* RAS

*********R1d. SOUS-PREFECTURE/COMMUNE
* Univers (questionnaire) : aucune (question toujours posee)
local univers 1
*Etape1: Valeurs manquantes
local anomalie missing(R1d) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R1d : reponse manquante" if `anomalie'
    export excel `contexte' R1d commentaire using "$document/S0/R1d_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R1d 1 questionnaire `n'
*Etape2: Coherence des sauts
* RAS : question posee a tous.
*Etape3: Domaine
cap drop _lib
capture decode R1d, gen(_lib)
if _rc gen _lib = "sans libelle"
local anomalie !missing(R1d) & _lib==""
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R1d : code absent de la nomenclature" if `anomalie'
    export excel `contexte' R1d commentaire using "$document/S0/R1d_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R1d 3 questionnaire `n'
cap drop _lib
*Etape4: Vraisemblance
* RAS

*********R1e. Localité/Village
* Univers (questionnaire) : aucune (question toujours posee)
local univers 1
*Etape1: Valeurs manquantes
local anomalie R1e=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R1e : reponse manquante" if `anomalie'
    export excel `contexte' R1e commentaire using "$document/S0/R1e_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R1e 1 questionnaire `n'
*Etape2: Coherence des sauts
* RAS : question posee a tous.
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********R1f. milieu
* Univers (questionnaire) : aucune (question toujours posee)
local univers 1
*Etape1: Valeurs manquantes
local anomalie missing(R1f) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R1f : reponse manquante" if `anomalie'
    export excel `contexte' R1f commentaire using "$document/S0/R1f_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R1f 1 questionnaire `n'
*Etape2: Coherence des sauts
* RAS : question posee a tous.
*Etape3: Domaine
local anomalie !missing(R1f) & !inlist(R1f,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R1f : modalite hors domaine" if `anomalie'
    export excel `contexte' R1f commentaire using "$document/S0/R1f_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R1f 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********R1fa. Quartier/Campement
* Univers (questionnaire) : aucune (question toujours posee)
local univers 1
*Etape1: Valeurs manquantes
local anomalie R1fa=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R1fa : reponse manquante" if `anomalie'
    export excel `contexte' R1fa commentaire using "$document/S0/R1fa_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R1fa 1 questionnaire `n'
*Etape2: Coherence des sauts
* RAS : question posee a tous.
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********R2b. Nom et code du chef d’équipe
* Univers (questionnaire) : aucune (question toujours posee)
local univers 1
*Etape1: Valeurs manquantes
local anomalie missing(R2b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R2b : reponse manquante" if `anomalie'
    export excel `contexte'  commentaire using "$document/S0/R2b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R2b 1 questionnaire `n'
*Etape2: Coherence des sauts
* RAS : question posee a tous.
*Etape3: Domaine
local anomalie !missing(R2b) & !inlist(R2b,1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R2b : modalite hors domaine" if `anomalie'
    export excel `contexte'  commentaire using "$document/S0/R2b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R2b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********R2a. Nom et code de l’agent enquêteur
* Univers (questionnaire) : aucune (question toujours posee)
local univers 1
*Etape1: Valeurs manquantes
local anomalie missing(R2a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R2a : reponse manquante" if `anomalie'
    export excel `contexte'  commentaire using "$document/S0/R2a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R2a 1 questionnaire `n'
*Etape2: Coherence des sauts
* RAS : question posee a tous.
*Etape3: Domaine
cap drop _lib
capture decode R2a, gen(_lib)
if _rc gen _lib = "sans libelle"
local anomalie !missing(R2a) & _lib==""
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R2a : code absent de la nomenclature" if `anomalie'
    export excel `contexte'  commentaire using "$document/S0/R2a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R2a 3 questionnaire `n'
cap drop _lib
*Etape4: Vraisemblance
* RAS

*********R3. Date et heure de début de l’interview
* Univers (questionnaire) : aucune (question toujours posee)
local univers 1
*Etape1: Valeurs manquantes
local anomalie R3=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R3 : reponse manquante" if `anomalie'
    export excel `contexte' R3 commentaire using "$document/S0/R3_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R3 1 questionnaire `n'
*Etape2: Coherence des sauts
* RAS : question posee a tous.
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********UPI_1. Le contact de l'UPI est-il joignable ?
* Univers (questionnaire) : R3!=null
local univers (R3!="")
*Etape1: Valeurs manquantes
local anomalie missing(UPI_1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_1 : reponse manquante" if `anomalie'
    export excel `contexte' UPI_1 commentaire using "$document/S0/UPI_1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(UPI_1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_1 : reponse hors univers" if `anomalie'
    export excel `contexte' UPI_1 commentaire using "$document/S0/UPI_1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(UPI_1) & !inlist(UPI_1,1,2,3)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_1 : modalite hors domaine" if `anomalie'
    export excel `contexte' UPI_1 commentaire using "$document/S0/UPI_1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********R5. Puis-je commencer l'interview maintenant ?
* Univers (questionnaire) : UPI_1!=3
local univers (UPI_1!=3)
*Etape1: Valeurs manquantes
local anomalie missing(R5) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R5 : reponse manquante" if `anomalie'
    export excel `contexte' R5 commentaire using "$document/S0/R5_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R5 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(R5) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R5 : reponse hors univers" if `anomalie'
    export excel `contexte' R5 commentaire using "$document/S0/R5_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R5 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(R5) & !inlist(R5,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R5 : modalite hors domaine" if `anomalie'
    export excel `contexte' R5 commentaire using "$document/S0/R5_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R5 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********UPI_2_0. Le repondant est-il le propriétaire de l'UPI ?
* Univers (questionnaire) : R5==1
local univers (R5==1)
*Etape1: Valeurs manquantes
local anomalie missing(UPI_2_0) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_2_0 : reponse manquante" if `anomalie'
    export excel `contexte' UPI_2_0 commentaire using "$document/S0/UPI_2_0_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_2_0 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(UPI_2_0) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_2_0 : reponse hors univers" if `anomalie'
    export excel `contexte' UPI_2_0 commentaire using "$document/S0/UPI_2_0_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_2_0 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(UPI_2_0) & !inlist(UPI_2_0,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_2_0 : modalite hors domaine" if `anomalie'
    export excel `contexte' UPI_2_0 commentaire using "$document/S0/UPI_2_0_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_2_0 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********UPI_2. L'UPI existe/fonctionne t-elle toujours ?
* Univers (questionnaire) : R5==1
local univers (R5==1)
*Etape1: Valeurs manquantes
local anomalie missing(UPI_2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_2 : reponse manquante" if `anomalie'
    export excel `contexte' UPI_2 commentaire using "$document/S0/UPI_2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(UPI_2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_2 : reponse hors univers" if `anomalie'
    export excel `contexte' UPI_2 commentaire using "$document/S0/UPI_2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(UPI_2) & !inlist(UPI_2,1,2,3)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_2 : modalite hors domaine" if `anomalie'
    export excel `contexte' UPI_2 commentaire using "$document/S0/UPI_2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********UPI_3. Pourquoi l'UPI n'existe plus ?
* Univers (questionnaire) : UPI_2==2
local univers (UPI_2==2)
*Etape1: Valeurs manquantes
local anomalie missing(UPI_3__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_3 : reponse manquante" if `anomalie'
    export excel `contexte' UPI_3__* commentaire using "$document/S0/UPI_3_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_3 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(UPI_3__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_3 : reponse hors univers" if `anomalie'
    export excel `contexte' UPI_3__* commentaire using "$document/S0/UPI_3_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_3 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist UPI_3__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout S0 UPI_3 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********UPI_3_AUT. Préciser l'autre raison
* Univers (questionnaire) : UPI_3.Contains(99)
local univers ((UPI_3__99==1))
*Etape1: Valeurs manquantes
local anomalie UPI_3_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_3_AUT : reponse manquante" if `anomalie'
    export excel `contexte' UPI_3_AUT commentaire using "$document/S0/UPI_3_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_3_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie UPI_3_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_3_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' UPI_3_AUT commentaire using "$document/S0/UPI_3_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_3_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********UPI_4. L'UPI se trouve t-elle toujours au même endroit ?
* Univers (questionnaire) : UPI_2==1
local univers (UPI_2==1)
*Etape1: Valeurs manquantes
local anomalie missing(UPI_4) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_4 : reponse manquante" if `anomalie'
    export excel `contexte' UPI_4 commentaire using "$document/S0/UPI_4_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_4 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(UPI_4) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_4 : reponse hors univers" if `anomalie'
    export excel `contexte' UPI_4 commentaire using "$document/S0/UPI_4_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_4 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(UPI_4) & !inlist(UPI_4,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_4 : modalite hors domaine" if `anomalie'
    export excel `contexte' UPI_4 commentaire using "$document/S0/UPI_4_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_4 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********UPI_4a. Donnez la région d'installation de l'UPI ?
* Univers (questionnaire) : UPI_4==2
local univers (UPI_4==2)
*Etape1: Valeurs manquantes
local anomalie missing(UPI_4a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_4a : reponse manquante" if `anomalie'
    export excel `contexte' UPI_4a commentaire using "$document/S0/UPI_4a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_4a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(UPI_4a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_4a : reponse hors univers" if `anomalie'
    export excel `contexte' UPI_4a commentaire using "$document/S0/UPI_4a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_4a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(UPI_4a) & !inlist(UPI_4a,10101,10207,10309,10325,10331,10405,10413,10510,10524,10615,10617,10702,10712,10811,10821,10829,10833,10916,10926,10930,11006,11018,11027,11103,11120,11132,11204,11228,11314,11319,11322,11408,11423)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_4a : modalite hors domaine" if `anomalie'
    export excel `contexte' UPI_4a commentaire using "$document/S0/UPI_4a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_4a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********UPI_4b. Donnez le Département d'installation de l'UPI ?
* Univers (questionnaire) : UPI_4==2
local univers (UPI_4==2)
*Etape1: Valeurs manquantes
local anomalie missing(UPI_4b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_4b : reponse manquante" if `anomalie'
    export excel `contexte' UPI_4b commentaire using "$document/S0/UPI_4b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_4b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(UPI_4b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_4b : reponse hors univers" if `anomalie'
    export excel `contexte' UPI_4b commentaire using "$document/S0/UPI_4b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_4b 2 questionnaire `n'
*Etape3: Domaine
cap drop _lib
capture decode UPI_4b, gen(_lib)
if _rc gen _lib = "sans libelle"
local anomalie !missing(UPI_4b) & _lib==""
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_4b : code absent de la nomenclature" if `anomalie'
    export excel `contexte' UPI_4b commentaire using "$document/S0/UPI_4b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_4b 3 questionnaire `n'
cap drop _lib
*Etape4: Vraisemblance
* RAS

*********UPI_4c. Donnez la Sous préfecture /commune d'installation de l'UPI ?
* Univers (questionnaire) : UPI_4==2
local univers (UPI_4==2)
*Etape1: Valeurs manquantes
local anomalie missing(UPI_4c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_4c : reponse manquante" if `anomalie'
    export excel `contexte' UPI_4c commentaire using "$document/S0/UPI_4c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_4c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(UPI_4c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_4c : reponse hors univers" if `anomalie'
    export excel `contexte' UPI_4c commentaire using "$document/S0/UPI_4c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_4c 2 questionnaire `n'
*Etape3: Domaine
cap drop _lib
capture decode UPI_4c, gen(_lib)
if _rc gen _lib = "sans libelle"
local anomalie !missing(UPI_4c) & _lib==""
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_4c : code absent de la nomenclature" if `anomalie'
    export excel `contexte' UPI_4c commentaire using "$document/S0/UPI_4c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_4c 3 questionnaire `n'
cap drop _lib
*Etape4: Vraisemblance
* RAS

*********UPI_4d. Donnez le Quartier/Campement d'installation de l'UPI ?
* Univers (questionnaire) : UPI_4==2
local univers (UPI_4==2)
*Etape1: Valeurs manquantes
local anomalie UPI_4d=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_4d : reponse manquante" if `anomalie'
    export excel `contexte' UPI_4d commentaire using "$document/S0/UPI_4d_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_4d 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie UPI_4d!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_4d : reponse hors univers" if `anomalie'
    export excel `contexte' UPI_4d commentaire using "$document/S0/UPI_4d_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_4d 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********UPI_5. Pouvez-vous décrire l'emplacement de l'UPI ?
* Univers (questionnaire) : UPI_2==1
local univers (UPI_2==1)
*Etape1: Valeurs manquantes
local anomalie UPI_5=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_5 : reponse manquante" if `anomalie'
    export excel `contexte' UPI_5 commentaire using "$document/S0/UPI_5_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_5 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie UPI_5!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "UPI_5 : reponse hors univers" if `anomalie'
    export excel `contexte' UPI_5 commentaire using "$document/S0/UPI_5_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 UPI_5 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********R6. Donnez le Nom et prénoms du répondant (en majuscule) ?
* Univers (questionnaire) : R5==1
local univers (R5==1)
*Etape1: Valeurs manquantes
local anomalie R6=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R6 : reponse manquante" if `anomalie'
    export excel `contexte' R6 commentaire using "$document/S0/R6_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R6 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie R6!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R6 : reponse hors univers" if `anomalie'
    export excel `contexte' R6 commentaire using "$document/S0/R6_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R6 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********R7. Etes-vous :
* Univers (questionnaire) : R5==1 && UPI_2==1
local univers (R5==1 & UPI_2==1)
*Etape1: Valeurs manquantes
local anomalie missing(R7) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R7 : reponse manquante" if `anomalie'
    export excel `contexte' R7 commentaire using "$document/S0/R7_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R7 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(R7) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R7 : reponse hors univers" if `anomalie'
    export excel `contexte' R7 commentaire using "$document/S0/R7_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R7 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(R7) & !inlist(R7,1,2,3)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R7 : modalite hors domaine" if `anomalie'
    export excel `contexte' R7 commentaire using "$document/S0/R7_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R7 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie (UPI_2_0==1 & R7==2) | (UPI_2_0==2 & inlist(R7,1,3))
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R7 incoherent avec UPI_2_0 (le repondant est-il le proprietaire ?)" if `anomalie'
    export excel `contexte' R7 commentaire using "$document/S0/Erreur_R7_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R7 4 metier_propose `n'

*********R7a. A qui appartient cette unité de production ?
* Univers (questionnaire) : R7!=2 && R5==1 && UPI_2==1
local univers (R7!=2 & R5==1 & UPI_2==1)
*Etape1: Valeurs manquantes
local anomalie missing(R7a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R7a : reponse manquante" if `anomalie'
    export excel `contexte' R7a commentaire using "$document/S0/R7a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R7a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(R7a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R7a : reponse hors univers" if `anomalie'
    export excel `contexte' R7a commentaire using "$document/S0/R7a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R7a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(R7a) & !inlist(R7a,1,2,3,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R7a : modalite hors domaine" if `anomalie'
    export excel `contexte' R7a commentaire using "$document/S0/R7a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R7a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********R7a_AUT. Préciser l'autre
* Univers (questionnaire) : R7a==9
local univers (R7a==9)
*Etape1: Valeurs manquantes
local anomalie R7a_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R7a_AUT : reponse manquante" if `anomalie'
    export excel `contexte' R7a_AUT commentaire using "$document/S0/R7a_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R7a_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie R7a_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R7a_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' R7a_AUT commentaire using "$document/S0/R7a_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R7a_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********R8. Nom du chef de l’unité de production (en majuscule)
* Univers (questionnaire) : R7==1 || R7==3
local univers (R7==1 | R7==3)
*Etape1: Valeurs manquantes
local anomalie R8=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R8 : reponse manquante" if `anomalie'
    export excel `contexte' R8 commentaire using "$document/S0/R8_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R8 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie R8!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R8 : reponse hors univers" if `anomalie'
    export excel `contexte' R8 commentaire using "$document/S0/R8_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R8 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********R9a2_R1. Contacts du chef de l’UPI (CONTACT 1)
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie R9a2_R1=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R9a2_R1 : reponse manquante" if `anomalie'
    export excel `contexte' R9a2_R1 commentaire using "$document/S0/R9a2_R1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R9a2_R1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie R9a2_R1!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R9a2_R1 : reponse hors univers" if `anomalie'
    export excel `contexte' R9a2_R1 commentaire using "$document/S0/R9a2_R1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R9a2_R1 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********R9a2_R1_1. Le chef de l'UPI a-t-il un second contact ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(R9a2_R1_1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R9a2_R1_1 : reponse manquante" if `anomalie'
    export excel `contexte' R9a2_R1_1 commentaire using "$document/S0/R9a2_R1_1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R9a2_R1_1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(R9a2_R1_1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R9a2_R1_1 : reponse hors univers" if `anomalie'
    export excel `contexte' R9a2_R1_1 commentaire using "$document/S0/R9a2_R1_1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R9a2_R1_1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(R9a2_R1_1) & !inlist(R9a2_R1_1,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R9a2_R1_1 : modalite hors domaine" if `anomalie'
    export excel `contexte' R9a2_R1_1 commentaire using "$document/S0/R9a2_R1_1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R9a2_R1_1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********R9a2_R2. Contacts du chef de l’UPI (CONTACT 2)
* Univers (questionnaire) : permission==1 && R9a2_R1_1==1
local univers (permission==1 & R9a2_R1_1==1)
*Etape1: Valeurs manquantes
local anomalie R9a2_R2=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R9a2_R2 : reponse manquante" if `anomalie'
    export excel `contexte' R9a2_R2 commentaire using "$document/S0/R9a2_R2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R9a2_R2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie R9a2_R2!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R9a2_R2 : reponse hors univers" if `anomalie'
    export excel `contexte' R9a2_R2 commentaire using "$document/S0/R9a2_R2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R9a2_R2 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********R9b2_R_0. Avez vous un e-mail qui fonctionne ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(R9b2_R_0) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R9b2_R_0 : reponse manquante" if `anomalie'
    export excel `contexte' R9b2_R_0 commentaire using "$document/S0/R9b2_R_0_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R9b2_R_0 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(R9b2_R_0) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R9b2_R_0 : reponse hors univers" if `anomalie'
    export excel `contexte' R9b2_R_0 commentaire using "$document/S0/R9b2_R_0_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R9b2_R_0 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(R9b2_R_0) & !inlist(R9b2_R_0,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R9b2_R_0 : modalite hors domaine" if `anomalie'
    export excel `contexte' R9b2_R_0 commentaire using "$document/S0/R9b2_R_0_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R9b2_R_0 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********R9b2_R. Mail du chef de l’UPI (en minuscule)
* Univers (questionnaire) : permission==1 && R9b2_R_0==1
local univers (permission==1 & R9b2_R_0==1)
*Etape1: Valeurs manquantes
local anomalie R9b2_R=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R9b2_R : reponse manquante" if `anomalie'
    export excel `contexte' R9b2_R commentaire using "$document/S0/R9b2_R_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R9b2_R 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie R9b2_R!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R9b2_R : reponse hors univers" if `anomalie'
    export excel `contexte' R9b2_R commentaire using "$document/S0/R9b2_R_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R9b2_R 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********R10. Contacts du répondant(CONTACT1)
* Univers (questionnaire) : R7==2 && permission==1
local univers (R7==2 & permission==1)
*Etape1: Valeurs manquantes
local anomalie R10=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R10 : reponse manquante" if `anomalie'
    export excel `contexte' R10 commentaire using "$document/S0/R10_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R10 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie R10!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R10 : reponse hors univers" if `anomalie'
    export excel `contexte' R10 commentaire using "$document/S0/R10_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R10 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********R10_A0. Le repondant a t-il un second contact ?
* Univers (questionnaire) : permission==1 && R7==2
local univers (permission==1 & R7==2)
*Etape1: Valeurs manquantes
local anomalie missing(R10_A0) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R10_A0 : reponse manquante" if `anomalie'
    export excel `contexte' R10_A0 commentaire using "$document/S0/R10_A0_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R10_A0 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(R10_A0) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R10_A0 : reponse hors univers" if `anomalie'
    export excel `contexte' R10_A0 commentaire using "$document/S0/R10_A0_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R10_A0 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(R10_A0) & !inlist(R10_A0,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R10_A0 : modalite hors domaine" if `anomalie'
    export excel `contexte' R10_A0 commentaire using "$document/S0/R10_A0_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R10_A0 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********R10A. Contacts du répondant(CONTACT2)
* Univers (questionnaire) : R7==2 && permission==1 && R10_A0==1
local univers (R7==2 & permission==1 & R10_A0==1)
*Etape1: Valeurs manquantes
local anomalie R10A=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R10A : reponse manquante" if `anomalie'
    export excel `contexte' R10A commentaire using "$document/S0/R10A_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R10A 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie R10A!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R10A : reponse hors univers" if `anomalie'
    export excel `contexte' R10A commentaire using "$document/S0/R10A_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R10A 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********R11_0. L'UPI dans laquelle vous exercez est-elle située :
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(R11_0) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R11_0 : reponse manquante" if `anomalie'
    export excel `contexte' R11_0 commentaire using "$document/S0/R11_0_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R11_0 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(R11_0) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R11_0 : reponse hors univers" if `anomalie'
    export excel `contexte' R11_0 commentaire using "$document/S0/R11_0_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R11_0 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(R11_0) & !inlist(R11_0,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R11_0 : modalite hors domaine" if `anomalie'
    export excel `contexte' R11_0 commentaire using "$document/S0/R11_0_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R11_0 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********R11a. Coordonnées GPS du local (prendre les coordonnées du ménage si l’UPI exerce à domicile ou est ambulant)
* Univers (questionnaire) : R5==1 && UPI_2==1 && R11_0==1
local univers (R5==1 & UPI_2==1 & R11_0==1)
*Etape1: Valeurs manquantes
local anomalie missing(R11a__Latitude) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R11a : reponse manquante" if `anomalie'
    export excel `contexte' R11a__Latitude R11a__Longitude R11a__Accuracy commentaire using "$document/S0/R11a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R11a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(R11a__Latitude) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R11a : reponse hors univers" if `anomalie'
    export excel `contexte' R11a__Latitude R11a__Longitude R11a__Accuracy commentaire using "$document/S0/R11a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R11a 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
local anomalie permission==1 & missing(R11a__Latitude) & missing(R11b__Latitude)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "Aucune coordonnee GPS (ni R11a ni R11b)" if `anomalie'
    export excel `contexte' R11a__Latitude R11a__Longitude R11a__Accuracy R11b__Latitude commentaire using "$document/S0/Erreur_GPS_absent.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R11a 4 metier_propose `n'
local anomalie (R11a__Accuracy>50 & !missing(R11a__Accuracy)) | (R11b__Accuracy>50 & !missing(R11b__Accuracy))
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "GPS : precision superieure a 50 m" if `anomalie'
    export excel `contexte' R11a__Latitude R11a__Longitude R11a__Accuracy R11b__Accuracy commentaire using "$document/S0/Erreur_GPS_precision.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R11a 4 metier_propose `n'

*********R11b. Coordonnées GPS du ménage ( prendre les coordonnées du local si l’UPI dispose d’un local fixe )
* Univers (questionnaire) : R11a==null && R11_0==2
local univers (missing(R11a__Latitude) & R11_0==2)
*Etape1: Valeurs manquantes
local anomalie missing(R11b__Latitude) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R11b : reponse manquante" if `anomalie'
    export excel `contexte' R11b__Latitude R11b__Longitude R11b__Accuracy commentaire using "$document/S0/R11b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R11b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(R11b__Latitude) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R11b : reponse hors univers" if `anomalie'
    export excel `contexte' R11b__Latitude R11b__Longitude R11b__Accuracy commentaire using "$document/S0/R11b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R11b 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********R12. De Combien d’UPI disposez-vous ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(R12) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R12 : reponse manquante" if `anomalie'
    export excel `contexte' R12 commentaire using "$document/S0/R12_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R12 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(R12) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R12 : reponse hors univers" if `anomalie'
    export excel `contexte' R12 commentaire using "$document/S0/R12_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R12 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(R12) & R12<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R12 : valeur negative" if `anomalie'
    export excel `contexte' R12 commentaire using "$document/S0/R12_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R12 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie R12==0 & permission==1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R12 : zero UPI declaree alors que le repondant dirige une UPI en activite" if `anomalie'
    export excel `contexte' R12 commentaire using "$document/S0/Erreur_R12_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R12 4 metier_propose `n'

*********R13. Date et Heure de fin
* Univers (questionnaire) : R3!=null
local univers (R3!="")
*Etape1: Valeurs manquantes
local anomalie R13=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R13 : reponse manquante" if `anomalie'
    export excel `contexte' R13 commentaire using "$document/S0/R13_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R13 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie R13!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "R13 : reponse hors univers" if `anomalie'
    export excel `contexte' R13 commentaire using "$document/S0/R13_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout S0 R13 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche n_mainoeuvre n_chefs ca_rosters
cap drop K1
save "$standard_upi/UPI_S0_identification.dta", replace
