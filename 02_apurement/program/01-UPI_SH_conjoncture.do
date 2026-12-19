
*********CONJONCTURES ET PERSPECTIVES

****Genere par tools/generer_sections.py a partir du questionnaire Survey Solutions.
****Ne pas modifier a la main : ajouter les regles dans REGLES (generer_sections.py) puis regenerer.
*=============================================

capture mkdir "$document/SH"

use "$datain_standard/UPI_SH_conjoncture.dta", clear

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

***********|||CONJONCTURES ET PERSPECTIVES******************

*Etape1: Valeurs manquantes: Est ce que ceux qui devaient repondre ont veritablement repondu?
*Etape2: Coherence des sauts: Est ce que ceux qui ont repondu devaient repondre?
*Etape3: Est ce que les reponses donnees sont celles qu'on attendait?
*Etape4: Les reponses donnees sont elles coherentes au regard des precedentes?
* Source de chaque controle : questionnaire (conditions du CAPI) ou metier_propose (a valider).
* Aucun controle ne modifie les donnees : les cas sont comptes, exportes et notes au bilan.

*********HHH_debut. Date et heure de début
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie HHH_debut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHH_debut : reponse manquante" if `anomalie'
    export excel `contexte' HHH_debut commentaire using "$document/SH/HHH_debut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH HHH_debut 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHH_debut!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHH_debut : reponse hors univers" if `anomalie'
    export excel `contexte' HHH_debut commentaire using "$document/SH/HHH_debut_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH HHH_debut 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********H1a. Disposez-vous de postes nouvellement crées, ou sur le point de se libérer ou encore inoccupés ?
* Univers (questionnaire) : permission==1 && HHH_debut!=null
local univers (permission==1) & (HHH_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(H1a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H1a : reponse manquante" if `anomalie'
    export excel `contexte' H1a commentaire using "$document/SH/H1a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H1a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H1a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H1a : reponse hors univers" if `anomalie'
    export excel `contexte' H1a commentaire using "$document/SH/H1a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H1a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H1a) & !inlist(H1a,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H1a : modalite hors domaine" if `anomalie'
    export excel `contexte' H1a commentaire using "$document/SH/H1a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H1a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H1b. Intitulé des postes concernés
* Univers (questionnaire) : permission==1 && H1a==1
local univers (permission==1) & (H1a==1)
*Etape1: Valeurs manquantes
local anomalie H1b__0=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H1b : reponse manquante" if `anomalie'
    export excel `contexte' H1b__0 commentaire using "$document/SH/H1b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H1b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie H1b__0!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H1b : reponse hors univers" if `anomalie'
    export excel `contexte' H1b__0 commentaire using "$document/SH/H1b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H1b 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********H2a. Avez-vous l'intention d'accroître l'effectif du personnel ?
* Univers (questionnaire) : permission==1 && HHH_debut!=null
local univers (permission==1) & (HHH_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(H2a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H2a : reponse manquante" if `anomalie'
    export excel `contexte' H2a commentaire using "$document/SH/H2a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H2a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H2a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H2a : reponse hors univers" if `anomalie'
    export excel `contexte' H2a commentaire using "$document/SH/H2a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H2a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H2a) & !inlist(H2a,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H2a : modalite hors domaine" if `anomalie'
    export excel `contexte' H2a commentaire using "$document/SH/H2a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H2a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H2c. Si vous deviez embaucher des salariés, qui choisiriez-vous en priorité ?
* Univers (questionnaire) : permission==1 && H2a==1
local univers (permission==1) & (H2a==1)
*Etape1: Valeurs manquantes
local anomalie missing(H2c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H2c : reponse manquante" if `anomalie'
    export excel `contexte' H2c commentaire using "$document/SH/H2c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H2c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H2c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H2c : reponse hors univers" if `anomalie'
    export excel `contexte' H2c commentaire using "$document/SH/H2c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H2c 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H2c) & !inlist(H2c,2,3,4,5,6,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H2c : modalite hors domaine" if `anomalie'
    export excel `contexte' H2c commentaire using "$document/SH/H2c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H2c 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H2c_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && H2c==9
local univers (permission==1) & (H2c==9)
*Etape1: Valeurs manquantes
local anomalie H2c_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H2c_AUT : reponse manquante" if `anomalie'
    export excel `contexte' H2c_AUT commentaire using "$document/SH/H2c_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H2c_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie H2c_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H2c_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' H2c_AUT commentaire using "$document/SH/H2c_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H2c_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********H3a. En cas de réduction de la demande de produits ou services, quelle stratégie principale adopterez-vous ?
* Univers (questionnaire) : permission==1 && HHH_debut!=null
local univers (permission==1) & (HHH_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(H3a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H3a : reponse manquante" if `anomalie'
    export excel `contexte' H3a commentaire using "$document/SH/H3a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H3a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H3a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H3a : reponse hors univers" if `anomalie'
    export excel `contexte' H3a commentaire using "$document/SH/H3a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H3a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H3a) & !inlist(H3a,1,2,3,4,5,6,7,8,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H3a : modalite hors domaine" if `anomalie'
    export excel `contexte' H3a commentaire using "$document/SH/H3a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H3a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H3a_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && H3a==9
local univers (permission==1) & (H3a==9)
*Etape1: Valeurs manquantes
local anomalie H3a_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H3a_AUT : reponse manquante" if `anomalie'
    export excel `contexte' H3a_AUT commentaire using "$document/SH/H3a_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H3a_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie H3a_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H3a_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' H3a_AUT commentaire using "$document/SH/H3a_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H3a_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********H3b. Combien de salariés souhaiteriez-vous licencier ?
* Univers (questionnaire) : permission==1 && H3a==1
local univers (permission==1) & (H3a==1)
*Etape1: Valeurs manquantes
local anomalie missing(H3b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H3b : reponse manquante" if `anomalie'
    export excel `contexte' H3b commentaire using "$document/SH/H3b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H3b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H3b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H3b : reponse hors univers" if `anomalie'
    export excel `contexte' H3b commentaire using "$document/SH/H3b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H3b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H3b) & H3b<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H3b : valeur negative" if `anomalie'
    export excel `contexte' H3b commentaire using "$document/SH/H3b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H3b 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(H3b) & !missing(A8b) & H3b>A8b
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H3b : salaries a licencier plus nombreux que l'effectif actuel (A8b)" if `anomalie'
    export excel `contexte' H3b A8b commentaire using "$document/SH/Erreur_H3b_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H3b 4 metier_propose `n'

*********H4. Quelle est la difficulté principale qui peut faire disparaître votre établissement selon-vous ?
* Univers (questionnaire) : permission==1 && HHH_debut!=null
local univers (permission==1) & (HHH_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(H4) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H4 : reponse manquante" if `anomalie'
    export excel `contexte' H4 commentaire using "$document/SH/H4_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H4 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H4) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H4 : reponse hors univers" if `anomalie'
    export excel `contexte' H4 commentaire using "$document/SH/H4_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H4 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H4) & !inlist(H4,1,2,3,4,5,6,7,8,9,10,11,12,13,14,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H4 : modalite hors domaine" if `anomalie'
    export excel `contexte' H4 commentaire using "$document/SH/H4_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H4 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H4_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && H4==99
local univers (permission==1) & (H4==99)
*Etape1: Valeurs manquantes
local anomalie H4_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H4_AUT : reponse manquante" if `anomalie'
    export excel `contexte' H4_AUT commentaire using "$document/SH/H4_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H4_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie H4_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H4_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' H4_AUT commentaire using "$document/SH/H4_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H4_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********H5a. Souhaiteriez-vous que vos enfants continuent l'activité de votre établissement s'ils le désiraient ?
* Univers (questionnaire) : permission==1 && HHH_debut!=null
local univers (permission==1) & (HHH_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(H5a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H5a : reponse manquante" if `anomalie'
    export excel `contexte' H5a commentaire using "$document/SH/H5a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H5a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H5a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H5a : reponse hors univers" if `anomalie'
    export excel `contexte' H5a commentaire using "$document/SH/H5a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H5a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H5a) & !inlist(H5a,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H5a : modalite hors domaine" if `anomalie'
    export excel `contexte' H5a commentaire using "$document/SH/H5a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H5a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H5b. Pour quelle(s) raison(s) souhaiteriez-vous (ou ne souhaiteriez-vous pas) que vos enfants poursuivent l'activité de votre établissement ?
* Univers (questionnaire) : permission==1 && HHH_debut!=null && (H5a == 1 || H5a == 2)
local univers (permission==1) & (HHH_debut!="" & (H5a == 1 | H5a == 2))
*Etape1: Valeurs manquantes
local anomalie missing(H5b__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H5b : reponse manquante" if `anomalie'
    export excel `contexte' H5b__* commentaire using "$document/SH/H5b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H5b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H5b__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H5b : reponse hors univers" if `anomalie'
    export excel `contexte' H5b__* commentaire using "$document/SH/H5b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H5b 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist H5b__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SH H5b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H5b_AUT. Veuillez préciser l'autre raison
* Univers (questionnaire) : permission==1 && H5b.Contains(99)
local univers (permission==1) & ((H5b__99==1))
*Etape1: Valeurs manquantes
local anomalie H5b_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H5b_AUT : reponse manquante" if `anomalie'
    export excel `contexte' H5b_AUT commentaire using "$document/SH/H5b_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H5b_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie H5b_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H5b_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' H5b_AUT commentaire using "$document/SH/H5b_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H5b_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********H6a. Par rapport au mois précédent, comment le bénéfice tiré de votre activité a-t-il évolué au cours du dernier mois ?
* Univers (questionnaire) : permission==1 && HHH_debut!=null
local univers (permission==1) & (HHH_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(H6a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H6a : reponse manquante" if `anomalie'
    export excel `contexte' H6a commentaire using "$document/SH/H6a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H6a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H6a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H6a : reponse hors univers" if `anomalie'
    export excel `contexte' H6a commentaire using "$document/SH/H6a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H6a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H6a) & !inlist(H6a,1,2,3,4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H6a : modalite hors domaine" if `anomalie'
    export excel `contexte' H6a commentaire using "$document/SH/H6a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H6a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H6b. Selon vous, quelles sont les raisons qui expliquent l'augmentation du bénéfice de votre activité au cours du dernier mois ?
* Univers (questionnaire) : permission==1 && H6a==1
local univers (permission==1) & (H6a==1)
*Etape1: Valeurs manquantes
local anomalie missing(H6b__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H6b : reponse manquante" if `anomalie'
    export excel `contexte' H6b__* commentaire using "$document/SH/H6b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H6b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H6b__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H6b : reponse hors univers" if `anomalie'
    export excel `contexte' H6b__* commentaire using "$document/SH/H6b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H6b 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist H6b__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SH H6b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H6b_AUT. Veuillez préciser l'autre raison
* Univers (questionnaire) : permission==1 && H6b.Contains(99)
local univers (permission==1) & ((H6b__99==1))
*Etape1: Valeurs manquantes
local anomalie H6b_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H6b_AUT : reponse manquante" if `anomalie'
    export excel `contexte' H6b_AUT commentaire using "$document/SH/H6b_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H6b_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie H6b_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H6b_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' H6b_AUT commentaire using "$document/SH/H6b_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H6b_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********H6c. Selon vous, quelles sont les raisons qui expliquent la diminution du bénéfice de votre activité au cours du dernier mois ?
* Univers (questionnaire) : permission==1 && H6a==3
local univers (permission==1) & (H6a==3)
*Etape1: Valeurs manquantes
local anomalie missing(H6c__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H6c : reponse manquante" if `anomalie'
    export excel `contexte' H6c__* commentaire using "$document/SH/H6c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H6c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H6c__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H6c : reponse hors univers" if `anomalie'
    export excel `contexte' H6c__* commentaire using "$document/SH/H6c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H6c 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist H6c__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SH H6c 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H6c_AUT. Veuillez préciser
* Univers (questionnaire) : permission==1 && H6c.Contains(99)
local univers (permission==1) & ((H6c__99==1))
*Etape1: Valeurs manquantes
local anomalie H6c_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H6c_AUT : reponse manquante" if `anomalie'
    export excel `contexte' H6c_AUT commentaire using "$document/SH/H6c_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H6c_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie H6c_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H6c_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' H6c_AUT commentaire using "$document/SH/H6c_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H6c_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********H7a. Tenez-vous compte de l’évolution du coût de la vie pour fixer vos prix ?
* Univers (questionnaire) : permission==1 && HHH_debut!=null
local univers (permission==1) & (HHH_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(H7a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H7a : reponse manquante" if `anomalie'
    export excel `contexte' H7a commentaire using "$document/SH/H7a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H7a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H7a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H7a : reponse hors univers" if `anomalie'
    export excel `contexte' H7a commentaire using "$document/SH/H7a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H7a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H7a) & !inlist(H7a,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H7a : modalite hors domaine" if `anomalie'
    export excel `contexte' H7a commentaire using "$document/SH/H7a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H7a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H7b. A votre avis, quelle est la meilleure façon de déterminer le prix des produits / services que vous vendez?
* Univers (questionnaire) : permission==1 && HHH_debut!=null
local univers (permission==1) & (HHH_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(H7b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H7b : reponse manquante" if `anomalie'
    export excel `contexte' H7b commentaire using "$document/SH/H7b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H7b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H7b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H7b : reponse hors univers" if `anomalie'
    export excel `contexte' H7b commentaire using "$document/SH/H7b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H7b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H7b) & !inlist(H7b,1,2,3,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H7b : modalite hors domaine" if `anomalie'
    export excel `contexte' H7b commentaire using "$document/SH/H7b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H7b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H7b_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && H7b==9
local univers (permission==1) & (H7b==9)
*Etape1: Valeurs manquantes
local anomalie H7b_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H7b_AUT : reponse manquante" if `anomalie'
    export excel `contexte' H7b_AUT commentaire using "$document/SH/H7b_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H7b_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie H7b_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H7b_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' H7b_AUT commentaire using "$document/SH/H7b_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H7b_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********H8a. Avez-vous en projet d’enregistrer votre activité auprès de l'administration ?
* Univers (questionnaire) : permission==1 && HHH_debut!=null
local univers (permission==1) & (HHH_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(H8a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8a : reponse manquante" if `anomalie'
    export excel `contexte' H8a commentaire using "$document/SH/H8a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H8a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8a : reponse hors univers" if `anomalie'
    export excel `contexte' H8a commentaire using "$document/SH/H8a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H8a) & !inlist(H8a,1,2,3,4,8)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8a : modalite hors domaine" if `anomalie'
    export excel `contexte' H8a commentaire using "$document/SH/H8a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H8c. Pour quelle raison principale ne souhaitez-vous pas enregistrer votre activité auprès de l’administration ?
* Univers (questionnaire) : permission==1 && H8a==4
local univers (permission==1) & (H8a==4)
*Etape1: Valeurs manquantes
local anomalie missing(H8c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8c : reponse manquante" if `anomalie'
    export excel `contexte' H8c commentaire using "$document/SH/H8c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H8c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8c : reponse hors univers" if `anomalie'
    export excel `contexte' H8c commentaire using "$document/SH/H8c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8c 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H8c) & !inlist(H8c,1,2,3,4,5,6,7,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8c : modalite hors domaine" if `anomalie'
    export excel `contexte' H8c commentaire using "$document/SH/H8c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8c 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H8c_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && H8c==9
local univers (permission==1) & (H8c==9)
*Etape1: Valeurs manquantes
local anomalie H8c_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8c_AUT : reponse manquante" if `anomalie'
    export excel `contexte' H8c_AUT commentaire using "$document/SH/H8c_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8c_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie H8c_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8c_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' H8c_AUT commentaire using "$document/SH/H8c_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8c_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********H8d. A votre avis, quel est le principal intérêt de se faire enregistrer ?
* Univers (questionnaire) : permission==1 && H8a!=null
local univers (permission==1) & (!missing(H8a))
*Etape1: Valeurs manquantes
local anomalie missing(H8d) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8d : reponse manquante" if `anomalie'
    export excel `contexte' H8d commentaire using "$document/SH/H8d_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8d 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H8d) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8d : reponse hors univers" if `anomalie'
    export excel `contexte' H8d commentaire using "$document/SH/H8d_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8d 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H8d) & !inlist(H8d,1,2,3,4,5,6,7,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8d : modalite hors domaine" if `anomalie'
    export excel `contexte' H8d commentaire using "$document/SH/H8d_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8d 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H8d_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && H8d==9
local univers (permission==1) & (H8d==9)
*Etape1: Valeurs manquantes
local anomalie H8d_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8d_AUT : reponse manquante" if `anomalie'
    export excel `contexte' H8d_AUT commentaire using "$document/SH/H8d_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8d_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie H8d_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8d_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' H8d_AUT commentaire using "$document/SH/H8d_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8d_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********H8e1. Connaissez-vous le CEPICI ?
* Univers (questionnaire) : permission==1 && HHH_debut!=null
local univers (permission==1) & (HHH_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(H8e1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8e1 : reponse manquante" if `anomalie'
    export excel `contexte' H8e1 commentaire using "$document/SH/H8e1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8e1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H8e1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8e1 : reponse hors univers" if `anomalie'
    export excel `contexte' H8e1 commentaire using "$document/SH/H8e1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8e1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H8e1) & !inlist(H8e1,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8e1 : modalite hors domaine" if `anomalie'
    export excel `contexte' H8e1 commentaire using "$document/SH/H8e1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8e1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H8e. Pour simplifier les démarches d'enregistrement, êtes-vous favorable au principe du guichet unique ?
* Univers (questionnaire) : permission==1 && H8d!=7 && H8e1!=2
local univers (permission==1) & (H8d!=7 & H8e1!=2)
*Etape1: Valeurs manquantes
local anomalie missing(H8e) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8e : reponse manquante" if `anomalie'
    export excel `contexte' H8e commentaire using "$document/SH/H8e_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8e 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H8e) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8e : reponse hors univers" if `anomalie'
    export excel `contexte' H8e commentaire using "$document/SH/H8e_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8e 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H8e) & !inlist(H8e,1,2,3)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8e : modalite hors domaine" if `anomalie'
    export excel `contexte' H8e commentaire using "$document/SH/H8e_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8e 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H8f. Avez-vous déjà essayé d’enregistrer votre établissement au guichet unique ?
* Univers (questionnaire) : permission==1 && H8d!=7 && H8e1!=2
local univers (permission==1) & (H8d!=7 & H8e1!=2)
*Etape1: Valeurs manquantes
local anomalie missing(H8f) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8f : reponse manquante" if `anomalie'
    export excel `contexte' H8f commentaire using "$document/SH/H8f_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8f 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H8f) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8f : reponse hors univers" if `anomalie'
    export excel `contexte' H8f commentaire using "$document/SH/H8f_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8f 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H8f) & !inlist(H8f,1,2,3)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8f : modalite hors domaine" if `anomalie'
    export excel `contexte' H8f commentaire using "$document/SH/H8f_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8f 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H8g. Pour quelle(s) raison(s) votre démarche d'enregistrement de l'établissement au guichet unique n'a-t-elle pas abouti ?
* Univers (questionnaire) : permission==1 && H8f==2
local univers (permission==1) & (H8f==2)
*Etape1: Valeurs manquantes
local anomalie missing(H8g) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8g : reponse manquante" if `anomalie'
    export excel `contexte' H8g commentaire using "$document/SH/H8g_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8g 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H8g) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8g : reponse hors univers" if `anomalie'
    export excel `contexte' H8g commentaire using "$document/SH/H8g_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8g 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H8g) & !inlist(H8g,1,2,3,4,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8g : modalite hors domaine" if `anomalie'
    export excel `contexte' H8g commentaire using "$document/SH/H8g_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8g 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H8g_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && H8g==9
local univers (permission==1) & (H8g==9)
*Etape1: Valeurs manquantes
local anomalie H8g_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8g_AUT : reponse manquante" if `anomalie'
    export excel `contexte' H8g_AUT commentaire using "$document/SH/H8g_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8g_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie H8g_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H8g_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' H8g_AUT commentaire using "$document/SH/H8g_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H8g_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********H9a. Seriez-vous prêt à payer des impôts/taxes sur votre activité ?
* Univers (questionnaire) : permission==1 && HHH_debut!=null
local univers (permission==1) & (HHH_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(H9a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H9a : reponse manquante" if `anomalie'
    export excel `contexte' H9a commentaire using "$document/SH/H9a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H9a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H9a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H9a : reponse hors univers" if `anomalie'
    export excel `contexte' H9a commentaire using "$document/SH/H9a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H9a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H9a) & !inlist(H9a,1,2,3)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H9a : modalite hors domaine" if `anomalie'
    export excel `contexte' H9a commentaire using "$document/SH/H9a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H9a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H9b. Seriez-vous favorable à la mise en place d'un impôt unique sur votre activité ?
* Univers (questionnaire) : permission==1 && H9a!=3
local univers (permission==1) & (H9a!=3)
*Etape1: Valeurs manquantes
local anomalie missing(H9b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H9b : reponse manquante" if `anomalie'
    export excel `contexte' H9b commentaire using "$document/SH/H9b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H9b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H9b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H9b : reponse hors univers" if `anomalie'
    export excel `contexte' H9b commentaire using "$document/SH/H9b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H9b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H9b) & !inlist(H9b,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H9b : modalite hors domaine" if `anomalie'
    export excel `contexte' H9b commentaire using "$document/SH/H9b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H9b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H9c. Pour vous, si l'on devait payer l'impôt. A quelle fréquence l'impôt doit être payé (Proposer les moidalités à l'enquêté) ?
* Univers (questionnaire) : permission==1 && H9b !=null
local univers (permission==1) & (!missing(H9b))
*Etape1: Valeurs manquantes
local anomalie missing(H9c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H9c : reponse manquante" if `anomalie'
    export excel `contexte' H9c commentaire using "$document/SH/H9c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H9c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H9c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H9c : reponse hors univers" if `anomalie'
    export excel `contexte' H9c commentaire using "$document/SH/H9c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H9c 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H9c) & !inlist(H9c,1,2,3,4,5)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H9c : modalite hors domaine" if `anomalie'
    export excel `contexte' H9c commentaire using "$document/SH/H9c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H9c 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H9d. Si vous devez payer l'impôt, Combien accepteriez-vous de payer par %H9c% ?
* Univers (questionnaire) : permission==1 && H9c!=null
local univers (permission==1) & (!missing(H9c))
*Etape1: Valeurs manquantes
local anomalie missing(H9d) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H9d : reponse manquante" if `anomalie'
    export excel `contexte' H9d commentaire using "$document/SH/H9d_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H9d 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H9d) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H9d : reponse hors univers" if `anomalie'
    export excel `contexte' H9d commentaire using "$document/SH/H9d_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H9d 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H9d) & H9d<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H9d : valeur negative" if `anomalie'
    export excel `contexte' H9d commentaire using "$document/SH/H9d_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H9d 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H11a. Qu’est-ce qui vous motive à continuer d’exercer cette activité ?
* Univers (questionnaire) : permission==1 && HHH_debut!=null
local univers (permission==1) & (HHH_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(H11a__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H11a : reponse manquante" if `anomalie'
    export excel `contexte' H11a__* commentaire using "$document/SH/H11a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H11a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H11a__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H11a : reponse hors univers" if `anomalie'
    export excel `contexte' H11a__* commentaire using "$document/SH/H11a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H11a 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist H11a__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SH H11a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H11a_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && H11a.ContainsAny(99)
local univers (permission==1) & ((H11a__99==1))
*Etape1: Valeurs manquantes
local anomalie H11a_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H11a_AUT : reponse manquante" if `anomalie'
    export excel `contexte' H11a_AUT commentaire using "$document/SH/H11a_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H11a_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie H11a_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H11a_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' H11a_AUT commentaire using "$document/SH/H11a_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H11a_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********H11b. Parmi les réponses précédemment mentionnées, précisez la plus importante
* Univers (questionnaire) : permission==1 && H11a!=null
local univers (permission==1) & (!missing(H11a__1))
*Etape1: Valeurs manquantes
local anomalie missing(H11b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H11b : reponse manquante" if `anomalie'
    export excel `contexte' H11b commentaire using "$document/SH/H11b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H11b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H11b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H11b : reponse hors univers" if `anomalie'
    export excel `contexte' H11b commentaire using "$document/SH/H11b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H11b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H11b) & !inlist(H11b,1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H11b : modalite hors domaine" if `anomalie'
    export excel `contexte' H11b commentaire using "$document/SH/H11b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H11b 3 questionnaire `n'
*Etape4: Vraisemblance
cap drop _coche
gen byte _coche = 0
foreach v of varlist H11a__* {
    local code = substr("`v'", strpos("`v'", "__") + 2, .)
    replace _coche = 1 if H11b==`code' & `v'==1
}
local anomalie !missing(H11b) & _coche==0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H11b : motivation principale non cochee en H11a" if `anomalie'
    export excel `contexte' H11b H11a__1 H11a__2 H11a__3 H11a__4 H11a__5 H11a__6 H11a__7 H11a__8 H11a__9 H11a__10 H11a__11 H11a__12 H11a__13 H11a__14 H11a__15 H11a__16 H11a__17 H11a__18 H11a__19 H11a__20 H11a__99 commentaire using "$document/SH/Erreur_H11b_H11a_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H11b 4 metier_propose `n'

*********H12. Si c'était possible que préféreriez-vous ?
* Univers (questionnaire) : permission==1 && HHH_debut!=null
local univers (permission==1) & (HHH_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(H12__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H12 : reponse manquante" if `anomalie'
    export excel `contexte' H12__* commentaire using "$document/SH/H12_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H12 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H12__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H12 : reponse hors univers" if `anomalie'
    export excel `contexte' H12__* commentaire using "$document/SH/H12_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H12 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist H12__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SH H12 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********HHH_fin. Date et heure de fin
* Univers (questionnaire) : permission==1 && HHH_debut!=null
local univers (permission==1) & (HHH_debut!="")
*Etape1: Valeurs manquantes
local anomalie HHH_fin=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHH_fin : reponse manquante" if `anomalie'
    export excel `contexte' HHH_fin commentaire using "$document/SH/HHH_fin_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH HHH_fin 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHH_fin!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHH_fin : reponse hors univers" if `anomalie'
    export excel `contexte' HHH_fin commentaire using "$document/SH/HHH_fin_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH HHH_fin 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche n_mainoeuvre n_chefs ca_rosters
cap drop A8b K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_upi/UPI_SH_conjoncture.dta", replace


///////////////////////// ROSTER Poste_New /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Poste_New.dta"
if _rc use "$datain_standard/ROSTER_Poste_New.dta", clear
else use "$standard_annexe/ROSTER_Poste_New.dta", clear

* Cle du roster
isid interview__key Poste_New__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SH Poste_New 0 donnees `r(N)'   // lignes de roster sans entretien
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
local contexte interview__key Poste_New__id H1b cle_UPI version_questionnaire R2b R2a K1 interview__status

*********H1c. Type de poste ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(H1c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H1c : reponse manquante" if `anomalie'
    export excel `contexte' H1c commentaire using "$document/SH/H1c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H1c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H1c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H1c : reponse hors univers" if `anomalie'
    export excel `contexte' H1c commentaire using "$document/SH/H1c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H1c 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H1c) & !inlist(H1c,1,2,3)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H1c : modalite hors domaine" if `anomalie'
    export excel `contexte' H1c commentaire using "$document/SH/H1c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H1c 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H1d. Niveau d’études requis
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(H1d) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H1d : reponse manquante" if `anomalie'
    export excel `contexte' H1d commentaire using "$document/SH/H1d_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H1d 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H1d) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H1d : reponse hors univers" if `anomalie'
    export excel `contexte' H1d commentaire using "$document/SH/H1d_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H1d 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H1d) & !inlist(H1d,1,2,3,4,5,6,7,8,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H1d : modalite hors domaine" if `anomalie'
    export excel `contexte' H1d commentaire using "$document/SH/H1d_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H1d 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********H1e. Effectif
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(H1e) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H1e : reponse manquante" if `anomalie'
    export excel `contexte' H1e commentaire using "$document/SH/H1e_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H1e 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(H1e) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H1e : reponse hors univers" if `anomalie'
    export excel `contexte' H1e commentaire using "$document/SH/H1e_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H1e 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(H1e) & H1e<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "H1e : valeur negative" if `anomalie'
    export excel `contexte' H1e commentaire using "$document/SH/H1e_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SH H1e 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Poste_New.dta", replace
