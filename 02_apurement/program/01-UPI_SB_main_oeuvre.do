
*********CARACTERISTIQUES DE LA MAIN D'OEUVRE

****Genere par tools/generer_sections.py a partir du questionnaire Survey Solutions.
****Ne pas modifier a la main : ajouter les regles dans REGLES (generer_sections.py) puis regenerer.
*=============================================

capture mkdir "$document/SB"

use "$datain_standard/UPI_SB_main_oeuvre.dta", clear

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

***********|||CARACTERISTIQUES DE LA MAIN D'OEUVRE******************

*Etape1: Valeurs manquantes: Est ce que ceux qui devaient repondre ont veritablement repondu?
*Etape2: Coherence des sauts: Est ce que ceux qui ont repondu devaient repondre?
*Etape3: Est ce que les reponses donnees sont celles qu'on attendait?
*Etape4: Les reponses donnees sont elles coherentes au regard des precedentes?
* Source de chaque controle : questionnaire (conditions du CAPI) ou metier_propose (a valider).
* Aucun controle ne modifie les donnees : les cas sont comptes, exportes et notes au bilan.

*********HHB_debut. Date et heure de début
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie HHB_debut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHB_debut : reponse manquante" if `anomalie'
    export excel `contexte' HHB_debut commentaire using "$document/SB/HHB_debut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB HHB_debut 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHB_debut!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHB_debut : reponse hors univers" if `anomalie'
    export excel `contexte' HHB_debut commentaire using "$document/SB/HHB_debut_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB HHB_debut 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********B1. Nom et prénoms de(s) employé(s)
* Univers (questionnaire) : permission==1 && HHB_debut!=null
local univers (permission==1) & (HHB_debut!="")
*Etape1: Valeurs manquantes
local anomalie B1__0=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B1 : reponse manquante" if `anomalie'
    export excel `contexte' B1__0 commentaire using "$document/SB/B1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie B1__0!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B1 : reponse hors univers" if `anomalie'
    export excel `contexte' B1__0 commentaire using "$document/SB/B1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B1 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
cap drop n_mainoeuvre n_chefs
preserve
    use "$datain_standard/ROSTER_mainoeuvre.dta", clear
    gen byte n_chefs = (B4==1)
    gen byte n_mainoeuvre = 1
    collapse (sum) n_mainoeuvre n_chefs, by(interview__key)
    tempfile nb_mainoeuvre
    save `nb_mainoeuvre'
restore
merge 1:1 interview__key using `nb_mainoeuvre', nogenerate keep(master match)
replace n_mainoeuvre = 0 if missing(n_mainoeuvre)
replace n_chefs = 0 if missing(n_chefs)
local anomalie permission==1 & !missing(A8b) & n_mainoeuvre!=A8b
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "Nombre de personnes listees en B1 different de l'effectif actuel A8b (y compris le chef)" if `anomalie'
    export excel `contexte' B1__0 A8b n_mainoeuvre commentaire using "$document/SB/Erreur_B1_A8b_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B1 4 metier_propose `n'
local anomalie permission==1 & n_mainoeuvre>0 & n_chefs!=1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "Main d'oeuvre : aucun ou plusieurs chefs d'UPI (B4==1) parmi les personnes listees" if `anomalie'
    export excel `contexte' B1__0 n_mainoeuvre n_chefs commentaire using "$document/SB/Erreur_B4_chef.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B1 4 metier_propose `n'

*********B11. Avez-vous eu bénéficié de l’entraide villageoise dans le cadre d'activité agricole ?
* Univers (questionnaire) : permission==1 && B1!=null
local univers (permission==1) & (B1__0!="")
*Etape1: Valeurs manquantes
local anomalie missing(B11) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B11 : reponse manquante" if `anomalie'
    export excel `contexte' B11 commentaire using "$document/SB/B11_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B11 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B11) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B11 : reponse hors univers" if `anomalie'
    export excel `contexte' B11 commentaire using "$document/SB/B11_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B11 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B11) & !inlist(B11,1,2,3)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B11 : modalite hors domaine" if `anomalie'
    export excel `contexte' B11 commentaire using "$document/SB/B11_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B11 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B12. Combien de personnes vous ont aidé (lire l'instruction) ?
* Univers (questionnaire) : permission==1 && B11==1
local univers (permission==1) & (B11==1)
*Etape1: Valeurs manquantes
local anomalie missing(B12) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B12 : reponse manquante" if `anomalie'
    export excel `contexte' B12 commentaire using "$document/SB/B12_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B12 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B12) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B12 : reponse hors univers" if `anomalie'
    export excel `contexte' B12 commentaire using "$document/SB/B12_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B12 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B12) & B12<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B12 : valeur negative" if `anomalie'
    export excel `contexte' B12 commentaire using "$document/SB/B12_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B12 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B13. A quel niveau sont-ils intervenus ?
* Univers (questionnaire) : permission==1 && B11==1
local univers (permission==1) & (B11==1)
*Etape1: Valeurs manquantes
local anomalie missing(B13__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B13 : reponse manquante" if `anomalie'
    export excel `contexte' B13__* commentaire using "$document/SB/B13_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B13 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B13__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B13 : reponse hors univers" if `anomalie'
    export excel `contexte' B13__* commentaire using "$document/SB/B13_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B13 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist B13__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SB B13 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B14. Comment sont-ils rémunérés ?
* Univers (questionnaire) : permission==1 && B11==1
local univers (permission==1) & (B11==1)
*Etape1: Valeurs manquantes
local anomalie missing(B14__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B14 : reponse manquante" if `anomalie'
    export excel `contexte' B14__* commentaire using "$document/SB/B14_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B14 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B14__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B14 : reponse hors univers" if `anomalie'
    export excel `contexte' B14__* commentaire using "$document/SB/B14_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B14 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist B14__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SB B14 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B14X. Préciser
* Univers (questionnaire) : permission==1 && B14.Contains(9)
local univers (permission==1) & ((B14__9==1))
*Etape1: Valeurs manquantes
local anomalie B14X=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B14X : reponse manquante" if `anomalie'
    export excel `contexte' B14X commentaire using "$document/SB/B14X_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B14X 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie B14X!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B14X : reponse hors univers" if `anomalie'
    export excel `contexte' B14X commentaire using "$document/SB/B14X_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B14X 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********B15. Pendant combien de jours ont-ils travaillé ?
* Univers (questionnaire) : permission==1 && B11==1
local univers (permission==1) & (B11==1)
*Etape1: Valeurs manquantes
local anomalie missing(B15) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B15 : reponse manquante" if `anomalie'
    export excel `contexte' B15 commentaire using "$document/SB/B15_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B15 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B15) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B15 : reponse hors univers" if `anomalie'
    export excel `contexte' B15 commentaire using "$document/SB/B15_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B15 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B15) & B15<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B15 : valeur negative" if `anomalie'
    export excel `contexte' B15 commentaire using "$document/SB/B15_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B15 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B16. Pendant combien d’heures en moyenne par jour ont-ils travaillé ?
* Univers (questionnaire) : permission==1 && B11==1
local univers (permission==1) & (B11==1)
*Etape1: Valeurs manquantes
local anomalie missing(B16) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B16 : reponse manquante" if `anomalie'
    export excel `contexte' B16 commentaire using "$document/SB/B16_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B16 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B16) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B16 : reponse hors univers" if `anomalie'
    export excel `contexte' B16 commentaire using "$document/SB/B16_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B16 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B16) & B16<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B16 : valeur negative" if `anomalie'
    export excel `contexte' B16 commentaire using "$document/SB/B16_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B16 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B17. A combien évaluez-vous la rémunération de cette entraide ?
* Univers (questionnaire) : permission==1 && B11==1
local univers (permission==1) & (B11==1)
*Etape1: Valeurs manquantes
local anomalie missing(B17) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B17 : reponse manquante" if `anomalie'
    export excel `contexte' B17 commentaire using "$document/SB/B17_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B17 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B17) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B17 : reponse hors univers" if `anomalie'
    export excel `contexte' B17 commentaire using "$document/SB/B17_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B17 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B17) & B17<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B17 : valeur negative" if `anomalie'
    export excel `contexte' B17 commentaire using "$document/SB/B17_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B17 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B18. Au cours de l'année dernière, avez-vous donné à vos employés (y compris vous même), en plus de leur salaire, des primes ou d'autres avantages ?
* Univers (questionnaire) : permission==1 && B1!=null
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (B11==1))) | (inlist(version_questionnaire,2,4) & ((permission==1) & (B1__0!="")))
*Etape1: Valeurs manquantes
local anomalie missing(B18) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18 : reponse manquante" if `anomalie'
    export excel `contexte' B18 commentaire using "$document/SB/B18_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B18) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18 : reponse hors univers" if `anomalie'
    export excel `contexte' B18 commentaire using "$document/SB/B18_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B18) & !inlist(B18,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18 : modalite hors domaine" if `anomalie'
    export excel `contexte' B18 commentaire using "$document/SB/B18_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B18a. Quel est le montant total des primes de fin d'année que vous avez versées à vos employés (y compris vous même) ? (FCFA)
* Univers (questionnaire) : permission==1 && B1!=null
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (B1__0!="" & B18==1))) | (inlist(version_questionnaire,2,4) & ((permission==1) & (B1__0!="")))
*Etape1: Valeurs manquantes
local anomalie missing(B18a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18a : reponse manquante" if `anomalie'
    export excel `contexte' B18a commentaire using "$document/SB/B18a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B18a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18a : reponse hors univers" if `anomalie'
    export excel `contexte' B18a commentaire using "$document/SB/B18a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B18a) & B18a<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18a : valeur negative" if `anomalie'
    export excel `contexte' B18a commentaire using "$document/SB/B18a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18a 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(B18a) & B18a<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18a : montant negatif" if `anomalie'
    export excel `contexte' B18a commentaire using "$document/SB/Erreur_B18a_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18a 4 questionnaire `n'

*********B18b. Quel est le montant total payé à vos employés (y compris vous même) pour leurs congés annuels ou leurs jours de congé non pris ? (FCFA)
* Univers (questionnaire) : permission==1 && B1!=null
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (B1__0!="" & B18==1))) | (inlist(version_questionnaire,2,4) & ((permission==1) & (B1__0!="")))
*Etape1: Valeurs manquantes
local anomalie missing(B18b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18b : reponse manquante" if `anomalie'
    export excel `contexte' B18b commentaire using "$document/SB/B18b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B18b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18b : reponse hors univers" if `anomalie'
    export excel `contexte' B18b commentaire using "$document/SB/B18b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B18b) & B18b<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18b : valeur negative" if `anomalie'
    export excel `contexte' B18b commentaire using "$document/SB/B18b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18b 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(B18b) & B18b<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18b : montant negatif" if `anomalie'
    export excel `contexte' B18b commentaire using "$document/SB/Erreur_B18b_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18b 4 questionnaire `n'

*********B18c. Quel est le montant total versé à vos employés (y compris vous même) pendant leurs congés de maladie ? (FCFA)
* Univers (questionnaire) : permission==1 && B1!=null
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (B1__0!="" & B18==1))) | (inlist(version_questionnaire,2,4) & ((permission==1) & (B1__0!="")))
*Etape1: Valeurs manquantes
local anomalie missing(B18c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18c : reponse manquante" if `anomalie'
    export excel `contexte' B18c commentaire using "$document/SB/B18c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B18c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18c : reponse hors univers" if `anomalie'
    export excel `contexte' B18c commentaire using "$document/SB/B18c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18c 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B18c) & B18c<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18c : valeur negative" if `anomalie'
    export excel `contexte' B18c commentaire using "$document/SB/B18c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18c 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(B18c) & B18c<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18c : montant negatif" if `anomalie'
    export excel `contexte' B18c commentaire using "$document/SB/Erreur_B18c_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18c 4 questionnaire `n'

*********B18d. Quel est le montant total des bénéfices que vous avez partagé avec vos employés (y compris vous même) ? (FCFA)
* Univers (questionnaire) : permission==1 && B1!=null
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (B1__0!="" & B18==1))) | (inlist(version_questionnaire,2,4) & ((permission==1) & (B1__0!="")))
*Etape1: Valeurs manquantes
local anomalie missing(B18d) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18d : reponse manquante" if `anomalie'
    export excel `contexte' B18d commentaire using "$document/SB/B18d_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18d 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B18d) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18d : reponse hors univers" if `anomalie'
    export excel `contexte' B18d commentaire using "$document/SB/B18d_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18d 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B18d) & B18d<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18d : valeur negative" if `anomalie'
    export excel `contexte' B18d commentaire using "$document/SB/B18d_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18d 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(B18d) & B18d<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18d : montant negatif" if `anomalie'
    export excel `contexte' B18d commentaire using "$document/SB/Erreur_B18d_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18d 4 questionnaire `n'

*********B18e. Quelle est la valeur totale des autres avantages que vous avez accordés à vos employés (y compris vous même), en dehors de l'argent ? (FCFA)
* Univers (questionnaire) : permission==1 && B1!=null
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (B1__0!="" & B18==1))) | (inlist(version_questionnaire,2,4) & ((permission==1) & (B1__0!="")))
*Etape1: Valeurs manquantes
local anomalie missing(B18e) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18e : reponse manquante" if `anomalie'
    export excel `contexte' B18e commentaire using "$document/SB/B18e_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18e 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B18e) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18e : reponse hors univers" if `anomalie'
    export excel `contexte' B18e commentaire using "$document/SB/B18e_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18e 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B18e) & B18e<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18e : valeur negative" if `anomalie'
    export excel `contexte' B18e commentaire using "$document/SB/B18e_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18e 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(B18e) & B18e<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18e : montant negatif" if `anomalie'
    export excel `contexte' B18e commentaire using "$document/SB/Erreur_B18e_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18e 4 questionnaire `n'

*********B18f. Quel est le montant total des autres primes ou avantages en argent que vous avez accordés à vos employés (y compris vous même) ? (FCFA)
* Univers (questionnaire) : permission==1 && B1!=null
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & (B1__0!="" & B18==1))) | (inlist(version_questionnaire,2,4) & ((permission==1) & (B1__0!="")))
*Etape1: Valeurs manquantes
local anomalie missing(B18f) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18f : reponse manquante" if `anomalie'
    export excel `contexte' B18f commentaire using "$document/SB/B18f_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18f 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B18f) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18f : reponse hors univers" if `anomalie'
    export excel `contexte' B18f commentaire using "$document/SB/B18f_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18f 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B18f) & B18f<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18f : valeur negative" if `anomalie'
    export excel `contexte' B18f commentaire using "$document/SB/B18f_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18f 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(B18f) & B18f<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B18f : montant negatif" if `anomalie'
    export excel `contexte' B18f commentaire using "$document/SB/Erreur_B18f_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B18f 4 questionnaire `n'

*********B19. Combien des personnes avez-vous recruté au total au cours des 12 derniers mois ?
* Univers (questionnaire) : permission==1 && HHB_debut!=null
local univers (permission==1) & (HHB_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(B19) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B19 : reponse manquante" if `anomalie'
    export excel `contexte' B19 commentaire using "$document/SB/B19_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B19 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B19) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B19 : reponse hors univers" if `anomalie'
    export excel `contexte' B19 commentaire using "$document/SB/B19_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B19 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B19) & B19<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B19 : valeur negative" if `anomalie'
    export excel `contexte' B19 commentaire using "$document/SB/B19_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B19 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(B19) & B19<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B19 : nombre de recrutements negatif" if `anomalie'
    export excel `contexte' B19 commentaire using "$document/SB/Erreur_B19_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B19 4 questionnaire `n'

*********B20. Parmi les personnes que vous avez recrutées, combien étaient à la recherche d'un emploi pour la première fois ?
* Univers (questionnaire) : permission==1 && B19>0
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & ((B12>0 & !missing(B12)) & B19!=0))) | (inlist(version_questionnaire,2) & ((permission==1) & ((B12>0 & !missing(B12))))) | (inlist(version_questionnaire,4) & ((permission==1) & ((B19>0 & !missing(B19)))))
*Etape1: Valeurs manquantes
local anomalie missing(B20) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B20 : reponse manquante" if `anomalie'
    export excel `contexte' B20 commentaire using "$document/SB/B20_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B20 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B20) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B20 : reponse hors univers" if `anomalie'
    export excel `contexte' B20 commentaire using "$document/SB/B20_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B20 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B20) & B20<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B20 : valeur negative" if `anomalie'
    export excel `contexte' B20 commentaire using "$document/SB/B20_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B20 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(B20) & !missing(B19) & (B20<0 | B20>B19)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B20 : primo-demandeurs hors de l'intervalle 0 - recrutements (B19). Le CAPI compare a B12 (entraide) : a corriger dans le questionnaire" if `anomalie'
    export excel `contexte' B20 commentaire using "$document/SB/Erreur_B20_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B20 4 metier_propose `n'

*********B21. Combien d’employés au total ont quitté votre unité de production au cours des 12 derniers mois ?
* Univers (questionnaire) : permission==1 && HHB_debut!=null
local univers (permission==1) & (HHB_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(B21) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B21 : reponse manquante" if `anomalie'
    export excel `contexte' B21 commentaire using "$document/SB/B21_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B21 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B21) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B21 : reponse hors univers" if `anomalie'
    export excel `contexte' B21 commentaire using "$document/SB/B21_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B21 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B21) & B21<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B21 : valeur negative" if `anomalie'
    export excel `contexte' B21 commentaire using "$document/SB/B21_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B21 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(B21) & B21<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B21 : nombre de departs negatif" if `anomalie'
    export excel `contexte' B21 commentaire using "$document/SB/Erreur_B21_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B21 4 questionnaire `n'

*********HHB_fin. Date et heure de fin
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie HHB_fin=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHB_fin : reponse manquante" if `anomalie'
    export excel `contexte' HHB_fin commentaire using "$document/SB/HHB_fin_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB HHB_fin 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHB_fin!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHB_fin : reponse hors univers" if `anomalie'
    export excel `contexte' HHB_fin commentaire using "$document/SB/HHB_fin_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB HHB_fin 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche n_mainoeuvre n_chefs ca_rosters
cap drop A8b K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_upi/UPI_SB_main_oeuvre.dta", replace


///////////////////////// ROSTER mainoeuvre /////////////////////////

capture confirm file "$standard_annexe/ROSTER_mainoeuvre.dta"
if _rc use "$datain_standard/ROSTER_mainoeuvre.dta", clear
else use "$standard_annexe/ROSTER_mainoeuvre.dta", clear

* Cle du roster
isid interview__key mainoeuvre__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SB mainoeuvre 0 donnees `r(N)'   // lignes de roster sans entretien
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
local contexte interview__key mainoeuvre__id B1 cle_UPI version_questionnaire R2b R2a K1 interview__status

*********B1A. Quel est le poste occupé par %rostertitle% ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie B1A=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B1A : reponse manquante" if `anomalie'
    export excel `contexte' B1A commentaire using "$document/SB/B1A_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B1A 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie B1A!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B1A : reponse hors univers" if `anomalie'
    export excel `contexte' B1A commentaire using "$document/SB/B1A_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B1A 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********B2. Sexe
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(B2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B2 : reponse manquante" if `anomalie'
    export excel `contexte' B2 commentaire using "$document/SB/B2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B2 : reponse hors univers" if `anomalie'
    export excel `contexte' B2 commentaire using "$document/SB/B2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B2) & !inlist(B2,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B2 : modalite hors domaine" if `anomalie'
    export excel `contexte' B2 commentaire using "$document/SB/B2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B3bJ. Date de naissance (Jours)
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(B3bJ) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3bJ : reponse manquante" if `anomalie'
    export excel `contexte' B3bJ commentaire using "$document/SB/B3bJ_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3bJ 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B3bJ) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3bJ : reponse hors univers" if `anomalie'
    export excel `contexte' B3bJ commentaire using "$document/SB/B3bJ_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3bJ 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B3bJ) & B3bJ<0 & !inlist(B3bJ,8888)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3bJ : valeur negative" if `anomalie'
    export excel `contexte' B3bJ commentaire using "$document/SB/B3bJ_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3bJ 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(B3bJ) & !(inrange(B3bJ,1,31) | B3bJ==8888)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3bJ : jour de naissance hors 1-31" if `anomalie'
    export excel `contexte' B3bJ commentaire using "$document/SB/Erreur_B3bJ_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3bJ 4 questionnaire `n'

*********B3bM. Date de naissance (Mois)
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(B3bM) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3bM : reponse manquante" if `anomalie'
    export excel `contexte' B3bM commentaire using "$document/SB/B3bM_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3bM 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B3bM) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3bM : reponse hors univers" if `anomalie'
    export excel `contexte' B3bM commentaire using "$document/SB/B3bM_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3bM 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B3bM) & B3bM<0 & !inlist(B3bM,8888)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3bM : valeur negative" if `anomalie'
    export excel `contexte' B3bM commentaire using "$document/SB/B3bM_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3bM 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(B3bM) & !(inrange(B3bM,1,12) | B3bM==8888)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3bM : mois de naissance hors 1-12" if `anomalie'
    export excel `contexte' B3bM commentaire using "$document/SB/Erreur_B3bM_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3bM 4 questionnaire `n'

*********B3bA. Date de naissance (Année)
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(B3bA) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3bA : reponse manquante" if `anomalie'
    export excel `contexte' B3bA commentaire using "$document/SB/B3bA_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3bA 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B3bA) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3bA : reponse hors univers" if `anomalie'
    export excel `contexte' B3bA commentaire using "$document/SB/B3bA_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3bA 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B3bA) & B3bA<0 & !inlist(B3bA,8888)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3bA : valeur negative" if `anomalie'
    export excel `contexte' B3bA commentaire using "$document/SB/B3bA_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3bA 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(B3bA) & !(inrange(B3bA,1925,2010) | B3bA==8888)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3bA : annee de naissance hors 1925-2010" if `anomalie'
    export excel `contexte' B3bA commentaire using "$document/SB/Erreur_B3bA_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3bA 4 questionnaire `n'

*********B3a. Âge (en année révolue) ?
* Univers (questionnaire) : permission==1 && B3bA==8888
local univers (permission==1) & (B3bA==8888)
*Etape1: Valeurs manquantes
local anomalie missing(B3a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3a : reponse manquante" if `anomalie'
    export excel `contexte' B3a commentaire using "$document/SB/B3a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B3a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3a : reponse hors univers" if `anomalie'
    export excel `contexte' B3a commentaire using "$document/SB/B3a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B3a) & B3a<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3a : valeur negative" if `anomalie'
    export excel `contexte' B3a commentaire using "$document/SB/B3a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3a 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(B3a) & !inrange(B3a,15,100)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B3a : age hors 15-100 ans" if `anomalie'
    export excel `contexte' B3a commentaire using "$document/SB/Erreur_B3a_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B3a 4 questionnaire `n'

*********B4. Lien de parenté avec le chef de l’UPI
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(B4) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B4 : reponse manquante" if `anomalie'
    export excel `contexte' B4 commentaire using "$document/SB/B4_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B4 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B4) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B4 : reponse hors univers" if `anomalie'
    export excel `contexte' B4 commentaire using "$document/SB/B4_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B4 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B4) & !inlist(B4,1,2,3,4,5)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B4 : modalite hors domaine" if `anomalie'
    export excel `contexte' B4 commentaire using "$document/SB/B4_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B4 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B5. Niveau d’études actuel ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(B5) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B5 : reponse manquante" if `anomalie'
    export excel `contexte' B5 commentaire using "$document/SB/B5_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B5 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B5) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B5 : reponse hors univers" if `anomalie'
    export excel `contexte' B5 commentaire using "$document/SB/B5_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B5 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B5) & !inlist(B5,1,2,3,4,5,6,7,8,9,10,11)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B5 : modalite hors domaine" if `anomalie'
    export excel `contexte' B5 commentaire using "$document/SB/B5_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B5 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B6. Ancienneté ( indiquez le temps passé dans l’UPI)
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(B6) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B6 : reponse manquante" if `anomalie'
    export excel `contexte' B6 commentaire using "$document/SB/B6_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B6 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B6) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B6 : reponse hors univers" if `anomalie'
    export excel `contexte' B6 commentaire using "$document/SB/B6_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B6 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B6) & B6<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B6 : valeur negative" if `anomalie'
    export excel `contexte' B6 commentaire using "$document/SB/B6_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B6 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(B6) & B6<=0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B6 : anciennete nulle ou negative" if `anomalie'
    export excel `contexte' B6 commentaire using "$document/SB/Erreur_B6_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B6 4 questionnaire `n'

*********B6_unite. Veuillez choisir l'unité ?
* Univers (questionnaire) : permission==1 && B6!=null
local univers (permission==1) & (!missing(B6))
*Etape1: Valeurs manquantes
local anomalie missing(B6_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B6_unite : reponse manquante" if `anomalie'
    export excel `contexte' B6_unite commentaire using "$document/SB/B6_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B6_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B6_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B6_unite : reponse hors univers" if `anomalie'
    export excel `contexte' B6_unite commentaire using "$document/SB/B6_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B6_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B6_unite) & !inlist(B6_unite,1,2,3,4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B6_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' B6_unite commentaire using "$document/SB/B6_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B6_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B6a. %rostertitle% a-t-il un handicap physique ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(B6a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B6a : reponse manquante" if `anomalie'
    export excel `contexte' B6a commentaire using "$document/SB/B6a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B6a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B6a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B6a : reponse hors univers" if `anomalie'
    export excel `contexte' B6a commentaire using "$document/SB/B6a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B6a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B6a) & !inlist(B6a,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B6a : modalite hors domaine" if `anomalie'
    export excel `contexte' B6a commentaire using "$document/SB/B6a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B6a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B7. %rostertitle% est-il un travailleur permanent ou temporaire ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(B7) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B7 : reponse manquante" if `anomalie'
    export excel `contexte' B7 commentaire using "$document/SB/B7_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B7 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B7) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B7 : reponse hors univers" if `anomalie'
    export excel `contexte' B7 commentaire using "$document/SB/B7_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B7 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B7) & !inlist(B7,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B7 : modalite hors domaine" if `anomalie'
    export excel `contexte' B7 commentaire using "$document/SB/B7_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B7 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B8. Nature de paiement de %rostertitle% ?
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(B8) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B8 : reponse manquante" if `anomalie'
    export excel `contexte' B8 commentaire using "$document/SB/B8_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B8 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B8) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B8 : reponse hors univers" if `anomalie'
    export excel `contexte' B8 commentaire using "$document/SB/B8_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B8 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B8) & !inlist(B8,1,2,3,4,5,6,7)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B8 : modalite hors domaine" if `anomalie'
    export excel `contexte' B8 commentaire using "$document/SB/B8_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B8 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B9. Indiquez la dernière rémunération perçue (en F.CFA)
* Univers (questionnaire) : permission==1 && B8!=7
local univers (permission==1) & (B8!=7)
*Etape1: Valeurs manquantes
local anomalie missing(B9) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B9 : reponse manquante" if `anomalie'
    export excel `contexte' B9 commentaire using "$document/SB/B9_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B9 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B9) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B9 : reponse hors univers" if `anomalie'
    export excel `contexte' B9 commentaire using "$document/SB/B9_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B9 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B9) & B9<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B9 : valeur negative" if `anomalie'
    export excel `contexte' B9 commentaire using "$document/SB/B9_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B9 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(B9) & B9<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B9 : remuneration negative" if `anomalie'
    export excel `contexte' B9 commentaire using "$document/SB/Erreur_B9_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B9 4 questionnaire `n'
local anomalie B9==0 & B8!=7 & !missing(B8)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B9 : remuneration nulle alors que la personne est remuneree (B8)" if `anomalie'
    export excel `contexte' B9 commentaire using "$document/SB/Erreur_B9_B8_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B9 4 metier_propose `n'

*********B9a. Veuillez choisir la périodicité ?
* Univers (questionnaire) : permission==1 && B8!=7
local univers (permission==1) & (B8!=7)
*Etape1: Valeurs manquantes
local anomalie missing(B9a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B9a : reponse manquante" if `anomalie'
    export excel `contexte' B9a commentaire using "$document/SB/B9a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B9a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B9a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B9a : reponse hors univers" if `anomalie'
    export excel `contexte' B9a commentaire using "$document/SB/B9a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B9a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B9a) & !inlist(B9a,1,2,3,4,5,6)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B9a : modalite hors domaine" if `anomalie'
    export excel `contexte' B9a commentaire using "$document/SB/B9a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B9a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********B10. Nationalité
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie missing(B10) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B10 : reponse manquante" if `anomalie'
    export excel `contexte' B10 commentaire using "$document/SB/B10_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B10 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(B10) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B10 : reponse hors univers" if `anomalie'
    export excel `contexte' B10 commentaire using "$document/SB/B10_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B10 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(B10) & !inlist(B10,1,2,3,4,5)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "B10 : modalite hors domaine" if `anomalie'
    export excel `contexte' B10 commentaire using "$document/SB/B10_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SB B10 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_mainoeuvre.dta", replace
