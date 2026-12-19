
*********DIFFICULTES ET PERSPECTIVES

****Genere par tools/generer_sections.py a partir du questionnaire Survey Solutions.
****Ne pas modifier a la main : ajouter les regles dans REGLES (generer_sections.py) puis regenerer.
*=============================================

capture mkdir "$document/SG"

use "$datain_standard/UPI_SG_difficultes.dta", clear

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

***********|||DIFFICULTES ET PERSPECTIVES******************

*Etape1: Valeurs manquantes: Est ce que ceux qui devaient repondre ont veritablement repondu?
*Etape2: Coherence des sauts: Est ce que ceux qui ont repondu devaient repondre?
*Etape3: Est ce que les reponses donnees sont celles qu'on attendait?
*Etape4: Les reponses donnees sont elles coherentes au regard des precedentes?
* Source de chaque controle : questionnaire (conditions du CAPI) ou metier_propose (a valider).
* Aucun controle ne modifie les donnees : les cas sont comptes, exportes et notes au bilan.

*********HHG_debut. Date et heure de début
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie HHG_debut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHG_debut : reponse manquante" if `anomalie'
    export excel `contexte' HHG_debut commentaire using "$document/SG/HHG_debut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG HHG_debut 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHG_debut!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHG_debut : reponse hors univers" if `anomalie'
    export excel `contexte' HHG_debut commentaire using "$document/SG/HHG_debut_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG HHG_debut 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********G1a. Avez-vous des problèmes ou difficultés dans les domaines suivants :
* Univers (questionnaire) : permission==1 && HHG_debut!=null
local univers (permission==1) & (HHG_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(G1a__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G1a : reponse manquante" if `anomalie'
    export excel `contexte' G1a__* commentaire using "$document/SG/G1a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G1a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(G1a__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G1a : reponse hors univers" if `anomalie'
    export excel `contexte' G1a__* commentaire using "$document/SG/G1a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G1a 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist G1a__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SG G1a 3 questionnaire `n'
*Etape4: Vraisemblance
cap drop _nb
egen _nb = rowtotal(G1a__*)
local anomalie G1a__22==1 & _nb>1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G1a : modalite exclusive (Aucun probleme) cochee avec une autre" if `anomalie'
    export excel `contexte' G1a__* commentaire using "$document/SG/Erreur_G1a_exclusif.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G1a 4 questionnaire `n'

*********G1a_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && G1a.Contains(99)
local univers (permission==1) & ((G1a__99==1))
*Etape1: Valeurs manquantes
local anomalie G1a_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G1a_AUT : reponse manquante" if `anomalie'
    export excel `contexte' G1a_AUT commentaire using "$document/SG/G1a_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G1a_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie G1a_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G1a_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' G1a_AUT commentaire using "$document/SG/G1a_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G1a_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********G1b. Comment assurez-vous principalement la formation de votre personnel ?
* Univers (questionnaire) : permission==1 && G1a.ContainsAny(8)
local univers (permission==1) & ((G1a__8==1))
*Etape1: Valeurs manquantes
local anomalie missing(G1b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G1b : reponse manquante" if `anomalie'
    export excel `contexte' G1b commentaire using "$document/SG/G1b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G1b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(G1b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G1b : reponse hors univers" if `anomalie'
    export excel `contexte' G1b commentaire using "$document/SG/G1b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G1b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(G1b) & !inlist(G1b,1,2,3,4,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G1b : modalite hors domaine" if `anomalie'
    export excel `contexte' G1b commentaire using "$document/SG/G1b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G1b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********G1b_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && G1b==9
local univers (permission==1) & (G1b==9)
*Etape1: Valeurs manquantes
local anomalie G1b_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G1b_AUT : reponse manquante" if `anomalie'
    export excel `contexte' G1b_AUT commentaire using "$document/SG/G1b_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G1b_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie G1b_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G1b_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' G1b_AUT commentaire using "$document/SG/G1b_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G1b_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********G2. Souhaiteriez-vous avoir des appuis dans les domaines suivants ?
* Univers (questionnaire) : permission==1 && HHG_debut!=null
local univers (permission==1) & (HHG_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(G2__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G2 : reponse manquante" if `anomalie'
    export excel `contexte' G2__* commentaire using "$document/SG/G2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(G2__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G2 : reponse hors univers" if `anomalie'
    export excel `contexte' G2__* commentaire using "$document/SG/G2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G2 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist G2__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SG G2 3 questionnaire `n'
*Etape4: Vraisemblance
cap drop _nb
egen _nb = rowtotal(G2__*)
local anomalie G2__10==1 & _nb>1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G2 : modalite exclusive (Pas besoin d'appui) cochee avec une autre" if `anomalie'
    export excel `contexte' G2__* commentaire using "$document/SG/Erreur_G2_exclusif.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G2 4 questionnaire `n'

*********G2_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && G2.ContainsAny(99)
local univers (permission==1) & ((G2__99==1))
*Etape1: Valeurs manquantes
local anomalie G2_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G2_AUT : reponse manquante" if `anomalie'
    export excel `contexte' G2_AUT commentaire using "$document/SG/G2_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G2_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie G2_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G2_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' G2_AUT commentaire using "$document/SG/G2_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G2_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********G3a. Appartenez-vous à une organisation professionnelle dans votre domaine d’activité ?
* Univers (questionnaire) : permission==1 && HHG_debut!=null
local univers (permission==1) & (HHG_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(G3a) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G3a : reponse manquante" if `anomalie'
    export excel `contexte' G3a commentaire using "$document/SG/G3a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G3a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(G3a) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G3a : reponse hors univers" if `anomalie'
    export excel `contexte' G3a commentaire using "$document/SG/G3a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G3a 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(G3a) & !inlist(G3a,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G3a : modalite hors domaine" if `anomalie'
    export excel `contexte' G3a commentaire using "$document/SG/G3a_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G3a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********G3b. Sinon, pourquoi ?
* Univers (questionnaire) : permission==1 && G3a==2
local univers (permission==1) & (G3a==2)
*Etape1: Valeurs manquantes
local anomalie missing(G3b__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G3b : reponse manquante" if `anomalie'
    export excel `contexte' G3b__* commentaire using "$document/SG/G3b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G3b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(G3b__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G3b : reponse hors univers" if `anomalie'
    export excel `contexte' G3b__* commentaire using "$document/SG/G3b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G3b 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist G3b__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SG G3b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********G3b_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && G3b.ContainsAny(9)
local univers (permission==1) & ((G3b__9==1))
*Etape1: Valeurs manquantes
local anomalie G3b_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G3b_AUT : reponse manquante" if `anomalie'
    export excel `contexte' G3b_AUT commentaire using "$document/SG/G3b_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G3b_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie G3b_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G3b_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' G3b_AUT commentaire using "$document/SG/G3b_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G3b_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********G4. Pour quel type de difficultés cette organisation vous aide-t-elle ?
* Univers (questionnaire) : permission==1 && G3a==1
local univers (permission==1) & (G3a==1)
*Etape1: Valeurs manquantes
local anomalie missing(G4__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G4 : reponse manquante" if `anomalie'
    export excel `contexte' G4__* commentaire using "$document/SG/G4_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G4 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(G4__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G4 : reponse hors univers" if `anomalie'
    export excel `contexte' G4__* commentaire using "$document/SG/G4_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G4 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist G4__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SG G4 3 questionnaire `n'
*Etape4: Vraisemblance
cap drop _nb
egen _nb = rowtotal(G4__*)
local anomalie G4__12==1 & _nb>1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G4 : modalite exclusive (Aucun probleme) cochee avec une autre" if `anomalie'
    export excel `contexte' G4__* commentaire using "$document/SG/Erreur_G4_exclusif.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G4 4 questionnaire `n'

*********G4_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && G4.ContainsAny(99)
local univers (permission==1) & ((G4__99==1))
*Etape1: Valeurs manquantes
local anomalie G4_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G4_AUT : reponse manquante" if `anomalie'
    export excel `contexte' G4_AUT commentaire using "$document/SG/G4_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G4_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie G4_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G4_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' G4_AUT commentaire using "$document/SG/G4_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G4_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********G5. Souhaiteriez-vous demander un crédit ?
* Univers (questionnaire) : permission==1 && HHG_debut!=null
local univers (permission==1) & (HHG_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(G5) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G5 : reponse manquante" if `anomalie'
    export excel `contexte' G5 commentaire using "$document/SG/G5_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G5 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(G5) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G5 : reponse hors univers" if `anomalie'
    export excel `contexte' G5 commentaire using "$document/SG/G5_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G5 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(G5) & !inlist(G5,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G5 : modalite hors domaine" if `anomalie'
    export excel `contexte' G5 commentaire using "$document/SG/G5_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G5 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********G6. Que feriez-vous en priorité si vous pouviez bénéficier d'un crédit pour votre activité ?
* Univers (questionnaire) : permission==1 && G5==1
local univers (permission==1) & (G5==1)
*Etape1: Valeurs manquantes
local anomalie missing(G6) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G6 : reponse manquante" if `anomalie'
    export excel `contexte' G6 commentaire using "$document/SG/G6_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G6 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(G6) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G6 : reponse hors univers" if `anomalie'
    export excel `contexte' G6 commentaire using "$document/SG/G6_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G6 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(G6) & !inlist(G6,1,2,3,4,5,6,7,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G6 : modalite hors domaine" if `anomalie'
    export excel `contexte' G6 commentaire using "$document/SG/G6_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G6 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********G6_AUT. Préciser l'autre
* Univers (questionnaire) : permission==1 && G6==9
local univers (permission==1) & (G6==9)
*Etape1: Valeurs manquantes
local anomalie G6_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G6_AUT : reponse manquante" if `anomalie'
    export excel `contexte' G6_AUT commentaire using "$document/SG/G6_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G6_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie G6_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "G6_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' G6_AUT commentaire using "$document/SG/G6_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG G6_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********HHG_fin. Date et heure de fin
* Univers (questionnaire) : permission==1 && HHG_debut!=null
local univers (permission==1) & (HHG_debut!="")
*Etape1: Valeurs manquantes
local anomalie HHG_fin=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHG_fin : reponse manquante" if `anomalie'
    export excel `contexte' HHG_fin commentaire using "$document/SG/HHG_fin_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG HHG_fin 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHG_fin!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHG_fin : reponse hors univers" if `anomalie'
    export excel `contexte' HHG_fin commentaire using "$document/SG/HHG_fin_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SG HHG_fin 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche n_mainoeuvre n_chefs ca_rosters
cap drop K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_upi/UPI_SG_difficultes.dta", replace
