
*********PRODUCTION ET VENTE

****Genere par tools/generer_sections.py a partir du questionnaire Survey Solutions.
****Ne pas modifier a la main : ajouter les regles dans REGLES (generer_sections.py) puis regenerer.
*=============================================

capture mkdir "$document/SC"

use "$datain_standard/UPI_SC_production.dta", clear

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

***********|||PRODUCTION ET VENTE******************

*Etape1: Valeurs manquantes: Est ce que ceux qui devaient repondre ont veritablement repondu?
*Etape2: Coherence des sauts: Est ce que ceux qui ont repondu devaient repondre?
*Etape3: Est ce que les reponses donnees sont celles qu'on attendait?
*Etape4: Les reponses donnees sont elles coherentes au regard des precedentes?
* Source de chaque controle : questionnaire (conditions du CAPI) ou metier_propose (a valider).
* Aucun controle ne modifie les donnees : les cas sont comptes, exportes et notes au bilan.

*********HHC_debut. Date et heure de début
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie HHC_debut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHC_debut : reponse manquante" if `anomalie'
    export excel `contexte' HHC_debut commentaire using "$document/SC/HHC_debut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC HHC_debut 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHC_debut!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHC_debut : reponse hors univers" if `anomalie'
    export excel `contexte' HHC_debut commentaire using "$document/SC/HHC_debut_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC HHC_debut 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********Activites. Au cours des « 12 derniers mois », dans quel(s) type(s) d'activités votre unité de production a-t-elle été engagée ?
* Univers (questionnaire) : permission==1 && HHC_debut!=null
local univers (permission==1) & (HHC_debut!="")
*Etape1: Valeurs manquantes
local anomalie missing(Activites__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "Activites : reponse manquante" if `anomalie'
    export excel `contexte' Activites__* commentaire using "$document/SC/Activites_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC Activites 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(Activites__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "Activites : reponse hors univers" if `anomalie'
    export excel `contexte' Activites__* commentaire using "$document/SC/Activites_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC Activites 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist Activites__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SC Activites 3 questionnaire `n'
*Etape4: Vraisemblance
cap drop _nb
egen _nb = rowtotal(Activites__*)
local anomalie permission==1 & !missing(Activites__1) & _nb==0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "Activites : aucune activite cochee" if `anomalie'
    export excel `contexte' Activites__* commentaire using "$document/SC/Erreur_Activites_aucune.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC Activites 4 metier_propose `n'

*********C1. Quel a été le montant total de vos ventes/prestations au cours du dernier mois complet, c'est-à-dire le mois dernier entièrement terminé « %MoisDernie
* Univers (questionnaire) : permission==1 && Activites!=null
local univers (permission==1) & (!missing(Activites__1))
*Etape1: Valeurs manquantes
local anomalie missing(C1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1 : reponse manquante" if `anomalie'
    export excel `contexte' C1 commentaire using "$document/SC/C1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1 : reponse hors univers" if `anomalie'
    export excel `contexte' C1 commentaire using "$document/SC/C1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1) & C1<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1 : valeur negative" if `anomalie'
    export excel `contexte' C1 commentaire using "$document/SC/C1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(C1) & C1<=0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1 : ventes du dernier mois nulles ou negatives" if `anomalie'
    export excel `contexte' C1 commentaire using "$document/SC/Erreur_C1_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1 4 metier_propose `n'
cap drop ca_rosters
gen double ca_rosters = 0
foreach couple in Prod_industrie:C4f Prod_commerce:C5f Prod_services:C6f {
    gettoken fichier montant : couple, parse(":")
    local montant = subinstr("`montant'", ":", "", .)
    preserve
        use "$datain_standard/ROSTER_`fichier'.dta", clear
        collapse (sum) ca_part = `montant', by(interview__key)
        tempfile ca_`fichier'
        save `ca_`fichier''
    restore
    merge 1:1 interview__key using `ca_`fichier'', nogenerate keep(master match)
    replace ca_rosters = ca_rosters + ca_part if !missing(ca_part)
    drop ca_part
}
local anomalie !missing(C1) & C1>0 & ca_rosters>0 & (ca_rosters/C1>3 | ca_rosters/C1<1/3)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1 : ventes du mois sans rapport avec la somme des productions detaillees (C4f + C5f + C6f) : ecart de plus de 1 a 3" if `anomalie'
    export excel `contexte' C1 ca_rosters commentaire using "$document/SC/Erreur_C1_rosters_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1 4 metier_propose `n'

*********C1_NORM. Par rapport à un mois habituel, comment avez-vous trouvé le niveau de vos ventes au cours de ce dernier mois complet ?
* Univers (questionnaire) : permission==1 && Activites!=null
local univers (permission==1) & (!missing(Activites__1))
*Etape1: Valeurs manquantes
local anomalie missing(C1_NORM) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1_NORM : reponse manquante" if `anomalie'
    export excel `contexte' C1_NORM commentaire using "$document/SC/C1_NORM_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1_NORM 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1_NORM) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1_NORM : reponse hors univers" if `anomalie'
    export excel `contexte' C1_NORM commentaire using "$document/SC/C1_NORM_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1_NORM 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1_NORM) & !inlist(C1_NORM,1,2,3)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1_NORM : modalite hors domaine" if `anomalie'
    export excel `contexte' C1_NORM commentaire using "$document/SC/C1_NORM_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1_NORM 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A. Au cours du dernier mois d'activité : « %MoisDerniers% » avez-vous effectué des activités agricoles ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && 1==2
* Question desactivee dans le questionnaire (condition 1==2) : toute reponse est hors univers.
*Etape2: Coherence des sauts
local anomalie !missing(C1A)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A : reponse a une question desactivee" if `anomalie'
    export excel `contexte' C1A commentaire using "$document/SC/C1A_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A 2 questionnaire `n'

*********C1A1. Combien de parcelles exploitez-vous pour vos activités agricoles ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1)
local univers (permission==1) & ((Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1A1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A1 : reponse manquante" if `anomalie'
    export excel `contexte' C1A1 commentaire using "$document/SC/C1A1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A1 : reponse hors univers" if `anomalie'
    export excel `contexte' C1A1 commentaire using "$document/SC/C1A1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A1) & C1A1<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A1 : valeur negative" if `anomalie'
    export excel `contexte' C1A1 commentaire using "$document/SC/C1A1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A2. Veuillez lister les parcelles - Demander à l'enquêté de nommer chacune des parcelles
* Univers (questionnaire) : permission==1 && Activites.Contains(1)
local univers (permission==1) & ((Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie C1A2__0=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A2 : reponse manquante" if `anomalie'
    export excel `contexte' C1A2__0 commentaire using "$document/SC/C1A2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1A2__0!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A2 : reponse hors univers" if `anomalie'
    export excel `contexte' C1A2__0 commentaire using "$document/SC/C1A2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A2 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1B. Au cours des « 12 derniers mois », avez-vous effectué des activités d’élevage ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2) && 1==2
* Question desactivee dans le questionnaire (condition 1==2) : toute reponse est hors univers.
*Etape2: Coherence des sauts
local anomalie !missing(C1B)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B : reponse a une question desactivee" if `anomalie'
    export excel `contexte' C1B commentaire using "$document/SC/C1B_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B 2 questionnaire `n'

*********C1B1. Quels sont les espèces animales concernées par vos activités d’élevage ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2)
local univers (permission==1) & ((Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1B1__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B1 : reponse manquante" if `anomalie'
    export excel `contexte' C1B1__* commentaire using "$document/SC/C1B1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B1__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B1 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B1__* commentaire using "$document/SC/C1B1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B1 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist C1B1__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SC C1B1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B1X. Préciser les autres espèces
* Univers (questionnaire) : permission==1 && Activites.Contains(2) && C1B1.Contains(99)
local univers (permission==1) & ((Activites__2==1)) & ((C1B1__99==1))
*Etape1: Valeurs manquantes
local anomalie C1B1X=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B1X : reponse manquante" if `anomalie'
    export excel `contexte' C1B1X commentaire using "$document/SC/C1B1X_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B1X 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1B1X!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B1X : reponse hors univers" if `anomalie'
    export excel `contexte' C1B1X commentaire using "$document/SC/C1B1X_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B1X 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1C. Au cours de « %MoisDerniers% », avez-vous effectué des activités d’aquaculture ?
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && 1==2
* Question desactivee dans le questionnaire (condition 1==2) : toute reponse est hors univers.
*Etape2: Coherence des sauts
local anomalie !missing(C1C)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C : reponse a une question desactivee" if `anomalie'
    export excel `contexte' C1C commentaire using "$document/SC/C1C_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C 2 questionnaire `n'

*********C1C1. Quels sont les espèces que vous avez élevé ?
* Univers (questionnaire) : permission==1 && Activites.Contains(3)
local univers (permission==1) & ((Activites__3==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1C1__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C1 : reponse manquante" if `anomalie'
    export excel `contexte' C1C1__* commentaire using "$document/SC/C1C1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C1__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C1 : reponse hors univers" if `anomalie'
    export excel `contexte' C1C1__* commentaire using "$document/SC/C1C1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C1 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist C1C1__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SC C1C1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C1x. Préciser l'autre espèce
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C1.Contains(9)
local univers (permission==1) & ((Activites__3==1)) & ((C1C1__9==1))
*Etape1: Valeurs manquantes
local anomalie C1C1x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C1x : reponse manquante" if `anomalie'
    export excel `contexte' C1C1x commentaire using "$document/SC/C1C1x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C1x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1C1x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C1x : reponse hors univers" if `anomalie'
    export excel `contexte' C1C1x commentaire using "$document/SC/C1C1x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C1x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1D. Au cours de « %MoisDerniers% », avez-vous effectué des activités de pêche (poissons, crustacés, palourdes/mollusques, grenouille) ?
* Univers (questionnaire) : permission==1 && Activites.Contains(4) && 1==2
* Question desactivee dans le questionnaire (condition 1==2) : toute reponse est hors univers.
*Etape2: Coherence des sauts
local anomalie !missing(C1D)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1D : reponse a une question desactivee" if `anomalie'
    export excel `contexte' C1D commentaire using "$document/SC/C1D_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1D 2 questionnaire `n'

*********C1DC1. Quels sont les espèces que vous avez pêché ?
* Univers (questionnaire) : permission==1 && Activites.Contains(4)
local univers (permission==1) & ((Activites__4==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1DC1__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC1 : reponse manquante" if `anomalie'
    export excel `contexte' C1DC1__* commentaire using "$document/SC/C1DC1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1DC1__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC1 : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC1__* commentaire using "$document/SC/C1DC1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC1 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist C1DC1__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SC C1DC1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1DC1_AUT. Préciser
* Univers (questionnaire) : permission==1 && Activites.Contains(4) && C1DC1.Contains(9)
* La condition differe selon la version du questionnaire : univers etabli version par version. Question absente des versions [1].
local univers (inlist(version_questionnaire,2,4) & ((permission==1) & ((Activites__4==1)) & ((C1DC1__9==1))))
*Etape1: Valeurs manquantes
local anomalie C1DC1_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC1_AUT : reponse manquante" if `anomalie'
    export excel `contexte' C1DC1_AUT commentaire using "$document/SC/C1DC1_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC1_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1DC1_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC1_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC1_AUT commentaire using "$document/SC/C1DC1_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC1_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1E. Au cours de « %MoisDerniers% », avez-vous exploité des produits forestiers (ligneux ou non ligneux) pour votre propre usage ou pour la vente ?
* Univers (questionnaire) : permission==1 && Activites.Contains(5) && 1==2
* Question desactivee dans le questionnaire (condition 1==2) : toute reponse est hors univers.
*Etape2: Coherence des sauts
local anomalie !missing(C1E)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E : reponse a une question desactivee" if `anomalie'
    export excel `contexte' C1E commentaire using "$document/SC/C1E_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E 2 questionnaire `n'

*********C1E1. Quels sont les produits que vous avez exploité des « 12 derniers mois »?
* Univers (questionnaire) : permission==1 && Activites.Contains(5)
local univers (permission==1) & ((Activites__5==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1E1__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E1 : reponse manquante" if `anomalie'
    export excel `contexte' C1E1__* commentaire using "$document/SC/C1E1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1E1__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E1 : reponse hors univers" if `anomalie'
    export excel `contexte' C1E1__* commentaire using "$document/SC/C1E1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E1 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist C1E1__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SC C1E1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1E1_AUT. Préciser
* Univers (questionnaire) : permission==1 && Activites.Contains(5) && C1E1.Contains(99)
* La condition differe selon la version du questionnaire : univers etabli version par version. Question absente des versions [1].
local univers (inlist(version_questionnaire,2,4) & ((permission==1) & ((Activites__5==1)) & ((C1E1__99==1))))
*Etape1: Valeurs manquantes
local anomalie C1E1_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E1_AUT : reponse manquante" if `anomalie'
    export excel `contexte' C1E1_AUT commentaire using "$document/SC/C1E1_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E1_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1E1_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E1_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' C1E1_AUT commentaire using "$document/SC/C1E1_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E1_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C2. Au cours du dernier mois d’activité c'est-à-dire du (« %MoisDerniers% »), avez-vous effectué des transformations de produits ?
* Univers (questionnaire) : permission==1 && Activites.Contains(6) && 1==2
* Question desactivee dans le questionnaire (condition 1==2) : toute reponse est hors univers.
*Etape2: Coherence des sauts
local anomalie !missing(C2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C2 : reponse a une question desactivee" if `anomalie'
    export excel `contexte' C2 commentaire using "$document/SC/C2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C2 2 questionnaire `n'

*********C3a. Comment vous procurez-vous les matières premières ?
* Univers (questionnaire) : permission==1 && Activites.Contains(6)
local univers (permission==1) & ((Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(C3a__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C3a : reponse manquante" if `anomalie'
    export excel `contexte' C3a__* commentaire using "$document/SC/C3a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C3a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C3a__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C3a : reponse hors univers" if `anomalie'
    export excel `contexte' C3a__* commentaire using "$document/SC/C3a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C3a 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist C3a__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SC C3a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C3a_AUT. Veuillez préciser
* Univers (questionnaire) : permission==1 && Activites.Contains(6) && C3a.Contains(9)
local univers (permission==1) & ((Activites__6==1)) & ((C3a__9==1))
*Etape1: Valeurs manquantes
local anomalie C3a_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C3a_AUT : reponse manquante" if `anomalie'
    export excel `contexte' C3a_AUT commentaire using "$document/SC/C3a_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C3a_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C3a_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C3a_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' C3a_AUT commentaire using "$document/SC/C3a_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C3a_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C3b. Comment se font les transactions financières avec vos fournisseurs ?
* Univers (questionnaire) : permission==1 && Activites.Contains(6) && !(C3a.ContainsAny(2))
local univers (permission==1) & ((Activites__6==1)) & (!((C3a__2==1)))
*Etape1: Valeurs manquantes
local anomalie missing(C3b__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C3b : reponse manquante" if `anomalie'
    export excel `contexte' C3b__* commentaire using "$document/SC/C3b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C3b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C3b__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C3b : reponse hors univers" if `anomalie'
    export excel `contexte' C3b__* commentaire using "$document/SC/C3b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C3b 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist C3b__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SC C3b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C4a. Les produits transformés au cours du dernier mois d’activité c'est-à-dire du (« %MoisDerniers% ») étaient-ils destinés à ?
* Univers (questionnaire) : permission==1 && Activites.Contains(6)
local univers (permission==1) & ((Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(C4a__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4a : reponse manquante" if `anomalie'
    export excel `contexte' C4a__* commentaire using "$document/SC/C4a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C4a__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4a : reponse hors univers" if `anomalie'
    export excel `contexte' C4a__* commentaire using "$document/SC/C4a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4a 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist C4a__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SC C4a 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C4b. Comment se font les transactions financières avec vos clients ?
* Univers (questionnaire) : permission==1 && Activites.Contains(6) && C4a.ContainsAny(1)
local univers (permission==1) & ((Activites__6==1)) & ((C4a__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(C4b__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4b : reponse manquante" if `anomalie'
    export excel `contexte' C4b__* commentaire using "$document/SC/C4b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C4b__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4b : reponse hors univers" if `anomalie'
    export excel `contexte' C4b__* commentaire using "$document/SC/C4b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4b 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist C4b__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SC C4b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C4a1. Quels sont les produits transformés que vous produisez ? (Lister les produits transformés)
* Univers (questionnaire) : permission==1 && Activites.Contains(6)
local univers (permission==1) & ((Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie C4a1__0=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4a1 : reponse manquante" if `anomalie'
    export excel `contexte' C4a1__0 commentaire using "$document/SC/C4a1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4a1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C4a1__0!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4a1 : reponse hors univers" if `anomalie'
    export excel `contexte' C4a1__0 commentaire using "$document/SC/C4a1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4a1 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C5. Au cours du dernier mois d’activité c'est-à-dire du (« %MoisDerniers% »), avez-vous vendu des produits achetés en état sans transformation ?
* Univers (questionnaire) : permission==1 && Activites.Contains(7) && 1==2
* Question desactivee dans le questionnaire (condition 1==2) : toute reponse est hors univers.
*Etape2: Coherence des sauts
local anomalie !missing(C5)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5 : reponse a une question desactivee" if `anomalie'
    export excel `contexte' C5 commentaire using "$document/SC/C5_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5 2 questionnaire `n'

*********C5a. Donner le Nom du produit que vous avez vendu sans transformation au cours du dernier mois.
* Univers (questionnaire) : permission==1 && Activites.Contains(7)
local univers (permission==1) & ((Activites__7==1))
*Etape1: Valeurs manquantes
local anomalie C5a__0=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5a : reponse manquante" if `anomalie'
    export excel `contexte' C5a__0 commentaire using "$document/SC/C5a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C5a__0!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5a : reponse hors univers" if `anomalie'
    export excel `contexte' C5a__0 commentaire using "$document/SC/C5a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5a 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C6. Au cours du dernier mois d’activité c'est-à-dire du (« %MoisDerniers% »), avez-vous effectué des prestations de services contre une rémunération ?
* Univers (questionnaire) : permission==1 && Activites.Contains(8) && 1==2
* Question desactivee dans le questionnaire (condition 1==2) : toute reponse est hors univers.
*Etape2: Coherence des sauts
local anomalie !missing(C6)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6 : reponse a une question desactivee" if `anomalie'
    export excel `contexte' C6 commentaire using "$document/SC/C6_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6 2 questionnaire `n'

*********C6a. Nom service
* Univers (questionnaire) : permission==1 && Activites.Contains(8)
local univers (permission==1) & ((Activites__8==1))
*Etape1: Valeurs manquantes
local anomalie C6a__0=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6a : reponse manquante" if `anomalie'
    export excel `contexte' C6a__0 commentaire using "$document/SC/C6a_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6a 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C6a__0!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6a : reponse hors univers" if `anomalie'
    export excel `contexte' C6a__0 commentaire using "$document/SC/C6a_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6a 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********HHC_fin. Date et heure de fin
* Univers (questionnaire) : permission==1
local univers (permission==1)
*Etape1: Valeurs manquantes
local anomalie HHC_fin=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHC_fin : reponse manquante" if `anomalie'
    export excel `contexte' HHC_fin commentaire using "$document/SC/HHC_fin_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC HHC_fin 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie HHC_fin!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "HHC_fin : reponse hors univers" if `anomalie'
    export excel `contexte' HHC_fin commentaire using "$document/SC/HHC_fin_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC HHC_fin 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche n_mainoeuvre n_chefs ca_rosters
cap drop K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_upi/UPI_SC_production.dta", replace


///////////////////////// ROSTER liste_parcelle /////////////////////////

capture confirm file "$standard_annexe/ROSTER_liste_parcelle.dta"
if _rc use "$datain_standard/ROSTER_liste_parcelle.dta", clear
else use "$standard_annexe/ROSTER_liste_parcelle.dta", clear

* Cle du roster
isid interview__key liste_parcelle__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__1 K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SC liste_parcelle 0 donnees `r(N)'   // lignes de roster sans entretien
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
local contexte interview__key liste_parcelle__id C1A2 cle_UPI version_questionnaire R2b R2a K1 interview__status

*********C1A3_nombre. C1A3. Indiquer la superficie de la parcelle
* Univers (questionnaire) : permission==1 && Activites.Contains(1)
local univers (permission==1) & ((Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1A3_nombre) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A3_nombre : reponse manquante" if `anomalie'
    export excel `contexte' C1A3_nombre commentaire using "$document/SC/C1A3_nombre_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A3_nombre 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A3_nombre) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A3_nombre : reponse hors univers" if `anomalie'
    export excel `contexte' C1A3_nombre commentaire using "$document/SC/C1A3_nombre_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A3_nombre 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A3_nombre) & C1A3_nombre<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A3_nombre : valeur negative" if `anomalie'
    export excel `contexte' C1A3_nombre commentaire using "$document/SC/C1A3_nombre_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A3_nombre 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A3_unite. C1A3. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(1)
* La forme de la reponse differe selon la version (colonnes differentes) : test etabli version par version.
local univers (permission==1) & ((Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie ((inlist(version_questionnaire,1) & missing(C1A3_unite__1)) | (inlist(version_questionnaire,2,4) & missing(C1A3_unite))) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A3_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1A3_unite__* C1A3_unite commentaire using "$document/SC/C1A3_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A3_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie ((inlist(version_questionnaire,1) & !missing(C1A3_unite__1)) | (inlist(version_questionnaire,2,4) & !missing(C1A3_unite))) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A3_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1A3_unite__* C1A3_unite commentaire using "$document/SC/C1A3_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A3_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A3_unite) & !inlist(C1A3_unite,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A3_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1A3_unite commentaire using "$document/SC/C1A3_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A3_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A4. Quelle est la principale source d'eau (irrigation) de cette parcelle ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1)
local univers (permission==1) & ((Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1A4) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A4 : reponse manquante" if `anomalie'
    export excel `contexte' C1A4 commentaire using "$document/SC/C1A4_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A4 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A4) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A4 : reponse hors univers" if `anomalie'
    export excel `contexte' C1A4 commentaire using "$document/SC/C1A4_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A4 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A4) & !inlist(C1A4,1,2,3,4,5,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A4 : modalite hors domaine" if `anomalie'
    export excel `contexte' C1A4 commentaire using "$document/SC/C1A4_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A4 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A4x. Préciser l'autre source d'eau
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A4==9
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & ((Activites__1==1)))) | (inlist(version_questionnaire,2,4) & ((permission==1) & ((Activites__1==1)) & (C1A4==9)))
*Etape1: Valeurs manquantes
local anomalie C1A4x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A4x : reponse manquante" if `anomalie'
    export excel `contexte' C1A4x commentaire using "$document/SC/C1A4x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A4x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1A4x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A4x : reponse hors univers" if `anomalie'
    export excel `contexte' C1A4x commentaire using "$document/SC/C1A4x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A4x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1A5. Quel est le mode d’occupation de la parcelle ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1)
local univers (permission==1) & ((Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1A5) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A5 : reponse manquante" if `anomalie'
    export excel `contexte' C1A5 commentaire using "$document/SC/C1A5_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A5 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A5) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A5 : reponse hors univers" if `anomalie'
    export excel `contexte' C1A5 commentaire using "$document/SC/C1A5_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A5 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A5) & !inlist(C1A5,1,2,3,4,5,6,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A5 : modalite hors domaine" if `anomalie'
    export excel `contexte' C1A5 commentaire using "$document/SC/C1A5_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A5 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A5x. Préciser l'autre mode d'occupation
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A5==9
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & ((Activites__1==1)))) | (inlist(version_questionnaire,2,4) & ((permission==1) & ((Activites__1==1)) & (C1A5==9)))
*Etape1: Valeurs manquantes
local anomalie C1A5x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A5x : reponse manquante" if `anomalie'
    export excel `contexte' C1A5x commentaire using "$document/SC/C1A5x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A5x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1A5x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A5x : reponse hors univers" if `anomalie'
    export excel `contexte' C1A5x commentaire using "$document/SC/C1A5x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A5x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1A6. Quel est le type de système de culture pratiqué sur cette parcelle ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1)
local univers (permission==1) & ((Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1A6) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A6 : reponse manquante" if `anomalie'
    export excel `contexte' C1A6 commentaire using "$document/SC/C1A6_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A6 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A6) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A6 : reponse hors univers" if `anomalie'
    export excel `contexte' C1A6 commentaire using "$document/SC/C1A6_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A6 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A6) & !inlist(C1A6,1,2,3,4,9)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A6 : modalite hors domaine" if `anomalie'
    export excel `contexte' C1A6 commentaire using "$document/SC/C1A6_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A6 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A6x. Préciser l'autre système
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A6==9
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & ((Activites__1==1)))) | (inlist(version_questionnaire,2,4) & ((permission==1) & ((Activites__1==1)) & (C1A6==9)))
*Etape1: Valeurs manquantes
local anomalie C1A6x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A6x : reponse manquante" if `anomalie'
    export excel `contexte' C1A6x commentaire using "$document/SC/C1A6x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A6x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1A6x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A6x : reponse hors univers" if `anomalie'
    export excel `contexte' C1A6x commentaire using "$document/SC/C1A6x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A6x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1A7. Quelles sont les cultures que vous pratiquez sur la parcelle « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1)
local univers (permission==1) & ((Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie C1A7__0=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A7 : reponse manquante" if `anomalie'
    export excel `contexte' C1A7__0 commentaire using "$document/SC/C1A7_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A7 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1A7__0!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A7 : reponse hors univers" if `anomalie'
    export excel `contexte' C1A7__0 commentaire using "$document/SC/C1A7_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A7 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__1 K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_liste_parcelle.dta", replace


///////////////////////// ROSTER Prod_agricole /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Prod_agricole.dta"
if _rc use "$datain_standard/ROSTER_Prod_agricole.dta", clear
else use "$standard_annexe/ROSTER_Prod_agricole.dta", clear

* Cle du roster
isid interview__key liste_parcelle__id Prod_agricole__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__1 C1A K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SC Prod_agricole 0 donnees `r(N)'   // lignes de roster sans entretien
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
local contexte interview__key liste_parcelle__id Prod_agricole__id C1A7 cle_UPI version_questionnaire R2b R2a K1 interview__status

*********C1A8. Quel pourcentage approximatif de la parcelle occupe « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1)
local univers (permission==1) & ((Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1A8) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A8 : reponse manquante" if `anomalie'
    export excel `contexte' C1A8 commentaire using "$document/SC/C1A8_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A8 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A8) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A8 : reponse hors univers" if `anomalie'
    export excel `contexte' C1A8 commentaire using "$document/SC/C1A8_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A8 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A8) & C1A8<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A8 : valeur negative" if `anomalie'
    export excel `contexte' C1A8 commentaire using "$document/SC/C1A8_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A8 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(C1A8) & !inrange(C1A8,0,100)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A8 : pourcentage hors 0-100" if `anomalie'
    export excel `contexte' C1A8 commentaire using "$document/SC/Erreur_C1A8_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A8 4 questionnaire `n'

*********C1A9. De quel type de culture s’agit-il ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1)
local univers (permission==1) & ((Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1A9) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A9 : reponse manquante" if `anomalie'
    export excel `contexte' C1A9 commentaire using "$document/SC/C1A9_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A9 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A9) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A9 : reponse hors univers" if `anomalie'
    export excel `contexte' C1A9 commentaire using "$document/SC/C1A9_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A9 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A9) & !inlist(C1A9,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A9 : modalite hors domaine" if `anomalie'
    export excel `contexte' C1A9 commentaire using "$document/SC/C1A9_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A9 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A10. Combien de récoltes de « %rostertitle% » faites-vous au cours de l’année ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1)
local univers (permission==1) & ((Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1A10) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A10 : reponse manquante" if `anomalie'
    export excel `contexte' C1A10 commentaire using "$document/SC/C1A10_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A10 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A10) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A10 : reponse hors univers" if `anomalie'
    export excel `contexte' C1A10 commentaire using "$document/SC/C1A10_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A10 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A10) & C1A10<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A10 : valeur negative" if `anomalie'
    export excel `contexte' C1A10 commentaire using "$document/SC/C1A10_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A10 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(C1A10) & C1A10<=0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A10 : nombre de recoltes nul ou negatif" if `anomalie'
    export excel `contexte' C1A10 commentaire using "$document/SC/Erreur_C1A10_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A10 4 questionnaire `n'

*********C1A11. Avez-vous récolté %rostertitle% au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1)
local univers (permission==1) & ((Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1A11) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A11 : reponse manquante" if `anomalie'
    export excel `contexte' C1A11 commentaire using "$document/SC/C1A11_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A11 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A11) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A11 : reponse hors univers" if `anomalie'
    export excel `contexte' C1A11 commentaire using "$document/SC/C1A11_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A11 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A11) & !inlist(C1A11,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A11 : modalite hors domaine" if `anomalie'
    export excel `contexte' C1A11 commentaire using "$document/SC/C1A11_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A11 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A12_quantite. Quelle est la quantité de %rostertitle% déjà récoltée au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A11==1
local univers (permission==1) & ((Activites__1==1)) & (C1A11==1)
*Etape1: Valeurs manquantes
local anomalie missing(C1A12_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A12_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1A12_quantite commentaire using "$document/SC/C1A12_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A12_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A12_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A12_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1A12_quantite commentaire using "$document/SC/C1A12_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A12_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A12_quantite) & C1A12_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A12_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1A12_quantite commentaire using "$document/SC/C1A12_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A12_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A12_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A12_quantite!=null
local univers (permission==1) & ((Activites__1==1)) & (!missing(C1A12_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1A12_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A12_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1A12_unite commentaire using "$document/SC/C1A12_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A12_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A12_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A12_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1A12_unite commentaire using "$document/SC/C1A12_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A12_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A12_unite) & !inlist(C1A12_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A12_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1A12_unite commentaire using "$document/SC/C1A12_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A12_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A12x. Autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A12_unite==99
local univers (permission==1) & ((Activites__1==1)) & (C1A12_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1A12x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A12x : reponse manquante" if `anomalie'
    export excel `contexte' C1A12x commentaire using "$document/SC/C1A12x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A12x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1A12x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A12x : reponse hors univers" if `anomalie'
    export excel `contexte' C1A12x commentaire using "$document/SC/C1A12x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A12x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1A13. Quelle est la part de la parcelle occupée par « %rostertitle% » qui a été récoltée ? (en pourcentage)
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A11==1
local univers (permission==1) & ((Activites__1==1)) & (C1A11==1)
*Etape1: Valeurs manquantes
local anomalie missing(C1A13) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A13 : reponse manquante" if `anomalie'
    export excel `contexte' C1A13 commentaire using "$document/SC/C1A13_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A13 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A13) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A13 : reponse hors univers" if `anomalie'
    export excel `contexte' C1A13 commentaire using "$document/SC/C1A13_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A13 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A13) & C1A13<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A13 : valeur negative" if `anomalie'
    export excel `contexte' C1A13 commentaire using "$document/SC/C1A13_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A13 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(C1A13) & !inrange(C1A13,0,100)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A13 : pourcentage hors 0-100" if `anomalie'
    export excel `contexte' C1A13 commentaire using "$document/SC/Erreur_C1A13_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A13 4 metier_propose `n'

*********C1A14_quantite. Quelle quantité de « %rostertitle% » récoltée avez-vous consommée dans le ménage ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A11==1
local univers (permission==1) & ((Activites__1==1)) & (C1A11==1)
*Etape1: Valeurs manquantes
local anomalie missing(C1A14_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A14_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1A14_quantite commentaire using "$document/SC/C1A14_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A14_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A14_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A14_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1A14_quantite commentaire using "$document/SC/C1A14_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A14_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A14_quantite) & C1A14_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A14_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1A14_quantite commentaire using "$document/SC/C1A14_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A14_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A14_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A14_quantite!=null
local univers (permission==1) & ((Activites__1==1)) & (!missing(C1A14_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1A14_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A14_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1A14_unite commentaire using "$document/SC/C1A14_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A14_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A14_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A14_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1A14_unite commentaire using "$document/SC/C1A14_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A14_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A14_unite) & !inlist(C1A14_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A14_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1A14_unite commentaire using "$document/SC/C1A14_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A14_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A14x. Autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A14_unite==99
local univers (permission==1) & ((Activites__1==1)) & (C1A14_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1A14x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A14x : reponse manquante" if `anomalie'
    export excel `contexte' C1A14x commentaire using "$document/SC/C1A14x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A14x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1A14x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A14x : reponse hors univers" if `anomalie'
    export excel `contexte' C1A14x commentaire using "$document/SC/C1A14x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A14x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1A15_quantite. Quelle quantité « %rostertitle% » récoltée avez-vous offert ou échangé contre un bien\service ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A11==1
local univers (permission==1) & ((Activites__1==1)) & (C1A11==1)
*Etape1: Valeurs manquantes
local anomalie missing(C1A15_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A15_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1A15_quantite commentaire using "$document/SC/C1A15_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A15_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A15_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A15_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1A15_quantite commentaire using "$document/SC/C1A15_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A15_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A15_quantite) & C1A15_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A15_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1A15_quantite commentaire using "$document/SC/C1A15_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A15_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A15_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A15_quantite!=null
local univers (permission==1) & ((Activites__1==1)) & (!missing(C1A15_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1A15_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A15_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1A15_unite commentaire using "$document/SC/C1A15_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A15_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A15_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A15_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1A15_unite commentaire using "$document/SC/C1A15_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A15_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A15_unite) & !inlist(C1A15_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A15_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1A15_unite commentaire using "$document/SC/C1A15_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A15_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A15x. Autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A15_unite==99
local univers (permission==1) & ((Activites__1==1)) & (C1A15_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1A15x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A15x : reponse manquante" if `anomalie'
    export excel `contexte' C1A15x commentaire using "$document/SC/C1A15x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A15x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1A15x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A15x : reponse hors univers" if `anomalie'
    export excel `contexte' C1A15x commentaire using "$document/SC/C1A15x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A15x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1A16_quantite. Quelle est la quantité « %rostertitle% » récoltée avez-vous stockée ou réservé comme semence ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1)
local univers (permission==1) & ((Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1A16_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A16_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1A16_quantite commentaire using "$document/SC/C1A16_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A16_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A16_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A16_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1A16_quantite commentaire using "$document/SC/C1A16_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A16_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A16_quantite) & C1A16_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A16_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1A16_quantite commentaire using "$document/SC/C1A16_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A16_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A16_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A16_quantite!=null
local univers (permission==1) & ((Activites__1==1)) & (!missing(C1A16_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1A16_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A16_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1A16_unite commentaire using "$document/SC/C1A16_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A16_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A16_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A16_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1A16_unite commentaire using "$document/SC/C1A16_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A16_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A16_unite) & !inlist(C1A16_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A16_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1A16_unite commentaire using "$document/SC/C1A16_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A16_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A16x. Autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A16_unite==99
local univers (permission==1) & ((Activites__1==1)) & (C1A16_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1A16x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A16x : reponse manquante" if `anomalie'
    export excel `contexte' C1A16x commentaire using "$document/SC/C1A16x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A16x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1A16x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A16x : reponse hors univers" if `anomalie'
    export excel `contexte' C1A16x commentaire using "$document/SC/C1A16x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A16x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1A17_quantite. Quelle est la quantité %rostertitle% récoltée avez-vous perdue ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A11==1
local univers (permission==1) & ((Activites__1==1)) & (C1A11==1)
*Etape1: Valeurs manquantes
local anomalie missing(C1A17_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A17_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1A17_quantite commentaire using "$document/SC/C1A17_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A17_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A17_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A17_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1A17_quantite commentaire using "$document/SC/C1A17_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A17_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A17_quantite) & C1A17_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A17_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1A17_quantite commentaire using "$document/SC/C1A17_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A17_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A17_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A17_quantite!=null
local univers (permission==1) & ((Activites__1==1)) & (!missing(C1A17_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1A17_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A17_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1A17_unite commentaire using "$document/SC/C1A17_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A17_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A17_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A17_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1A17_unite commentaire using "$document/SC/C1A17_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A17_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A17_unite) & !inlist(C1A17_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A17_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1A17_unite commentaire using "$document/SC/C1A17_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A17_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A17x. Autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A17_unite==99
local univers (permission==1) & ((Activites__1==1)) & (C1A17_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1A17x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A17x : reponse manquante" if `anomalie'
    export excel `contexte' C1A17x commentaire using "$document/SC/C1A17x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A17x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1A17x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A17x : reponse hors univers" if `anomalie'
    export excel `contexte' C1A17x commentaire using "$document/SC/C1A17x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A17x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1A18_quantite. C1A18. Quelle est la quantité %rostertitle% récoltée avez-vous vendue ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A11==1
local univers (permission==1) & ((Activites__1==1)) & (C1A11==1)
*Etape1: Valeurs manquantes
local anomalie missing(C1A18_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A18_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1A18_quantite commentaire using "$document/SC/C1A18_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A18_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A18_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A18_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1A18_quantite commentaire using "$document/SC/C1A18_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A18_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A18_quantite) & C1A18_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A18_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1A18_quantite commentaire using "$document/SC/C1A18_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A18_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A18_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A18_quantite!=null
local univers (permission==1) & ((Activites__1==1)) & (!missing(C1A18_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1A18_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A18_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1A18_unite commentaire using "$document/SC/C1A18_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A18_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A18_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A18_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1A18_unite commentaire using "$document/SC/C1A18_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A18_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A18_unite) & !inlist(C1A18_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A18_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1A18_unite commentaire using "$document/SC/C1A18_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A18_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A18x. Autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A18_unite==99
local univers (permission==1) & ((Activites__1==1)) & (C1A18_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1A18x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A18x : reponse manquante" if `anomalie'
    export excel `contexte' C1A18x commentaire using "$document/SC/C1A18x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A18x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1A18x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A18x : reponse hors univers" if `anomalie'
    export excel `contexte' C1A18x commentaire using "$document/SC/C1A18x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A18x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1A19. Quel est le montant tiré de la vente de « %rostertitle% » des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1)
local univers (permission==1) & ((Activites__1==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1A19) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A19 : reponse manquante" if `anomalie'
    export excel `contexte' C1A19 commentaire using "$document/SC/C1A19_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A19 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A19) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A19 : reponse hors univers" if `anomalie'
    export excel `contexte' C1A19 commentaire using "$document/SC/C1A19_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A19 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A19) & C1A19<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A19 : valeur negative" if `anomalie'
    export excel `contexte' C1A19 commentaire using "$document/SC/C1A19_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A19 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A20_cout. Quel est le coût unitaire de la vente « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A11==1
local univers (permission==1) & ((Activites__1==1)) & (C1A11==1)
*Etape1: Valeurs manquantes
local anomalie missing(C1A20_cout) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A20_cout : reponse manquante" if `anomalie'
    export excel `contexte' C1A20_cout commentaire using "$document/SC/C1A20_cout_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A20_cout 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A20_cout) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A20_cout : reponse hors univers" if `anomalie'
    export excel `contexte' C1A20_cout commentaire using "$document/SC/C1A20_cout_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A20_cout 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A20_cout) & C1A20_cout<0 & !inlist(C1A20_cout,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A20_cout : valeur negative" if `anomalie'
    export excel `contexte' C1A20_cout commentaire using "$document/SC/C1A20_cout_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A20_cout 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A20_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A20_cout!=null
local univers (permission==1) & ((Activites__1==1)) & (!missing(C1A20_cout))
*Etape1: Valeurs manquantes
local anomalie missing(C1A20_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A20_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1A20_unite commentaire using "$document/SC/C1A20_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A20_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A20_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A20_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1A20_unite commentaire using "$document/SC/C1A20_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A20_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A20_unite) & !inlist(C1A20_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A20_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1A20_unite commentaire using "$document/SC/C1A20_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A20_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A20_Aut_unite. Précisez l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A20_unite==99
local univers (permission==1) & ((Activites__1==1)) & (C1A20_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1A20_Aut_unite=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A20_Aut_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1A20_Aut_unite commentaire using "$document/SC/C1A20_Aut_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A20_Aut_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1A20_Aut_unite!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A20_Aut_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1A20_Aut_unite commentaire using "$document/SC/C1A20_Aut_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A20_Aut_unite 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1A21. Avez-vous vendu des résidus de la production de « %rostertitle% » des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && Activites.Contains(1)
* La condition differe selon la version du questionnaire : univers etabli version par version.
local univers (inlist(version_questionnaire,1) & ((permission==1) & ((Activites__1==1)) & (C1A==1))) | (inlist(version_questionnaire,2,4) & ((permission==1) & ((Activites__1==1)) & ((Activites__1==1))))
*Etape1: Valeurs manquantes
local anomalie missing(C1A21) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A21 : reponse manquante" if `anomalie'
    export excel `contexte' C1A21 commentaire using "$document/SC/C1A21_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A21 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A21) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A21 : reponse hors univers" if `anomalie'
    export excel `contexte' C1A21 commentaire using "$document/SC/C1A21_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A21 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A21) & !inlist(C1A21,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A21 : modalite hors domaine" if `anomalie'
    export excel `contexte' C1A21 commentaire using "$document/SC/C1A21_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A21 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1A22. Quel montant avez-vous tiré de la vente des résidus de « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(1) && C1A21==1
local univers (permission==1) & ((Activites__1==1)) & (C1A21==1)
*Etape1: Valeurs manquantes
local anomalie missing(C1A22) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A22 : reponse manquante" if `anomalie'
    export excel `contexte' C1A22 commentaire using "$document/SC/C1A22_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A22 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1A22) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A22 : reponse hors univers" if `anomalie'
    export excel `contexte' C1A22 commentaire using "$document/SC/C1A22_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A22 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1A22) & C1A22<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1A22 : valeur negative" if `anomalie'
    export excel `contexte' C1A22 commentaire using "$document/SC/C1A22_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1A22 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__1 C1A K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Prod_agricole.dta", replace


///////////////////////// ROSTER Prod_elevage /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Prod_elevage.dta"
if _rc use "$datain_standard/ROSTER_Prod_elevage.dta", clear
else use "$standard_annexe/ROSTER_Prod_elevage.dta", clear

* Cle du roster
isid interview__key Prod_elevage__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__2 K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SC Prod_elevage 0 donnees `r(N)'   // lignes de roster sans entretien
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
local contexte interview__key Prod_elevage__id cle_UPI version_questionnaire R2b R2a K1 interview__status

*********C1B2. Quel est le type d’élevage pratiqué pour l'élevage de « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2)
local univers (permission==1) & ((Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1B2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B2 : reponse manquante" if `anomalie'
    export excel `contexte' C1B2 commentaire using "$document/SC/C1B2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B2 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B2 commentaire using "$document/SC/C1B2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B2) & !inlist(C1B2,1,2,3)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B2 : modalite hors domaine" if `anomalie'
    export excel `contexte' C1B2 commentaire using "$document/SC/C1B2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B3. Quel était l'effectif total de « %rostertitle% » il y a 12 mois ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2)
local univers (permission==1) & ((Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1B3) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B3 : reponse manquante" if `anomalie'
    export excel `contexte' C1B3 commentaire using "$document/SC/C1B3_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B3 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B3) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B3 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B3 commentaire using "$document/SC/C1B3_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B3 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B3) & C1B3<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B3 : valeur negative" if `anomalie'
    export excel `contexte' C1B3 commentaire using "$document/SC/C1B3_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B3 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B4. Quel était l'effectif total de « %rostertitle% » maintenant (nombre de têtes) ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2)
local univers (permission==1) & ((Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1B4) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B4 : reponse manquante" if `anomalie'
    export excel `contexte' C1B4 commentaire using "$document/SC/C1B4_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B4 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B4) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B4 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B4 commentaire using "$document/SC/C1B4_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B4 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B4) & C1B4<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B4 : valeur negative" if `anomalie'
    export excel `contexte' C1B4 commentaire using "$document/SC/C1B4_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B4 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B5. Quel est l'effectif de « %rostertitle% » vendu vivant au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2)
local univers (permission==1) & ((Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1B5) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B5 : reponse manquante" if `anomalie'
    export excel `contexte' C1B5 commentaire using "$document/SC/C1B5_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B5 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B5) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B5 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B5 commentaire using "$document/SC/C1B5_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B5 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B5) & C1B5<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B5 : valeur negative" if `anomalie'
    export excel `contexte' C1B5 commentaire using "$document/SC/C1B5_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B5 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B6. Quel est le montant tiré de la vente de « %rostertitle% » au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2)
local univers (permission==1) & ((Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1B6) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B6 : reponse manquante" if `anomalie'
    export excel `contexte' C1B6 commentaire using "$document/SC/C1B6_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B6 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B6) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B6 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B6 commentaire using "$document/SC/C1B6_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B6 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B6) & C1B6<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B6 : valeur negative" if `anomalie'
    export excel `contexte' C1B6 commentaire using "$document/SC/C1B6_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B6 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B7. Quel est l’effectif de « %rostertitle% » abattu pour la production de viande au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2)
local univers (permission==1) & ((Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1B7) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B7 : reponse manquante" if `anomalie'
    export excel `contexte' C1B7 commentaire using "$document/SC/C1B7_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B7 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B7) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B7 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B7 commentaire using "$document/SC/C1B7_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B7 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B7) & C1B7<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B7 : valeur negative" if `anomalie'
    export excel `contexte' C1B7 commentaire using "$document/SC/C1B7_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B7 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B8. Quel pourcentage (en moyenne) de la viande de « %rostertitle% » produite a été vendue ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2)
local univers (permission==1) & ((Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1B8) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B8 : reponse manquante" if `anomalie'
    export excel `contexte' C1B8 commentaire using "$document/SC/C1B8_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B8 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B8) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B8 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B8 commentaire using "$document/SC/C1B8_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B8 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B8) & C1B8<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B8 : valeur negative" if `anomalie'
    export excel `contexte' C1B8 commentaire using "$document/SC/C1B8_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B8 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(C1B8) & !inrange(C1B8,0,100)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B8 : pourcentage hors 0-100" if `anomalie'
    export excel `contexte' C1B8 commentaire using "$document/SC/Erreur_C1B8_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B8 4 questionnaire `n'

*********C1B9. Quel est le montant tiré de cette vente de viande de « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2)
local univers (permission==1) & ((Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1B9) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B9 : reponse manquante" if `anomalie'
    export excel `contexte' C1B9 commentaire using "$document/SC/C1B9_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B9 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B9) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B9 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B9 commentaire using "$document/SC/C1B9_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B9 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B9) & C1B9<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B9 : valeur negative" if `anomalie'
    export excel `contexte' C1B9 commentaire using "$document/SC/C1B9_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B9 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B10. Combien de « %rostertitle% » avez-vous achetés au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2)
local univers (permission==1) & ((Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1B10) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B10 : reponse manquante" if `anomalie'
    export excel `contexte' C1B10 commentaire using "$document/SC/C1B10_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B10 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B10) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B10 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B10 commentaire using "$document/SC/C1B10_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B10 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B10) & C1B10<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B10 : valeur negative" if `anomalie'
    export excel `contexte' C1B10 commentaire using "$document/SC/C1B10_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B10 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B11. Quel est le montant total de « %rostertitle% » achetés au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2)
local univers (permission==1) & ((Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1B11) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B11 : reponse manquante" if `anomalie'
    export excel `contexte' C1B11 commentaire using "$document/SC/C1B11_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B11 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B11) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B11 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B11 commentaire using "$document/SC/C1B11_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B11 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B11) & C1B11<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B11 : valeur negative" if `anomalie'
    export excel `contexte' C1B11 commentaire using "$document/SC/C1B11_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B11 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B12. Combien de « %rostertitle% » avez-vous consommé dans votre ménage au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2)
local univers (permission==1) & ((Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1B12) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B12 : reponse manquante" if `anomalie'
    export excel `contexte' C1B12 commentaire using "$document/SC/C1B12_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B12 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B12) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B12 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B12 commentaire using "$document/SC/C1B12_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B12 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B12) & C1B12<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B12 : valeur negative" if `anomalie'
    export excel `contexte' C1B12 commentaire using "$document/SC/C1B12_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B12 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B13. Combien de « %rostertitle% » avez-vous offert en don au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2)
local univers (permission==1) & ((Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1B13) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B13 : reponse manquante" if `anomalie'
    export excel `contexte' C1B13 commentaire using "$document/SC/C1B13_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B13 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B13) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B13 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B13 commentaire using "$document/SC/C1B13_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B13 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B13) & C1B13<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B13 : valeur negative" if `anomalie'
    export excel `contexte' C1B13 commentaire using "$document/SC/C1B13_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B13 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B14. Combien de « %rostertitle% » avez-vous perdu (décès, disparition, etc…) au cours des « 12 derniers mois » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2)
local univers (permission==1) & ((Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1B14) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B14 : reponse manquante" if `anomalie'
    export excel `contexte' C1B14 commentaire using "$document/SC/C1B14_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B14 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B14) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B14 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B14 commentaire using "$document/SC/C1B14_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B14 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B14) & C1B14<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B14 : valeur negative" if `anomalie'
    export excel `contexte' C1B14 commentaire using "$document/SC/C1B14_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B14 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B15. Avez-vous obtenu des produits dérivés de l’élevage « %rostertitle% » au cours de « %MoisDerniers% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2)
local univers (permission==1) & ((Activites__2==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1B15) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B15 : reponse manquante" if `anomalie'
    export excel `contexte' C1B15 commentaire using "$document/SC/C1B15_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B15 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B15) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B15 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B15 commentaire using "$document/SC/C1B15_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B15 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B15) & !inlist(C1B15,1,2)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B15 : modalite hors domaine" if `anomalie'
    export excel `contexte' C1B15 commentaire using "$document/SC/C1B15_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B15 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B16_quantite. Quelle quantité de produits dérivés de l’élevage de « %rostertitle% » avez-vous obtenus au cours de « %MoisDerniers% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2) && C1B15==1
local univers (permission==1) & ((Activites__2==1)) & (C1B15==1)
*Etape1: Valeurs manquantes
local anomalie missing(C1B16_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B16_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1B16_quantite commentaire using "$document/SC/C1B16_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B16_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B16_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B16_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1B16_quantite commentaire using "$document/SC/C1B16_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B16_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B16_quantite) & C1B16_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B16_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1B16_quantite commentaire using "$document/SC/C1B16_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B16_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B16_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(2) && C1B16_quantite!=null
local univers (permission==1) & ((Activites__2==1)) & (!missing(C1B16_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1B16_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B16_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1B16_unite commentaire using "$document/SC/C1B16_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B16_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B16_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B16_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1B16_unite commentaire using "$document/SC/C1B16_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B16_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B16_unite) & !inlist(C1B16_unite,1,2,3,4,5,6,7,8,9,10,11,12,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B16_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1B16_unite commentaire using "$document/SC/C1B16_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B16_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B16x. Autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(2) && C1B16_unite==99
local univers (permission==1) & ((Activites__2==1)) & (C1B16_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1B16x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B16x : reponse manquante" if `anomalie'
    export excel `contexte' C1B16x commentaire using "$document/SC/C1B16x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B16x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1B16x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B16x : reponse hors univers" if `anomalie'
    export excel `contexte' C1B16x commentaire using "$document/SC/C1B16x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B16x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1B17_quantite. Quelle quantité de produits dérivés de l’élevage de « %rostertitle% » avez-vous vendus au cours de « %MoisDerniers% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2) && C1B15==1
local univers (permission==1) & ((Activites__2==1)) & (C1B15==1)
*Etape1: Valeurs manquantes
local anomalie missing(C1B17_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B17_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1B17_quantite commentaire using "$document/SC/C1B17_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B17_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B17_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B17_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1B17_quantite commentaire using "$document/SC/C1B17_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B17_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B17_quantite) & C1B17_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B17_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1B17_quantite commentaire using "$document/SC/C1B17_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B17_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B17_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(2) && C1B17_quantite!=null
local univers (permission==1) & ((Activites__2==1)) & (!missing(C1B17_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1B17_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B17_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1B17_unite commentaire using "$document/SC/C1B17_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B17_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B17_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B17_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1B17_unite commentaire using "$document/SC/C1B17_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B17_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B17_unite) & !inlist(C1B17_unite,1,2,3,4,5,6,7,8,9,10,11,12,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B17_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1B17_unite commentaire using "$document/SC/C1B17_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B17_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B17x. Autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(2) && C1B17_unite==99
local univers (permission==1) & ((Activites__2==1)) & (C1B17_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1B17x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B17x : reponse manquante" if `anomalie'
    export excel `contexte' C1B17x commentaire using "$document/SC/C1B17x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B17x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1B17x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B17x : reponse hors univers" if `anomalie'
    export excel `contexte' C1B17x commentaire using "$document/SC/C1B17x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B17x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1B18. Quel est le coût unitaire de la vente des produits dérivés de « %rostertitle% » ont-ils été vendus au cours de « %MoisDerniers% »
* Univers (questionnaire) : permission==1 && Activites.Contains(2) && C1B15==1
local univers (permission==1) & ((Activites__2==1)) & (C1B15==1)
*Etape1: Valeurs manquantes
local anomalie missing(C1B18) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B18 : reponse manquante" if `anomalie'
    export excel `contexte' C1B18 commentaire using "$document/SC/C1B18_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B18 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B18) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B18 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B18 commentaire using "$document/SC/C1B18_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B18 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B18) & C1B18<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B18 : valeur negative" if `anomalie'
    export excel `contexte' C1B18 commentaire using "$document/SC/C1B18_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B18 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1B19. Quel est le montant total tiré de la vente ces produits dérivés de « %rostertitle% » au cours de « %MoisDerniers% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(2) && C1B18!=null
local univers (permission==1) & ((Activites__2==1)) & (!missing(C1B18))
*Etape1: Valeurs manquantes
local anomalie missing(C1B19) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B19 : reponse manquante" if `anomalie'
    export excel `contexte' C1B19 commentaire using "$document/SC/C1B19_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B19 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1B19) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B19 : reponse hors univers" if `anomalie'
    export excel `contexte' C1B19 commentaire using "$document/SC/C1B19_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B19 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1B19) & C1B19<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1B19 : valeur negative" if `anomalie'
    export excel `contexte' C1B19 commentaire using "$document/SC/C1B19_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1B19 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__2 K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Prod_elevage.dta", replace


///////////////////////// ROSTER Prod_aquaculture /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Prod_aquaculture.dta"
if _rc use "$datain_standard/ROSTER_Prod_aquaculture.dta", clear
else use "$standard_annexe/ROSTER_Prod_aquaculture.dta", clear

* Cle du roster
isid interview__key Prod_aquaculture__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__3 K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SC Prod_aquaculture 0 donnees `r(N)'   // lignes de roster sans entretien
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
local contexte interview__key Prod_aquaculture__id cle_UPI version_questionnaire R2b R2a K1 interview__status

*********C1C2. Que produisez-vous ?
* Univers (questionnaire) : permission==1 && Activites.Contains(3)
local univers (permission==1) & ((Activites__3==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1C2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C2 : reponse manquante" if `anomalie'
    export excel `contexte' C1C2 commentaire using "$document/SC/C1C2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C2 : reponse hors univers" if `anomalie'
    export excel `contexte' C1C2 commentaire using "$document/SC/C1C2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C2) & !inlist(C1C2,1,2,3)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C2 : modalite hors domaine" if `anomalie'
    export excel `contexte' C1C2 commentaire using "$document/SC/C1C2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C3. Combien d'alevins de « %rostertitle% » avez-vous produit au cours des 12 derniers mois ?
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C2 !=2
local univers (permission==1) & ((Activites__3==1)) & (C1C2 !=2)
*Etape1: Valeurs manquantes
local anomalie missing(C1C3) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C3 : reponse manquante" if `anomalie'
    export excel `contexte' C1C3 commentaire using "$document/SC/C1C3_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C3 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C3) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C3 : reponse hors univers" if `anomalie'
    export excel `contexte' C1C3 commentaire using "$document/SC/C1C3_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C3 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C3) & C1C3<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C3 : valeur negative" if `anomalie'
    export excel `contexte' C1C3 commentaire using "$document/SC/C1C3_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C3 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C4_nombre. Combien d'alevins de « %rostertitle% » avez-vous vendu au cours des 12 derniers mois ?
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C2!=2
local univers (permission==1) & ((Activites__3==1)) & (C1C2!=2)
*Etape1: Valeurs manquantes
local anomalie missing(C1C4_nombre) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C4_nombre : reponse manquante" if `anomalie'
    export excel `contexte' C1C4_nombre commentaire using "$document/SC/C1C4_nombre_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C4_nombre 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C4_nombre) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C4_nombre : reponse hors univers" if `anomalie'
    export excel `contexte' C1C4_nombre commentaire using "$document/SC/C1C4_nombre_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C4_nombre 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C4_nombre) & C1C4_nombre<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C4_nombre : valeur negative" if `anomalie'
    export excel `contexte' C1C4_nombre commentaire using "$document/SC/C1C4_nombre_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C4_nombre 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C4_montant. Combien d'alevin de « %rostertitle% » avez-vous vendu au cours des 12 derniers mois ?
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C2!=2
local univers (permission==1) & ((Activites__3==1)) & (C1C2!=2)
*Etape1: Valeurs manquantes
local anomalie missing(C1C4_montant) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C4_montant : reponse manquante" if `anomalie'
    export excel `contexte' C1C4_montant commentaire using "$document/SC/C1C4_montant_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C4_montant 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C4_montant) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C4_montant : reponse hors univers" if `anomalie'
    export excel `contexte' C1C4_montant commentaire using "$document/SC/C1C4_montant_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C4_montant 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C4_montant) & C1C4_montant<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C4_montant : valeur negative" if `anomalie'
    export excel `contexte' C1C4_montant commentaire using "$document/SC/C1C4_montant_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C4_montant 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C5_quantite. Quelle est la quantité de « %rostertitle% » produite au cours des 12 derniers mois ?
* Univers (questionnaire) : permission==1 && Activites.Contains(3)
local univers (permission==1) & ((Activites__3==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1C5_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C5_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1C5_quantite commentaire using "$document/SC/C1C5_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C5_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C5_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C5_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1C5_quantite commentaire using "$document/SC/C1C5_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C5_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C5_quantite) & C1C5_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C5_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1C5_quantite commentaire using "$document/SC/C1C5_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C5_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C5_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C5_quantite!=null
local univers (permission==1) & ((Activites__3==1)) & (!missing(C1C5_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1C5_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C5_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1C5_unite commentaire using "$document/SC/C1C5_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C5_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C5_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C5_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1C5_unite commentaire using "$document/SC/C1C5_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C5_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C5_unite) & !inlist(C1C5_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C5_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1C5_unite commentaire using "$document/SC/C1C5_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C5_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C5x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C5_unite==99
local univers (permission==1) & ((Activites__3==1)) & (C1C5_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1C5x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C5x : reponse manquante" if `anomalie'
    export excel `contexte' C1C5x commentaire using "$document/SC/C1C5x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C5x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1C5x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C5x : reponse hors univers" if `anomalie'
    export excel `contexte' C1C5x commentaire using "$document/SC/C1C5x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C5x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1C6_quantite. Quelle quantité de « %rostertitle% » récoltée a été consommée au cours des 12 derniers mois ?
* Univers (questionnaire) : permission==1 && Activites.Contains(3)
local univers (permission==1) & ((Activites__3==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1C6_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C6_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1C6_quantite commentaire using "$document/SC/C1C6_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C6_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C6_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C6_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1C6_quantite commentaire using "$document/SC/C1C6_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C6_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C6_quantite) & C1C6_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C6_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1C6_quantite commentaire using "$document/SC/C1C6_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C6_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C6_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C6_quantite!=null
local univers (permission==1) & ((Activites__3==1)) & (!missing(C1C6_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1C6_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C6_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1C6_unite commentaire using "$document/SC/C1C6_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C6_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C6_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C6_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1C6_unite commentaire using "$document/SC/C1C6_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C6_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C6_unite) & !inlist(C1C6_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C6_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1C6_unite commentaire using "$document/SC/C1C6_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C6_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C6x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C6_unite==99
local univers (permission==1) & ((Activites__3==1)) & (C1C6_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1C6x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C6x : reponse manquante" if `anomalie'
    export excel `contexte' C1C6x commentaire using "$document/SC/C1C6x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C6x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1C6x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C6x : reponse hors univers" if `anomalie'
    export excel `contexte' C1C6x commentaire using "$document/SC/C1C6x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C6x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1C7_quantite. Quelle quantité de « %rostertitle% » récoltée a été offerte au cours des 12 derniers mois ?
* Univers (questionnaire) : permission==1 && Activites.Contains(3)
local univers (permission==1) & ((Activites__3==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1C7_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C7_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1C7_quantite commentaire using "$document/SC/C1C7_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C7_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C7_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C7_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1C7_quantite commentaire using "$document/SC/C1C7_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C7_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C7_quantite) & C1C7_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C7_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1C7_quantite commentaire using "$document/SC/C1C7_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C7_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C7_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C7_quantite!=null
local univers (permission==1) & ((Activites__3==1)) & (!missing(C1C7_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1C7_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C7_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1C7_unite commentaire using "$document/SC/C1C7_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C7_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C7_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C7_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1C7_unite commentaire using "$document/SC/C1C7_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C7_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C7_unite) & !inlist(C1C7_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C7_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1C7_unite commentaire using "$document/SC/C1C7_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C7_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C7x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C7_unite==99
local univers (permission==1) & ((Activites__3==1)) & (C1C7_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1C7x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C7x : reponse manquante" if `anomalie'
    export excel `contexte' C1C7x commentaire using "$document/SC/C1C7x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C7x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1C7x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C7x : reponse hors univers" if `anomalie'
    export excel `contexte' C1C7x commentaire using "$document/SC/C1C7x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C7x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1C8_quantite. Quelle quantité de « %rostertitle% » a été perdue au cours des 12 derniers mois ?
* Univers (questionnaire) : permission==1 && Activites.Contains(3)
local univers (permission==1) & ((Activites__3==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1C8_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C8_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1C8_quantite commentaire using "$document/SC/C1C8_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C8_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C8_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C8_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1C8_quantite commentaire using "$document/SC/C1C8_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C8_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C8_quantite) & C1C8_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C8_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1C8_quantite commentaire using "$document/SC/C1C8_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C8_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C8_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C8_quantite!=null
local univers (permission==1) & ((Activites__3==1)) & (!missing(C1C8_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1C8_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C8_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1C8_unite commentaire using "$document/SC/C1C8_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C8_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C8_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C8_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1C8_unite commentaire using "$document/SC/C1C8_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C8_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C8_unite) & !inlist(C1C8_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C8_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1C8_unite commentaire using "$document/SC/C1C8_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C8_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C8x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C8_unite==99
local univers (permission==1) & ((Activites__3==1)) & (C1C8_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1C8x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C8x : reponse manquante" if `anomalie'
    export excel `contexte' C1C8x commentaire using "$document/SC/C1C8x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C8x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1C8x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C8x : reponse hors univers" if `anomalie'
    export excel `contexte' C1C8x commentaire using "$document/SC/C1C8x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C8x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1C9_quantite. Quelle quantité de « %rostertitle% » récoltée a été vendue au cours des 12 derniers mois ?
* Univers (questionnaire) : permission==1 && Activites.Contains(3)
local univers (permission==1) & ((Activites__3==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1C9_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C9_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1C9_quantite commentaire using "$document/SC/C1C9_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C9_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C9_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C9_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1C9_quantite commentaire using "$document/SC/C1C9_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C9_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C9_quantite) & C1C9_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C9_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1C9_quantite commentaire using "$document/SC/C1C9_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C9_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C9_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C9_quantite!=null
local univers (permission==1) & ((Activites__3==1)) & (!missing(C1C9_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1C9_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C9_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1C9_unite commentaire using "$document/SC/C1C9_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C9_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C9_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C9_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1C9_unite commentaire using "$document/SC/C1C9_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C9_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C9_unite) & !inlist(C1C9_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C9_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1C9_unite commentaire using "$document/SC/C1C9_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C9_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C9x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C9_unite==99
local univers (permission==1) & ((Activites__3==1)) & (C1C9_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1C9x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C9x : reponse manquante" if `anomalie'
    export excel `contexte' C1C9x commentaire using "$document/SC/C1C9x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C9x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1C9x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C9x : reponse hors univers" if `anomalie'
    export excel `contexte' C1C9x commentaire using "$document/SC/C1C9x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C9x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1C10_quantite. Quel est le montant tiré de la vente de « %rostertitle% » récoltée au cours de « %MoisDerniers% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(3)
local univers (permission==1) & ((Activites__3==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1C10_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C10_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1C10_quantite commentaire using "$document/SC/C1C10_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C10_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C10_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C10_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1C10_quantite commentaire using "$document/SC/C1C10_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C10_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C10_quantite) & C1C10_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C10_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1C10_quantite commentaire using "$document/SC/C1C10_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C10_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C10_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C10_quantite!=null
local univers (permission==1) & ((Activites__3==1)) & (!missing(C1C10_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1C10_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C10_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1C10_unite commentaire using "$document/SC/C1C10_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C10_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1C10_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C10_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1C10_unite commentaire using "$document/SC/C1C10_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C10_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1C10_unite) & !inlist(C1C10_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C10_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1C10_unite commentaire using "$document/SC/C1C10_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C10_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1C10x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(3) && C1C10_unite==99
local univers (permission==1) & ((Activites__3==1)) & (C1C10_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1C10x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C10x : reponse manquante" if `anomalie'
    export excel `contexte' C1C10x commentaire using "$document/SC/C1C10x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C10x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1C10x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1C10x : reponse hors univers" if `anomalie'
    export excel `contexte' C1C10x commentaire using "$document/SC/C1C10x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1C10x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__3 K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Prod_aquaculture.dta", replace


///////////////////////// ROSTER Prod_peche_continentale /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Prod_peche_continentale.dta"
if _rc use "$datain_standard/ROSTER_Prod_peche_continentale.dta", clear
else use "$standard_annexe/ROSTER_Prod_peche_continentale.dta", clear

* Cle du roster
isid interview__key Prod_peche_continentale__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__4 K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SC Prod_peche_continentale 0 donnees `r(N)'   // lignes de roster sans entretien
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
local contexte interview__key Prod_peche_continentale__id cle_UPI version_questionnaire R2b R2a K1 interview__status

*********C1D2. De quel type de pêche il s’agit ?
* Univers (questionnaire) : permission==1 && Activites.Contains(4)
local univers (permission==1) & ((Activites__4==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1D2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1D2 : reponse manquante" if `anomalie'
    export excel `contexte' C1D2 commentaire using "$document/SC/C1D2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1D2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1D2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1D2 : reponse hors univers" if `anomalie'
    export excel `contexte' C1D2 commentaire using "$document/SC/C1D2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1D2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1D2) & !inlist(C1D2,1,2,3)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1D2 : modalite hors domaine" if `anomalie'
    export excel `contexte' C1D2 commentaire using "$document/SC/C1D2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1D2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1DC2. Au cours des « 12 derniers mois » pendant combien de mois avez-vous pêché « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(4)
local univers (permission==1) & ((Activites__4==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1DC2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC2 : reponse manquante" if `anomalie'
    export excel `contexte' C1DC2 commentaire using "$document/SC/C1DC2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1DC2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC2 : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC2 commentaire using "$document/SC/C1DC2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1DC2) & C1DC2<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC2 : valeur negative" if `anomalie'
    export excel `contexte' C1DC2 commentaire using "$document/SC/C1DC2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1DC3. Pendant ces mois, combien de sorties en moyenne avez-vous effectué pour la pêche de « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(4)
local univers (permission==1) & ((Activites__4==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1DC3) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC3 : reponse manquante" if `anomalie'
    export excel `contexte' C1DC3 commentaire using "$document/SC/C1DC3_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC3 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1DC3) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC3 : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC3 commentaire using "$document/SC/C1DC3_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC3 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1DC3) & C1DC3<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC3 : valeur negative" if `anomalie'
    export excel `contexte' C1DC3 commentaire using "$document/SC/C1DC3_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC3 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1DC4_quantite. C1DC4_quantité. Lors d’une sortie normale de pêche, en moyenne quelle quantité de « %rostertitle% » pêchez-vous ?
* Univers (questionnaire) : permission==1 && Activites.Contains(4)
local univers (permission==1) & ((Activites__4==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1DC4_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC4_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1DC4_quantite commentaire using "$document/SC/C1DC4_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC4_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1DC4_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC4_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC4_quantite commentaire using "$document/SC/C1DC4_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC4_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1DC4_quantite) & C1DC4_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC4_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1DC4_quantite commentaire using "$document/SC/C1DC4_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC4_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1DC4_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(4) && C1DC4_quantite!=null
local univers (permission==1) & ((Activites__4==1)) & (!missing(C1DC4_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1DC4_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC4_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1DC4_unite commentaire using "$document/SC/C1DC4_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC4_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1DC4_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC4_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC4_unite commentaire using "$document/SC/C1DC4_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC4_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1DC4_unite) & !inlist(C1DC4_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC4_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1DC4_unite commentaire using "$document/SC/C1DC4_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC4_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1DC4x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(4) && C1DC4_unite==99
local univers (permission==1) & ((Activites__4==1)) & (C1DC4_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1DC4x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC4x : reponse manquante" if `anomalie'
    export excel `contexte' C1DC4x commentaire using "$document/SC/C1DC4x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC4x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1DC4x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC4x : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC4x commentaire using "$document/SC/C1DC4x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC4x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1DC5_quantite. Après une sortie normale de pêche, en moyenne quelle quantité de « %rostertitle% » est destinée à la consommation ?
* Univers (questionnaire) : permission==1 && Activites.Contains(4)
local univers (permission==1) & ((Activites__4==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1DC5_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC5_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1DC5_quantite commentaire using "$document/SC/C1DC5_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC5_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1DC5_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC5_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC5_quantite commentaire using "$document/SC/C1DC5_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC5_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1DC5_quantite) & C1DC5_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC5_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1DC5_quantite commentaire using "$document/SC/C1DC5_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC5_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1DC5_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(4) && C1DC5_quantite!=null
local univers (permission==1) & ((Activites__4==1)) & (!missing(C1DC5_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1DC5_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC5_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1DC5_unite commentaire using "$document/SC/C1DC5_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC5_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1DC5_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC5_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC5_unite commentaire using "$document/SC/C1DC5_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC5_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1DC5_unite) & !inlist(C1DC5_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC5_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1DC5_unite commentaire using "$document/SC/C1DC5_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC5_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1DC5x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(4) && C1DC5_unite==99
local univers (permission==1) & ((Activites__4==1)) & (C1DC5_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1DC5x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC5x : reponse manquante" if `anomalie'
    export excel `contexte' C1DC5x commentaire using "$document/SC/C1DC5x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC5x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1DC5x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC5x : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC5x commentaire using "$document/SC/C1DC5x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC5x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1DC6_quantite. Après une sortie normale de pêche, en moyenne quelle quantité de « %rostertitle% » est destinée à la vente ?
* Univers (questionnaire) : permission==1 && Activites.Contains(4)
local univers (permission==1) & ((Activites__4==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1DC6_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC6_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1DC6_quantite commentaire using "$document/SC/C1DC6_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC6_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1DC6_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC6_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC6_quantite commentaire using "$document/SC/C1DC6_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC6_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1DC6_quantite) & C1DC6_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC6_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1DC6_quantite commentaire using "$document/SC/C1DC6_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC6_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1DC6_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(4) && C1DC6_quantite!=null
local univers (permission==1) & ((Activites__4==1)) & (!missing(C1DC6_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1DC6_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC6_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1DC6_unite commentaire using "$document/SC/C1DC6_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC6_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1DC6_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC6_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC6_unite commentaire using "$document/SC/C1DC6_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC6_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1DC6_unite) & !inlist(C1DC6_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC6_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1DC6_unite commentaire using "$document/SC/C1DC6_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC6_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1DC6x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(4) && C1DC6_unite==99
local univers (permission==1) & ((Activites__4==1)) & (C1DC6_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1DC6x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC6x : reponse manquante" if `anomalie'
    export excel `contexte' C1DC6x commentaire using "$document/SC/C1DC6x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC6x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1DC6x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC6x : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC6x commentaire using "$document/SC/C1DC6x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC6x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1DC7. Quel est, en moyenne, le montant tiré de la vente de « %rostertitle% » en moyenne ?
* Univers (questionnaire) : permission==1 && Activites.Contains(4)
local univers (permission==1) & ((Activites__4==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1DC7) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC7 : reponse manquante" if `anomalie'
    export excel `contexte' C1DC7 commentaire using "$document/SC/C1DC7_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC7 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1DC7) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC7 : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC7 commentaire using "$document/SC/C1DC7_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC7 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1DC7) & C1DC7<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC7 : valeur negative" if `anomalie'
    export excel `contexte' C1DC7 commentaire using "$document/SC/C1DC7_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC7 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1DC8_quantite. Quelle quantité de « %rostertitle% » en moyenne utilisez-vous pour transformation (fumage, salage, séchage, …) lors d'une sortie de pêche ?
* Univers (questionnaire) : permission==1 && Activites.Contains(4)
local univers (permission==1) & ((Activites__4==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1DC8_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC8_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1DC8_quantite commentaire using "$document/SC/C1DC8_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC8_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1DC8_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC8_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC8_quantite commentaire using "$document/SC/C1DC8_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC8_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1DC8_quantite) & C1DC8_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC8_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1DC8_quantite commentaire using "$document/SC/C1DC8_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC8_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1DC8_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(4) && C1DC8_quantite!=null
local univers (permission==1) & ((Activites__4==1)) & (!missing(C1DC8_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1DC8_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC8_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1DC8_unite commentaire using "$document/SC/C1DC8_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC8_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1DC8_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC8_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC8_unite commentaire using "$document/SC/C1DC8_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC8_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1DC8_unite) & !inlist(C1DC8_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC8_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1DC8_unite commentaire using "$document/SC/C1DC8_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC8_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1DC8x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(4) && C1DC8_unite==99
local univers (permission==1) & ((Activites__4==1)) & (C1DC8_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1DC8x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC8x : reponse manquante" if `anomalie'
    export excel `contexte' C1DC8x commentaire using "$document/SC/C1DC8x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC8x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1DC8x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC8x : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC8x commentaire using "$document/SC/C1DC8x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC8x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1DC9_quantite. Quelle quantité de « %rostertitle% » en moyenne vous utilisez comme paiement ?
* Univers (questionnaire) : permission==1 && Activites.Contains(4)
local univers (permission==1) & ((Activites__4==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1DC9_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC9_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1DC9_quantite commentaire using "$document/SC/C1DC9_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC9_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1DC9_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC9_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC9_quantite commentaire using "$document/SC/C1DC9_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC9_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1DC9_quantite) & C1DC9_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC9_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1DC9_quantite commentaire using "$document/SC/C1DC9_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC9_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1DC9_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(4) && C1DC9_quantite!=null
local univers (permission==1) & ((Activites__4==1)) & (!missing(C1DC9_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1DC9_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC9_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1DC9_unite commentaire using "$document/SC/C1DC9_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC9_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1DC9_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC9_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC9_unite commentaire using "$document/SC/C1DC9_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC9_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1DC9_unite) & !inlist(C1DC9_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC9_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1DC9_unite commentaire using "$document/SC/C1DC9_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC9_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1DC9x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(4) && C1DC9_unite==99
local univers (permission==1) & ((Activites__4==1)) & (C1DC9_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1DC9x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC9x : reponse manquante" if `anomalie'
    export excel `contexte' C1DC9x commentaire using "$document/SC/C1DC9x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC9x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1DC9x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1DC9x : reponse hors univers" if `anomalie'
    export excel `contexte' C1DC9x commentaire using "$document/SC/C1DC9x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1DC9x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__4 K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Prod_peche_continentale.dta", replace


///////////////////////// ROSTER Prod_sylviculture /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Prod_sylviculture.dta"
if _rc use "$datain_standard/ROSTER_Prod_sylviculture.dta", clear
else use "$standard_annexe/ROSTER_Prod_sylviculture.dta", clear

* Cle du roster
isid interview__key Prod_sylviculture__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__5 K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SC Prod_sylviculture 0 donnees `r(N)'   // lignes de roster sans entretien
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
local contexte interview__key Prod_sylviculture__id cle_UPI version_questionnaire R2b R2a K1 interview__status

*********C1E2. Au cours des « 12 derniers mois » pendant combien de mois votre ménage a-t-il récolté du/des des « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(5)
local univers (permission==1) & ((Activites__5==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1E2) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E2 : reponse manquante" if `anomalie'
    export excel `contexte' C1E2 commentaire using "$document/SC/C1E2_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E2 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1E2) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E2 : reponse hors univers" if `anomalie'
    export excel `contexte' C1E2 commentaire using "$document/SC/C1E2_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E2 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1E2) & C1E2<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E2 : valeur negative" if `anomalie'
    export excel `contexte' C1E2 commentaire using "$document/SC/C1E2_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E2 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1E3. En moyenne, combien de jours par mois vous avez récolté du/des « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(5)
local univers (permission==1) & ((Activites__5==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1E3) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E3 : reponse manquante" if `anomalie'
    export excel `contexte' C1E3 commentaire using "$document/SC/C1E3_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E3 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1E3) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E3 : reponse hors univers" if `anomalie'
    export excel `contexte' C1E3 commentaire using "$document/SC/C1E3_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E3 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1E3) & C1E3<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E3 : valeur negative" if `anomalie'
    export excel `contexte' C1E3 commentaire using "$document/SC/C1E3_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E3 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1E4_quantite. Lors d'une journée de récolte, en moyenne, quelle quantité de « %rostertitle% » vous récoltez ?
* Univers (questionnaire) : permission==1 && Activites.Contains(5)
local univers (permission==1) & ((Activites__5==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1E4_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E4_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1E4_quantite commentaire using "$document/SC/C1E4_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E4_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1E4_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E4_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1E4_quantite commentaire using "$document/SC/C1E4_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E4_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1E4_quantite) & C1E4_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E4_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1E4_quantite commentaire using "$document/SC/C1E4_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E4_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1E4_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(5) && C1E4_quantite!=null
local univers (permission==1) & ((Activites__5==1)) & (!missing(C1E4_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1E4_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E4_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1E4_unite commentaire using "$document/SC/C1E4_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E4_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1E4_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E4_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1E4_unite commentaire using "$document/SC/C1E4_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E4_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1E4_unite) & !inlist(C1E4_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E4_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1E4_unite commentaire using "$document/SC/C1E4_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E4_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1E4x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(5) && C1E4_unite==99
local univers (permission==1) & ((Activites__5==1)) & (C1E4_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1E4x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E4x : reponse manquante" if `anomalie'
    export excel `contexte' C1E4x commentaire using "$document/SC/C1E4x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E4x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1E4x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E4x : reponse hors univers" if `anomalie'
    export excel `contexte' C1E4x commentaire using "$document/SC/C1E4x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E4x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1E5_quantite. Lors d'une journée de récolte, en moyenne quelle quantité de « %rostertitle% » votre ménage consomme-t-il ?
* Univers (questionnaire) : permission==1 && Activites.Contains(5)
local univers (permission==1) & ((Activites__5==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1E5_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E5_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1E5_quantite commentaire using "$document/SC/C1E5_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E5_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1E5_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E5_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1E5_quantite commentaire using "$document/SC/C1E5_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E5_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1E5_quantite) & C1E5_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E5_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1E5_quantite commentaire using "$document/SC/C1E5_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E5_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1E5_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(5) && C1E5_quantite!=null
local univers (permission==1) & ((Activites__5==1)) & (!missing(C1E5_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1E5_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E5_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1E5_unite commentaire using "$document/SC/C1E5_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E5_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1E5_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E5_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1E5_unite commentaire using "$document/SC/C1E5_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E5_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1E5_unite) & !inlist(C1E5_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E5_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1E5_unite commentaire using "$document/SC/C1E5_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E5_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1E5x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(5) && C1E5_unite==99
local univers (permission==1) & ((Activites__5==1)) & (C1E5_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1E5x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E5x : reponse manquante" if `anomalie'
    export excel `contexte' C1E5x commentaire using "$document/SC/C1E5x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E5x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1E5x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E5x : reponse hors univers" if `anomalie'
    export excel `contexte' C1E5x commentaire using "$document/SC/C1E5x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E5x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1E6_quantite. Lors d'une journée de récolte, en moyenne, quelle quantité de « %rostertitle% » récolté est vendue ?
* Univers (questionnaire) : permission==1 && Activites.Contains(5)
local univers (permission==1) & ((Activites__5==1))
*Etape1: Valeurs manquantes
local anomalie missing(C1E6_quantite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E6_quantite : reponse manquante" if `anomalie'
    export excel `contexte' C1E6_quantite commentaire using "$document/SC/C1E6_quantite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E6_quantite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1E6_quantite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E6_quantite : reponse hors univers" if `anomalie'
    export excel `contexte' C1E6_quantite commentaire using "$document/SC/C1E6_quantite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E6_quantite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1E6_quantite) & C1E6_quantite<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E6_quantite : valeur negative" if `anomalie'
    export excel `contexte' C1E6_quantite commentaire using "$document/SC/C1E6_quantite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E6_quantite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1E6_unite. Préciser l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(5) && C1E6_quantite!=null
local univers (permission==1) & ((Activites__5==1)) & (!missing(C1E6_quantite))
*Etape1: Valeurs manquantes
local anomalie missing(C1E6_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E6_unite : reponse manquante" if `anomalie'
    export excel `contexte' C1E6_unite commentaire using "$document/SC/C1E6_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E6_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C1E6_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E6_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C1E6_unite commentaire using "$document/SC/C1E6_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E6_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C1E6_unite) & !inlist(C1E6_unite,1,2,3,4,5,6,7,8,9,10,11,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E6_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C1E6_unite commentaire using "$document/SC/C1E6_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E6_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C1E6x. Préciser l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(5) && C1E6_unite==99
local univers (permission==1) & ((Activites__5==1)) & (C1E6_unite==99)
*Etape1: Valeurs manquantes
local anomalie C1E6x=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E6x : reponse manquante" if `anomalie'
    export excel `contexte' C1E6x commentaire using "$document/SC/C1E6x_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E6x 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1E6x!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E6x : reponse hors univers" if `anomalie'
    export excel `contexte' C1E6x commentaire using "$document/SC/C1E6x_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E6x 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C1E7. Quel est le montant tiré de la vente de des « %rostertitle% » au cours d’une journée de récolte ?
* Univers (questionnaire) : permission==1 && Activites.Contains(5)
local univers (permission==1) & ((Activites__5==1))
*Etape1: Valeurs manquantes
local anomalie C1E7=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E7 : reponse manquante" if `anomalie'
    export excel `contexte' C1E7 commentaire using "$document/SC/C1E7_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E7 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C1E7!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C1E7 : reponse hors univers" if `anomalie'
    export excel `contexte' C1E7 commentaire using "$document/SC/C1E7_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C1E7 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__5 K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Prod_sylviculture.dta", replace


///////////////////////// ROSTER Prod_industrie /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Prod_industrie.dta"
if _rc use "$datain_standard/ROSTER_Prod_industrie.dta", clear
else use "$standard_annexe/ROSTER_Prod_industrie.dta", clear

* Cle du roster
isid interview__key Prod_industrie__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__6 K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SC Prod_industrie 0 donnees `r(N)'   // lignes de roster sans entretien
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
local contexte interview__key Prod_industrie__id C4a1 cle_UPI version_questionnaire R2b R2a K1 interview__status

*********C4b1. Quelle est la fréquence de transformation de « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(6)
local univers (permission==1) & ((Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(C4b1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4b1 : reponse manquante" if `anomalie'
    export excel `contexte' C4b1 commentaire using "$document/SC/C4b1_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4b1 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C4b1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4b1 : reponse hors univers" if `anomalie'
    export excel `contexte' C4b1 commentaire using "$document/SC/C4b1_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4b1 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C4b1) & !inlist(C4b1,1,2,3,4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4b1 : modalite hors domaine" if `anomalie'
    export excel `contexte' C4b1 commentaire using "$document/SC/C4b1_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4b1 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C4c. Pendant combien de - « %C4b1% »- durant le dernier mois avez-vous fait la transformation de « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(6)
local univers (permission==1) & ((Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(C4c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4c : reponse manquante" if `anomalie'
    export excel `contexte' C4c commentaire using "$document/SC/C4c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C4c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4c : reponse hors univers" if `anomalie'
    export excel `contexte' C4c commentaire using "$document/SC/C4c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4c 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C4c) & C4c<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4c : valeur negative" if `anomalie'
    export excel `contexte' C4c commentaire using "$document/SC/C4c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4c 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(C4c) & ((C4b1==1 & C4c>31) | (C4b1==2 & C4c>5) | (C4b1==3 & C4c>2) | (C4b1==4 & C4c>1))
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4c : nombre de periodes superieur au maximum possible sur un mois selon C4b1" if `anomalie'
    export excel `contexte' C4c commentaire using "$document/SC/Erreur_C4c_periodicite.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4c 4 metier_propose `n'

*********C4d. Combien de « %rostertitle% » sont transformés par « %C4b1% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(6)
local univers (permission==1) & ((Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(C4d) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4d : reponse manquante" if `anomalie'
    export excel `contexte' C4d commentaire using "$document/SC/C4d_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4d 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C4d) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4d : reponse hors univers" if `anomalie'
    export excel `contexte' C4d commentaire using "$document/SC/C4d_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4d 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C4d) & C4d<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4d : valeur negative" if `anomalie'
    export excel `contexte' C4d commentaire using "$document/SC/C4d_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4d 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C4d_unite. Précisez l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(6)
local univers (permission==1) & ((Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(C4d_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4d_unite : reponse manquante" if `anomalie'
    export excel `contexte' C4d_unite commentaire using "$document/SC/C4d_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4d_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C4d_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4d_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C4d_unite commentaire using "$document/SC/C4d_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4d_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C4d_unite) & !inlist(C4d_unite,1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,24,25,26,27,28,29,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4d_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C4d_unite commentaire using "$document/SC/C4d_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4d_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C4d_unite_Aut. Précisez l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(6) && C4d_unite.InList(4,13,25,99)
local univers (permission==1) & ((Activites__6==1)) & (inlist(C4d_unite,4,13,25,99))
*Etape1: Valeurs manquantes
local anomalie C4d_unite_Aut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4d_unite_Aut : reponse manquante" if `anomalie'
    export excel `contexte' C4d_unite_Aut commentaire using "$document/SC/C4d_unite_Aut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4d_unite_Aut 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C4d_unite_Aut!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4d_unite_Aut : reponse hors univers" if `anomalie'
    export excel `contexte' C4d_unite_Aut commentaire using "$document/SC/C4d_unite_Aut_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4d_unite_Aut 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C4e. Quel est le prix unitaire (FCFA) de « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(6)
local univers (permission==1) & ((Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(C4e) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4e : reponse manquante" if `anomalie'
    export excel `contexte' C4e commentaire using "$document/SC/C4e_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4e 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C4e) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4e : reponse hors univers" if `anomalie'
    export excel `contexte' C4e commentaire using "$document/SC/C4e_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4e 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C4e) & C4e<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4e : valeur negative" if `anomalie'
    export excel `contexte' C4e commentaire using "$document/SC/C4e_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4e 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(C4e) & C4e<=0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4e : prix unitaire nul ou negatif" if `anomalie'
    export excel `contexte' C4e commentaire using "$document/SC/Erreur_C4e_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4e 4 metier_propose `n'

*********C4g. A qui est destiné les produits transformés : « %rostertitle% »
* Univers (questionnaire) : permission==1 && Activites.Contains(6)
local univers (permission==1) & ((Activites__6==1))
*Etape1: Valeurs manquantes
local anomalie missing(C4g__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4g : reponse manquante" if `anomalie'
    export excel `contexte' C4g__* commentaire using "$document/SC/C4g_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4g 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C4g__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4g : reponse hors univers" if `anomalie'
    export excel `contexte' C4g__* commentaire using "$document/SC/C4g_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4g 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist C4g__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SC C4g 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C4g_AUT. Préciser l'autre destination
* Univers (questionnaire) : permission==1 && Activites.Contains(6) && C4g.Contains(9)
local univers (permission==1) & ((Activites__6==1)) & ((C4g__9==1))
*Etape1: Valeurs manquantes
local anomalie C4g_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4g_AUT : reponse manquante" if `anomalie'
    export excel `contexte' C4g_AUT commentaire using "$document/SC/C4g_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4g_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C4g_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C4g_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' C4g_AUT commentaire using "$document/SC/C4g_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C4g_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__6 K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Prod_industrie.dta", replace


///////////////////////// ROSTER Prod_commerce /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Prod_commerce.dta"
if _rc use "$datain_standard/ROSTER_Prod_commerce.dta", clear
else use "$standard_annexe/ROSTER_Prod_commerce.dta", clear

* Cle du roster
isid interview__key Prod_commerce__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__7 K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SC Prod_commerce 0 donnees `r(N)'   // lignes de roster sans entretien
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
local contexte interview__key Prod_commerce__id C5a cle_UPI version_questionnaire R2b R2a K1 interview__status

*********C5b. À quelle fréquence avez-vous vendu le produit « %rostertitle% » au cours du dernier mois ?
* Univers (questionnaire) : permission==1 && Activites.Contains(7)
local univers (permission==1) & ((Activites__7==1))
*Etape1: Valeurs manquantes
local anomalie missing(C5b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5b : reponse manquante" if `anomalie'
    export excel `contexte' C5b commentaire using "$document/SC/C5b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C5b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5b : reponse hors univers" if `anomalie'
    export excel `contexte' C5b commentaire using "$document/SC/C5b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C5b) & !inlist(C5b,1,2,3,4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5b : modalite hors domaine" if `anomalie'
    export excel `contexte' C5b commentaire using "$document/SC/C5b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C5c. Pendant combien de - « %C5b% » - durant le dernier mois avez-vous vendu ?
* Univers (questionnaire) : permission==1 && Activites.Contains(7) && C5b<4
local univers (permission==1) & ((Activites__7==1)) & (C5b<4)
*Etape1: Valeurs manquantes
local anomalie missing(C5c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5c : reponse manquante" if `anomalie'
    export excel `contexte' C5c commentaire using "$document/SC/C5c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C5c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5c : reponse hors univers" if `anomalie'
    export excel `contexte' C5c commentaire using "$document/SC/C5c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5c 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C5c) & C5c<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5c : valeur negative" if `anomalie'
    export excel `contexte' C5c commentaire using "$document/SC/C5c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5c 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(C5c) & ((C5b==1 & C5c>31) | (C5b==2 & C5c>5) | (C5b==3 & C5c>2) | (C5b==4 & C5c>1))
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5c : nombre de periodes superieur au maximum possible sur un mois selon C5b" if `anomalie'
    export excel `contexte' C5c commentaire using "$document/SC/Erreur_C5c_periodicite.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5c 4 metier_propose `n'

*********C5d. Combien de « %rostertitle% » par « %C5b% » avez-vous vendu ?
* Univers (questionnaire) : permission==1 && Activites.Contains(7)
local univers (permission==1) & ((Activites__7==1))
*Etape1: Valeurs manquantes
local anomalie missing(C5d) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5d : reponse manquante" if `anomalie'
    export excel `contexte' C5d commentaire using "$document/SC/C5d_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5d 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C5d) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5d : reponse hors univers" if `anomalie'
    export excel `contexte' C5d commentaire using "$document/SC/C5d_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5d 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C5d) & C5d<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5d : valeur negative" if `anomalie'
    export excel `contexte' C5d commentaire using "$document/SC/C5d_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5d 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C5d_unite. Précisez l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(7)
local univers (permission==1) & ((Activites__7==1))
*Etape1: Valeurs manquantes
local anomalie missing(C5d_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5d_unite : reponse manquante" if `anomalie'
    export excel `contexte' C5d_unite commentaire using "$document/SC/C5d_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5d_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C5d_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5d_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C5d_unite commentaire using "$document/SC/C5d_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5d_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C5d_unite) & !inlist(C5d_unite,1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,24,25,26,27,28,29,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5d_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C5d_unite commentaire using "$document/SC/C5d_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5d_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C5d_unite_Aut. Précisez l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(7) && C5d_unite.InList(4,13,25,99)
local univers (permission==1) & ((Activites__7==1)) & (inlist(C5d_unite,4,13,25,99))
*Etape1: Valeurs manquantes
local anomalie C5d_unite_Aut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5d_unite_Aut : reponse manquante" if `anomalie'
    export excel `contexte' C5d_unite_Aut commentaire using "$document/SC/C5d_unite_Aut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5d_unite_Aut 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C5d_unite_Aut!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5d_unite_Aut : reponse hors univers" if `anomalie'
    export excel `contexte' C5d_unite_Aut commentaire using "$document/SC/C5d_unite_Aut_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5d_unite_Aut 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C5e. Prix unitaire (FCFA)
* Univers (questionnaire) : permission==1 && Activites.Contains(7)
local univers (permission==1) & ((Activites__7==1))
*Etape1: Valeurs manquantes
local anomalie missing(C5e) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5e : reponse manquante" if `anomalie'
    export excel `contexte' C5e commentaire using "$document/SC/C5e_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5e 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C5e) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5e : reponse hors univers" if `anomalie'
    export excel `contexte' C5e commentaire using "$document/SC/C5e_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5e 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C5e) & C5e<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5e : valeur negative" if `anomalie'
    export excel `contexte' C5e commentaire using "$document/SC/C5e_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5e 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie C5b==4 & !missing(C5d) & !missing(C5e) & missing(C5f)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5f non calcule quand la frequence est le mois (C5c n'est pas pose) : montant a recalculer C5d x C5e, variable calculee a corriger dans le questionnaire" if `anomalie'
    export excel `contexte' C5e C5f commentaire using "$document/SC/Erreur_C5f_non_calcule.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5e 4 metier_propose `n'

*********C5g. A qui est destiné la vente de « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(7)
local univers (permission==1) & ((Activites__7==1))
*Etape1: Valeurs manquantes
local anomalie missing(C5g__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5g : reponse manquante" if `anomalie'
    export excel `contexte' C5g__* commentaire using "$document/SC/C5g_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5g 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C5g__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5g : reponse hors univers" if `anomalie'
    export excel `contexte' C5g__* commentaire using "$document/SC/C5g_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5g 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist C5g__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SC C5g 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C5g_AUT. Préciser l'autre destination
* Univers (questionnaire) : permission==1 && Activites.Contains(7) && C5g.Contains(9)
local univers (permission==1) & ((Activites__7==1)) & ((C5g__9==1))
*Etape1: Valeurs manquantes
local anomalie C5g_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5g_AUT : reponse manquante" if `anomalie'
    export excel `contexte' C5g_AUT commentaire using "$document/SC/C5g_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5g_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C5g_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C5g_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' C5g_AUT commentaire using "$document/SC/C5g_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C5g_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__7 K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Prod_commerce.dta", replace


///////////////////////// ROSTER Prod_services /////////////////////////

capture confirm file "$standard_annexe/ROSTER_Prod_services.dta"
if _rc use "$datain_standard/ROSTER_Prod_services.dta", clear
else use "$standard_annexe/ROSTER_Prod_services.dta", clear

* Cle du roster
isid interview__key Prod_services__id

cap drop _merge
merge m:1 interview__key using "$brute_upi_work", keepusing(Activites__8 K1 R2a R2b cle_UPI interview__status permission version_questionnaire)
count if _merge==1
bilan_ajout SC Prod_services 0 donnees `r(N)'   // lignes de roster sans entretien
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
local contexte interview__key Prod_services__id C6a cle_UPI version_questionnaire R2b R2a K1 interview__status

*********C6b. A quelle fréquence offrez-vous les services de « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(8)
local univers (permission==1) & ((Activites__8==1))
*Etape1: Valeurs manquantes
local anomalie missing(C6b) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6b : reponse manquante" if `anomalie'
    export excel `contexte' C6b commentaire using "$document/SC/C6b_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6b 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C6b) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6b : reponse hors univers" if `anomalie'
    export excel `contexte' C6b commentaire using "$document/SC/C6b_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6b 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C6b) & !inlist(C6b,1,2,3,4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6b : modalite hors domaine" if `anomalie'
    export excel `contexte' C6b commentaire using "$document/SC/C6b_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6b 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C6c. Pendant combien de « %C6b% » durant le dernier mois avez-vous offert les services de « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(8)
local univers (permission==1) & ((Activites__8==1))
*Etape1: Valeurs manquantes
local anomalie missing(C6c) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6c : reponse manquante" if `anomalie'
    export excel `contexte' C6c commentaire using "$document/SC/C6c_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6c 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C6c) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6c : reponse hors univers" if `anomalie'
    export excel `contexte' C6c commentaire using "$document/SC/C6c_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6c 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C6c) & C6c<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6c : valeur negative" if `anomalie'
    export excel `contexte' C6c commentaire using "$document/SC/C6c_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6c 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(C6c) & ((C6b==1 & C6c>31) | (C6b==2 & C6c>5) | (C6b==3 & C6c>2) | (C6b==4 & C6c>1))
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6c : nombre de periodes superieur au maximum possible sur un mois selon C6b" if `anomalie'
    export excel `contexte' C6c commentaire using "$document/SC/Erreur_C6c_periodicite.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6c 4 metier_propose `n'

*********C6d. Combien de « %rostertitle% » par « %C6b% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(8)
local univers (permission==1) & ((Activites__8==1))
*Etape1: Valeurs manquantes
local anomalie missing(C6d) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6d : reponse manquante" if `anomalie'
    export excel `contexte' C6d commentaire using "$document/SC/C6d_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6d 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C6d) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6d : reponse hors univers" if `anomalie'
    export excel `contexte' C6d commentaire using "$document/SC/C6d_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6d 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C6d) & C6d<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6d : valeur negative" if `anomalie'
    export excel `contexte' C6d commentaire using "$document/SC/C6d_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6d 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C6d_unite. Précisez l'unité
* Univers (questionnaire) : permission==1 && Activites.Contains(8)
local univers (permission==1) & ((Activites__8==1))
*Etape1: Valeurs manquantes
local anomalie missing(C6d_unite) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6d_unite : reponse manquante" if `anomalie'
    export excel `contexte' C6d_unite commentaire using "$document/SC/C6d_unite_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6d_unite 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C6d_unite) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6d_unite : reponse hors univers" if `anomalie'
    export excel `contexte' C6d_unite commentaire using "$document/SC/C6d_unite_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6d_unite 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C6d_unite) & !inlist(C6d_unite,1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,24,25,26,27,28,29,99)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6d_unite : modalite hors domaine" if `anomalie'
    export excel `contexte' C6d_unite commentaire using "$document/SC/C6d_unite_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6d_unite 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C6d_unite_Aut. Précisez l'autre unité
* Univers (questionnaire) : permission==1 && Activites.Contains(8) && C6d_unite.InList(4,13,25,99)
local univers (permission==1) & ((Activites__8==1)) & (inlist(C6d_unite,4,13,25,99))
*Etape1: Valeurs manquantes
local anomalie C6d_unite_Aut=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6d_unite_Aut : reponse manquante" if `anomalie'
    export excel `contexte' C6d_unite_Aut commentaire using "$document/SC/C6d_unite_Aut_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6d_unite_Aut 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C6d_unite_Aut!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6d_unite_Aut : reponse hors univers" if `anomalie'
    export excel `contexte' C6d_unite_Aut commentaire using "$document/SC/C6d_unite_Aut_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6d_unite_Aut 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

*********C6e. Coût unitaire (FCFA)
* Univers (questionnaire) : permission==1 && Activites.Contains(8)
local univers (permission==1) & ((Activites__8==1))
*Etape1: Valeurs manquantes
local anomalie missing(C6e) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6e : reponse manquante" if `anomalie'
    export excel `contexte' C6e commentaire using "$document/SC/C6e_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6e 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C6e) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6e : reponse hors univers" if `anomalie'
    export excel `contexte' C6e commentaire using "$document/SC/C6e_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6e 2 questionnaire `n'
*Etape3: Domaine
local anomalie !missing(C6e) & C6e<0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6e : valeur negative" if `anomalie'
    export excel `contexte' C6e commentaire using "$document/SC/C6e_domaine.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6e 3 questionnaire `n'
*Etape4: Vraisemblance
local anomalie !missing(C6e) & C6e<=0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6e : prix unitaire nul ou negatif" if `anomalie'
    export excel `contexte' C6e commentaire using "$document/SC/Erreur_C6e_coh.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6e 4 metier_propose `n'

*********C6g. A qui faites-vous les prestations de services de « %rostertitle% » ?
* Univers (questionnaire) : permission==1 && Activites.Contains(8)
local univers (permission==1) & ((Activites__8==1))
*Etape1: Valeurs manquantes
local anomalie missing(C6g__1) & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6g : reponse manquante" if `anomalie'
    export excel `contexte' C6g__* commentaire using "$document/SC/C6g_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6g 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie !missing(C6g__1) & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6g : reponse hors univers" if `anomalie'
    export excel `contexte' C6g__* commentaire using "$document/SC/C6g_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6g 2 questionnaire `n'
*Etape3: Domaine
local n = 0
foreach v of varlist C6g__* {
    count if !missing(`v') & !inlist(`v',0,1)
    local n = `n' + r(N)
}
bilan_ajout SC C6g 3 questionnaire `n'
*Etape4: Vraisemblance
* RAS

*********C6g_AUT. Préciser l'autre destination
* Univers (questionnaire) : permission==1 && Activites.Contains(8) && C6g.Contains(9)
local univers (permission==1) & ((Activites__8==1)) & ((C6g__9==1))
*Etape1: Valeurs manquantes
local anomalie C6g_AUT=="" & (`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6g_AUT : reponse manquante" if `anomalie'
    export excel `contexte' C6g_AUT commentaire using "$document/SC/C6g_AUT_Manquants.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6g_AUT 1 questionnaire `n'
*Etape2: Coherence des sauts
local anomalie C6g_AUT!="" & !(`univers')
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "C6g_AUT : reponse hors univers" if `anomalie'
    export excel `contexte' C6g_AUT commentaire using "$document/SC/C6g_AUT_saut.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout SC C6g_AUT 2 questionnaire `n'
*Etape3: Domaine
* RAS : reponse libre.
*Etape4: Vraisemblance
* RAS

cap drop commentaire _nb _lib _coche
cap drop Activites__8 K1 R2a R2b cle_UPI interview__status permission version_questionnaire
save "$standard_annexe/ROSTER_Prod_services.dta", replace
