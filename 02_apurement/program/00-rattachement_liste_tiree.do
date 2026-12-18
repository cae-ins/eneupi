
*********RATTACHEMENT DES ENTRETIENS A LA LISTE TIREE ET DOUBLONS

*=============================================
* cle_UPI (prechargee dans le CAPI) est la cle du MENAGE de l'ENE-M (interview_key du
* T1 2026), pas celle de l'UPI : un menage peut avoir plusieurs chefs d'UPI tires. Deux
* entretiens avec la meme cle_UPI ne sont donc pas forcement des doublons.
*
* Regle de rattachement a id_upi (liste tiree, 01_tirage) :
*   1. menage avec une seule UPI tiree            -> rattachement direct ;
*   2. menage avec plusieurs UPI tirees           -> UPI dont le nom du chef (m0) ressemble
*      le plus a nom_upi, si au moins la moitie des mots du nom le plus court concordent ;
*   3. sinon                                       -> rattachement incertain, a valider ;
*   4. cle_UPI absente de la liste tiree           -> hors liste, a valider.
* Un classeur $codification/rattachement_manuel.xlsx (interview__key, id_upi), s'il existe,
* l'emporte sur la regle (source : metier_valide).
*
* Doublon = deux entretiens rattaches au meme id_upi. Ils sont signales, pas supprimes :
* l'entretien a garder est une decision de terrain.
*=============================================

capture mkdir "$document/rattachement"

capture program drop nom_normalise
program define nom_normalise
    * Majuscules sans accents ni ponctuation, espaces simples
    args source cible
    gen `cible' = ustrupper(ustrtrim(`source'))
    replace `cible' = "" if `cible' == "##N/A##"
    replace `cible' = ustrto(ustrnormalize(`cible', "nfd"), "ascii", 2)
    replace `cible' = ustrregexra(`cible', "[^A-Z ]", " ")
    replace `cible' = stritrim(strtrim(`cible'))
end

use "$brute_upi_work", clear
keep interview__key cle_UPI nom_upi nom_cm_upi activites_upi R2b R2a R3 R6 R8 K1 interview__status permission
nom_normalise nom_upi nom_a
tempfile entretiens
save `entretiens'

capture confirm file "$tirage_upi"
if _rc {
    display as error "Liste tiree absente : $tirage_upi"
    display as error "Rattachement non fait : id_upi reste vide. Telecharger la liste (eneupi_minio.py download) puis relancer."
    gen long id_upi = .
    gen membres_id_enem = .
    gen n_upi_tirees_menage = .
    gen similarite_nom = .
    gen byte statut_rattachement = 4
}
else {
    use id_upi interview_key membres_id m0 using "$tirage_upi", clear
    rename (interview_key membres_id) (cle_UPI membres_id_enem)
    nom_normalise m0 nom_b
    bysort cle_UPI: gen n_upi_tirees_menage = _N
    tempfile tiree
    save `tiree'

    use `entretiens', clear
    joinby cle_UPI using `tiree', unmatched(master)

    * Part des mots du nom le plus court retrouves dans l'autre nom
    gen communs = 0
    forvalues i = 1/12 {
        replace communs = communs + (strpos(" " + nom_b + " ", " " + word(nom_a, `i') + " ") > 0) if word(nom_a, `i') != ""
    }
    gen similarite_nom = communs / min(wordcount(nom_a), wordcount(nom_b)) if wordcount(nom_a) > 0 & wordcount(nom_b) > 0
    replace similarite_nom = 0 if missing(similarite_nom) & _merge == 3

    * Meilleur candidat de chaque entretien
    gsort interview__key -similarite_nom membres_id_enem
    by interview__key: keep if _n == 1

    gen byte statut_rattachement = 4 if _merge == 1
    replace statut_rattachement = 1 if _merge == 3 & n_upi_tirees_menage == 1
    replace statut_rattachement = 2 if _merge == 3 & n_upi_tirees_menage > 1 & similarite_nom >= 0.5
    replace statut_rattachement = 3 if _merge == 3 & n_upi_tirees_menage > 1 & similarite_nom < 0.5
    replace id_upi = . if inlist(statut_rattachement, 3, 4)
    replace membres_id_enem = . if inlist(statut_rattachement, 3, 4)
    replace n_upi_tirees_menage = 0 if statut_rattachement == 4
    drop _merge communs nom_b m0
}

* Rattachements valides a la main
capture confirm file "$codification/rattachement_manuel.xlsx"
if !_rc {
    preserve
        import excel "$codification/rattachement_manuel.xlsx", firstrow clear
        keep interview__key id_upi
        rename id_upi id_upi_manuel
        drop if missing(id_upi_manuel)
        isid interview__key
        tempfile manuel
        save `manuel'
    restore
    merge 1:1 interview__key using `manuel', keep(master match)
    replace id_upi = id_upi_manuel if _merge == 3
    replace statut_rattachement = 5 if _merge == 3
    drop _merge id_upi_manuel
}

label define statut_rattachement 1 "Seule UPI tiree du menage" 2 "Par le nom du chef d'UPI" 3 "Incertain (plusieurs UPI, nom different)" 4 "Hors liste tiree" 5 "Valide a la main", replace
label values statut_rattachement statut_rattachement
label variable id_upi "Identifiant de l'UPI dans la liste tiree"
label variable membres_id_enem "Rang du chef d'UPI dans le menage de l'ENE-M (membres_id)"
label variable n_upi_tirees_menage "Nombre d'UPI tirees dans le menage (cle_UPI)"
label variable similarite_nom "Concordance entre nom_upi et le nom de la liste tiree (0 a 1)"
label variable statut_rattachement "Rattachement de l'entretien a la liste tiree"

tabulate statut_rattachement, missing

* Doublons : plusieurs entretiens pour la meme UPI tiree
duplicates tag id_upi if !missing(id_upi), generate(doublon_upi)
replace doublon_upi = 0 if missing(doublon_upi)
label variable doublon_upi "Nombre d'autres entretiens rattaches a la meme UPI"
bysort cle_UPI: gen n_entretiens_meme_cle = _N
label variable n_entretiens_meme_cle "Nombre d'entretiens avec la meme cle_UPI (menage)"

cap drop commentaire
gen commentaire = ""
local contexte interview__key cle_UPI R2b R2a R3 K1 interview__status nom_upi nom_cm_upi R6 R8 activites_upi

local anomalie inlist(statut_rattachement, 3, 4)
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "Menage avec plusieurs UPI tirees et nom du chef non reconnu : indiquer id_upi dans rattachement_manuel.xlsx" if statut_rattachement == 3
    replace commentaire = "cle_UPI absente de la liste tiree" if statut_rattachement == 4
    export excel `contexte' n_upi_tirees_menage similarite_nom statut_rattachement commentaire using "$document/rattachement/Rattachement_a_valider.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout RATT statut_rattachement 4 terrain `n'

local anomalie doublon_upi > 0
count if `anomalie'
local n = r(N)
if r(N)>0 {
    sort id_upi R3
    replace commentaire = "Meme UPI tiree enquetee plusieurs fois : entretien a garder a decider par la supervision" if `anomalie'
    export excel `contexte' id_upi membres_id_enem similarite_nom doublon_upi commentaire using "$document/rattachement/Doublons_UPI.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout RATT doublon_upi 4 terrain `n'

* Menages a plusieurs UPI tirees dont une seule a ete enquetee pour l'instant : suivi de collecte
count if n_upi_tirees_menage > 1 & n_entretiens_meme_cle < n_upi_tirees_menage
bilan_ajout RATT menage_incomplet 0 donnees `r(N)'

keep interview__key id_upi membres_id_enem n_upi_tirees_menage similarite_nom statut_rattachement doublon_upi n_entretiens_meme_cle
isid interview__key
merge 1:1 interview__key using "$datain_standard/UPI_derivees.dta", assert(match) nogenerate
save "$datain_standard/UPI_derivees.dta", replace
