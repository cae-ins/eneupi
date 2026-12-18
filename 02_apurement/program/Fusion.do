************FUSION DES SECTIONS APUREES ET CONTRAT DE SORTIE********************

* Base finale : une ligne par entretien, toutes les sections du fichier principal et les
* variables derivees (formalite, rattachement, statut). Aucun entretien n'est supprime :
* les filtres d'exploitation (statut_upi, UPI_secteur, doublon_upi) se font a l'analyse,
* une fois les decisions validees.
* Les rosters ne sont pas fusionnes (plusieurs lignes par entretien) : ils restent dans
* data/sorties/apurement/rosters, relies par interview__key.

quietly describe using "$brute_upi_work"
local n_brut = r(N)

use "$standard_upi/UPI_S0_identification.dta", clear
isid interview__key

foreach section in UPI_SA_caracteristiques UPI_SB_main_oeuvre UPI_SC_production UPI_SD_depenses ///
    UPI_SE_financement UPI_SG_difficultes UPI_SH_conjoncture UPI_SI_securite_sociale ///
    UPI_SJ_migrants UPI_SDI_rappel UPI_SK_resultat {
    cap drop _merge
    merge 1:1 interview__key using "$standard_upi/`section'.dta"
    count if _merge != 3
    if r(N)>0 {
        display as error "Fusion : `section' ne couvre pas tous les entretiens."
        exit 459
    }
    drop _merge
}

merge 1:1 interview__key using "$datain_standard/UPI_derivees.dta"
count if _merge != 3
if r(N)>0 {
    display as error "Fusion : variables derivees incompletes."
    exit 459
}
drop _merge

* Contrat de sortie
isid interview__key
if _N != `n_brut' {
    display as error "Fusion : " _N " entretiens en sortie contre `n_brut' dans l'export."
    exit 459
}
foreach v in cle_UPI permission statut_upi UPI_secteur id_upi statut_rattachement doublon_upi K1 interview__status {
    confirm variable `v'
}
count if missing(statut_upi)
if r(N)>0 display as error "Attention : " r(N) " entretien(s) sans statut_upi."

order interview__key interview__id cle_UPI id_upi membres_id_enem statut_rattachement doublon_upi statut_upi UPI_secteur
label data "ENE-UPI $cycle - base apuree - export $export_ss"
save "$dataout/ENE_UPI_${cycle}_apure.dta", replace

display as result "Base finale : $dataout/ENE_UPI_${cycle}_apure.dta (" _N " entretiens)"
tabulate statut_upi UPI_secteur, missing
