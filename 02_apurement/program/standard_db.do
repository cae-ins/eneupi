///////////////////////////////////////////////***Standardiser les bases de l'ENE-UPI***//////////////////////
* Genere par tools/generer_sections.py : ne pas modifier a la main.
* Une base par section du questionnaire (fichier principal) et une copie de chaque roster.

use "$brute_upi_work", clear

***S0 : IDENTIFICATION ET RENSEIGNEMENTS GENERAUX
preserve
    keep interview__key - R13 sssys_irnd has__errors interview__status assignment__id version_questionnaire
    save "$datain_standard/UPI_S0_identification.dta", replace
restore

***SA : CARACTERISTIQUES DE L'UNITE DE PRODUCTION INFORMELLE
preserve
    keep interview__key interview__id HHA_debut - HHA_fin
    save "$datain_standard/UPI_SA_caracteristiques.dta", replace
restore

***SB : CARACTERISTIQUES DE LA MAIN D'OEUVRE
preserve
    keep interview__key interview__id HHB_debut - HHB_fin
    save "$datain_standard/UPI_SB_main_oeuvre.dta", replace
restore

***SC : PRODUCTION ET VENTE
preserve
    keep interview__key interview__id HHC_debut - HHC_fin
    save "$datain_standard/UPI_SC_production.dta", replace
restore

***SD : DEPENSES ET CHARGES
preserve
    keep interview__key interview__id HHD_debut - HHD_fin
    save "$datain_standard/UPI_SD_depenses.dta", replace
restore

***SE : FINANCEMENT ET ENDETTEMENT
preserve
    keep interview__key interview__id HHE_debut - HHE_fin
    save "$datain_standard/UPI_SE_financement.dta", replace
restore

***SG : DIFFICULTES ET PERSPECTIVES
preserve
    keep interview__key interview__id HHG_debut - HHG_fin
    save "$datain_standard/UPI_SG_difficultes.dta", replace
restore

***SH : CONJONCTURES ET PERSPECTIVES
preserve
    keep interview__key interview__id HHH_debut - HHH_fin
    save "$datain_standard/UPI_SH_conjoncture.dta", replace
restore

***SI : SECURITE SOCIALE
preserve
    keep interview__key interview__id HHI_debut - HHI_fin
    save "$datain_standard/UPI_SI_securite_sociale.dta", replace
restore

***SJ : MIGRANTS
preserve
    keep interview__key interview__id HHJ_debut - HHJ_fin
    save "$datain_standard/UPI_SJ_migrants.dta", replace
restore

***SDI : ACCORD POUR UN RAPPEL DE VERIFICATION
preserve
    keep interview__key interview__id HHDI_debut - HHDI_fin
    save "$datain_standard/UPI_SDI_rappel.dta", replace
restore

***SK : RESULTAT DU QUESTIONNAIRE
preserve
    keep interview__key interview__id HHK_debut - HHK_fin
    save "$datain_standard/UPI_SK_resultat.dta", replace
restore

///////////////////////////////////////////////***Rosters***//////////////////////

use "$datain_brute/mainoeuvre.dta", clear
save "$datain_standard/ROSTER_mainoeuvre.dta", replace

use "$datain_brute/liste_parcelle.dta", clear
save "$datain_standard/ROSTER_liste_parcelle.dta", replace

use "$datain_brute/Prod_agricole.dta", clear
save "$datain_standard/ROSTER_Prod_agricole.dta", replace

use "$datain_brute/Prod_elevage.dta", clear
save "$datain_standard/ROSTER_Prod_elevage.dta", replace

use "$datain_brute/Prod_aquaculture.dta", clear
save "$datain_standard/ROSTER_Prod_aquaculture.dta", replace

use "$datain_brute/Prod_peche_continentale.dta", clear
save "$datain_standard/ROSTER_Prod_peche_continentale.dta", replace

use "$datain_brute/Prod_sylviculture.dta", clear
save "$datain_standard/ROSTER_Prod_sylviculture.dta", replace

use "$datain_brute/Prod_industrie.dta", clear
save "$datain_standard/ROSTER_Prod_industrie.dta", replace

use "$datain_brute/Prod_commerce.dta", clear
save "$datain_standard/ROSTER_Prod_commerce.dta", replace

use "$datain_brute/Prod_services.dta", clear
save "$datain_standard/ROSTER_Prod_services.dta", replace

use "$datain_brute/Intrant_agricole.dta", clear
save "$datain_standard/ROSTER_Intrant_agricole.dta", replace

use "$datain_brute/Intrants_elevage.dta", clear
save "$datain_standard/ROSTER_Intrants_elevage.dta", replace

use "$datain_brute/Intrants_sylviculture.dta", clear
save "$datain_standard/ROSTER_Intrants_sylviculture.dta", replace

use "$datain_brute/matieres_premires_industrie.dta", clear
save "$datain_standard/ROSTER_matieres_premires_industrie.dta", replace

use "$datain_brute/Dep_produits_commerce.dta", clear
save "$datain_standard/ROSTER_Dep_produits_commerce.dta", replace

use "$datain_brute/Dep_produits_services.dta", clear
save "$datain_standard/ROSTER_Dep_produits_services.dta", replace

use "$datain_brute/charges_fixes.dta", clear
save "$datain_standard/ROSTER_charges_fixes.dta", replace

use "$datain_brute/Origine_fin.dta", clear
save "$datain_standard/ROSTER_Origine_fin.dta", replace

use "$datain_brute/Service.dta", clear
save "$datain_standard/ROSTER_Service.dta", replace

use "$datain_brute/Servie_detail.dta", clear
save "$datain_standard/ROSTER_Servie_detail.dta", replace

use "$datain_brute/Poste_New.dta", clear
save "$datain_standard/ROSTER_Poste_New.dta", replace
