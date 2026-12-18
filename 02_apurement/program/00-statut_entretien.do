
*********RESULTAT DE LA VISITE ET ETAT DE L'ENTRETIEN

*=============================================
* statut_upi resume le parcours reellement suivi dans le questionnaire (filtres R3, UPI_1,
* R5, UPI_2, permission), independamment de ce que l'agent a saisi en K1. L'ecart entre
* les deux est controle dans la section K.
*
*   0 non commence        R3 vide
*   1 complet             questionnaire administre (permission==1) et K1 = entierement rempli
*   2 partiel             questionnaire administre et K1 different de 1
*   3 UPI disparue        UPI_2 == 2 (l'UPI n'existe plus / ne fonctionne plus)
*   4 refus               R5 == 2
*   5 injoignable         UPI_1 == 3
*   6 existence inconnue  UPI_2 == 3 (ne sait pas)
*
* Etat Survey Solutions (interview__status) : 65 rejete par le superviseur, 100 termine,
* 120 approuve par le superviseur, 130 approuve par le siege. Un entretien rejete est en
* cours de correction par l'agent : ses anomalies sont provisoires.
*=============================================

use "$brute_upi_work", clear

gen byte statut_upi = .
replace statut_upi = 0 if inlist(R3, "", "##N/A##")
replace statut_upi = 5 if missing(statut_upi) & UPI_1 == 3
replace statut_upi = 4 if missing(statut_upi) & R5 == 2
replace statut_upi = 3 if missing(statut_upi) & UPI_2 == 2
replace statut_upi = 6 if missing(statut_upi) & UPI_2 == 3
replace statut_upi = 1 if missing(statut_upi) & permission == 1 & K1 == 1
replace statut_upi = 2 if missing(statut_upi) & permission == 1
label define statut_upi 0 "Non commence" 1 "Complet" 2 "Partiel" 3 "UPI disparue" 4 "Refus" 5 "Injoignable" 6 "Existence inconnue", replace
label values statut_upi statut_upi
label variable statut_upi "Resultat de la visite d'apres le parcours du questionnaire"

gen byte entretien_valide_ss = inlist(interview__status, 100, 120, 130)
label variable entretien_valide_ss "Entretien termine ou approuve dans Survey Solutions"

* Duree declaree par les horodatages du questionnaire (R3 -> HHK_fin), en minutes
gen double _debut = clock(subinstr(R3, "T", " ", .), "YMDhms")
gen double _fin   = clock(subinstr(HHK_fin, "T", " ", .), "YMDhms")
gen duree_declaree_min = round((_fin - _debut) / 60000, 0.1)
label variable duree_declaree_min "Duree de R3 a HHK_fin (minutes)"
drop _debut _fin

tabulate statut_upi K1, missing
tabulate statut_upi interview__status, missing

count if missing(statut_upi)
bilan_ajout STAT statut_upi 1 donnees `r(N)'
count if statut_upi == 0
bilan_ajout STAT non_commence 0 donnees `r(N)'
count if !entretien_valide_ss
bilan_ajout STAT rejete_superviseur 0 donnees `r(N)'
count if duree_declaree_min < 0
bilan_ajout STAT duree_negative 4 donnees `r(N)'

keep interview__key statut_upi entretien_valide_ss duree_declaree_min
isid interview__key
merge 1:1 interview__key using "$datain_standard/UPI_derivees.dta", assert(match) nogenerate
save "$datain_standard/UPI_derivees.dta", replace
