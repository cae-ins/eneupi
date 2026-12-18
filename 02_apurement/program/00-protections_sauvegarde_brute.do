/*
Protection contre l'ecrasement de la copie de travail du fichier principal.

La sauvegarde verifie des variables sentinelles propres au fichier principal de
l'ENE-UPI. Le pipeline s'arrete si le dataset charge n'est pas le bon (un roster,
une section standardisee) ou s'il a perdu des entretiens.
*/

capture program drop save_brute_upi_safe
program define save_brute_upi_safe
    foreach v in interview__key cle_UPI permission HHA_debut K1 {
        capture confirm variable `v'
        if _rc {
            display as error "Sauvegarde du fichier principal refusee: `v' absente."
            exit 459
        }
    }
    capture confirm variable mainoeuvre__id
    if !_rc {
        display as error "Sauvegarde du fichier principal refusee: roster mainoeuvre charge en memoire."
        exit 459
    }
    capture isid interview__key
    if _rc {
        display as error "Sauvegarde du fichier principal refusee: interview__key n'identifie plus les lignes."
        exit 459
    }
    quietly describe using "$brute_upi_work"
    if _N != r(N) {
        display as error "Sauvegarde du fichier principal refusee: " _N " lignes en memoire contre " r(N) " dans la copie de travail."
        exit 459
    }
    save "$brute_upi_work", replace
end
