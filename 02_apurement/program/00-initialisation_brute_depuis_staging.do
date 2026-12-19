/*
Reinitialise la copie de travail Stata avant chaque apurement.

L'export Survey Solutions (data/entrees/survey_data/<export>) reste immuable.
Les do-files metier peuvent ensuite modifier data/apurement/brute sans
detruire l'export original.

Les sections standardisees, les sorties et les rapports Excel d'une execution
precedente sont supprimes pour eviter de melanger des resultats anciens et
nouveaux si l'apurement s'interrompt en cours de route.
*/

capture confirm file "$datain_staging/$brute_upi_source_name"
if _rc {
    display as error "Export Survey Solutions absent: $datain_staging/$brute_upi_source_name"
    display as error "Deposer l'export dans data/entrees/survey_data avant de lancer l'apurement."
    exit 601
}

capture program drop vider_dossier
program define vider_dossier
    * Efface les fichiers d'une extension donnee dans un dossier (sans toucher aux sous-dossiers)
    args dossier extension
    local fichiers : dir "`dossier'" files "*.`extension'", respectcase
    foreach f of local fichiers {
        capture erase "`dossier'/`f'"
    }
end

foreach dossier in "$datatravail" "$datain_brute" "$datain_standard" "$folderpath/data/sorties" "$dataout" "$standard_upi" "$standard_annexe" "$document" "$codification" {
    capture mkdir "`dossier'"
}

vider_dossier "$datain_brute" dta
vider_dossier "$datain_standard" dta
vider_dossier "$standard_upi" dta
vider_dossier "$standard_annexe" dta
vider_dossier "$dataout" dta
vider_dossier "$document" xlsx
local sous_dossiers : dir "$document" dirs "*", respectcase
foreach sd of local sous_dossiers {
    vider_dossier "$document/`sd'" xlsx
}

* Copie de l'export de reference (version la plus recente du questionnaire) vers la copie de travail
local fichiers : dir "$datain_staging" files "*.dta", respectcase
local nb = 0
foreach f of local fichiers {
    copy "$datain_staging/`f'" "$datain_brute/`f'", replace
    local nb = `nb' + 1
}
display as result "`nb' fichiers copies de $datain_staging vers $datain_brute"

*=============================================
* AGREGATION DES VERSIONS DU QUESTIONNAIRE
*=============================================
* Chaque fichier des autres versions est empile sous celui de la version de reference.
*   - version_questionnaire (fichier principal) dit de quelle version vient chaque entretien ;
*   - les variables propres a une version restent vides pour les entretiens des autres versions ;
*   - les libelles de valeurs de la version de reference priment ;
*   - une variable texte dans une version et numerique dans l'autre prend le type de la version
*     de reference ; les saisies non numeriques d'une variable passee en nombre sont perdues et
*     leur nombre est affiche dans le log.

capture program drop version_export
program define version_export, rclass
    * Version du questionnaire d'apres le nom du dossier : ENE_UPI_2026_<version>_STATA_All_<horodatage>
    args dossier
    if regexm("`dossier'", "_([0-9]+)_(STATA|Tabular|SPSS)_") return local version = regexs(1)
    else return local version = "0"
end

capture program drop ajouter_version
program define ajouter_version
    args fichier source version
    capture confirm file "$datain_brute/`fichier'"
    local nouveau = _rc
    use "`source'", clear
    if "`fichier'" == "$brute_upi_source_name" gen int version_questionnaire = `version'
    if `nouveau' {
        * fichier absent de la version de reference (roster supprime depuis) : repris tel quel
        save "$datain_brute/`fichier'", replace
        exit
    }
    if _N == 0 exit
    quietly ds
    local vars_autre `r(varlist)'
    capture frame drop reference
    frame create reference
    frame reference {
        use "$datain_brute/`fichier'", clear
        quietly ds
        local vars_ref `r(varlist)'
    }
    local communes : list vars_autre & vars_ref
    foreach v of local communes {
        capture confirm string variable `v'
        local texte_autre = (_rc == 0)
        capture frame reference: confirm string variable `v'
        local texte_ref = (_rc == 0)
        if `texte_autre' != `texte_ref' {
            * Le type de la version de reference prime : la variable de l'autre version est convertie.
            if `texte_autre' {
                * texte -> nombre (question passee en numerique) : les saisies non numeriques sont perdues
                quietly replace `v' = "" if `v' == "##N/A##"
                quietly count if `v' != ""
                local n_avant = r(N)
                quietly destring `v', replace force
                quietly count if !missing(`v')
                local n_perdues = `n_avant' - r(N)
                display as text "  `fichier' : `v' convertie de texte en nombre pour la version `version' (`n_perdues' saisie(s) non numerique(s) perdue(s) sur `n_avant')"
            }
            else {
                * nombre -> texte
                quietly tostring `v', replace force
                quietly replace `v' = "" if `v' == "."
                display as text "  `fichier' : `v' convertie de nombre en texte pour la version `version'"
            }
        }
    }
    local n_ajout = _N
    tempfile autre
    quietly save `autre'
    frame reference {
        quietly append using `autre'
        save "$datain_brute/`fichier'", replace
    }
    frame drop reference
    display as result "  `fichier' : `n_ajout' ligne(s) de la version `version' ajoutee(s)"
end

version_export "$export_ss"
local v_ref = r(version)
use "$brute_upi_work", clear
gen int version_questionnaire = `v_ref'
save "$brute_upi_work", replace

if $nb_exports > 1 {
    local nb_autres = $nb_exports - 1
    forvalues i = 1/`nb_autres' {
        local dossier : word `i' of $exports_ss
        version_export "`dossier'"
        local v = r(version)
        display as result "Agregation de la version `v' : `dossier'"
        local fichiers : dir "$datain/survey_data/`dossier'" files "*.dta", respectcase
        foreach f of local fichiers {
            ajouter_version "`f'" "$datain/survey_data/`dossier'/`f'" `v'
        }
    }
}

use "$brute_upi_work", clear
label variable version_questionnaire "Version du questionnaire Survey Solutions de l'entretien"
isid interview__key
tabulate version_questionnaire, missing
save "$brute_upi_work", replace

* Marqueur de l'export des sorties. data/sorties/apurement vient d'etre vide : tout ce
* qui y sera ecrit provient de cet export.
tempname marqueur
file open `marqueur' using "$dataout/apurement_export.txt", write text replace
file write `marqueur' "$export_ss" _n
file close `marqueur'

display as result "Copie de travail et sorties generees reinitialisees."
