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

* Copie de l'export vers la copie de travail
local fichiers : dir "$datain_staging" files "*.dta", respectcase
local nb = 0
foreach f of local fichiers {
    copy "$datain_staging/`f'" "$datain_brute/`f'", replace
    local nb = `nb' + 1
}
display as result "`nb' fichiers copies de $datain_staging vers $datain_brute"

* Marqueur de l'export des sorties. data/sorties/apurement vient d'etre vide : tout ce
* qui y sera ecrit provient de cet export.
tempname marqueur
file open `marqueur' using "$dataout/apurement_export.txt", write text replace
file write `marqueur' "$export_ss" _n
file close `marqueur'

display as result "Copie de travail et sorties generees reinitialisees."
