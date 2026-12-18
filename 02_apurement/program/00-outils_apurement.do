/*
Commandes communes aux do-files d'apurement.

bilan_ajout              note le nombre de cas d'un controle dans le bilan des anomalies
integrer_recodage_autre  applique un classeur de recodage d'un « Autre a preciser » rendu par les codeurs
*/

* Bilan des anomalies : une ligne par (section, variable, etape).
*   etape  0 = constat sur les donnees (effectifs, lignes orphelines, textes a coder)
*          1 = valeurs manquantes   2 = sauts   3 = domaine   4 = vraisemblance
*   source questionnaire | donnees | metier_propose | metier_valide | terrain
capture frame drop bilan
frame create bilan str8 section str40 variable byte etape str20 source long n

capture program drop bilan_ajout
program define bilan_ajout
    args section variable etape source n
    if "`n'" == "" local n = 0
    frame post bilan ("`section'") ("`variable'") (`etape') ("`source'") (`n')
    if `n' > 0 display as result "  -> `section' `variable' etape `etape' (`source') : `n' cas"
end

* Recodage d'un « Autre a preciser » du fichier principal.
* Le classeur $codification/autres/<variable>_recode.xlsx contient interview__key et
* code_valide (modalite de la question fermee retenue par le codeur ; vide = laisser « Autre »).
* Le texte d'origine est conserve.
capture program drop integrer_recodage_autre
program define integrer_recodage_autre
    args variable parent
    preserve
        import excel "$codification/autres/`variable'_recode.xlsx", firstrow clear
        foreach v in interview__key code_valide {
            capture confirm variable `v'
            if _rc {
                display as error "`variable'_recode.xlsx : colonne `v' absente."
                exit 459
            }
        }
        keep interview__key code_valide
        capture confirm numeric variable code_valide
        if _rc destring code_valide, replace
        drop if missing(code_valide)
        isid interview__key
        tempfile recodage
        save `recodage'
    restore
    merge 1:1 interview__key using `recodage', keep(master match)
    count if _merge == 3
    bilan_ajout AUT `variable'_recode 0 metier_valide `r(N)'
    replace `parent' = code_valide if _merge == 3
    drop _merge code_valide
end
