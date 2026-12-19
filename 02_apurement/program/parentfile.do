/*                          *        ENQUETE NATIONALE SUR L'EMPLOI AUPRES DES UNITES DE PRODUCTION INFORMELLE (ENE-UPI)        *

							----------------------------------PHASE APUREMENT DES DONNEES - CYCLE 2026--------------------------------
							-------------------------DATE: DECEMBRE 2026-------------------------------------------------------
							-----------------------------------------------------------------------------------------
																																						*/
clear all
********Paramétrages de départ*****************
set more off
*===============Racine du dépôt et cycle=============*
* Aucun chemin propre au poste n'est écrit ici. La racine du dépôt est :
*   1. la variable d'environnement ENEUPI_BASE_DIR si elle est définie ;
*   2. sinon le répertoire courant de Stata (racine du dépôt, 02_apurement/ ou
*      02_apurement/program/ : on remonte alors jusqu'à la racine).
* Les données ne sont pas dans le dépôt (data/ est ignoré par git) : les exports
* Survey Solutions sont déposés dans <racine>/data/entrees/survey_data/<export>/.
local root : env ENEUPI_BASE_DIR
if `"`root'"' == "" {
	local root `"`c(pwd)'"'
	forvalues niveau = 1/2 {
		capture confirm file `"`root'/02_apurement/program/parentfile.do"'
		if _rc {
			quietly cd ..
			local root `"`c(pwd)'"'
		}
	}
}
* Retire un séparateur final éventuel
while inlist(substr(`"`root'"', -1, 1), "/", char(92)) {
	local root = substr(`"`root'"', 1, length(`"`root'"') - 1)
}
capture confirm file `"`root'/02_apurement/program/parentfile.do"'
if _rc {
	display as error "Racine du dépôt eneupi introuvable : `root'"
	display as error "Lancer Stata depuis la racine du dépôt (ou depuis 02_apurement/program), ou définir ENEUPI_BASE_DIR."
	exit 601
}
global folderpath `"`root'"'
quietly cd "$folderpath"

* Cycle traité : ENEUPI_CYCLE (même variable que les scripts MinIO), sinon 2026.
global cycle : env ENEUPI_CYCLE
if "$cycle" == "" global cycle "2026"
if !regexm("$cycle", "^[0-9][0-9][0-9][0-9]$") {
	display as error "ENEUPI_CYCLE doit être une année (ex. 2026) : $cycle"
	exit 198
}

*===============Dossiers=============*
* staging  : export Survey Solutions, jamais modifié
* brute    : copie de travail, reconstruite à chaque exécution
* standard : bases intermédiaires par section (entrée des do-files de section)
* sorties  : sections apurées, base finale, rosters, rapports Excel
global dofiles          "$folderpath/02_apurement/program"
global outils           "$folderpath/02_apurement/tools"
global datain           "$folderpath/data/entrees"
global codification     "$folderpath/data/entrees/codification"
global datatravail      "$folderpath/data/apurement"
global datain_brute     "$folderpath/data/apurement/brute"
global datain_standard  "$folderpath/data/apurement/standard"
global dataout          "$folderpath/data/sorties/apurement"
global standard_upi     "$folderpath/data/sorties/apurement/standard"
global standard_annexe  "$folderpath/data/sorties/apurement/rosters"
global document         "$folderpath/data/sorties/apurement/document"
global tirage_upi       "$folderpath/data/sorties/tirage/$cycle/Base_UPI_tiree.dta"

* Exports Survey Solutions à apurer. Un export porte sur UNE version du questionnaire :
* si le questionnaire a été republié en cours de collecte, il y a un dossier par version
* (ENE_UPI_2026_1_STATA_..., ENE_UPI_2026_2_STATA_...), réunis à l'initialisation.
*   - ENEUPI_EXPORT si défini : un ou plusieurs noms de dossiers séparés par des espaces ;
*   - sinon le dernier « lot » de data/entrees/survey_data : tous les dossiers qui portent
*     l'horodatage final le plus récent (14 derniers caractères, ex. 20261219T1026Z).
global exports_ss : env ENEUPI_EXPORT
if "$exports_ss" == "" {
	local exports : dir "$datain/survey_data" dirs "*", respectcase
	local nb : word count `exports'
	if `nb' == 0 {
		display as error "Aucun export Survey Solutions dans $datain/survey_data"
		exit 601
	}
	local dernier ""
	foreach e of local exports {
		local h = substr("`e'", -14, 14)
		if "`h'" > "`dernier'" local dernier "`h'"
	}
	local lot ""
	foreach e of local exports {
		if substr("`e'", -14, 14) == "`dernier'" local lot `lot' `e'
	}
	global exports_ss `lot'
}
* Du plus ancien au plus récent (ordre alphabétique = ordre des versions jusqu'à la version 9).
* Le dernier dossier est la version de référence : ses libellés et l'ordre de ses variables priment.
local lot $exports_ss
local lot : list sort lot
global exports_ss `lot'
global nb_exports : word count $exports_ss
global export_ss : word $nb_exports of $exports_ss
global datain_staging "$datain/survey_data/$export_ss"

* Fichier principal de l'export (une ligne par entretien)
global brute_upi_source_name : env ENEUPI_FICHIER_PRINCIPAL
if "$brute_upi_source_name" == "" global brute_upi_source_name "ENE_UPI_$cycle.dta"
global brute_upi_work "$datain_brute/$brute_upi_source_name"

display as text "Racine : $folderpath | cycle : $cycle | export(s) : $exports_ss"

local today=c(current_date)
global date="`today'"

*===============Configuration des Logs=============*
global logs "$folderpath/02_apurement/logs"
cap mkdir "$logs"

* Fermeture d'un éventuel log ouvert
cap log close

* Génération du nom de fichier log avec horodatage
local d = subinstr("`c(current_date)'", " ", "_", .)
local t = subinstr("`c(current_time)'", ":", "-", .)
global current_log "$logs/apurement_`d'_`t'.log"

log using "$current_log", replace text
display "Log de session démarré : $current_log"

*include "$dofiles/apurement.do"
