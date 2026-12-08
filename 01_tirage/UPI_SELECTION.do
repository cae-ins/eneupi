*==============================================================================
* ENE-UPI 2026 - Base de sondage et tirage des UPI (premier cycle)
* Depot cae-ins/eneupi, etape 01_tirage. Version du 08/12/2026 (remplace UPI_SELECTION_Emploi_PrincipalVF_04_12_2026.do)
*
* Decisions retenues (08/12/2026) :
*   - base : menages enquetes par l'ENE-M au T1 2026 seulement ;
*   - regle de formalite : formalite_A1_production du 05/11/2026 (do_formalite.do),
*     EP14b conservee ; seule la syntaxe a ete corrigee ;
*   - chef d'UPI = personne en emploi (emploi principal), employeur ou a son compte
*     (CISE_18_new 1-2), dont l'unite est classee dans le secteur informel (A1_secteur == 2) ;
*   - toutes les UPI non agricoles sont retenues ; les UPI agricoles (branche1 == 1)
*     sont tirees par tirage systematique a probabilites egales, apres tri par
*     region, classe CIAP (niveau classe, 7 caracteres), milieu et grappe (stratification implicite ;
*     code CIAP corrige codeciapactivit_) ;
*   - poids de base de l'UPI = poids de l'individu dans l'ENE-M (pmencor_ind)
*     x inverse du taux de sondage de la seconde phase.
*
* Sorties (dossier de ce do-file) :
*   Base_UPI_cadre.dta   toutes les UPI de la base de sondage (+ indicatrice de tirage)
*   Base_UPI_tiree.dta   UPI retenues pour la collecte, avec poids de base
*   UPI_tirees.xlsx      liste de terrain (identifiants, localisation, contacts, activite)
* Entrees (data/entrees/enem/T1_2026, depuis MinIO) : gold Traite_26T1 + bronze QM_S0_identification
*   et INDIV_S3_emploi_principal ; sorties : data/sorties/tirage/2026, publiees dans staging/eneupi/2026/tirage
*
* Lancement : depuis le dossier 01_tirage, do "UPI_SELECTION.do"
*==============================================================================
version 17
clear all
set more off

*------------------------------------------------------------------------------
* 0. Parametres
*------------------------------------------------------------------------------
local entrees   "../data/entrees/enem/T1_2026"     // alimente par : python scripts/minio/eneupi_minio.py download-tirage
local base_men  "`entrees'/Traite_26T1.dta"
local n_agri    2250          // UPI agricoles a tirer (TDR : 6 050 UPI dont 2 250 agricoles)
local graine    20261208      // graine du tirage : ne pas modifier une fois la liste diffusee
local sortie    "../data/sorties/tirage/2026"
capture mkdir "../data/sorties"
capture mkdir "../data/sorties/tirage"
capture mkdir "`sortie'"
* Bases brutes ENE-M T1 2026 (contacts, GPS, adresse du lieu de travail), telechargees de MinIO :
*   s3://dom-ddi/bronze/enem/T1_2026/menage/QM_S0_identification.dta
*   s3://dom-ddi/bronze/enem/T1_2026/individu/INDIV_S3_emploi_principal.dta
local sources   "`entrees'"
foreach f in Traite_26T1 QM_S0_identification INDIV_S3_emploi_principal {
    capture confirm file "`sources'/`f'.dta"
    if _rc {
        di as error "Fichier manquant : `sources'/`f'.dta (lancer : python scripts/minio/eneupi_minio.py download-tirage)."
        exit 601
    }
}

*------------------------------------------------------------------------------
* 0 bis. Contacts du menage et adresse du lieu de travail (bases brutes MinIO)
*------------------------------------------------------------------------------
* Telephone et nom du chef de menage, GPS : valeur du passage courant, sinon
* celle de la premiere interrogation (variables V1*), reprise en reinterrogation.
use interview__key HH10_1 HH10_2 V1HH10_1 V1HH10_2 HH10_1_1a V1HH10_1_1a ///
    nom_prenom_cm V1nom_prenom_cm GPS__Latitude GPS__Longitude V1GPS_Lattitude V1GPS_longitude ///
    using "`sources'/QM_S0_identification.dta", clear
foreach v of varlist HH10_1 HH10_2 V1HH10_1 V1HH10_2 HH10_1_1a V1HH10_1_1a nom_prenom_cm V1nom_prenom_cm V1GPS_Lattitude V1GPS_longitude {
    capture confirm string variable `v'
    if _rc tostring `v', replace usedisplayformat
    replace `v' = strtrim(`v')
    replace `v' = "" if inlist(`v', "##N/A##", ".", "-999999999")
}
gen str tel_cm_1   = cond(HH10_1 != "", HH10_1, V1HH10_1)
gen str tel_cm_2   = cond(HH10_2 != "", HH10_2, V1HH10_2)
gen str tel_repondant = cond(HH10_1_1a != "", HH10_1_1a, V1HH10_1_1a)
gen str nom_chef_menage = cond(nom_prenom_cm != "", nom_prenom_cm, V1nom_prenom_cm)
* les coordonnees de la premiere interrogation sont en texte avec virgule decimale
gen double gps_lat  = cond(!missing(GPS__Latitude),  GPS__Latitude,  real(subinstr(V1GPS_Lattitude, ",", ".", 1)))
gen double gps_long = cond(!missing(GPS__Longitude), GPS__Longitude, real(subinstr(V1GPS_longitude, ",", ".", 1)))
label var tel_cm_1        "Telephone 1 du chef de menage"
label var tel_cm_2        "Telephone 2 du chef de menage"
label var tel_repondant   "Telephone du repondant (si autre que le chef de menage)"
label var nom_chef_menage "Nom du chef de menage"
label var gps_lat         "Latitude du menage"
label var gps_long        "Longitude du menage"
keep interview__key tel_cm_1 tel_cm_2 tel_repondant nom_chef_menage gps_lat gps_long
rename interview__key interview_key
isid interview_key
tempfile contacts
save `contacts'

use interview__key membres__id EP2g0 using "`sources'/INDIV_S3_emploi_principal.dta", clear
rename (interview__key membres__id EP2g0) (interview_key membres_id adresse_lieu_travail)
capture confirm string variable adresse_lieu_travail
if _rc tostring adresse_lieu_travail, replace
replace adresse_lieu_travail = "" if inlist(strtrim(adresse_lieu_travail), "##N/A##", ".")
label var adresse_lieu_travail "Adresse du lieu de l'emploi principal (EP2g0)"
isid interview_key membres_id
tempfile adresses
save `adresses'

*------------------------------------------------------------------------------
* 1. Regle de formalite (code du 05/11/2026, syntaxe corrigee, EP14b conservee)
*------------------------------------------------------------------------------
capture program drop formalite_A1_production
program define formalite_A1_production
    * Univers : personnes de 15 ans et plus (PAT) en emploi (pop_emp_dich), emploi principal
    local U "PAT == 1 & pop_emp_dich == 1"
    capture drop A1_secteur A1_emploi

    *==========================================================================
    * SECTEUR (formalite de l'unite de production)
    * Codage : 1 = secteur formel, 2 = secteur informel, 3 = menages
    *==========================================================================
    * Par defaut, toute personne en emploi dont le statut (EP3) et le type d'unite (EP11)
    * sont renseignes est classee dans le secteur informel ; les lignes suivantes la
    * reclassent en formel (ou en menage) si l'une des conditions est remplie.
    gen byte A1_secteur = 2 if `U' & !missing(ep3) & !missing(ep11)

    * 1) Salaries (CISE 4)
    * Salarie employe par un menage (personnel de maison, EP11 = 8) -> secteur des menages
    replace A1_secteur = 3 if `U' & CISE_18_new == 4 & ep11 == 8
    * Salarie de l'administration publique (1), d'une entreprise publique ou parapublique (2)
    * ou d'une organisation internationale / ambassade (5) -> unite formelle d'office
    replace A1_secteur = 1 if `U' & CISE_18_new == 4 & inlist(ep11,1,2,5)
    * Salarie d'une unite privee non agricole (3), agricole (4), entreprise associative (6)
    * ou organisation associative (7) : unite formelle si elle est erigee en societe / a une
    * existence legale (EP14b), est inscrite au registre du commerce (EP20) ou a une
    * declaration fiscale d'existence / numero de contribuable (EP22)
    replace A1_secteur = 1 if `U' & CISE_18_new == 4 & inlist(ep11,3,4,6,7) & (ep14b == 1 | ep20 == 1 | ep22 == 1)
    * ... ou si elle tient une comptabilite formelle OHADA (EP24_1) ou harmonisee (EP24_2)
    replace A1_secteur = 1 if `U' & CISE_18_new == 4 & inlist(ep11,3,4,6,7) & (ep24_1 == 1 | ep24_2 == 1)
    * ... ou si le salarie est declare a la CNPS / CGRAE (EP37) ou beneficie de conges annuels
    * payes (EP38) ou de conges maladie payes (EP39) : l'unite qui le declare est formelle
    replace A1_secteur = 1 if `U' & CISE_18_new == 4 & inlist(ep11,3,4,6,7) & (ep37 == 1 | ep38 == 1 | ep39 == 1)

    * 2) Independants : employeurs (CISE 1) et travailleurs a leur compte (CISE 2)
    * Unite formelle si societe / existence legale (EP14b), registre du commerce (EP20)
    * ou DFE / numero de contribuable (EP22), quel que soit le type d'unite (EP11)
    replace A1_secteur = 1 if `U' & inlist(CISE_18_new,1,2) & (ep14b == 1 | ep20 == 1 | ep22 == 1)
    * ... ou comptabilite formelle OHADA (EP24_1) ou harmonisee (EP24_2)
    replace A1_secteur = 1 if `U' & inlist(CISE_18_new,1,2) & (ep24_1 == 1 | ep24_2 == 1)
    * Les independants restants sont les chefs d'UPI (A1_secteur == 2)

    * 3) Non-salaries dependants (CISE 3)
    * Dependant qui se declare a son compte (EP3 = 3) : unite formelle si EP14b, EP20 ou EP22
    replace A1_secteur = 1 if `U' & CISE_18_new == 3 & ep3 == 3 & (ep14b == 1 | ep20 == 1 | ep22 == 1)
    * ... ou comptabilite formelle (EP24_1 ou EP24_2)
    replace A1_secteur = 1 if `U' & CISE_18_new == 3 & ep3 == 3 & (ep24_1 == 1 | ep24_2 == 1)
    * Dependant qui se declare salarie (EP3 = 1) : unite formelle si EP14b, EP20 ou EP22
    * (pas de test de la comptabilite pour ce groupe)
    replace A1_secteur = 1 if `U' & CISE_18_new == 3 & ep3 == 1 & (ep14b == 1 | ep20 == 1 | ep22 == 1)

    * 4) Travailleurs familiaux (CISE 5)
    * Unite familiale formelle si EP14b, EP20 ou EP22
    replace A1_secteur = 1 if `U' & CISE_18_new == 5 & (ep14b == 1 | ep20 == 1 | ep22 == 1)
    * ... ou comptabilite formelle (EP24_1 ou EP24_2)
    replace A1_secteur = 1 if `U' & CISE_18_new == 5 & (ep24_1 == 1 | ep24_2 == 1)

    label define A1_secteur 1 "Secteur formel" 2 "Secteur informel" 3 "Menages", replace
    label values A1_secteur A1_secteur

    *==========================================================================
    * EMPLOI (formalite de l'emploi occupe)
    * Codage : 1 = emploi formel, 2 = emploi informel
    *==========================================================================
    * Par defaut, l'emploi est informel
    gen byte A1_emploi = 2 if `U' & !missing(ep3) & !missing(ep11)
    * Salaries : emploi formel s'ils sont declares a la CNPS / CGRAE (EP37) ou beneficient
    * de conges annuels payes (EP38) ou de conges maladie payes (EP39), quel que soit le secteur
    replace A1_emploi = 1 if `U' & CISE_18_new == 4 & (ep37 == 1 | ep38 == 1 | ep39 == 1)
    * Employeurs et travailleurs a leur compte : l'emploi suit la formalite de leur unite
    replace A1_emploi = 1 if `U' & inlist(CISE_18_new,1,2) & A1_secteur == 1
    * Non-salaries dependants : emploi formel si l'unite est formelle ET s'ils sont declares
    * a la CNPS / CGRAE (EP37) ou beneficient de conges payes (EP38, EP39)
    replace A1_emploi = 1 if `U' & CISE_18_new == 3 & A1_secteur == 1 & (ep37 == 1 | ep38 == 1 | ep39 == 1)
    * Travailleurs familiaux : emploi formel des que l'unite familiale est formelle
    replace A1_emploi = 1 if `U' & CISE_18_new == 5 & A1_secteur == 1

    label define A1_emploi 1 "Emploi formel" 2 "Emploi informel", replace
    label values A1_emploi A1_emploi
end

*------------------------------------------------------------------------------
* 2. Base de sondage : chefs d'UPI du T1 2026 (emploi principal)
*------------------------------------------------------------------------------
use "`base_men'", clear
keep if PAT == 1 & pop_emp_dich == 1
formalite_A1_production

gen byte chef_upi = inlist(CISE_18_new,1,2) & A1_secteur == 2
keep if chef_upi
isid interview_key membres_id

gen byte agri = (branche1 == 1)
quietly count if missing(branche1)
if r(N) > 0 di as error "Attention : " r(N) " chefs d'UPI sans branche, comptes comme non agricoles."
label define agri 0 "Non agricole" 1 "Agricole", replace
label values agri agri

assert !missing(pmencor_ind) & pmencor_ind > 0

* Activite : code CIAP corrige de l'emploi principal (9 caracteres).
* Niveaux : section (1) / division (3) / groupe (5) / classe (7) / produit (9).
gen str9 ciap = strtrim(codeciapactivit_)
assert substr(ciap,1,1) == "A" if agri            // agricole = section A de la CIAP
gen str5 ciap_groupe = substr(ciap,1,5)
gen str7 ciap_classe = substr(ciap,1,7)
label var ciap        "Code CIAP corrige de l'activite principale"
label var ciap_groupe "Groupe CIAP (5 caracteres)"
label var ciap_classe "Classe CIAP (7 caracteres)"

di as result _n "Base de sondage T1 2026 :"
tab agri

*------------------------------------------------------------------------------
* 3. Tirage systematique des UPI agricoles
*------------------------------------------------------------------------------
quietly count if agri
local N_agri = r(N)
assert `N_agri' >= `n_agri'
local pas = `N_agri' / `n_agri'

set seed `graine'
local depart = runiform() * `pas'
if `depart' == 0 local depart = `pas'      // garantit exactement n_agri tirages

* tri : stratification implicite par region, classe CIAP (7 caracteres, qui contient le groupe), milieu, grappe ;
* ordre stable a l'interieur de la grappe
sort agri hh2 ciap_classe milieu hh7 interview_key membres_id
by agri: gen long rang_tri = _n

gen byte tire = 1 if !agri
replace tire = (floor((rang_tri - `depart') / `pas') > floor((rang_tri - 1 - `depart') / `pas')) if agri
quietly count if agri & tire
assert r(N) == `n_agri'

gen double f_tirage = cond(agri, `n_agri' / `N_agri', 1)
gen double poids_base = pmencor_ind / f_tirage
label var tire       "UPI retenue pour la collecte"
label var f_tirage   "Taux de sondage de la seconde phase"
label var poids_base "Poids de base de l'UPI (poids ENE-M / taux de sondage)"

* Controles : le tirage conserve les totaux ponderes (a l'alea pres)
di as result _n "Totaux ponderes : base de sondage vs UPI tirees (poids de base)"
tabstat pmencor_ind, by(agri) stat(sum n) format(%14.0fc)
tabstat poids_base if tire, by(agri) stat(sum n) format(%14.0fc)
di as result _n "Repartition par region : base vs tirees (UPI agricoles)"
tab hh2 tire if agri
di as result _n "Repartition par groupe et par classe CIAP : base vs tirees (UPI agricoles)"
tab ciap_groupe tire if agri
tab ciap_classe tire if agri

save "`sortie'/Base_UPI_cadre.dta", replace

*------------------------------------------------------------------------------
* 4. Liste des UPI retenues
*------------------------------------------------------------------------------
keep if tire == 1
gen long id_upi = _n
label var id_upi "Identifiant UPI (ENE-UPI 2026)"
* Cles de liaison avec l'ENE-M : interview_key + membres_id (passage du T1 2026, = interview__key /
* membres__id des bases brutes) ; v1interviewkey + membre_id_v1 (premiere interrogation du menage).
label var interview_key  "Cle du menage, passage T1 2026 (interview__key)"
label var membres_id     "Rang de la personne dans le menage (membres__id)"
label var interview_id   "Identifiant long de l'entretien T1 2026 (interview__id)"
label var v1interviewkey "Cle du menage a la premiere interrogation"
label var membre_id_v1   "Rang de la personne a la premiere interrogation"

* Contacts (obligatoires) : chaque UPI doit retrouver son menage dans la base brute
merge m:1 interview_key using `contacts', keep(master match)
assert _merge == 3
drop _merge
merge 1:1 interview_key membres_id using `adresses', keep(master match)
assert _merge == 3
drop _merge

di as result _n "Couverture des contacts parmi les UPI retenues :"
count if tel_cm_1 == "" & tel_cm_2 == "" & tel_repondant == ""
di as text "  UPI sans aucun telephone : " r(N)
count if missing(gps_lat)
di as text "  UPI sans GPS du menage   : " r(N)

order id_upi interview_key membres_id interview_id v1interviewkey membre_id_v1 rang hh1 hh2 hh3 hh4 milieu hh7 segment hh8a hh9 m0 ///
      nom_chef_menage tel_cm_1 tel_cm_2 tel_repondant gps_lat gps_long adresse_lieu_travail ///
      ep2a ep2b ep2d ep2f ep2f_loc ciap ciap_groupe branche1 agri CISE_18_new ep3 pmencor_ind f_tirage poids_base
save "`sortie'/Base_UPI_tiree.dta", replace

export excel id_upi interview_key membres_id interview_id v1interviewkey membre_id_v1 rang hh1 hh2 hh3 hh4 milieu hh7 segment hh8a hh9 m0 ///
      nom_chef_menage tel_cm_1 tel_cm_2 tel_repondant gps_lat gps_long adresse_lieu_travail ///
      ep2a ep2b ep2d ep2f ep2f_loc ciap agri CISE_18_new ///
      using "`sortie'/UPI_tirees.xlsx", sheet("UPI_tirees") sheetreplace firstrow(varlabels)

di as result _n "UPI retenues :"
tab agri
