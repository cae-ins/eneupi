
*********PREMIER CONTROLE : L'UNITE ENQUETEE EST-ELLE BIEN INFORMELLE ?

*=============================================
* Regle de formalite du 05/11/2026 (programme formalite_A1_production de l'ENE-M),
* dont on ne retient que la formalite du SECTEUR, c'est-a-dire de l'unite de production.
*
* Les chefs d'UPI sont des independants : employeurs (CISE 1) ou travailleurs a leur
* compte (CISE 2). Pour eux, la regle de l'ENE-M classe l'unite dans le secteur formel si
*     EP14b == 1  societe / existence legale
*  ou EP20  == 1  registre du commerce
*  ou EP22  == 1  declaration fiscale d'existence / numero de contribuable
*  ou EP24_1 == 1 comptabilite formelle OHADA
*  ou EP24_2 == 1 comptabilite harmonisee
* Sinon l'unite est informelle.
*
* Correspondance avec le questionnaire UPI (section A), libelles identiques a ceux de l'ENE-M :
*     EP14b  -> A4a0_1   erigee en societe ou existence legale
*     EP20   -> A4a0_3   immatriculee au registre de commerce (RCCM)
*     EP22   -> A4a0_4   declaration fiscale d'existence (DFE) ou numero de la DGI
*     EP24_1 -> A4a0_7 == 1   comptabilite formelle (OHADA)
*     EP24_2 -> A4a0_7 == 2   comptabilite harmonisee
*
* Non retenus, comme dans la regle de l'ENE-M pour les independants :
*     A4a0_5 (numero de compte contribuable, = EP21) et A4a0_6 (CNPS).
*
* Source de la regle : metier_valide (code du 05/11/2026). Le sort des unites formelles
* (retour terrain, exclusion du champ) reste a decider : rien n'est supprime ici.
*=============================================

capture program drop formalite_upi_secteur
program define formalite_upi_secteur
    * Univers : UPI dont le questionnaire a ete administre (permission == 1)
    local U "permission == 1"

    * Systeme comptable : A4a0_7 est a choix unique dans la version 1 du questionnaire (une colonne)
    * et a choix multiple a partir de la version 2 (colonnes A4a0_7__1, A4a0_7__2..., comme EP24).
    tempvar compta_formelle compta_nsp
    gen byte `compta_formelle' = 0
    gen byte `compta_nsp' = 0
    capture confirm variable A4a0_7
    if !_rc {
        replace `compta_formelle' = 1 if inlist(A4a0_7, 1, 2)
        replace `compta_nsp' = 1 if A4a0_7 == 9998
    }
    capture confirm variable A4a0_7__1
    if !_rc {
        replace `compta_formelle' = 1 if A4a0_7__1 == 1 | A4a0_7__2 == 1
        replace `compta_nsp' = 1 if A4a0_7__9998 == 1
    }
    capture drop UPI_secteur UPI_formel_societe UPI_formel_rccm UPI_formel_dfe UPI_formel_compta UPI_formalite_nsp

    *==========================================================================
    * SECTEUR (formalite de l'unite de production)
    * Codage : 1 = secteur formel, 2 = secteur informel
    *==========================================================================
    * Par defaut, toute UPI enquetee est classee dans le secteur informel ; les lignes
    * suivantes la reclassent en formel si l'une des conditions est remplie.
    gen byte UPI_secteur = 2 if `U'

    * Unite formelle si societe / existence legale (A4a0_1), registre du commerce (A4a0_3)
    * ou DFE / numero de la DGI (A4a0_4)
    replace UPI_secteur = 1 if `U' & (A4a0_1 == 1 | A4a0_3 == 1 | A4a0_4 == 1)
    * ... ou comptabilite formelle OHADA (modalite 1 de A4a0_7) ou harmonisee (modalite 2)
    replace UPI_secteur = 1 if `U' & `compta_formelle' == 1

    label define UPI_secteur 1 "Secteur formel" 2 "Secteur informel", replace
    label values UPI_secteur UPI_secteur
    label variable UPI_secteur "Formalite de l'unite (regle du 05/11/2026, secteur seul)"

    * Critere(s) qui rendent l'unite formelle
    gen byte UPI_formel_societe = (A4a0_1 == 1) if `U'
    gen byte UPI_formel_rccm    = (A4a0_3 == 1) if `U'
    gen byte UPI_formel_dfe     = (A4a0_4 == 1) if `U'
    gen byte UPI_formel_compta  = (`compta_formelle' == 1) if `U'
    label variable UPI_formel_societe "Formelle : societe ou existence legale (A4a0_1)"
    label variable UPI_formel_rccm    "Formelle : registre du commerce (A4a0_3)"
    label variable UPI_formel_dfe     "Formelle : DFE ou numero DGI (A4a0_4)"
    label variable UPI_formel_compta  "Formelle : comptabilite OHADA ou harmonisee (A4a0_7)"

    * Classement fragile : unite classee informelle avec au moins un critere en « Ne sait pas »
    gen byte UPI_formalite_nsp = (UPI_secteur == 2 & (A4a0_1 == 9998 | A4a0_3 == 9998 | A4a0_4 == 9998 | `compta_nsp' == 1)) if `U'
    label variable UPI_formalite_nsp "Informelle avec un critere de formalite en Ne sait pas"
end

capture mkdir "$document/formalite"

use "$brute_upi_work", clear
formalite_upi_secteur

tabulate UPI_secteur, missing
capture noisily tabulate A4a0_7 UPI_secteur, missing

* Reponses du meme chef d'UPI a l'ENE-M (base de tirage), pour comparer.
* cle_UPI est la cle du MENAGE : le rapprochement individuel est fait par
* 00-rattachement_liste_tiree.do ; on donne ici le nombre d'UPI tirees du menage.
capture confirm file "$tirage_upi"
if !_rc {
    preserve
        use interview_key A1_secteur using "$tirage_upi", clear
        rename interview_key cle_UPI
        collapse (count) n_upi_tirees_menage = A1_secteur (min) A1_secteur_enem = A1_secteur, by(cle_UPI)
        tempfile enem
        save `enem'
    restore
    merge m:1 cle_UPI using `enem', keep(master match) nogenerate
    label variable A1_secteur_enem "A1_secteur a l'ENE-M (1 formel, 2 informel) pour le menage"
}
else {
    gen n_upi_tirees_menage = .
    gen A1_secteur_enem = .
}

cap drop commentaire
gen commentaire = ""
local contexte interview__key cle_UPI R2b R2a K1 interview__status nom_upi A1 A8b
local criteres A4a0_1 A4a0_3 A4a0_4 A4a0_7 A4a0_7_AUT A4a0_5 A4a0_6 A10 A1_secteur_enem
capture confirm variable A4a0_7__1
if !_rc local criteres `criteres' A4a0_7__1 A4a0_7__2 A4a0_7__9998

* Unites formelles selon la regle : hors du champ de l'enquete, a retourner au terrain
local anomalie UPI_secteur == 1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "Unite formelle selon la regle du 05/11/2026 :" if `anomalie'
    replace commentaire = commentaire + " societe ou existence legale ;" if `anomalie' & UPI_formel_societe == 1
    replace commentaire = commentaire + " registre du commerce ;" if `anomalie' & UPI_formel_rccm == 1
    replace commentaire = commentaire + " DFE ou numero DGI ;" if `anomalie' & UPI_formel_dfe == 1
    replace commentaire = commentaire + " comptabilite OHADA ou harmonisee ;" if `anomalie' & UPI_formel_compta == 1
    replace commentaire = commentaire + " informelle a l'ENE-M : a confirmer aupres du chef d'UPI" if `anomalie' & A1_secteur_enem == 2
    export excel `contexte' `criteres' UPI_secteur commentaire using "$document/formalite/UPI_formelles.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout FORM UPI_secteur 4 metier_valide `n'

* Classement informel fragile : un critere en « Ne sait pas »
local anomalie UPI_formalite_nsp == 1
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "Classee informelle mais au moins un critere de formalite est en Ne sait pas" if `anomalie'
    export excel `contexte' `criteres' UPI_secteur commentaire using "$document/formalite/UPI_formalite_ne_sait_pas.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout FORM UPI_formalite_nsp 4 metier_propose `n'

* Indices contraires non retenus par la regle : numero de compte contribuable (A4a0_5),
* CNPS (A4a0_6), regime d'imposition normal ou simplifie (A10). A examiner, sans reclasser.
local anomalie UPI_secteur == 2 & (A4a0_5 == 1 | A4a0_6 == 1 | inlist(A10, 1, 2))
count if `anomalie'
local n = r(N)
if r(N)>0 {
    replace commentaire = "Informelle selon la regle, mais compte contribuable, CNPS ou regime d'imposition normal/simplifie declare" if `anomalie'
    export excel `contexte' `criteres' UPI_secteur commentaire using "$document/formalite/UPI_informelles_indices_contraires.xlsx" if `anomalie', firstrow(variables) replace
    replace commentaire = ""
}
bilan_ajout FORM indices_contraires 4 metier_propose `n'

* Variables derivees (une ligne par entretien), completees par les do-files suivants
keep interview__key UPI_secteur UPI_formel_societe UPI_formel_rccm UPI_formel_dfe UPI_formel_compta UPI_formalite_nsp
isid interview__key
save "$datain_standard/UPI_derivees.dta", replace
