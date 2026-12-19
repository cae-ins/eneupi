************TRAITEMENT DES « AUTRE A PRECISER »********************
* Genere par tools/generer_sections.py : ne pas modifier a la main.
* Etape 1 : un classeur par champ « Autre a preciser » non vide, avec la question fermee de rattachement.
* Etape 2 : integration des recodages rendus par les agents de codification, si le fichier existe :
*           $codification/autres/<variable>_recode.xlsx, colonnes interview__key et code_valide
*           (fichier principal seulement ; les rosters sont exportes mais recodes a la main).
* Aucun code n'est invente : sans fichier rendu, la reponse reste « Autre ».

capture mkdir "$document/autres"
capture mkdir "$codification"
capture mkdir "$codification/autres"

///////////////////////// FICHIER PRINCIPAL /////////////////////////
use "$brute_upi_work", clear

foreach var of varlist UPI_3_AUT R7a_AUT A2a_AUT A2b1_AUT A2b2_AUT A4a0_2_AUT A4a0_7_AUT A4b_AUT A7_AUT A9a_AUT B14X C1B1X C1C1x C1DC1_AUT C1E1_AUT C3a_AUT D1A1x D1B1x D1E1x E1b_AUT E1c_Aut E2a_AUT G1a_AUT G1b_AUT G2_AUT G3b_AUT G4_AUT G6_AUT H2c_AUT H3a_AUT H4_AUT H5b_AUT H6b_AUT H6c_AUT H7b_AUT H8c_AUT H8d_AUT H8g_AUT H11a_AUT I3_AUT I5_AUT I6c_AUT I6d_AUT J2_AUT J3_AUT K1_AUT {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* UPI_3_AUT : precision de UPI_3
count if UPI_3_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 UPI_3__* UPI_3_AUT using "$document/autres/UPI_3_AUT_Aut.xlsx" if UPI_3_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT UPI_3_AUT 0 donnees `n'

* R7a_AUT : precision de R7a
count if R7a_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 R7a R7a_AUT using "$document/autres/R7a_AUT_Aut.xlsx" if R7a_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT R7a_AUT 0 donnees `n'
capture confirm file "$codification/autres/R7a_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre R7a_AUT R7a
}

* A2a_AUT : precision de A2a
count if A2a_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 A2a A2a_AUT using "$document/autres/A2a_AUT_Aut.xlsx" if A2a_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT A2a_AUT 0 donnees `n'
capture confirm file "$codification/autres/A2a_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre A2a_AUT A2a
}

* A2b1_AUT : precision de A2b1
count if A2b1_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 A2b1 A2b1_AUT using "$document/autres/A2b1_AUT_Aut.xlsx" if A2b1_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT A2b1_AUT 0 donnees `n'
capture confirm file "$codification/autres/A2b1_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre A2b1_AUT A2b1
}

* A2b2_AUT : precision de A2b2
count if A2b2_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 A2b2 A2b2_AUT using "$document/autres/A2b2_AUT_Aut.xlsx" if A2b2_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT A2b2_AUT 0 donnees `n'
capture confirm file "$codification/autres/A2b2_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre A2b2_AUT A2b2
}

* A4a0_2_AUT : precision de A4a0_2
count if A4a0_2_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 A4a0_2 A4a0_2_AUT using "$document/autres/A4a0_2_AUT_Aut.xlsx" if A4a0_2_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT A4a0_2_AUT 0 donnees `n'
capture confirm file "$codification/autres/A4a0_2_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre A4a0_2_AUT A4a0_2
}

* A4a0_7_AUT : precision de A4a0_7
count if A4a0_7_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 A4a0_7__* A4a0_7_AUT using "$document/autres/A4a0_7_AUT_Aut.xlsx" if A4a0_7_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT A4a0_7_AUT 0 donnees `n'

* A4b_AUT : precision de A4b
count if A4b_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 A4b A4b_AUT using "$document/autres/A4b_AUT_Aut.xlsx" if A4b_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT A4b_AUT 0 donnees `n'
capture confirm file "$codification/autres/A4b_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre A4b_AUT A4b
}

* A7_AUT : precision de A7
count if A7_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 A7 A7_AUT using "$document/autres/A7_AUT_Aut.xlsx" if A7_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT A7_AUT 0 donnees `n'
capture confirm file "$codification/autres/A7_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre A7_AUT A7
}

* A9a_AUT : precision de A9a
count if A9a_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 A9a A9a_AUT using "$document/autres/A9a_AUT_Aut.xlsx" if A9a_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT A9a_AUT 0 donnees `n'
capture confirm file "$codification/autres/A9a_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre A9a_AUT A9a
}

* B14X : precision de B14
count if B14X != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 B14__* B14X using "$document/autres/B14X_Aut.xlsx" if B14X != "", firstrow(variables) replace
}
bilan_ajout AUT B14X 0 donnees `n'

* C1B1X : precision de C1B1
count if C1B1X != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 C1B1__* C1B1X using "$document/autres/C1B1X_Aut.xlsx" if C1B1X != "", firstrow(variables) replace
}
bilan_ajout AUT C1B1X 0 donnees `n'

* C1C1x : precision de C1C1
count if C1C1x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 C1C1__* C1C1x using "$document/autres/C1C1x_Aut.xlsx" if C1C1x != "", firstrow(variables) replace
}
bilan_ajout AUT C1C1x 0 donnees `n'

* C1DC1_AUT : precision de C1DC1
count if C1DC1_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 C1DC1__* C1DC1_AUT using "$document/autres/C1DC1_AUT_Aut.xlsx" if C1DC1_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT C1DC1_AUT 0 donnees `n'

* C1E1_AUT : precision de C1E1
count if C1E1_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 C1E1__* C1E1_AUT using "$document/autres/C1E1_AUT_Aut.xlsx" if C1E1_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT C1E1_AUT 0 donnees `n'

* C3a_AUT : precision de C3a
count if C3a_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 C3a__* C3a_AUT using "$document/autres/C3a_AUT_Aut.xlsx" if C3a_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT C3a_AUT 0 donnees `n'

* D1A1x : precision de D1A1
count if D1A1x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 D1A1__* D1A1x using "$document/autres/D1A1x_Aut.xlsx" if D1A1x != "", firstrow(variables) replace
}
bilan_ajout AUT D1A1x 0 donnees `n'

* D1B1x : precision de D1B1
count if D1B1x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 D1B1__* D1B1x using "$document/autres/D1B1x_Aut.xlsx" if D1B1x != "", firstrow(variables) replace
}
bilan_ajout AUT D1B1x 0 donnees `n'

* D1E1x : precision de D1E1
count if D1E1x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 D1E1__* D1E1x using "$document/autres/D1E1x_Aut.xlsx" if D1E1x != "", firstrow(variables) replace
}
bilan_ajout AUT D1E1x 0 donnees `n'

* E1b_AUT : precision de E1b
count if E1b_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 E1b E1b_AUT using "$document/autres/E1b_AUT_Aut.xlsx" if E1b_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT E1b_AUT 0 donnees `n'
capture confirm file "$codification/autres/E1b_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre E1b_AUT E1b
}

* E1c_Aut : precision de E1c
count if E1c_Aut != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 E1c E1c_Aut using "$document/autres/E1c_Aut_Aut.xlsx" if E1c_Aut != "", firstrow(variables) replace
}
bilan_ajout AUT E1c_Aut 0 donnees `n'
capture confirm file "$codification/autres/E1c_Aut_recode.xlsx"
if !_rc {
    integrer_recodage_autre E1c_Aut E1c
}

* E2a_AUT : precision de E2a
count if E2a_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 E2a__* E2a_AUT using "$document/autres/E2a_AUT_Aut.xlsx" if E2a_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT E2a_AUT 0 donnees `n'

* G1a_AUT : precision de G1a
count if G1a_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 G1a__* G1a_AUT using "$document/autres/G1a_AUT_Aut.xlsx" if G1a_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT G1a_AUT 0 donnees `n'

* G1b_AUT : precision de G1b
count if G1b_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 G1b G1b_AUT using "$document/autres/G1b_AUT_Aut.xlsx" if G1b_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT G1b_AUT 0 donnees `n'
capture confirm file "$codification/autres/G1b_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre G1b_AUT G1b
}

* G2_AUT : precision de G2
count if G2_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 G2__* G2_AUT using "$document/autres/G2_AUT_Aut.xlsx" if G2_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT G2_AUT 0 donnees `n'

* G3b_AUT : precision de G3b
count if G3b_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 G3b__* G3b_AUT using "$document/autres/G3b_AUT_Aut.xlsx" if G3b_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT G3b_AUT 0 donnees `n'

* G4_AUT : precision de G4
count if G4_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 G4__* G4_AUT using "$document/autres/G4_AUT_Aut.xlsx" if G4_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT G4_AUT 0 donnees `n'

* G6_AUT : precision de G6
count if G6_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 G6 G6_AUT using "$document/autres/G6_AUT_Aut.xlsx" if G6_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT G6_AUT 0 donnees `n'
capture confirm file "$codification/autres/G6_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre G6_AUT G6
}

* H2c_AUT : precision de H2c
count if H2c_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 H2c H2c_AUT using "$document/autres/H2c_AUT_Aut.xlsx" if H2c_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT H2c_AUT 0 donnees `n'
capture confirm file "$codification/autres/H2c_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre H2c_AUT H2c
}

* H3a_AUT : precision de H3a
count if H3a_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 H3a H3a_AUT using "$document/autres/H3a_AUT_Aut.xlsx" if H3a_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT H3a_AUT 0 donnees `n'
capture confirm file "$codification/autres/H3a_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre H3a_AUT H3a
}

* H4_AUT : precision de H4
count if H4_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 H4 H4_AUT using "$document/autres/H4_AUT_Aut.xlsx" if H4_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT H4_AUT 0 donnees `n'
capture confirm file "$codification/autres/H4_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre H4_AUT H4
}

* H5b_AUT : precision de H5b
count if H5b_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 H5b__* H5b_AUT using "$document/autres/H5b_AUT_Aut.xlsx" if H5b_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT H5b_AUT 0 donnees `n'

* H6b_AUT : precision de H6b
count if H6b_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 H6b__* H6b_AUT using "$document/autres/H6b_AUT_Aut.xlsx" if H6b_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT H6b_AUT 0 donnees `n'

* H6c_AUT : precision de H6c
count if H6c_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 H6c__* H6c_AUT using "$document/autres/H6c_AUT_Aut.xlsx" if H6c_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT H6c_AUT 0 donnees `n'

* H7b_AUT : precision de H7b
count if H7b_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 H7b H7b_AUT using "$document/autres/H7b_AUT_Aut.xlsx" if H7b_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT H7b_AUT 0 donnees `n'
capture confirm file "$codification/autres/H7b_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre H7b_AUT H7b
}

* H8c_AUT : precision de H8c
count if H8c_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 H8c H8c_AUT using "$document/autres/H8c_AUT_Aut.xlsx" if H8c_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT H8c_AUT 0 donnees `n'
capture confirm file "$codification/autres/H8c_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre H8c_AUT H8c
}

* H8d_AUT : precision de H8d
count if H8d_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 H8d H8d_AUT using "$document/autres/H8d_AUT_Aut.xlsx" if H8d_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT H8d_AUT 0 donnees `n'
capture confirm file "$codification/autres/H8d_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre H8d_AUT H8d
}

* H8g_AUT : precision de H8g
count if H8g_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 H8g H8g_AUT using "$document/autres/H8g_AUT_Aut.xlsx" if H8g_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT H8g_AUT 0 donnees `n'
capture confirm file "$codification/autres/H8g_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre H8g_AUT H8g
}

* H11a_AUT : precision de H11a
count if H11a_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 H11a__* H11a_AUT using "$document/autres/H11a_AUT_Aut.xlsx" if H11a_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT H11a_AUT 0 donnees `n'

* I3_AUT : precision de I3
count if I3_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 I3 I3_AUT using "$document/autres/I3_AUT_Aut.xlsx" if I3_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT I3_AUT 0 donnees `n'
capture confirm file "$codification/autres/I3_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre I3_AUT I3
}

* I5_AUT : precision de I5
count if I5_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 I5__* I5_AUT using "$document/autres/I5_AUT_Aut.xlsx" if I5_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT I5_AUT 0 donnees `n'

* I6c_AUT : precision de I6c
count if I6c_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 I6c I6c_AUT using "$document/autres/I6c_AUT_Aut.xlsx" if I6c_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT I6c_AUT 0 donnees `n'
capture confirm file "$codification/autres/I6c_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre I6c_AUT I6c
}

* I6d_AUT : precision de I6d
count if I6d_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 I6d__* I6d_AUT using "$document/autres/I6d_AUT_Aut.xlsx" if I6d_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT I6d_AUT 0 donnees `n'

* J2_AUT : precision de J2
count if J2_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 J2 J2_AUT using "$document/autres/J2_AUT_Aut.xlsx" if J2_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT J2_AUT 0 donnees `n'
capture confirm file "$codification/autres/J2_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre J2_AUT J2
}

* J3_AUT : precision de J3
count if J3_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 J3 J3_AUT using "$document/autres/J3_AUT_Aut.xlsx" if J3_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT J3_AUT 0 donnees `n'
capture confirm file "$codification/autres/J3_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre J3_AUT J3
}

* K1_AUT : precision de K1
count if K1_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key cle_UPI R2b R2a A1 K1 K1_AUT using "$document/autres/K1_AUT_Aut.xlsx" if K1_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT K1_AUT 0 donnees `n'
capture confirm file "$codification/autres/K1_AUT_recode.xlsx"
if !_rc {
    integrer_recodage_autre K1_AUT K1
}

save_brute_upi_safe

///////////////////////// ROSTER liste_parcelle /////////////////////////
use "$datain_brute/liste_parcelle.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist C1A4x C1A5x C1A6x {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* C1A4x : precision de C1A4
count if C1A4x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key liste_parcelle__id C1A2 cle_UPI R2b R2a A1 C1A4 C1A4x using "$document/autres/C1A4x_Aut.xlsx" if C1A4x != "", firstrow(variables) replace
}
bilan_ajout AUT C1A4x 0 donnees `n'

* C1A5x : precision de C1A5
count if C1A5x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key liste_parcelle__id C1A2 cle_UPI R2b R2a A1 C1A5 C1A5x using "$document/autres/C1A5x_Aut.xlsx" if C1A5x != "", firstrow(variables) replace
}
bilan_ajout AUT C1A5x 0 donnees `n'

* C1A6x : precision de C1A6
count if C1A6x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key liste_parcelle__id C1A2 cle_UPI R2b R2a A1 C1A6 C1A6x using "$document/autres/C1A6x_Aut.xlsx" if C1A6x != "", firstrow(variables) replace
}
bilan_ajout AUT C1A6x 0 donnees `n'

///////////////////////// ROSTER Prod_agricole /////////////////////////
use "$datain_brute/Prod_agricole.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist C1A12x C1A14x C1A15x C1A16x C1A17x C1A18x C1A20_Aut_unite {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* C1A12x : precision de C1A12_unite
count if C1A12x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key liste_parcelle__id Prod_agricole__id C1A7 cle_UPI R2b R2a A1 C1A12_unite C1A12x using "$document/autres/C1A12x_Aut.xlsx" if C1A12x != "", firstrow(variables) replace
}
bilan_ajout AUT C1A12x 0 donnees `n'

* C1A14x : precision de C1A14_unite
count if C1A14x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key liste_parcelle__id Prod_agricole__id C1A7 cle_UPI R2b R2a A1 C1A14_unite C1A14x using "$document/autres/C1A14x_Aut.xlsx" if C1A14x != "", firstrow(variables) replace
}
bilan_ajout AUT C1A14x 0 donnees `n'

* C1A15x : precision de C1A15_unite
count if C1A15x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key liste_parcelle__id Prod_agricole__id C1A7 cle_UPI R2b R2a A1 C1A15_unite C1A15x using "$document/autres/C1A15x_Aut.xlsx" if C1A15x != "", firstrow(variables) replace
}
bilan_ajout AUT C1A15x 0 donnees `n'

* C1A16x : precision de C1A16_unite
count if C1A16x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key liste_parcelle__id Prod_agricole__id C1A7 cle_UPI R2b R2a A1 C1A16_unite C1A16x using "$document/autres/C1A16x_Aut.xlsx" if C1A16x != "", firstrow(variables) replace
}
bilan_ajout AUT C1A16x 0 donnees `n'

* C1A17x : precision de C1A17_unite
count if C1A17x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key liste_parcelle__id Prod_agricole__id C1A7 cle_UPI R2b R2a A1 C1A17_unite C1A17x using "$document/autres/C1A17x_Aut.xlsx" if C1A17x != "", firstrow(variables) replace
}
bilan_ajout AUT C1A17x 0 donnees `n'

* C1A18x : precision de C1A18_unite
count if C1A18x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key liste_parcelle__id Prod_agricole__id C1A7 cle_UPI R2b R2a A1 C1A18_unite C1A18x using "$document/autres/C1A18x_Aut.xlsx" if C1A18x != "", firstrow(variables) replace
}
bilan_ajout AUT C1A18x 0 donnees `n'

* C1A20_Aut_unite : precision de C1A20_unite
count if C1A20_Aut_unite != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key liste_parcelle__id Prod_agricole__id C1A7 cle_UPI R2b R2a A1 C1A20_unite C1A20_Aut_unite using "$document/autres/C1A20_Aut_unite_Aut.xlsx" if C1A20_Aut_unite != "", firstrow(variables) replace
}
bilan_ajout AUT C1A20_Aut_unite 0 donnees `n'

///////////////////////// ROSTER Prod_elevage /////////////////////////
use "$datain_brute/Prod_elevage.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist C1B16x C1B17x {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* C1B16x : precision de C1B16_unite
count if C1B16x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_elevage__id cle_UPI R2b R2a A1 C1B16_unite C1B16x using "$document/autres/C1B16x_Aut.xlsx" if C1B16x != "", firstrow(variables) replace
}
bilan_ajout AUT C1B16x 0 donnees `n'

* C1B17x : precision de C1B17_unite
count if C1B17x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_elevage__id cle_UPI R2b R2a A1 C1B17_unite C1B17x using "$document/autres/C1B17x_Aut.xlsx" if C1B17x != "", firstrow(variables) replace
}
bilan_ajout AUT C1B17x 0 donnees `n'

///////////////////////// ROSTER Prod_aquaculture /////////////////////////
use "$datain_brute/Prod_aquaculture.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist C1C5x C1C6x C1C7x C1C8x C1C9x C1C10x {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* C1C5x : precision de C1C5_unite
count if C1C5x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_aquaculture__id cle_UPI R2b R2a A1 C1C5_unite C1C5x using "$document/autres/C1C5x_Aut.xlsx" if C1C5x != "", firstrow(variables) replace
}
bilan_ajout AUT C1C5x 0 donnees `n'

* C1C6x : precision de C1C6_unite
count if C1C6x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_aquaculture__id cle_UPI R2b R2a A1 C1C6_unite C1C6x using "$document/autres/C1C6x_Aut.xlsx" if C1C6x != "", firstrow(variables) replace
}
bilan_ajout AUT C1C6x 0 donnees `n'

* C1C7x : precision de C1C7_unite
count if C1C7x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_aquaculture__id cle_UPI R2b R2a A1 C1C7_unite C1C7x using "$document/autres/C1C7x_Aut.xlsx" if C1C7x != "", firstrow(variables) replace
}
bilan_ajout AUT C1C7x 0 donnees `n'

* C1C8x : precision de C1C8_unite
count if C1C8x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_aquaculture__id cle_UPI R2b R2a A1 C1C8_unite C1C8x using "$document/autres/C1C8x_Aut.xlsx" if C1C8x != "", firstrow(variables) replace
}
bilan_ajout AUT C1C8x 0 donnees `n'

* C1C9x : precision de C1C9_unite
count if C1C9x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_aquaculture__id cle_UPI R2b R2a A1 C1C9_unite C1C9x using "$document/autres/C1C9x_Aut.xlsx" if C1C9x != "", firstrow(variables) replace
}
bilan_ajout AUT C1C9x 0 donnees `n'

* C1C10x : precision de C1C10_unite
count if C1C10x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_aquaculture__id cle_UPI R2b R2a A1 C1C10_unite C1C10x using "$document/autres/C1C10x_Aut.xlsx" if C1C10x != "", firstrow(variables) replace
}
bilan_ajout AUT C1C10x 0 donnees `n'

///////////////////////// ROSTER Prod_peche_continentale /////////////////////////
use "$datain_brute/Prod_peche_continentale.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist C1DC4x C1DC5x C1DC6x C1DC8x C1DC9x {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* C1DC4x : precision de C1DC4_unite
count if C1DC4x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_peche_continentale__id cle_UPI R2b R2a A1 C1DC4_unite C1DC4x using "$document/autres/C1DC4x_Aut.xlsx" if C1DC4x != "", firstrow(variables) replace
}
bilan_ajout AUT C1DC4x 0 donnees `n'

* C1DC5x : precision de C1DC5_unite
count if C1DC5x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_peche_continentale__id cle_UPI R2b R2a A1 C1DC5_unite C1DC5x using "$document/autres/C1DC5x_Aut.xlsx" if C1DC5x != "", firstrow(variables) replace
}
bilan_ajout AUT C1DC5x 0 donnees `n'

* C1DC6x : precision de C1DC6_unite
count if C1DC6x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_peche_continentale__id cle_UPI R2b R2a A1 C1DC6_unite C1DC6x using "$document/autres/C1DC6x_Aut.xlsx" if C1DC6x != "", firstrow(variables) replace
}
bilan_ajout AUT C1DC6x 0 donnees `n'

* C1DC8x : precision de C1DC8_unite
count if C1DC8x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_peche_continentale__id cle_UPI R2b R2a A1 C1DC8_unite C1DC8x using "$document/autres/C1DC8x_Aut.xlsx" if C1DC8x != "", firstrow(variables) replace
}
bilan_ajout AUT C1DC8x 0 donnees `n'

* C1DC9x : precision de C1DC9_unite
count if C1DC9x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_peche_continentale__id cle_UPI R2b R2a A1 C1DC9_unite C1DC9x using "$document/autres/C1DC9x_Aut.xlsx" if C1DC9x != "", firstrow(variables) replace
}
bilan_ajout AUT C1DC9x 0 donnees `n'

///////////////////////// ROSTER Prod_sylviculture /////////////////////////
use "$datain_brute/Prod_sylviculture.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist C1E4x C1E5x C1E6x {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* C1E4x : precision de C1E4_unite
count if C1E4x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_sylviculture__id cle_UPI R2b R2a A1 C1E4_unite C1E4x using "$document/autres/C1E4x_Aut.xlsx" if C1E4x != "", firstrow(variables) replace
}
bilan_ajout AUT C1E4x 0 donnees `n'

* C1E5x : precision de C1E5_unite
count if C1E5x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_sylviculture__id cle_UPI R2b R2a A1 C1E5_unite C1E5x using "$document/autres/C1E5x_Aut.xlsx" if C1E5x != "", firstrow(variables) replace
}
bilan_ajout AUT C1E5x 0 donnees `n'

* C1E6x : precision de C1E6_unite
count if C1E6x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_sylviculture__id cle_UPI R2b R2a A1 C1E6_unite C1E6x using "$document/autres/C1E6x_Aut.xlsx" if C1E6x != "", firstrow(variables) replace
}
bilan_ajout AUT C1E6x 0 donnees `n'

///////////////////////// ROSTER Prod_industrie /////////////////////////
use "$datain_brute/Prod_industrie.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist C4d_unite_Aut C4g_AUT {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* C4d_unite_Aut : precision de C4d_unite
count if C4d_unite_Aut != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_industrie__id C4a1 cle_UPI R2b R2a A1 C4d_unite C4d_unite_Aut using "$document/autres/C4d_unite_Aut_Aut.xlsx" if C4d_unite_Aut != "", firstrow(variables) replace
}
bilan_ajout AUT C4d_unite_Aut 0 donnees `n'

* C4g_AUT : precision de C4g
count if C4g_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_industrie__id C4a1 cle_UPI R2b R2a A1 C4g__* C4g_AUT using "$document/autres/C4g_AUT_Aut.xlsx" if C4g_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT C4g_AUT 0 donnees `n'

///////////////////////// ROSTER Prod_commerce /////////////////////////
use "$datain_brute/Prod_commerce.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist C5d_unite_Aut C5g_AUT {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* C5d_unite_Aut : precision de C5d_unite
count if C5d_unite_Aut != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_commerce__id C5a cle_UPI R2b R2a A1 C5d_unite C5d_unite_Aut using "$document/autres/C5d_unite_Aut_Aut.xlsx" if C5d_unite_Aut != "", firstrow(variables) replace
}
bilan_ajout AUT C5d_unite_Aut 0 donnees `n'

* C5g_AUT : precision de C5g
count if C5g_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_commerce__id C5a cle_UPI R2b R2a A1 C5g__* C5g_AUT using "$document/autres/C5g_AUT_Aut.xlsx" if C5g_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT C5g_AUT 0 donnees `n'

///////////////////////// ROSTER Prod_services /////////////////////////
use "$datain_brute/Prod_services.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist C6d_unite_Aut C6g_AUT {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* C6d_unite_Aut : precision de C6d_unite
count if C6d_unite_Aut != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_services__id C6a cle_UPI R2b R2a A1 C6d_unite C6d_unite_Aut using "$document/autres/C6d_unite_Aut_Aut.xlsx" if C6d_unite_Aut != "", firstrow(variables) replace
}
bilan_ajout AUT C6d_unite_Aut 0 donnees `n'

* C6g_AUT : precision de C6g
count if C6g_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Prod_services__id C6a cle_UPI R2b R2a A1 C6g__* C6g_AUT using "$document/autres/C6g_AUT_Aut.xlsx" if C6g_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT C6g_AUT 0 donnees `n'

///////////////////////// ROSTER Intrant_agricole /////////////////////////
use "$datain_brute/Intrant_agricole.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist D1A2x D1A6x D1A8x {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* D1A2x : precision de D1A2_unite
count if D1A2x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Intrant_agricole__id cle_UPI R2b R2a A1 D1A2_unite D1A2x using "$document/autres/D1A2x_Aut.xlsx" if D1A2x != "", firstrow(variables) replace
}
bilan_ajout AUT D1A2x 0 donnees `n'

* D1A6x : precision de D1A6_unite
count if D1A6x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Intrant_agricole__id cle_UPI R2b R2a A1 D1A6_unite D1A6x using "$document/autres/D1A6x_Aut.xlsx" if D1A6x != "", firstrow(variables) replace
}
bilan_ajout AUT D1A6x 0 donnees `n'

* D1A8x : precision de D1A8_unite
count if D1A8x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Intrant_agricole__id cle_UPI R2b R2a A1 D1A8_unite D1A8x using "$document/autres/D1A8x_Aut.xlsx" if D1A8x != "", firstrow(variables) replace
}
bilan_ajout AUT D1A8x 0 donnees `n'

///////////////////////// ROSTER Intrants_sylviculture /////////////////////////
use "$datain_brute/Intrants_sylviculture.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist D1E2x D1E3x D1E5x D1E6x D1E8x {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* D1E2x : precision de D1E2_unite
count if D1E2x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Intrants_sylviculture__id cle_UPI R2b R2a A1 D1E2_unite D1E2x using "$document/autres/D1E2x_Aut.xlsx" if D1E2x != "", firstrow(variables) replace
}
bilan_ajout AUT D1E2x 0 donnees `n'

* D1E3x : precision de D1E3
count if D1E3x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Intrants_sylviculture__id cle_UPI R2b R2a A1 D1E3 D1E3x using "$document/autres/D1E3x_Aut.xlsx" if D1E3x != "", firstrow(variables) replace
}
bilan_ajout AUT D1E3x 0 donnees `n'

* D1E5x : precision de D1E5
count if D1E5x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Intrants_sylviculture__id cle_UPI R2b R2a A1 D1E5 D1E5x using "$document/autres/D1E5x_Aut.xlsx" if D1E5x != "", firstrow(variables) replace
}
bilan_ajout AUT D1E5x 0 donnees `n'

* D1E6x : precision de D1E6_unite
count if D1E6x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Intrants_sylviculture__id cle_UPI R2b R2a A1 D1E6_unite D1E6x using "$document/autres/D1E6x_Aut.xlsx" if D1E6x != "", firstrow(variables) replace
}
bilan_ajout AUT D1E6x 0 donnees `n'

* D1E8x : precision de D1E8_unite
count if D1E8x != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Intrants_sylviculture__id cle_UPI R2b R2a A1 D1E8_unite D1E8x using "$document/autres/D1E8x_Aut.xlsx" if D1E8x != "", firstrow(variables) replace
}
bilan_ajout AUT D1E8x 0 donnees `n'

///////////////////////// ROSTER matieres_premires_industrie /////////////////////////
use "$datain_brute/matieres_premires_industrie.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist D1g_AUT D1h_AUT D1i_AUT {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* D1g_AUT : precision de D1g_1
count if D1g_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key matieres_premires_industrie__id D1a_liste cle_UPI R2b R2a A1 D1g_1__* D1g_AUT using "$document/autres/D1g_AUT_Aut.xlsx" if D1g_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT D1g_AUT 0 donnees `n'

* D1h_AUT : precision de D1h_1
count if D1h_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key matieres_premires_industrie__id D1a_liste cle_UPI R2b R2a A1 D1h_1 D1h_AUT using "$document/autres/D1h_AUT_Aut.xlsx" if D1h_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT D1h_AUT 0 donnees `n'

* D1i_AUT : precision de D1i_1
count if D1i_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key matieres_premires_industrie__id D1a_liste cle_UPI R2b R2a A1 D1i_1 D1i_AUT using "$document/autres/D1i_AUT_Aut.xlsx" if D1i_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT D1i_AUT 0 donnees `n'

///////////////////////// ROSTER Dep_produits_commerce /////////////////////////
use "$datain_brute/Dep_produits_commerce.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist D2g_AUT D2h_AUT D2i_AUT {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* D2g_AUT : precision de D2g
count if D2g_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Dep_produits_commerce__id D2A_liste cle_UPI R2b R2a A1 D2g__* D2g_AUT using "$document/autres/D2g_AUT_Aut.xlsx" if D2g_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT D2g_AUT 0 donnees `n'

* D2h_AUT : precision de D2h
count if D2h_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Dep_produits_commerce__id D2A_liste cle_UPI R2b R2a A1 D2h D2h_AUT using "$document/autres/D2h_AUT_Aut.xlsx" if D2h_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT D2h_AUT 0 donnees `n'

* D2i_AUT : precision de D2i
count if D2i_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Dep_produits_commerce__id D2A_liste cle_UPI R2b R2a A1 D2i D2i_AUT using "$document/autres/D2i_AUT_Aut.xlsx" if D2i_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT D2i_AUT 0 donnees `n'

///////////////////////// ROSTER Dep_produits_services /////////////////////////
use "$datain_brute/Dep_produits_services.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist D3g_AUT D3h_AUT D3i_AUT {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* D3g_AUT : precision de D3g
count if D3g_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Dep_produits_services__id D3a_liste cle_UPI R2b R2a A1 D3g__* D3g_AUT using "$document/autres/D3g_AUT_Aut.xlsx" if D3g_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT D3g_AUT 0 donnees `n'

* D3h_AUT : precision de D3h
count if D3h_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Dep_produits_services__id D3a_liste cle_UPI R2b R2a A1 D3h D3h_AUT using "$document/autres/D3h_AUT_Aut.xlsx" if D3h_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT D3h_AUT 0 donnees `n'

* D3i_AUT : precision de D3i
count if D3i_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Dep_produits_services__id D3a_liste cle_UPI R2b R2a A1 D3i D3i_AUT using "$document/autres/D3i_AUT_Aut.xlsx" if D3i_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT D3i_AUT 0 donnees `n'

///////////////////////// ROSTER charges_fixes /////////////////////////
use "$datain_brute/charges_fixes.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist D3b_Aut {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* D3b_Aut : precision de D3b_1
count if D3b_Aut != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key charges_fixes__id cle_UPI R2b R2a A1 D3b_1 D3b_Aut using "$document/autres/D3b_Aut_Aut.xlsx" if D3b_Aut != "", firstrow(variables) replace
}
bilan_ajout AUT D3b_Aut 0 donnees `n'

///////////////////////// ROSTER Origine_fin /////////////////////////
use "$datain_brute/Origine_fin.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist E2c_AUT E2e_AUT E2i_AUT E2j_AUT {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* E2c_AUT : precision de E2c
count if E2c_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Origine_fin__id cle_UPI R2b R2a A1 E2c E2c_AUT using "$document/autres/E2c_AUT_Aut.xlsx" if E2c_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT E2c_AUT 0 donnees `n'

* E2e_AUT : precision de E2e
count if E2e_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Origine_fin__id cle_UPI R2b R2a A1 E2e E2e_AUT using "$document/autres/E2e_AUT_Aut.xlsx" if E2e_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT E2e_AUT 0 donnees `n'

* E2i_AUT : precision de E2i
count if E2i_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Origine_fin__id cle_UPI R2b R2a A1 E2i__* E2i_AUT using "$document/autres/E2i_AUT_Aut.xlsx" if E2i_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT E2i_AUT 0 donnees `n'

* E2j_AUT : precision de E2j
count if E2j_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Origine_fin__id cle_UPI R2b R2a A1 E2j__* E2j_AUT using "$document/autres/E2j_AUT_Aut.xlsx" if E2j_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT E2j_AUT 0 donnees `n'

///////////////////////// ROSTER Servie_detail /////////////////////////
use "$datain_brute/Servie_detail.dta", clear
merge m:1 interview__key using "$brute_upi_work", keepusing(cle_UPI R2b R2a A1) keep(master match) nogenerate

foreach var of varlist E5d2_AUT {
    replace `var' = strtrim(`var')
    replace `var' = "" if `var' == "##N/A##"
}

* E5d2_AUT : precision de E5d2
count if E5d2_AUT != ""
local n = r(N)
if r(N)>0 {
    export excel interview__key Service__id Servie_detail__id E5ca cle_UPI R2b R2a A1 E5d2__* E5d2_AUT using "$document/autres/E5d2_AUT_Aut.xlsx" if E5d2_AUT != "", firstrow(variables) replace
}
bilan_ajout AUT E5d2_AUT 0 donnees `n'
