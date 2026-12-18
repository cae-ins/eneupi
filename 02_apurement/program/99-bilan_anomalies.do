************BILAN DES ANOMALIES********************

* Une ligne par controle (section, variable, etape, source) avec le nombre de cas.
* Les controles sans cas sont conserves dans le .dta (trace de ce qui a ete verifie) ;
* le classeur Excel ne liste que les controles avec au moins un cas.

frame change bilan

label define etape 0 "0 constat" 1 "1 manquants" 2 "2 sauts" 3 "3 domaine" 4 "4 vraisemblance", replace
label values etape etape
gen long ordre = _n
compress
save "$dataout/bilan_anomalies.dta", replace

display as result "Controles executes : " _N
* Nombre de controles avec au moins un cas, puis nombre de cas
tabulate section etape if n > 0
tabulate section etape [fweight = n] if n > 0

preserve
    keep if n > 0
    gsort section etape -n
    export excel section variable etape source n using "$document/bilan_anomalies.xlsx", sheet("controles", replace) firstrow(variables)
restore
preserve
    collapse (sum) cas = n (count) controles = n, by(section etape source)
    export excel using "$document/bilan_anomalies.xlsx", sheet("synthese", replace) firstrow(variables)
restore

frame change default
