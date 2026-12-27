# ENE-UPI — précision : erreurs-types, intervalles de confiance et CV des indicateurs.
#   Rscript 05_precision/run.R          (périmètre : ENEUPI_PERIMETRE = phase1 ou national)
# À lancer après 03_ponderation/run.R. Sorties : data/sorties/precision/<cycle>/<périmètre>/

arguments <- commandArgs(FALSE)
fichier <- sub("^--file=", "", arguments[grep("^--file=", arguments)])
DOSSIER <- if (length(fichier)) dirname(normalizePath(fichier, winslash = "/")) else getwd()

for (script in c("00_parametres.R", "fonctions_variance.R", "01_plans.R", "02_estimations.R", "03_sorties.R")) {
  source(file.path(DOSSIER, script), encoding = "UTF-8")
}

options(width = 220)
print(as.data.frame(qualite), digits = 3)
print(as.data.frame(count(resultats, diffusion_status, sort = TRUE)))
cat("\n== Ensemble du périmètre ==\n")
print(as.data.frame(ensemble |> transmute(
  code, indicateur = substr(indicateur, 1, 48), n_upi, estimate = signif(estimate, 5), se = signif(std_error, 3), cv = round(cv_percent, 1),
  bas = signif(ci_low, 4), haut = signif(ci_high, 4), deff = round(design_effect, 2), se_totaux_connus = signif(std_error_totaux_connus, 3))))
if (isTRUE(calage$provisoire)) cat("\nRÉSULTATS PROVISOIRES : collecte incomplète, ne pas diffuser.\n")
cat("Sorties : ", D_SORTIE, "\n", sep = "")
