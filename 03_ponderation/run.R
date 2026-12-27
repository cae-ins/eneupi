# ENE-UPI — pondération : lance les quatre étapes.
#   Rscript 03_ponderation/run.R          (périmètre : ENEUPI_PERIMETRE = phase1 ou national)
# Sorties : data/sorties/ponderation/<cycle>/<périmètre>/

arguments <- commandArgs(FALSE)
fichier <- sub("^--file=", "", arguments[grep("^--file=", arguments)])
DOSSIER <- if (length(fichier)) dirname(normalizePath(fichier, winslash = "/")) else getwd()

for (script in c("00_parametres.R", "01_poids_base.R", "02_non_reponse.R", "03_calage.R", "04_sorties.R")) {
  source(file.path(DOSSIER, script), encoding = "UTF-8")
}

options(width = 200)
cat("\n== Collecte ==\n"); print(as.data.frame(par_region))
cat("\n== Non-réponse, classes de propension (AUC", round(AUC_MODELE, 3), ") ==\n"); print(as.data.frame(nr_classes), digits = 3)
cat("\n== Non-réponse, cellules ==\n"); print(as.data.frame(nr_cellules), digits = 3)
cat("\n== Contraintes ==\n"); print(X_Summary_Table[c("X_Constraints", "Libelle", "Sample_Size", "Initial_Estimate", "Known_Total", "Diff_Known_Tot_Final_Est", "Mean_corr_factor", "High_corr_factor", "Small_sample_size")], digits = 6)
cat("\n== Contrôles ==\n"); print(as.data.frame(controles), digits = 4)
cat("\n== Comparaison des poids ==\n"); print(as.data.frame(comparaison), digits = 5)
if (PROVISOIRE) cat("\nPOIDS PROVISOIRES : collecte incomplète, ne pas diffuser.\n")
cat("Sorties : ", D_SORTIE, "\n", sep = "")
