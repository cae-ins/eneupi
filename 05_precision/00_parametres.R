# ==============================================================================
# ENE-UPI — précision : paramètres et chemins. Chargé par run.R.
# Modèle : dépôt ENE_PRECISION_ESTIMATION (mêmes noms d'options que config/precision.yml).
# ==============================================================================

suppressPackageStartupMessages({
  library(haven)
  library(dplyr)
  library(tidyr)
  library(arrow)
  library(jsonlite)
  library(ggplot2)
  library(openxlsx)
})

# --------------------------------------------------------------------------- chemins
RACINE    <- Sys.getenv("ENEUPI_BASE_DIR", unset = dirname(DOSSIER))
CYCLE     <- Sys.getenv("ENEUPI_CYCLE", unset = "2026")
PERIMETRE <- Sys.getenv("ENEUPI_PERIMETRE", unset = "phase1")
if (!PERIMETRE %in% c("phase1", "national")) stop("ENEUPI_PERIMETRE : phase1 ou national.", call. = FALSE)
PERIODE   <- paste0(CYCLE, "_", PERIMETRE)

TRIMESTRE_ENEM <- c("2026" = "T1_2026")[[CYCLE]]
D_POIDS      <- file.path(RACINE, "data/sorties/ponderation", CYCLE, PERIMETRE)
F_CALAGE     <- file.path(D_POIDS, paste0("calage_ENE_UPI_", PERIODE, ".rds"))
F_POIDS      <- file.path(D_POIDS, paste0("poids_ENE_UPI_", PERIODE, ".dta"))
F_TIREE      <- file.path(RACINE, "data/sorties/tirage", CYCLE, "Base_UPI_tiree.dta")
F_IMAGE_ENEM <- file.path(RACINE, "data/entrees/enem", TRIMESTRE_ENEM, "calage",
                          sprintf("LFS_CALIBRATION_%s_%s_180X_1D_IMAGE.RData", substr(TRIMESTRE_ENEM, 4, 7), substr(TRIMESTRE_ENEM, 1, 2)))
D_TABULATION <- file.path(dirname(DOSSIER), "04_tabulation")
D_SORTIE     <- file.path(RACINE, "data/sorties/precision", CYCLE, PERIMETRE)

# --------------------------------------------------------------------------- options
NIVEAU_CONFIANCE <- 0.95
# L'ENE-M garde par défaut les réglages de ses chiffres déjà publiés (normal, n_only, current). L'ENE-UPI n'a
# encore rien publié : elle prend les options plus strictes ajoutées après l'audit de l'ENE-M.
CONFIDENCE_INTERVAL_QUANTILE <- "student"             # student ou normal
DIFFUSION_RULE               <- "n_cv_psu"            # n_cv_psu ou n_only
ZERO_ESTIMATE_POLICY         <- "flag_non_estimable"  # flag_non_estimable ou current
CV_WARNING_PERCENT    <- 15
CV_UNRELIABLE_PERCENT <- 30
MINIMUM_N   <- 30    # en UPI, unité de sondage, même pour les indicateurs sur les personnes ou les produits
MINIMUM_PSU <- 10
TOLERANCE_POIDS <- 1e-6

# --------------------------------------------------------------------------- ReGenesees, version CAE-INS
LIB_REGENESEES <- Sys.getenv("ENEUPI_R_LIB", unset = file.path(
  RACINE, "data/r_lib", paste(R.version$major, sub("\\..*$", "", R.version$minor), sep = ".")))
if (!dir.exists(file.path(LIB_REGENESEES, "ReGenesees")))
  stop("ReGenesees (CAE-INS) absent de ", LIB_REGENESEES, " : voir 03_ponderation/README.md.", call. = FALSE)
suppressPackageStartupMessages(library(ReGenesees, lib.loc = LIB_REGENESEES))
