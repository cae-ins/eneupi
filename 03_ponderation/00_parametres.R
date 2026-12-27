# ==============================================================================
# ENE-UPI — pondération : paramètres, chemins, chargement de ReGenesees (CAE-INS)
# Chargé par run.R. Rien n'est calculé ici.
# ==============================================================================

suppressPackageStartupMessages({
  library(haven)
  library(dplyr)
  library(openxlsx)
})

# --------------------------------------------------------------------------- chemins
RACINE <- Sys.getenv("ENEUPI_BASE_DIR", unset = normalizePath(file.path(DOSSIER, ".."), winslash = "/"))
CYCLE  <- Sys.getenv("ENEUPI_CYCLE", unset = "2026")

F_CADRE  <- file.path(RACINE, "data/sorties/tirage", CYCLE, "Base_UPI_cadre.dta")
F_TIREE  <- file.path(RACINE, "data/sorties/tirage", CYCLE, "Base_UPI_tiree.dta")
F_APURE  <- file.path(RACINE, "data/sorties/apurement", paste0("ENE_UPI_", CYCLE, "_apure.dta"))
F_EXPORT <- file.path(RACINE, "data/sorties/apurement/apurement_export.txt")

# --------------------------------------------------------------------------- périmètre
# "phase1"   : cinq régions de la première phase de collecte, totaux de ces cinq régions. Poids d'essai.
# "national" : 33 régions, totaux nationaux. Refusé tant qu'une région n'a aucune UPI résolue.
PERIMETRE <- Sys.getenv("ENEUPI_PERIMETRE", unset = "phase1")
REGIONS_PHASE1 <- c(10101, 10413, 10916, 10926, 10930)
if (!PERIMETRE %in% c("phase1", "national")) stop("ENEUPI_PERIMETRE : phase1 ou national.", call. = FALSE)

D_SORTIE <- file.path(RACINE, "data/sorties/ponderation", CYCLE, PERIMETRE)

# --------------------------------------------------------------------------- choix de méthode
# Non-réponse retenue pour d_weights. Comme à l'ENE-M depuis le T1 2026, le modèle de propension est la
# méthode de production et les cellules (branche x statut) la référence. Les deux ne se cumulent jamais.
METHODE_NR <- "modele"            # "modele" ou "cellules"
N_CLASSES  <- 5L                  # classes de propension (quintiles)

INCLURE_PARTIELS <- FALSE         # même valeur que dans 04_tabulation/00_parametres.R

# Les UPI disparues sont des unités résolues : elles gardent leur part du total des chefs d'UPI de l'ENE-M,
# puis sortent du champ des indicateurs. Avec FALSE, leur poids passerait aux UPI encore en activité.
DISPARUES_RESOLUES <- TRUE

EFFECTIF_MIN <- 30L               # effectif minimal d'une cellule ou d'une contrainte

# Calage : réglages du script 04c de l'ENE-M (180X_1D), tolérance resserrée
CALFUN  <- "logit"
BORNES  <- c(0.01, 5)
MAXIT   <- 30
EPSILON <- 1e-7
SEUILS_FACTEUR <- c(0.95, 1.65)   # alertes sur le facteur moyen, seuils de l'ENE-M

# --------------------------------------------------------------------------- branches
# Section CIAP, division pour l'agriculture. Un groupe de moins de EFFECTIF_MIN unités résolues rejoint
# son groupe parent (regrouper_branches, dans 02_non_reponse.R).
groupe_branche <- function(ciap) {
  section <- substr(ciap, 1, 1)
  case_when(
    substr(ciap, 1, 3) == "A01" ~ "A01 Culture et élevage",
    section == "A"              ~ "A02-A03 Sylviculture et pêche",
    section %in% c("B", "C", "D", "E") ~ "B-E Industrie",
    section == "F" ~ "F Construction",
    section == "G" ~ "G Commerce",
    section == "H" ~ "H Transport",
    section == "I" ~ "I Hébergement et restauration",
    section == ""  ~ "Branche non codée",
    TRUE           ~ "J-T Autres services"
  )
}
PARENTS <- c("A02-A03 Sylviculture et pêche" = "A01 Culture et élevage",
             "F Construction" = "B-E Industrie",
             "H Transport" = "J-T Autres services",
             "I Hébergement et restauration" = "J-T Autres services",
             "Branche non codée" = "J-T Autres services")
# Libellé d'un groupe parent quand il en a absorbé un autre
LIBELLES_FUSION <- c("A01 Culture et élevage" = "A Agriculture", "B-E Industrie" = "B-F Industrie et construction",
                     "J-T Autres services" = "Autres services et branches regroupées")

# --------------------------------------------------------------------------- ReGenesees, version CAE-INS
# Bibliothèque propre au projet : la version de la bibliothèque personnelle (production ENE-M) reste intacte.
LIB_REGENESEES <- Sys.getenv("ENEUPI_R_LIB", unset = file.path(
  RACINE, "data/r_lib", paste(R.version$major, sub("\\..*$", "", R.version$minor), sep = ".")))
if (!dir.exists(file.path(LIB_REGENESEES, "ReGenesees")))
  stop("ReGenesees (CAE-INS) absent de ", LIB_REGENESEES, " : voir 03_ponderation/README.md.", call. = FALSE)
suppressPackageStartupMessages(library(ReGenesees, lib.loc = LIB_REGENESEES))
VERSION_REGENESEES <- as.character(packageVersion("ReGenesees", lib.loc = LIB_REGENESEES))
if (!grepl("CAE-INS", packageDescription("ReGenesees", lib.loc = LIB_REGENESEES)$Maintainer) || VERSION_REGENESEES < "2.5.1")
  stop("ReGenesees chargé n'est pas la version CAE-INS (2.5.1 ou plus).", call. = FALSE)
