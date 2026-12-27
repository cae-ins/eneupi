# ==============================================================================
# ENE-UPI — précision : objets de calage de l'ENE-UPI et de l'ENE-M, raccordement
# ==============================================================================

for (f in c(F_CALAGE, F_POIDS))
  if (!file.exists(f)) stop("Fichier absent : ", f, " (lancer 03_ponderation/run.R).", call. = FALSE)
if (!file.exists(F_IMAGE_ENEM))
  stop("Image de calage de l'ENE-M absente : ", F_IMAGE_ENEM,
       " (python scripts/minio/eneupi_minio.py download-precision).", call. = FALSE)

calage <- readRDS(F_CALAGE)
calib_upi <- calage$calib_upi
noms_x <- names(calage$libelles_x)
cadre <- calage$cadre
if (is.null(cadre)) stop("Objet de calage sans la base de sondage : relancer 03_ponderation/run.R.", call. = FALSE)
poids <- zap_labels(read_dta(F_POIDS))

image_enem <- new.env()
load(F_IMAGE_ENEM, envir = image_enem)
calib_lfs <- image_enem$calib_lfs
rm(image_enem)
# Jamais de plan simplifié de remplacement (invariant de l'ENE-M)
if (!inherits(calib_lfs, "cal.analytic") || !inherits(calib_upi, "cal.analytic"))
  stop("Objet de calage absent ou d'une autre classe que cal.analytic.", call. = FALSE)

# --------------------------------------------------------------------------- raccordement
# INDKEY de l'ENE-M (enem_weight_nv, docs/MANUEL.md, 7.3) : hh2-hh3-hh4-hh8-interview_key-membres_id
nombre <- function(x) if (is.numeric(x)) sprintf("%.0f", x) else trimws(x)
indkey <- function(d) paste(nombre(d$hh2), nombre(d$hh3), nombre(d$hh4), nombre(d$hh8), d$interview_key, nombre(d$membres_id), sep = "-")
vu <- calib_upi$variables
tirage <- zap_labels(read_dta(F_TIREE, col_select = c("id_upi", "hh2", "hh3", "hh4", "hh8", "interview_key", "membres_id")))
cle_lfs <- as.character(calib_lfs$variables$INDKEY)
lien1 <- match(indkey(cadre), cle_lfs)
lien2 <- match(indkey(tirage)[match(vu$id_upi, tirage$id_upi)], cle_lfs)
if (anyDuplicated(cle_lfs) || anyNA(lien1) || anyNA(lien2) || anyDuplicated(lien1) || !all(lien2 %in% lien1))
  stop("Raccordement incomplet à l'objet de calage de l'ENE-M : ", sum(!is.na(lien1)), "/", length(lien1), " chefs d'UPI.", call. = FALSE)

w_upi <- as.numeric(weights(calib_upi))
w_lfs <- as.numeric(weights(calib_lfs))
ecart_poids_enem <- max(abs(w_lfs[lien1] / cadre$pmencor_ind - 1))
ecart_poids_upi  <- max(abs(w_upi / poids$FINAL_WEIGHT[match(vu$id_upi, poids$id_upi)] - 1))
if (max(ecart_poids_enem, ecart_poids_upi) > TOLERANCE_POIDS)
  stop("Les poids ne correspondent pas aux objets de calage (écarts : ENE-M ", ecart_poids_enem, ", ENE-UPI ", ecart_poids_upi, ").", call. = FALSE)
