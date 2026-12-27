# ==============================================================================
# ENE-UPI — pondération : poids de base et résultat final de chaque UPI tirée
# Produit : cadre (base de sondage du périmètre), upi (une ligne par UPI tirée du périmètre)
# ==============================================================================

lire <- function(fichier, ...) {
  if (!file.exists(fichier)) stop("Fichier absent : ", fichier, call. = FALSE)
  zap_labels(read_dta(fichier, ...))
}

cadre <- lire(F_CADRE, col_select = c("region", "ciap", "CISE_18_new", "pmencor_ind", "tire",
                                          "hh2", "hh3", "hh4", "hh8", "interview_key", "membres_id"))
tiree <- lire(F_TIREE, col_select = c(
  "id_upi", "interview_key", "membres_id", "region", "milieu", "sexe", "age", "niveau_instruction", "ciap",
  "CISE_18_new", "rang", "modintr", "pluriactivite", "tel_cm_1", "tel_cm_2", "tel_repondant",
  "pmencor_ind", "f_tirage", "poids_base", "STRATAKEY", "PSUKEY", "HHKEY"))
stopifnot(!anyDuplicated(tiree$id_upi), !anyNA(tiree$poids_base),
          max(abs(tiree$poids_base - tiree$pmencor_ind / tiree$f_tirage)) < 1e-6)

regions <- if (PERIMETRE == "phase1") REGIONS_PHASE1 else sort(unique(cadre$region))
habiller <- function(d) mutate(d, branche_detail = groupe_branche(ciap), employeur = as.integer(CISE_18_new == 1))
cadre <- cadre |> filter(region %in% regions) |> habiller()
upi   <- tiree |> filter(region %in% regions) |> habiller()
stopifnot(!anyNA(cadre$employeur), !anyNA(cadre$pmencor_ind))

# --------------------------------------------------------------------------- résultat de collecte par UPI
# Une UPI visitée plusieurs fois : un entretien complet l'emporte, puis le constat de disparition.
# Entretien retenu : le premier complet, même règle que 04_tabulation/01_base_analyse.R.
apure <- lire(F_APURE, col_select = c("interview__key", "id_upi", "statut_upi", "UPI_secteur")) |>
  filter(!is.na(id_upi))
statuts_complets <- if (INCLURE_PARTIELS) c(1, 2) else 1
complets <- apure |> filter(statut_upi %in% statuts_complets) |> arrange(interview__key) |>
  distinct(id_upi, .keep_all = TRUE) |> select(id_upi, interview__key, UPI_secteur)
disparues <- unique(apure$id_upi[apure$statut_upi %in% 3])

hors_perimetre <- setdiff(apure$id_upi, upi$id_upi)
if (length(hors_perimetre)) warning(length(hors_perimetre), " UPI enquêtées hors du périmètre.", call. = FALSE)

upi <- upi |> left_join(complets, by = "id_upi") |>
  mutate(
    resultat = case_when(!is.na(interview__key) ~ 1L, id_upi %in% disparues ~ 2L, id_upi %in% apure$id_upi ~ 3L, TRUE ~ 4L),
    resolue  = as.integer(resultat == 1L | (DISPARUES_RESOLUES & resultat == 2L))
  )
if (!DISPARUES_RESOLUES) upi <- filter(upi, resultat != 2L)   # hors champ : ni répondantes, ni non-répondantes

par_region <- upi |> group_by(region) |> summarise(tirees = n(), repondantes = sum(resultat == 1),
  disparues = sum(resultat == 2), non_reponse = sum(resultat == 3), non_visitees = sum(resultat == 4), .groups = "drop")
sans_resolue <- par_region$region[par_region$repondantes + par_region$disparues == 0]
if (length(sans_resolue)) stop(length(sans_resolue), " région(s) du périmètre ", PERIMETRE,
                               " sans aucune UPI résolue : la pondération attend la suite de la collecte.", call. = FALSE)
PROVISOIRE <- PERIMETRE == "phase1" || any(upi$resultat == 4L)
