# ==============================================================================
# ENE-UPI — précision : estimations et erreurs-types des indicateurs de 04_tabulation
# Les définitions ne sont pas recopiées : 04_tabulation est exécuté dans un environnement séparé, où la fonction
# estimer() est remplacée. Elle ramène le numérateur et le dénominateur à l'UPI (somme sur ses personnes ou ses
# produits) et les enregistre ; chaque indicateur devient un total ou un rapport de totaux d'UPI.
# ==============================================================================

tab <- new.env(parent = globalenv())
tab$DOSSIER <- D_TABULATION
for (script in c("00_parametres.R", "01_base_analyse.R")) source(file.path(D_TABULATION, script), local = tab, encoding = "UTF-8")

# --------------------------------------------------------------------------- lignes de l'objet calé
repondantes <- poids |> filter(resultat == 1)
for (table in c("upi", "mo", "origines"))
  tab[[table]]$.ligne <- match(repondantes$id_upi[match(tab[[table]]$interview__key, repondantes$interview__key)], vu$id_upi)
retenues <- tab$upi$interview__key[!is.na(tab$upi$id_upi)]
if (!all(retenues %in% repondantes$interview__key) || (!tab$EXCLURE_FORMELLES && length(retenues) != nrow(repondantes)))
  stop("Les entretiens de la tabulation et de la pondération diffèrent : relancer 03_ponderation/run.R après l'apurement.", call. = FALSE)
n_sans_poids <- sum(is.na(tab$upi$.ligne))

# UPI disparues : une ligne par UPI résolue
tab$visites <- tab$base |> filter(id_upi %in% vu$id_upi) |> distinct(id_upi, .keep_all = TRUE) |>
  mutate(.ligne = match(id_upi, vu$id_upi), disparue = as.numeric(vu$resultat[.ligne] == 2))
stopifnot(nrow(tab$visites) == nrow(vu))

# --------------------------------------------------------------------------- enregistrement des indicateurs
registre <- new.env()
registre$specs <- list()
tab$estimer <- function(d, num, den = "un") {
  d <- d[!is.na(d$.ligne), , drop = FALSE]
  x <- as.numeric(d[[num]])
  y <- if (is.null(den)) rep(1, nrow(d)) else as.numeric(d[[den]])
  ok <- !is.na(x) & !is.na(y)
  par_upi <- function(z) {
    s <- numeric(nrow(vu))
    if (any(ok)) {
      a <- rowsum(z[ok], d$.ligne[ok])
      s[as.integer(rownames(a))] <- a[, 1]
    }
    s
  }
  domaine <- unique(d$.ligne)
  s <- list(num = par_upi(x), den = if (is.null(den)) NULL else par_upi(y), n_upi = length(unique(d$.ligne[ok])),
            n_psu = length(unique(vu$PSUKEY[domaine])), n_strates = length(unique(vu$STRATAKEY[domaine])))
  registre$specs[[length(registre$specs) + 1L]] <- s
  total_num <- sum(w_upi * s$num)
  total_den <- if (is.null(den)) 1 else sum(w_upi * s$den)
  tibble(n = sum(ok), valeur_np = NA_real_, valeur_p = if (any(ok) && total_den > 0) total_num / total_den else NA_real_,
         spec = length(registre$specs))
}
source(file.path(D_TABULATION, "02_indicateurs.R"), local = tab, encoding = "UTF-8")
lignes <- bind_rows(tab$r)
lignes$note[lignes$code == "I29"] <-
  "UPI disparues parmi les UPI résolues (répondantes ou disparues) ; les entretiens partiels comptent comme non-réponse."

# --------------------------------------------------------------------------- variables linéarisées et variances
specs <- registre$specs[lignes$spec]
estimables <- which(!is.na(lignes$valeur_p))
linearisees <- vapply(estimables, function(i) {
  s <- specs[[i]]
  if (is.null(s$den)) return(s$num)
  D <- sum(w_upi * s$den)
  (s$num - sum(w_upi * s$num) / D * s$den) / D
}, numeric(nrow(vu)))
variances <- variance_deux_phases(calib_lfs, calib_upi, linearisees, noms_x, cadre, lien1, lien2)

# --------------------------------------------------------------------------- mesures
champ <- function(nom) vapply(specs, function(s) as.numeric(s[[nom]]), numeric(1))
echelle <- ifelse(lignes$unite == "%", 100, 1)
erreur_type <- function(variance) {
  se <- rep(NA_real_, nrow(lignes))
  se[estimables] <- sqrt(variance)
  se * echelle
}
resultats <- lignes |> transmute(
  period = PERIODE, code, indicateur,
  statistic = case_when(vapply(specs, function(s) is.null(s$den), logical(1)) ~ "total", unite == "%" ~ "rate", TRUE ~ "ratio"),
  desagregation, modalite, reponse, rang, unite, n_unweighted = n, n_upi = champ("n_upi"), n_psu = champ("n_psu"),
  estimate = valeur_p,
  std_error = erreur_type(variances$variance),
  cv_percent = ifelse(estimate != 0, 100 * std_error / abs(estimate), NA_real_),
  ci_degrees_of_freedom = if (CONFIDENCE_INTERVAL_QUANTILE == "student") pmax(n_psu - champ("n_strates"), 1) else Inf,
  ci_low = estimate - qt(0.5 + NIVEAU_CONFIANCE / 2, ci_degrees_of_freedom) * std_error,
  ci_high = estimate + qt(0.5 + NIVEAU_CONFIANCE / 2, ci_degrees_of_freedom) * std_error,
  design_effect = (std_error / erreur_type(variances$variance_sas))^2,
  std_error_totaux_connus = erreur_type(variances$variance_totaux_connus),
  note
)

# --------------------------------------------------------------------------- règles de diffusion
# Variance nulle parce qu'aucun cas (ou tous les cas) n'est observé : non estimable, et non parfaitement précise
degenere <- !is.na(resultats$std_error) &
  (resultats$std_error <= 1e-9 * abs(resultats$estimate) | resultats$estimate == 0 |
     (resultats$statistic == "rate" & resultats$estimate >= 100 - 1e-9))
if (ZERO_ESTIMATE_POLICY != "flag_non_estimable") degenere[] <- FALSE
resultats[degenere, c("std_error", "cv_percent", "ci_low", "ci_high", "design_effect", "std_error_totaux_connus")] <- NA_real_

resultats <- resultats |> mutate(
  design_effect = ifelse(is.finite(design_effect), design_effect, NA_real_),
  reliability = case_when(is.na(cv_percent) ~ "ND", cv_percent < CV_WARNING_PERCENT ~ "A",
                          cv_percent < CV_UNRELIABLE_PERCENT ~ "B", TRUE ~ "C"),
  # Un intervalle hors bornes est signalé, jamais tronqué
  ci_out_of_bounds = statistic == "rate" & !is.na(ci_low) & (ci_low < 0 | ci_high > 100),
  small_cell = n_upi < MINIMUM_N,
  motifs = paste0(
    ifelse(small_cell, "_ET_N_INSUFFISANT", ""),
    ifelse(DIFFUSION_RULE == "n_cv_psu" & reliability %in% c("C", "ND"), paste0("_ET_FIABILITE_", reliability), ""),
    ifelse(DIFFUSION_RULE == "n_cv_psu" & n_psu < MINIMUM_PSU, "_ET_PSU_INSUFFISANTS", "")),
  diffusion_status = case_when(is.na(estimate) ~ "SANS_OBSERVATION", degenere ~ "NON_ESTIMABLE",
                               motifs != "" ~ paste0("NON_DIFFUSABLE_", sub("^_ET_", "", motifs)), TRUE ~ "DIFFUSABLE"),
  provisoire = isTRUE(calage$provisoire)
) |> select(-motifs) |> relocate(note, .after = last_col())
