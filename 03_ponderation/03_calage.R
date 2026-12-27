# ==============================================================================
# ENE-UPI — pondération : calage avec ReGenesees (CAE-INS)
# Totaux connus : chefs d'UPI de la base de sondage (poids calés de l'ENE-M, pmencor_ind) par branche, plus
# l'effectif des employeurs. Un seul domaine, pas de croisement avec la région.
# ==============================================================================

branches <- sort(unique(upi$branche))
AVEC_EMPLOYEURS <- sum(upi$resolue * upi$employeur) >= EFFECTIF_MIN
libelles_x <- c(branches, if (AVEC_EMPLOYEURS) "Employeurs (toutes branches)")
XNUM <- length(libelles_x)
noms_x <- paste0("X", seq_len(XNUM))
if (!AVEC_EMPLOYEURS) warning("Moins de ", EFFECTIF_MIN, " employeurs résolus : pas de contrainte sur le statut.", call. = FALSE)

ajouter_x <- function(d) {
  for (i in seq_along(branches)) d[[noms_x[i]]] <- as.numeric(d$branche == branches[i])
  if (AVEC_EMPLOYEURS) d[[noms_x[XNUM]]] <- as.numeric(d$employeur)
  d
}

# --------------------------------------------------------------------------- échantillon et totaux
echantillon <- upi |> filter(resolue == 1) |> ajouter_x() |>
  mutate(DOMAIN = factor("1"), ONES = 1, across(c(STRATAKEY, PSUKEY, HHKEY), factor)) |> as.data.frame()
cadre_x <- ajouter_x(cadre)
totaux <- data.frame(DOMAIN = factor("1"), as.list(colSums(cadre_x[noms_x] * cadre_x$pmencor_ind)))
TOTAL_CHEFS <- sum(cadre$pmencor_ind)
stopifnot(all.equal(sum(totaux[noms_x[seq_along(branches)]]), TOTAL_CHEFS))

contraintes <- as.formula(paste("~", paste(noms_x, collapse = " + "), "- 1"))
modele_pop <- pop.template(data = echantillon, calmodel = contraintes, partition = ~ DOMAIN)
population <- modele_pop
population[1, noms_x] <- totaux[1, noms_x]

# --------------------------------------------------------------------------- plan et calage
# Strates régionales, ZD unités primaires, ménages au second degré : plan de l'ENE-M.
caler <- function(poids) {
  plan <- e.svydesign(data = echantillon, ids = ~ PSUKEY + HHKEY, strata = ~ STRATAKEY,
                      weights = as.formula(paste("~", poids)), fpc = NULL, self.rep.str = NULL, check.data = TRUE)
  objet <- e.calibrate(design = plan, df.population = population, calmodel = contraintes, partition = ~ DOMAIN,
                       calfun = CALFUN, bounds = BORNES, aggregate.stage = NULL,
                       maxit = MAXIT, epsilon = EPSILON, force = TRUE)
  # Version CAE-INS : le statut est attaché à l'objet calé, rien n'est écrit dans .GlobalEnv
  statut <- attr(objet, "ecal.status")
  if (is.null(statut)) stop("Statut de calage absent de l'objet rendu par e.calibrate.", call. = FALSE)
  codes <- unlist(statut$return.code)
  if (any(codes != 0)) stop("Le calage sur ", poids, " n'a pas convergé (code ", paste(codes, collapse = ", "), ").", call. = FALSE)
  objet
}
calib_upi          <- caler("d_weights")
calib_upi_cellules <- caler("d_weights_cellules")
STRATES_UNE_ZD <- echantillon |> distinct(STRATAKEY, PSUKEY) |> count(STRATAKEY) |> filter(n == 1) |> nrow()

echantillon$FINAL_WEIGHT               <- as.numeric(weights(calib_upi))
echantillon$FINAL_CORR_FACTOR          <- echantillon$FINAL_WEIGHT / echantillon$d_weights
echantillon$FINAL_WEIGHT_cellules      <- as.numeric(weights(calib_upi_cellules))
echantillon$FINAL_CORR_FACTOR_cellules <- echantillon$FINAL_WEIGHT_cellules / echantillon$d_weights_cellules

# --------------------------------------------------------------------------- X_Summary_Table (colonnes de l'ENE-M)
somme_x <- function(poids) unname(colSums(as.matrix(echantillon[noms_x]) * echantillon[[poids]]))
X_Summary_Table <- data.frame(
  Domain = "1", X_Constraints = noms_x, Libelle = libelles_x,
  Sample_Size = somme_x("ONES"), Initial_Estimate = somme_x("d_weights"),
  Known_Total = as.numeric(population[1, noms_x]), Final_Estimate = somme_x("FINAL_WEIGHT")
) |> mutate(
  Diff_Known_Tot_Final_Est = Known_Total - Final_Estimate,
  Mean_corr_factor  = Known_Total / Initial_Estimate,
  Error_in_X        = ifelse((Known_Total == 0) != (Initial_Estimate == 0), "Error", "."),
  High_corr_factor  = case_when(Mean_corr_factor > SEUILS_FACTEUR[2] ~ paste("Higher than", SEUILS_FACTEUR[2]),
                                Mean_corr_factor < SEUILS_FACTEUR[1] ~ paste("Lower than", SEUILS_FACTEUR[1]), TRUE ~ "."),
  Small_sample_size = ifelse(Sample_Size < EFFECTIF_MIN, paste("Sample size <", EFFECTIF_MIN), ".")
)
