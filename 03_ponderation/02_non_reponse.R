# ==============================================================================
# ENE-UPI — pondération : correction de la non-réponse
# Unités résolues : entretien complet ou disparition constatée. Leur poids porte celui des UPI non résolues
# (refus, injoignables, entretiens partiels, UPI non visitées).
#   d_weights_cellules : cellules branche x statut (plan initial, référence)
#   d_weights_modele   : classes de propension (méthode de production de l'ENE-M)
# ==============================================================================

# --------------------------------------------------------------------------- regroupement des branches
regrouper_branches <- function(detail, resolue) {
  groupe <- detail
  for (g in names(PARENTS)) if (sum(resolue[groupe == g]) < EFFECTIF_MIN) groupe[groupe == g] <- PARENTS[[g]]
  groupe
}
upi$branche <- regrouper_branches(upi$branche_detail, upi$resolue)
table_branches <- distinct(upi, branche_detail, branche)
# Un détail du cadre absent des UPI tirées suit la même règle : son parent
absents <- setdiff(unique(cadre$branche_detail), table_branches$branche_detail)
if (length(absents)) table_branches <- bind_rows(table_branches, tibble(branche_detail = absents, branche = unname(PARENTS[absents])))
absorbants <- unique(table_branches$branche[table_branches$branche != table_branches$branche_detail])
renommer <- function(b) ifelse(b %in% absorbants, LIBELLES_FUSION[b], b)
table_branches$branche <- unname(renommer(table_branches$branche))
upi$branche <- unname(renommer(upi$branche))
cadre <- left_join(cadre, table_branches, by = "branche_detail")
stopifnot(!anyNA(cadre$branche))

# --------------------------------------------------------------------------- 1. cellules branche x statut
upi <- upi |> group_by(branche, employeur) |> mutate(n_cellule = sum(resolue)) |> group_by(branche) |>
  mutate(cellule = if (min(n_cellule) < EFFECTIF_MIN) branche else paste(branche, ifelse(employeur == 1, "employeur", "à son compte"), sep = " | ")) |>
  ungroup() |> select(-n_cellule)
facteurs <- function(d, classe) d |> group_by(classe = .data[[classe]]) |>
  summarise(n_tirees = n(), n_resolues = sum(resolue), taux = n_resolues / n_tirees,
            facteur = sum(poids_base) / sum(poids_base * resolue), .groups = "drop")
nr_cellules <- facteurs(upi, "cellule")
upi$f_cellule <- nr_cellules$facteur[match(upi$cellule, nr_cellules$classe)]

# --------------------------------------------------------------------------- 2. propension de réponse
# Covariables connues avant la collecte ENE-UPI (base de sondage ENE-M) ; regroupements de l'ENE-M.
cle <- function(x) !trimws(as.character(x)) %in% c("", "nan", "NA", "##N/A##", ".", "0")
upi <- upi |> mutate(
  region_f   = factor(region),
  urbain     = as.integer(milieu == 1),
  femme      = as.integer(sexe == 2),
  age_c      = cut(age, c(-Inf, 29, 44, 59, Inf), labels = c("<30", "30-44", "45-59", "60+")),
  instr_c    = factor(case_when(is.na(niveau_instruction) | niveau_instruction %in% c(-99, 0, 1) ~ "aucun",
                                niveau_instruction == 2 ~ "primaire", niveau_instruction %in% 3:6 ~ "secondaire", TRUE ~ "supérieur")),
  rang_f     = factor(rang),
  appel      = as.integer(modintr %in% 2),
  pluri      = as.integer(pluriactivite %in% 1),
  contacts_c = factor(pmin(cle(tel_cm_1) + cle(tel_cm_2) + cle(tel_repondant), 2), levels = 0:2, labels = c("aucun", "un", "deux+")),
  branche_f  = factor(branche)
)
termes <- c("region_f", "urbain", "branche_f", "employeur", "femme", "age_c", "instr_c", "rang_f", "appel", "pluri", "contacts_c")
termes <- termes[vapply(termes, function(v) length(unique(upi[[v]])) > 1, logical(1))]
stopifnot(!anyNA(upi[termes]))
modele <- glm(reformulate(termes, "resolue"), family = binomial(), data = upi)
if (!modele$converged) stop("Le modèle de propension n'a pas convergé.", call. = FALSE)
upi$p_hat <- unname(fitted(modele))
upi$classe_propension <- ntile(upi$p_hat, N_CLASSES)
nr_classes <- facteurs(upi, "classe_propension")
upi$f_classe <- nr_classes$facteur[match(upi$classe_propension, nr_classes$classe)]

auc <- function(y, p) { r <- rank(p); n1 <- sum(y); n0 <- sum(1 - y); (sum(r[y == 1]) - n1 * (n1 + 1) / 2) / (n1 * n0) }
AUC_MODELE <- auc(upi$resolue, upi$p_hat)
nr_coefficients <- as.data.frame(summary(modele)$coefficients)
nr_coefficients <- cbind(terme = rownames(nr_coefficients), nr_coefficients)

upi <- upi |> mutate(
  d_weights_cellules = ifelse(resolue == 1, poids_base * f_cellule, NA_real_),
  d_weights_modele   = ifelse(resolue == 1, poids_base * f_classe, NA_real_),
  d_weights          = if (METHODE_NR == "modele") d_weights_modele else d_weights_cellules
)
# Chaque méthode conserve le total des poids de base
stopifnot(all.equal(sum(upi$d_weights_cellules, na.rm = TRUE), sum(upi$poids_base)),
          all.equal(sum(upi$d_weights_modele, na.rm = TRUE), sum(upi$poids_base)))
