# ENE-UPI — tabulation : paramètres, chemins et fonctions d'estimation.
# Chargé par run.R. Rien n'est calculé ici.

suppressPackageStartupMessages({
  library(haven)
  library(dplyr)
  library(tidyr)
  library(openxlsx)
})

# --------------------------------------------------------------------------- chemins
RACINE <- Sys.getenv("ENEUPI_BASE_DIR", unset = normalizePath(file.path(DOSSIER, ".."), winslash = "/"))
CYCLE  <- Sys.getenv("ENEUPI_CYCLE", unset = "2026")

F_APURE   <- file.path(RACINE, "data/sorties/apurement", paste0("ENE_UPI_", CYCLE, "_apure.dta"))
D_ROSTERS <- file.path(RACINE, "data/apurement/brute")
F_TIREE   <- file.path(RACINE, "data/sorties/tirage", CYCLE, "Base_UPI_tiree.dta")
F_EXPORT  <- file.path(RACINE, "data/sorties/apurement/apurement_export.txt")
D_SORTIE  <- file.path(RACINE, "data/sorties/tabulation")

# --------------------------------------------------------------------------- choix de méthode
# Tout ce qui suit est une convention à valider ; changer la valeur ici suffit.

INCLURE_PARTIELS  <- FALSE  # FALSE : seuls les entretiens complets (statut_upi == 1) entrent dans les indicateurs
EXCLURE_FORMELLES <- FALSE  # TRUE : retire les unités formelles selon la règle du 05/11/2026 (UPI_secteur == 1)

# Poids : poids de base de la liste tirée (poids ENE-M / taux de sondage). Ni correction de la
# non-réponse ni calage (03_ponderation à faire) : les proportions et moyennes pondérées sont
# utilisables, les totaux pondérés ne sont PAS extrapolables à la population.
VAR_POIDS <- "poids_base"

# Secteur de l'UPI : la réponse à A1a quand elle existe (question visible à partir de la version 4 du
# questionnaire). À défaut, pour les entretiens des versions 1 et 2 : "tirage" = branche de l'emploi principal à l'ENE-M (liste tirée), complétée par
# le type d'activité déclaré à l'ENE-UPI ; "upi" = l'inverse. Les deux sources divergent pour près
# d'une UPI sur trois : à trancher, ou à remplacer par la CIAP codée de A1 quand elle sera disponible.
SOURCE_SECTEUR <- "tirage"

# Valeurs aberrantes écartées du calcul (les données ne sont pas corrigées à l'apurement)
A8A_MAX <- 50          # effectif au démarrage au-delà : montant saisi à la place d'un effectif
VA_RATIO_CI_MAX <- 5   # consommations intermédiaires > 5 fois les ventes du mois : UPI écartée de la valeur ajoutée

# Valeur ajoutée : TRUE = une UPI dont un achat n'a pas de valeur (marchandise du commerce sans D2f, intrant
# agricole acheté sans D1A8_montant) est écartée du calcul, au lieu d'être comptée sans cette dépense.
# C'est le cas des entretiens des versions 1 et 2 du questionnaire tant que les rappels ne sont pas intégrés.
VA_EXIGER_ACHATS_COMPLETS <- TRUE
NE_SAIT_PAS <- 8888    # code « ne sait pas » des montants (D1A8_montant)

# Taille de l'unité d'après l'effectif actuel (A8b, chef compris). La matrice ne donne pas les seuils.
SEUILS_TAILLE <- c(TPE = 1, PE = 10, PME = 50, GE = 200)

# Passage au mois
JOURS_TRAVAILLES_MOIS <- 26    # rémunération payée au jour (B9a = 1)
JOURS_MOIS            <- 30    # charge payée au jour (D3b_1 = 1)
SEMAINES_MOIS         <- 52 / 12
MENSUEL_SALAIRE <- c(`1` = JOURS_TRAVAILLES_MOIS, `2` = SEMAINES_MOIS, `3` = 1, `4` = 1 / 3, `5` = 1 / 6, `6` = 1 / 12)
MENSUEL_CHARGE  <- c(`1` = JOURS_MOIS, `2` = SEMAINES_MOIS, `3` = 2, `4` = 1, `5` = 1 / 2, `6` = 1 / 3, `7` = 1 / 6, `8` = 1 / 12)
# Charges retenues comme consommations intermédiaires : loyer, eau, gaz, électricité, téléphone,
# carburant, petit outillage, transport, réparations, autres services, autres charges.
# Exclues : mutuelles, cotisations sociales, intérêts, impôts et taxes (11 à 18), « aucune charge » (19).
CHARGES_CI <- c(1:10, 99)

NIVEAUX_MILIEU  <- c("Abidjan", "Autres urbains", "Ensemble urbain", "Rural", "Côte d'Ivoire")
NIVEAUX_SECTEUR <- c("Agriculture", "Industrie", "Commerce", "Services")

# --------------------------------------------------------------------------- estimation
# Une ligne = une unité d'observation (UPI, personne, produit) portant son poids.
# valeur = somme(poids x num) / somme(poids x den) ; den = NULL donne un total.
# Proportion : num = 0/1, den = "un". Moyenne : num = x, den = "un".
estimer <- function(d, num, den = "un") {
  x <- as.numeric(d[[num]])
  y <- if (is.null(den)) rep(1, nrow(d)) else as.numeric(d[[den]])
  ok <- !is.na(x) & !is.na(y)
  x <- x[ok]; y <- y[ok]; w <- d$poids[ok]
  rapport <- function(a, b) if (is.null(den)) a else if (isTRUE(b > 0)) a / b else NA_real_
  avec_poids <- !is.na(w)
  tibble(
    n         = sum(ok),
    valeur_np = if (!length(x)) NA_real_ else rapport(sum(x), sum(y)),
    valeur_p  = if (!any(avec_poids)) NA_real_ else rapport(sum(w[avec_poids] * x[avec_poids]), sum(w[avec_poids] * y[avec_poids]))
  )
}

# Sous-populations d'une désagrégation : liste nommée de vecteurs logiques.
groupes <- function(d, par) {
  tous <- rep(TRUE, nrow(d))
  if (par == "ensemble") return(list(Ensemble = tous))
  if (par == "milieu") {
    return(list(`Abidjan` = d$milieu3 %in% "Abidjan", `Autres urbains` = d$milieu3 %in% "Autres urbains",
                `Ensemble urbain` = d$milieu3 %in% c("Abidjan", "Autres urbains"), `Rural` = d$milieu3 %in% "Rural",
                `Côte d'Ivoire` = tous))
  }
  niveaux <- levels(d[[par]])
  c(setNames(lapply(niveaux, function(k) d[[par]] %in% k), niveaux), list(Ensemble = tous))
}

# Un indicateur, décliné sur une ou plusieurs désagrégations.
indicateur <- function(d, code, libelle, num, den = "un", par = "ensemble", unite = "%", echelle = if (unite == "%") 100 else 1, note = "") {
  bind_rows(lapply(par, function(p) {
    g <- groupes(d, p)
    bind_rows(lapply(names(g), function(k) {
      estimer(d[g[[k]], , drop = FALSE], num, den) |>
        mutate(code = code, indicateur = libelle, desagregation = p, modalite = k, unite = unite,
               valeur_np = valeur_np * echelle, valeur_p = valeur_p * echelle, note = note)
    }))
  }))
}

# Répartition d'une variable qualitative (pour les « deux principales ... ») : part de chaque
# réponse dans chaque sous-population, et rang de la réponse d'après la part pondérée.
repartition <- function(d, code, libelle, variable, par = "milieu", note = "") {
  d <- d[!is.na(d[[variable]]) & d[[variable]] != "", , drop = FALSE]
  reponses <- sort(unique(as.character(d[[variable]])))
  bind_rows(lapply(reponses, function(r) {
    d$.r <- as.numeric(d[[variable]] == r)
    indicateur(d, code, libelle, ".r", par = par, note = note) |> mutate(reponse = r)
  })) |>
    group_by(desagregation, modalite) |>
    mutate(rang = rank(-coalesce(valeur_p, valeur_np), ties.method = "min")) |>
    ungroup()
}
