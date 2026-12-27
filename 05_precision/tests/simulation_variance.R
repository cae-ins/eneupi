# Vérification de variance_deux_phases() par simulation : la moyenne des variances estimées doit rejoindre la
# variance observée entre échantillons. Population fictive, plan semblable à celui de l'enquête : grappes, calage de
# la première phase, taux de sondage différent selon le secteur, non-réponse, calage sur des totaux estimés.
#   Rscript 05_precision/tests/simulation_variance.R [répétitions]

fichier <- sub("^--file=", "", grep("^--file=", commandArgs(FALSE), value = TRUE))
racine <- dirname(dirname(dirname(normalizePath(fichier, winslash = "/"))))
suppressPackageStartupMessages({
  library(dplyr)
  library(ReGenesees, lib.loc = Sys.getenv("ENEUPI_R_LIB", unset = file.path(
    racine, "data/r_lib", paste(R.version$major, sub("\\..*$", "", R.version$minor), sep = "."))))
})
source(file.path(racine, "05_precision/fonctions_variance.R"), encoding = "UTF-8")
arg <- commandArgs(TRUE)
B <- if (length(arg)) as.integer(arg[1]) else 400L
set.seed(20261224)

H <- 4; M <- 300; K <- 25; m <- 15     # strates, ZD par strate, personnes par ZD, ZD tirées par strate
pop <- expand.grid(i = 1:K, zd = 1:M, h = 1:H)
pop$PSUKEY <- paste(pop$h, pop$zd)
effet <- rnorm(H * M, 0, 0.6)[as.integer(factor(pop$PSUKEY))]
pop <- pop |> mutate(
  STRATAKEY = h, femme = rbinom(n(), 1, 0.5), chef = rbinom(n(), 1, plogis(-0.6 + effet)),
  agri = rbinom(n(), 1, plogis(-0.3 + effet)), y = exp(1 + 0.5 * agri + effet / 2 + rnorm(n(), 0, 0.5)),
  bin = rbinom(n(), 1, plogis(effet - 0.4 * agri)))
total_sexe <- c(sum(pop$femme), sum(1 - pop$femme))
vrai <- with(pop[pop$chef == 1, ], c(sum(agri), sum(y), mean(bin), sum(y * agri) / sum(agri)))

une <- function(b) {
  zd <- unlist(lapply(1:H, function(h) paste(h, sample(M, m))))
  s1 <- pop[pop$PSUKEY %in% zd, ] |> mutate(d = M / m, F1 = femme, F2 = 1 - femme, across(c(PSUKEY, STRATAKEY), factor))
  p1 <- e.svydesign(s1, ids = ~PSUKEY, strata = ~STRATAKEY, weights = ~d)
  t1 <- pop.template(s1, ~F1 + F2 - 1)
  t1[1, ] <- total_sexe
  c1 <- e.calibrate(p1, t1, calfun = "logit", bounds = c(0.01, 5))
  w1 <- as.numeric(weights(c1))
  base <- which(s1$chef == 1)
  x1 <- data.frame(X1 = s1$agri, X2 = 1 - s1$agri)[base, ]
  taux <- ifelse(s1$agri[base] == 1, 0.5, 1)
  garde <- runif(length(base)) < taux * 0.8            # tirage de la seconde phase, puis réponse à 80 %
  l2 <- base[garde]
  s2 <- cbind(s1[l2, ], x1[garde, ])
  s2$d2 <- w1[l2] / taux[garde] / 0.8
  p2 <- e.svydesign(s2, ids = ~PSUKEY, strata = ~STRATAKEY, weights = ~d2)
  t2 <- pop.template(s2, ~X1 + X2 - 1)
  t2[1, ] <- colSums(w1[base] * x1)
  c2 <- e.calibrate(p2, t2, calfun = "logit", bounds = c(0.01, 5))
  w2 <- as.numeric(weights(c2))
  R1 <- sum(w2 * s2$bin) / sum(w2)
  D <- sum(w2 * s2$agri)
  R2 <- sum(w2 * s2$y * s2$agri) / D
  l <- cbind(s2$agri, s2$y, (s2$bin - R1) / sum(w2), s2$agri * (s2$y - R2) / D)
  v <- variance_deux_phases(c1, c2, l, c("X1", "X2"), x1, base, l2)
  c(sum(w2 * s2$agri), sum(w2 * s2$y), R1, R2, v$variance, v$variance_totaux_connus)
}
# Répétitions réparties sur quelques processeurs, avec un générateur aléatoire par processus
grappe <- parallel::makeCluster(max(1L, min(4L, parallel::detectCores() - 2L)))
parallel::clusterSetRNGStream(grappe, 20261224)
parallel::clusterExport(grappe, c("racine", "pop", "total_sexe", "H", "M", "m", "une"))
invisible(parallel::clusterEvalQ(grappe, {
  suppressPackageStartupMessages({
    library(dplyr)
    library(ReGenesees, lib.loc = Sys.getenv("ENEUPI_R_LIB", unset = file.path(
      racine, "data/r_lib", paste(R.version$major, sub("\\..*$", "", R.version$minor), sep = "."))))
  })
  source(file.path(racine, "05_precision/fonctions_variance.R"), encoding = "UTF-8")
}))
sims <- parallel::parLapply(grappe, seq_len(B), function(b) {
  utils::capture.output(r <- suppressMessages(suppressWarnings(une(b))))
  r
})
parallel::stopCluster(grappe)
sims <- do.call(rbind, sims)

observee <- apply(sims[, 1:4], 2, var)
bilan <- data.frame(
  estimateur = c("total d'une variable de calage", "total de y", "proportion", "moyenne d'un domaine"),
  biais_pct = 100 * (colMeans(sims[, 1:4]) / vrai - 1),
  rapport_variance = colMeans(sims[, 5:8]) / observee,
  rapport_totaux_connus = colMeans(sims[, 9:12]) / observee,
  couverture_95 = 100 * colMeans(abs(sweep(sims[, 1:4], 2, vrai)) <= qt(0.975, H * (m - 1)) * sqrt(sims[, 5:8])))
print(bilan, digits = 3, row.names = FALSE)
tolerance <- 4 * sqrt(2 / B)
if (any(abs(bilan$rapport_variance - 1) > tolerance)) stop("Variance estimée éloignée de la variance simulée.", call. = FALSE)
cat("Simulation conforme (", B, " répétitions, tolérance ", round(tolerance, 2), ").\n", sep = "")
