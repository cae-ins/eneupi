# ==============================================================================
# ENE-UPI — précision : variance d'un estimateur calé, sondage en deux phases
#
# L'estimateur calé d'un total s'écrit
#   somme_s2 w2 l  =  somme_s2 w2 e  +  somme_s1 w1 x'B
# s1 : base de sondage (chefs d'UPI de l'ENE-M, poids w1) ; s2 : UPI résolues (poids calés w2) ; e : résidu de l
# sur les variables de calage x ; B : coefficients. Le second terme vient des totaux de calage, estimés par
# l'ENE-M et non connus. Tout se ramène à un total de l'échantillon ENE-M, somme_s1 w1 v, avec
#   v = x'B + (w2 / w1) e   (e = 0 hors de s2 ; v = 0 pour les personnes qui ne sont pas chefs d'UPI)
# dont la variance se calcule par l'objet de calage de l'ENE-M : résidus sur ses 180 contraintes, totaux par ZD,
# dispersion entre ZD dans chaque région (grappes ultimes, tirage avec remise au premier degré).
# ==============================================================================

variance_grappes <- function(contributions, zd, strate) {
  zd <- as.character(zd)
  u <- rowsum(contributions, zd, reorder = FALSE)
  h <- as.character(strate[match(rownames(u), zd)])
  n <- table(h)
  if (any(n < 2)) stop("Strate à une seule ZD : variance non estimable.", call. = FALSE)
  centre <- u - rowsum(u, h)[h, , drop = FALSE] / as.numeric(n[h])
  unname(colSums(centre^2 * as.numeric(n[h] / (n[h] - 1))))
}

residus <- function(objet, valeurs) {
  noms <- sprintf("lin_%05d", seq_len(ncol(valeurs)))
  colnames(valeurs) <- noms
  objet$variables[noms] <- as.data.frame(valeurs)
  e <- get.residuals(objet, reformulate(noms), scale = "no")
  matrix(as.numeric(e), nrow(valeurs), ncol(valeurs))
}

# calib1, calib2 : objets cal.analytic de l'ENE-M et de l'ENE-UPI ; l : matrice des variables linéarisées (lignes
# de calib2) ; x1 : variables de calage des unités de s1 ; lien1, lien2 : lignes de calib1 des unités de s1 et de s2.
variance_deux_phases <- function(calib1, calib2, l, noms_x, x1, lien1, lien2, bloc = 100L) {
  stopifnot(inherits(calib1, "cal.analytic"), inherits(calib2, "cal.analytic"),
            nrow(l) == nrow(calib2$variables), !anyNA(l), !anyNA(lien1), !anyNA(lien2),
            !anyDuplicated(lien1), !anyDuplicated(lien2), all(lien2 %in% lien1))
  w1 <- as.numeric(weights(calib1))
  w2 <- as.numeric(weights(calib2))
  x2 <- as.matrix(calib2$variables[noms_x])
  x1 <- as.matrix(x1[, noms_x])
  blocs <- split(seq_len(ncol(l)), ceiling(seq_len(ncol(l)) / bloc))
  bind_rows(lapply(blocs, function(k) {
    lk <- unname(l[, k, drop = FALSE])
    # Mise à l'échelle : les variables linéarisées d'un taux et d'un total en francs n'ont pas le même ordre de grandeur
    echelle <- apply(abs(lk), 2, max)
    echelle[echelle == 0] <- 1
    lk <- sweep(lk, 2, echelle, "/")
    e <- residus(calib2, lk)
    ajuste <- lm.fit(x2, lk - e)
    if (ajuste$rank < ncol(x2) || max(abs(ajuste$residuals)) > 1e-6)
      stop("Les résidus de calage ne correspondent pas aux variables de calage.", call. = FALSE)
    v <- matrix(0, length(w1), length(k))
    v[lien1, ] <- x1 %*% matrix(ajuste$coefficients, ncol = length(k))
    v[lien2, ] <- v[lien2, , drop = FALSE] + e * (w2 / w1[lien2])
    # Identité : le total ENE-M de v redonne le total calé de l
    ecart <- abs(colSums(w1 * v) - colSums(w2 * lk)) / (colSums(w2 * abs(lk)) + 1e-12)
    if (max(ecart) > 1e-5) stop("Décomposition en deux phases inexacte : écart ", max(ecart), call. = FALSE)
    n <- length(w2)
    N <- sum(w2)
    moyenne <- colSums(w2 * lk) / N
    tibble(
      variance = variance_grappes(w1 * residus(calib1, v), calib1$variables$PSUKEY, calib1$variables$STRATAKEY) * echelle^2,
      # Même calcul que l'ENE-M (totaux de calage supposés connus) : pour comparaison
      variance_totaux_connus = variance_grappes(w2 * e, calib2$variables$PSUKEY, calib2$variables$STRATAKEY) * echelle^2,
      # Sondage aléatoire simple de même taille : dénominateur de l'effet de plan
      variance_sas = colSums(w2 * sweep(lk, 2, moyenne)^2) / N * n / (n - 1) * N * (N - n) / n * echelle^2
    )
  }))
}
