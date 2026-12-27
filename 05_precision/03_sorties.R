# ==============================================================================
# ENE-UPI — précision : contrôles et fichiers de sortie
# ==============================================================================

# Contrôle externe : avec des totaux supposés connus, le calcul doit redonner ReGenesees (svystatTM, svystatR)
calculees <- !is.na(resultats$std_error_totaux_connus)
temoins <- c(head(which(calculees & resultats$statistic == "total"), 3), head(which(calculees & resultats$statistic != "total"), 5))
ecart_regenesees <- max(vapply(temoins, function(i) {
  s <- specs[[i]]
  plan <- calib_upi
  plan$variables$t_num <- s$num
  se <- if (is.null(s$den)) {
    SE(svystatTM(plan, ~t_num))
  } else {
    plan$variables$t_den <- s$den
    SE(svystatR(plan, ~t_num, ~t_den))
  }
  abs(as.numeric(unlist(se)) * echelle[i] / resultats$std_error_totaux_connus[i] - 1)
}, numeric(1)))

variances_valides <- all(is.finite(variances$variance)) && all(variances$variance >= 0)
qualite <- tribble(
  ~controle, ~valeur, ~statut,
  "Chefs d'UPI raccordés à l'objet de calage de l'ENE-M", length(lien1), "OK",
  "Écart relatif maximal des poids ENE-M", ecart_poids_enem, "OK",
  "Écart relatif maximal des poids ENE-UPI", ecart_poids_upi, "OK",
  "Écart relatif aux erreurs-types de ReGenesees (totaux connus)", ecart_regenesees, ifelse(ecart_regenesees < 1e-6, "OK", "FAIL"),
  "Variances calculées", nrow(variances), ifelse(variances_valides, "OK", "FAIL"),
  "UPI de la tabulation sans poids (non rattachées à la liste tirée)", n_sans_poids, ifelse(n_sans_poids == 0, "OK", "WARN"),
  "Estimations", nrow(resultats), "INFO",
  "Estimations diffusables selon les règles", sum(resultats$diffusion_status == "DIFFUSABLE"), "INFO"
)
if (any(qualite$statut == "FAIL")) {
  print(as.data.frame(qualite))
  stop("Contrôle bloquant non conforme.", call. = FALSE)
}

# --------------------------------------------------------------------------- tables
dir.create(D_SORTIE, recursive = TRUE, showWarnings = FALSE)
sortie <- function(debut, ext) file.path(D_SORTIE, paste0(debut, "_ENE_UPI_", PERIODE, ".", ext))
write_parquet(resultats, sortie("precision", "parquet"))
write_parquet(qualite, sortie("qualite", "parquet"))

lisez_moi <- tribble(
  ~rubrique, ~contenu,
  "Statut", ifelse(isTRUE(calage$provisoire), "PROVISOIRE : collecte incomplète, ne pas diffuser", "Définitif"),
  "Périmètre", PERIMETRE,
  "std_error", "Erreur-type en deux phases : tient compte du fait que les totaux de calage sont estimés par l'ENE-M",
  "std_error_totaux_connus", "Erreur-type de ReGenesees si ces totaux étaient connus sans erreur ; pour comparaison seulement",
  "reliability", paste0("A : CV de moins de ", CV_WARNING_PERCENT, " % ; B : moins de ", CV_UNRELIABLE_PERCENT, " % ; C : au-delà ; ND : non disponible"),
  "ci_low, ci_high", paste0("Intervalle à ", 100 * NIVEAU_CONFIANCE, " %, loi ", CONFIDENCE_INTERVAL_QUANTILE, " ; jamais tronqué (voir ci_out_of_bounds)"),
  "diffusion_status", paste0("Règle ", DIFFUSION_RULE, " : au moins ", MINIMUM_N, " UPI, au moins ", MINIMUM_PSU, " ZD, fiabilité A ou B"),
  "n_unweighted, n_upi, n_psu", "Observations utilisées ; UPI contributrices ; ZD du domaine",
  "Non pris en compte", "Aléa du modèle de non-réponse ; erreurs de mesure"
)
classeur <- createWorkbook()
feuilles <- list(`lisez-moi` = lisez_moi, precision = resultats, qualite = qualite)
entete <- createStyle(textDecoration = "bold", fgFill = "#1F3864", fontColour = "#FFFFFF")
for (n in names(feuilles)) {
  addWorksheet(classeur, n)
  writeData(classeur, n, feuilles[[n]], withFilter = n == "precision", headerStyle = entete)
  freezePane(classeur, n, firstRow = TRUE)
}
setColWidths(classeur, "lisez-moi", 1:2, c(28, 100))
setColWidths(classeur, "qualite", 1:3, c(65, 15, 10))
setColWidths(classeur, "precision", c(3, 6, 7), c(50, 20, 40))
if (!isTRUE(saveWorkbook(classeur, sortie("precision", "xlsx"), overwrite = TRUE, returnValue = TRUE)))
  stop("Classeur non écrit (ouvert dans Excel ?) : ", sortie("precision", "xlsx"), call. = FALSE)

# --------------------------------------------------------------------------- figure des CV
ensemble <- resultats |>
  filter(modalite %in% c("Ensemble", "Côte d'Ivoire"), is.na(reponse), !is.na(cv_percent)) |>
  distinct(code, indicateur, .keep_all = TRUE)
figure <- ggplot(mutate(ensemble, nom = paste(code, substr(indicateur, 1, 60))), aes(x = reorder(nom, cv_percent), y = cv_percent)) +
  geom_col(fill = "#1B5E7A", width = 0.7) +
  geom_hline(yintercept = CV_WARNING_PERCENT, colour = "#E69F00", linetype = "dashed") +
  geom_hline(yintercept = CV_UNRELIABLE_PERCENT, colour = "#D55E00", linetype = "dashed") +
  coord_flip() + theme_minimal() +
  labs(title = paste0("Précision, ensemble du périmètre (", PERIMETRE, if (isTRUE(calage$provisoire)) ", provisoire", ")"),
       x = NULL, y = "Coefficient de variation (%)")
ggsave(sortie("cv", "png"), figure, width = 10, height = 6.5, dpi = 200, bg = "white")

# --------------------------------------------------------------------------- manifeste
write_json(list(
  periode = PERIODE, provisoire = isTRUE(calage$provisoire), cree_le_utc = format(Sys.time(), tz = "UTC", usetz = TRUE),
  methode = "Linéarisation de Taylor, estimateur calé en deux phases, grappes ultimes (ZD) de l'ENE-M",
  regenesees = as.character(packageVersion("ReGenesees", lib.loc = LIB_REGENESEES)),
  intrants = lapply(list(calage = F_CALAGE, poids = F_POIDS, calage_enem = F_IMAGE_ENEM),
                    function(f) list(fichier = basename(f), md5 = unname(tools::md5sum(f)))),
  options = list(confidence_interval_quantile = CONFIDENCE_INTERVAL_QUANTILE, diffusion_rule = DIFFUSION_RULE,
                 zero_estimate_policy = ZERO_ESTIMATE_POLICY, cv_warning_percent = CV_WARNING_PERCENT,
                 cv_unreliable_percent = CV_UNRELIABLE_PERCENT, minimum_n = MINIMUM_N, minimum_psu = MINIMUM_PSU),
  lignes = nrow(resultats),
  fichiers = basename(c(sortie("precision", "parquet"), sortie("precision", "xlsx"), sortie("qualite", "parquet"), sortie("cv", "png")))
), file.path(D_SORTIE, paste0("manifest_", PERIODE, ".json")), auto_unbox = TRUE, pretty = TRUE)
capture.output(sessionInfo(), file = file.path(D_SORTIE, "sessionInfo.txt"))
