# ==============================================================================
# ENE-UPI — pondération : contrôles et fichiers de sortie
# ==============================================================================

deff_kish <- function(w) length(w) * sum(w^2) / sum(w)^2
f <- echantillon$FINAL_CORR_FACTOR
controles <- tribble(
  ~controle, ~valeur, ~conforme,
  "Contraintes en erreur (total nul d'un seul côté)", sum(X_Summary_Table$Error_in_X == "Error"), all(X_Summary_Table$Error_in_X == "."),
  "Écart maximal aux totaux connus", max(abs(X_Summary_Table$Diff_Known_Tot_Final_Est)), max(abs(X_Summary_Table$Diff_Known_Tot_Final_Est)) < 1,
  "Écart entre la somme des poids et le total des chefs d'UPI", sum(echantillon$FINAL_WEIGHT) - TOTAL_CHEFS, abs(sum(echantillon$FINAL_WEIGHT) - TOTAL_CHEFS) < 1,
  "Contraintes de petit effectif", sum(X_Summary_Table$Small_sample_size != "."), all(X_Summary_Table$Small_sample_size == "."),
  "Contraintes dont le facteur moyen sort des seuils", sum(X_Summary_Table$High_corr_factor != "."), all(X_Summary_Table$High_corr_factor == "."),
  "Facteur de calage minimal", min(f), min(f) > BORNES[1] * 1.01,
  "Facteur de calage maximal", max(f), max(f) < BORNES[2] * 0.99,
  "Poids finals manquants ou nuls", sum(!(echantillon$FINAL_WEIGHT > 0)), all(echantillon$FINAL_WEIGHT > 0),
  "Strates à une seule ZD", STRATES_UNE_ZD, STRATES_UNE_ZD == 0
)
bloquants <- c(1, 2, 3, 8)
if (!all(controles$conforme[bloquants])) { print(as.data.frame(controles)); stop("Contrôle bloquant non conforme.", call. = FALSE) }

comparaison <- bind_rows(lapply(c("poids_base", "d_weights_modele", "d_weights_cellules", "FINAL_WEIGHT", "FINAL_WEIGHT_cellules"), function(p) {
  w <- echantillon[[p]]; r <- echantillon$resultat == 1
  tibble(poids = p, somme = sum(w), min = min(w), mediane = median(w), max = max(w), deff_kish = deff_kish(w),
         upi_en_activite = sum(w[r]), part_disparues = 100 * sum(w[!r]) / sum(w),
         part_femmes = 100 * sum(w * (echantillon$femme == 1) * r) / sum(w[r]),
         part_urbain = 100 * sum(w * (echantillon$urbain == 1) * r) / sum(w[r]))
}))

# --------------------------------------------------------------------------- fichier des poids (clé id_upi)
poids <- upi |>
  left_join(select(echantillon, id_upi, FINAL_WEIGHT, FINAL_CORR_FACTOR, FINAL_WEIGHT_cellules, FINAL_CORR_FACTOR_cellules), by = "id_upi") |>
  transmute(id_upi, interview__key, region, branche, employeur, STRATAKEY, PSUKEY, HHKEY, resultat, resolue,
            f_tirage, poids_base, p_hat, classe_propension, f_classe, f_cellule, d_weights_cellules, d_weights,
            FINAL_CORR_FACTOR, FINAL_WEIGHT, FINAL_CORR_FACTOR_cellules, FINAL_WEIGHT_cellules,
            provisoire = as.integer(PROVISOIRE))
stopifnot(!anyDuplicated(poids$id_upi), !anyNA(poids$FINAL_WEIGHT[poids$resolue == 1]))
poids$resultat <- labelled(poids$resultat, c("Répondante" = 1L, "Disparue" = 2L, "Visitée sans résultat" = 3L, "Non visitée" = 4L))
etiquettes <- c(
  interview__key = "Entretien ENE-UPI retenu", branche = "Branche (après regroupement)", employeur = "Chef employeur (CISE-18)",
  resultat = "Résultat de la collecte pour l'UPI", resolue = "UPI résolue (répondante ou disparue)",
  poids_base = "Poids de base (poids ENE-M / taux de sondage)", p_hat = "Propension de réponse estimée",
  classe_propension = "Classe de propension", f_classe = "Facteur de non-réponse, classe de propension",
  f_cellule = "Facteur de non-réponse, cellule branche x statut", d_weights = paste0("Poids avant calage (non-réponse : ", METHODE_NR, ")"),
  d_weights_cellules = "Poids avant calage, cellules (référence)", FINAL_CORR_FACTOR = "Facteur de calage",
  FINAL_WEIGHT = "Poids final calé", FINAL_CORR_FACTOR_cellules = "Facteur de calage (référence)",
  FINAL_WEIGHT_cellules = "Poids final calé, cellules (référence)", provisoire = "Poids provisoire (collecte incomplète)")
for (v in names(etiquettes)) attr(poids[[v]], "label") <- etiquettes[[v]]

dir.create(D_SORTIE, recursive = TRUE, showWarnings = FALSE)
nom <- function(debut, ext) file.path(D_SORTIE, paste0(debut, "_ENE_UPI_", CYCLE, "_", PERIMETRE, ".", ext))
write_dta(poids, nom("poids", "dta"))

base_ponderee <- read_dta(F_APURE) |>
  inner_join(poids |> filter(resultat == 1) |>
               select(interview__key, STRATAKEY, PSUKEY, HHKEY, poids_base, d_weights, FINAL_WEIGHT, FINAL_WEIGHT_cellules, provisoire),
             by = "interview__key")
stopifnot(nrow(base_ponderee) == sum(poids$resultat == 1), !anyDuplicated(base_ponderee$id_upi))
write_dta(base_ponderee, nom("base_ponderee", "dta"))

# Objet de calage, pour 05_precision (comme l'image de calage de l'ENE-M)
saveRDS(list(calib_upi = calib_upi, calib_upi_cellules = calib_upi_cellules, population = population,
             # Base de sondage du périmètre : les totaux de calage sont estimés par l'ENE-M, leur variance se calcule dessus
             cadre = cadre_x |> select(hh2, hh3, hh4, hh8, interview_key, membres_id, pmencor_ind, all_of(noms_x)),
             provisoire = PROVISOIRE,
             libelles_x = setNames(libelles_x, noms_x), version_regenesees = VERSION_REGENESEES), nom("calage", "rds"))

# --------------------------------------------------------------------------- rapport
export <- if (file.exists(F_EXPORT)) trimws(readLines(F_EXPORT, warn = FALSE, encoding = "UTF-8")[1]) else "inconnu"
lisez_moi <- tribble(
  ~rubrique, ~valeur,
  "Export Survey Solutions", export,
  "Périmètre", paste0(PERIMETRE, " (", length(regions), " régions)"),
  "Statut des poids", ifelse(PROVISOIRE, "PROVISOIRES : collecte incomplète, ne pas diffuser", "définitifs"),
  "Total des chefs d'UPI (ENE-M)", format(round(TOTAL_CHEFS), big.mark = " "),
  "UPI tirées / résolues / répondantes", paste(nrow(upi), sum(upi$resolue), sum(upi$resultat == 1), sep = " / "),
  "Non-réponse retenue", METHODE_NR,
  "AUC du modèle de propension", format(round(AUC_MODELE, 3)),
  "UPI disparues", ifelse(DISPARUES_RESOLUES, "résolues : elles gardent leur poids et sortent du champ", "exclues avant correction"),
  "Contrainte sur les employeurs", ifelse(AVEC_EMPLOYEURS, "oui", "non (effectif insuffisant)"),
  "Calage", paste0(CALFUN, ", bornes ", paste(BORNES, collapse = " à "), ", tolérance ", EPSILON),
  "ReGenesees", paste0(VERSION_REGENESEES, " (CAE-INS)")
)
write.xlsx(list(`lisez-moi` = lisez_moi, controles = controles, X_Summary_Table = X_Summary_Table, comparaison = comparaison,
                collecte = par_region, nr_classes = nr_classes, nr_cellules = nr_cellules, nr_modele = nr_coefficients,
                regroupement = table_branches), nom("Rapport_ponderation", "xlsx"), overwrite = TRUE)
