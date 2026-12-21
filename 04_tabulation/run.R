# ENE-UPI — tabulation : lance la préparation, le calcul et l'export des indicateurs.
#   Rscript 04_tabulation/run.R
# Sortie : data/sorties/tabulation/Indicateurs_ENE_UPI_<export>.xlsx

arguments <- commandArgs(FALSE)
fichier <- sub("^--file=", "", arguments[grep("^--file=", arguments)])
DOSSIER <- if (length(fichier)) dirname(normalizePath(fichier, winslash = "/")) else getwd()

for (script in c("00_parametres.R", "01_base_analyse.R", "02_indicateurs.R")) {
  source(file.path(DOSSIER, script), encoding = "UTF-8")
}

export <- if (file.exists(F_EXPORT)) trimws(readLines(F_EXPORT, warn = FALSE, encoding = "UTF-8")[1]) else "export_inconnu"
horodatage <- regmatches(export, regexpr("[0-9]{8}T[0-9]{4}Z$", export))
if (!length(horodatage)) horodatage <- format(Sys.time(), "%Y%m%dT%H%M")

# --------------------------------------------------------------------------- mises en forme
arrondi <- function(x, unite) ifelse(unite %in% c("%", "personnes"), round(x, 1), ifelse(unite == "FCFA par FCFA de capital", round(x, 3), round(x)))
long <- resultats |> mutate(valeur_np = arrondi(valeur_np, unite), valeur_p = arrondi(valeur_p, unite))

# Tableau par milieu, à la manière de la feuille « INDICATEUR UPI 2 » ; pour les répartitions,
# seules les deux premières réponses au niveau national sont gardées.
premieres <- long |> filter(desagregation == "milieu", modalite == "Côte d'Ivoire", !is.na(reponse), rang <= 2) |> distinct(code, reponse)
milieu <- long |> filter(desagregation == "milieu") |>
  filter(is.na(reponse) | code == "I14" | paste(code, reponse) %in% paste(premieres$code, premieres$reponse)) |>
  mutate(ligne = ifelse(is.na(reponse), indicateur, paste0(indicateur, " : ", reponse)),
         modalite = factor(modalite, levels = NIVEAUX_MILIEU))
en_colonnes <- function(valeur) {
  milieu |> select(code, ligne, unite, modalite, v = all_of(valeur)) |> arrange(modalite) |>
    pivot_wider(names_from = modalite, values_from = v) |> arrange(code)
}

lisez_moi <- tribble(
  ~rubrique, ~valeur,
  "Export Survey Solutions", export,
  "Entretiens dans la base apurée", as.character(nrow(apure)),
  "UPI retenues pour les indicateurs", as.character(nrow(upi)),
  "dont sans poids (non rattachées à la liste tirée)", as.character(sum(is.na(upi$poids))),
  "dont sans secteur", as.character(sum(is.na(upi$secteur))),
  "Entretiens partiels inclus", ifelse(INCLURE_PARTIELS, "oui", "non"),
  "Unités formelles exclues", ifelse(EXCLURE_FORMELLES, "oui", paste0("non (", sum(upi$UPI_secteur %in% 1), " unités formelles gardées)")),
  "Doublons d'UPI retirés", as.character(n_doublons),
  "Source du secteur", SOURCE_SECTEUR,
  "Secteur : liste tirée et type d'activité déclaré en désaccord", as.character(sum(upi$secteur_tirage != upi$secteur_upi, na.rm = TRUE)),
  "Sexe du chef : main-d'œuvre (B4 = 1) et ENE-M en désaccord", as.character(sum(upi$n_chefs_liste == 1 & upi$sexe_chef_roster != upi$sexe_tirage, na.rm = TRUE)),
  "Effectifs au démarrage écartés (A8a aberrant)", as.character(sum(upi$A8a > A8A_MAX, na.rm = TRUE)),
  "Secteur tiré de A1a (version 4 du questionnaire)", as.character(sum(!is.na(upi$secteur_a1a))),
  "UPI écartées de la valeur ajoutée (consommations aberrantes)", as.character(sum(upi$va_aberrante)),
  "UPI dont un achat n'a pas de valeur (versions 1 et 2 du questionnaire)", paste0(sum(upi$achats_incomplets), ifelse(VA_EXIGER_ACHATS_COMPLETS, " : écartées de la valeur ajoutée", " : gardées, valeur ajoutée surestimée")),
  "UPI retenues pour la valeur ajoutée", as.character(sum(!is.na(upi$va_mois))),
  "UPI à valeur ajoutée négative", as.character(sum(upi$va_mois < 0, na.rm = TRUE)),
  "Personnes de la main-d'œuvre", as.character(nrow(mo)),
  "Poids", paste0(VAR_POIDS, " (liste tirée) : poids de base, sans correction de la non-réponse ni calage"),
  "valeur_np", "valeur non pondérée",
  "valeur_p", "valeur pondérée. Proportions et moyennes : utilisables. Totaux et effectifs : NON extrapolables à la population.",
  "n", "nombre d'observations utilisées (UPI, personnes ou produits selon l'indicateur)",
  "Taille", paste(names(SEUILS_TAILLE), "à partir de", SEUILS_TAILLE, "personnes (A8b)", collapse = " ; ")
)

# --------------------------------------------------------------------------- export
dir.create(D_SORTIE, recursive = TRUE, showWarnings = FALSE)
sortie <- file.path(D_SORTIE, paste0("Indicateurs_ENE_UPI_", horodatage, ".xlsx"))
classeur <- createWorkbook()
entete <- createStyle(textDecoration = "bold", fgFill = "#1F3864", fontColour = "#FFFFFF", wrapText = TRUE)
feuilles <- list(`lisez-moi` = lisez_moi, indicateurs = long, milieu_pondere = en_colonnes("valeur_p"),
                 milieu_non_pondere = en_colonnes("valeur_np"), milieu_n = en_colonnes("n"), non_produits = non_produits)
for (nom in names(feuilles)) {
  addWorksheet(classeur, nom)
  writeData(classeur, nom, feuilles[[nom]], headerStyle = entete)
  setColWidths(classeur, nom, cols = seq_along(feuilles[[nom]]), widths = "auto")
  freezePane(classeur, nom, firstRow = TRUE)
}
setColWidths(classeur, "indicateurs", cols = c(2, 11), widths = c(55, 80))
saveWorkbook(classeur, sortie, overwrite = TRUE)

cat(sprintf("%d UPI retenues (%d sans poids), %d personnes de la main-d'oeuvre.\n", nrow(upi), sum(is.na(upi$poids)), nrow(mo)))
cat(sprintf("%d lignes de résultats, %d indicateurs. Classeur : %s\n", nrow(long), n_distinct(long$code), sortie))
