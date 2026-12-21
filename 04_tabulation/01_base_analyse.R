# ENE-UPI — tabulation : base d'analyse.
# Produit : upi (une ligne par UPI retenue), visites (toutes les UPI visitées, pour le taux de
# disparition), mo (une ligne par personne de la main-d'œuvre), origines (une ligne par matière
# première ou marchandise achetée). Chaque table porte poids, milieu3, secteur, taille et un = 1.

lire <- function(fichier, ...) {
  if (!file.exists(fichier)) stop("Fichier absent : ", fichier, call. = FALSE)
  read_dta(fichier, ...)
}
libelle <- function(x) as.character(as_factor(x))
vide_na <- function(x) { x <- zap_labels(x); if (is.numeric(x)) x[x %in% c(-999999999)] <- NA; x }

apure <- lire(F_APURE)
tiree <- lire(F_TIREE, col_select = any_of(c("id_upi", VAR_POIDS, "milieu", "hh1", "branche1", "sexe")))

# --------------------------------------------------------------------------- liste tirée
tiree <- tiree |>
  transmute(id_upi = as.numeric(id_upi),
            poids = as.numeric(.data[[VAR_POIDS]]),
            milieu_tirage = libelle(milieu),
            district_tirage = as.numeric(hh1),
            branche_tirage = libelle(branche1),
            sexe_tirage = as.numeric(sexe))

# --------------------------------------------------------------------------- rosters
roster <- function(nom) lire(file.path(D_ROSTERS, paste0(nom, ".dta")))

mo_brut <- roster("mainoeuvre") |> mutate(across(where(is.numeric), vide_na))
chefs <- mo_brut |> filter(B4 == 1) |> group_by(interview__key) |>
  summarise(n_chefs_liste = n(), sexe_chef_roster = first(as.numeric(B2)), .groups = "drop")

postes <- roster("Poste_New") |> group_by(interview__key) |>
  summarise(postes_vacants = sum(as.numeric(H1e), na.rm = TRUE), .groups = "drop")

somme_roster <- function(nom, expression, sortie) {
  roster(nom) |> mutate(across(where(is.numeric), vide_na)) |> group_by(interview__key) |>
    summarise("{sortie}" := sum({{ expression }}, na.rm = TRUE), .groups = "drop")
}
# Consommations intermédiaires ramenées au mois
ci_industrie <- somme_roster("matieres_premires_industrie", D1f_1 / 3, "ci_matieres")       # valeur sur 3 mois
ci_services  <- somme_roster("Dep_produits_services", D3f / 3, "ci_services")                # valeur sur 3 mois
ci_elevage   <- somme_roster("Intrants_elevage", (coalesce(D1B2, 0) + coalesce(D1B3, 0) + coalesce(D1B4, 0) +
                                                  coalesce(D1B5, 0) + coalesce(D1B7, 0)) / 12, "ci_elevage")  # valeur sur 12 mois
# Intrants de l'aquaculture (montants sur 12 mois) et de la pêche (montants par sortie x sorties par mois x mois de
# pêche sur 12 mois). Survey Solutions exporte ces tableaux dans les fichiers de production de même source.
zero <- function(x) coalesce(x, 0)
ci_aquaculture <- somme_roster("Prod_aquaculture", (zero(D1C2) + zero(D1C3) + zero(D1C4) + zero(D1C5) + zero(D1C6) + zero(D1C8)) / 12, "ci_aquaculture")
ci_peche <- somme_roster("Prod_peche_continentale", (zero(D1D2) + zero(D1D3) + zero(D1D4) + zero(D1D5) + zero(D1D6)) * zero(C1DC3) * zero(C1DC2) / 12, "ci_peche")
# Achats de marchandises du commerce : valeur du dernier mois (D2f = D2c x D2d x D2e), vide avant la version 4
ci_commerce <- roster("Dep_produits_commerce") |> mutate(across(where(is.numeric), vide_na)) |> group_by(interview__key) |>
  summarise(ci_commerce = sum(D2f, na.rm = TRUE), achats_sans_valeur = sum(is.na(D2f)), .groups = "drop")
# Intrants agricoles achetés (D1A7 = Oui) : montant sur 12 mois, demandé à partir de la version 4.
# La question s'affiche aussi pour les intrants non achetés : le montant n'est retenu que si D1A7 = Oui.
intrants_agricoles <- roster("Intrant_agricole") |> mutate(across(where(is.numeric), vide_na))
if (!"D1A8_montant" %in% names(intrants_agricoles)) intrants_agricoles$D1A8_montant <- NA_real_
ci_agricole <- intrants_agricoles |> filter(D1A7 %in% 1) |>
  mutate(montant = ifelse(D1A8_montant %in% NE_SAIT_PAS, NA, D1A8_montant)) |> group_by(interview__key) |>
  summarise(ci_agricole = sum(montant, na.rm = TRUE) / 12, intrants_sans_montant = sum(is.na(montant)), .groups = "drop")
ci_charges   <- roster("charges_fixes") |> mutate(across(where(is.numeric), vide_na)) |>
  filter(charges_fixes__id %in% CHARGES_CI) |>
  mutate(mensuel = D3f_1 * unname(MENSUEL_CHARGE[as.character(D3b_1)])) |>
  group_by(interview__key) |>
  summarise(ci_charges = sum(mensuel, na.rm = TRUE), charges_sans_periodicite = sum(is.na(mensuel) & !is.na(D3f_1) & D3f_1 > 0), .groups = "drop")

# --------------------------------------------------------------------------- UPI
classe_taille <- function(effectif) {
  cut(effectif, breaks = c(SEUILS_TAILLE, Inf), labels = names(SEUILS_TAILLE), right = FALSE)
}

base <- apure |>
  mutate(A9a_lib = libelle(A9a), H8c_lib = libelle(H8c), H8d_lib = libelle(H8d), G6_lib = libelle(G6)) |>
  mutate(across(where(is.numeric), vide_na)) |>
  mutate(id_upi = as.numeric(id_upi)) |>
  left_join(tiree, by = "id_upi") |>
  left_join(chefs, by = "interview__key") |>
  left_join(postes, by = "interview__key") |>
  left_join(ci_industrie, by = "interview__key") |> left_join(ci_services, by = "interview__key") |>
  left_join(ci_elevage, by = "interview__key") |> left_join(ci_charges, by = "interview__key") |>
  left_join(ci_commerce, by = "interview__key") |> left_join(ci_agricole, by = "interview__key") |>
  left_join(ci_aquaculture, by = "interview__key") |> left_join(ci_peche, by = "interview__key") |>
  mutate(
    un = 1,
    # Milieu : celui de la liste tirée, à défaut celui du questionnaire (R1f, R1a)
    urbain = case_when(milieu_tirage == "Urbain" ~ TRUE, milieu_tirage == "Rural" ~ FALSE, R1f == 1 ~ TRUE, R1f == 2 ~ FALSE),
    abidjan = coalesce(district_tirage, as.numeric(R1a)) == 101,
    milieu3 = factor(case_when(urbain & abidjan ~ "Abidjan", urbain ~ "Autres urbains", !urbain ~ "Rural"),
                     levels = c("Abidjan", "Autres urbains", "Rural")),
    # Secteur : réponse à A1a (version 4) ; sinon branche de l'emploi principal à l'ENE-M ; à défaut, type d'activité
    # déclaré à l'ENE-UPI quand il est unique (Activites : 1 à 5 primaire, 6 transformation, 7 commerce, 8 services)
    secteur_a1a = unname(c(`1` = "Agriculture", `2` = "Industrie", `3` = "Commerce", `4` = "Services")[as.character(as.numeric(A1a))]),
    agri_upi = pmax(Activites__1, Activites__2, Activites__3, Activites__4, Activites__5, na.rm = TRUE),
    n_types = agri_upi + Activites__6 + Activites__7 + Activites__8,
    secteur_upi = case_when(n_types != 1 ~ NA_character_, agri_upi == 1 ~ "Agriculture", Activites__6 == 1 ~ "Industrie",
                            Activites__7 == 1 ~ "Commerce", Activites__8 == 1 ~ "Services"),
    secteur_tirage = recode(branche_tirage, "Autre service" = "Services", .default = branche_tirage),
    secteur = factor(if (SOURCE_SECTEUR == "upi") coalesce(secteur_a1a, secteur_upi, secteur_tirage) else coalesce(secteur_a1a, secteur_tirage, secteur_upi),
                     levels = NIVEAUX_SECTEUR),
    effectif_depart = ifelse(A8a > A8A_MAX, NA, A8a),
    taille = classe_taille(A8b),
    # Sexe du chef : personne codée chef (B4 = 1) dans la main-d'œuvre si elle est unique, sinon sexe à l'ENE-M
    sexe_chef = factor(case_when(n_chefs_liste == 1 & sexe_chef_roster == 1 ~ "Hommes", n_chefs_liste == 1 & sexe_chef_roster == 2 ~ "Femmes",
                                 sexe_tirage == 1 ~ "Hommes", sexe_tirage == 2 ~ "Femmes"), levels = c("Hommes", "Femmes")),
    chef_femme = as.numeric(sexe_chef == "Femmes"),
    chef_homme = as.numeric(sexe_chef == "Hommes"),
    # Local, recrutements, postes
    a_domicile = as.numeric(A2a %in% c(6, 7)) + ifelse(is.na(A2a), NA, 0),
    postes_vacants = case_when(H1a == 2 ~ 0, H1a == 1 ~ coalesce(postes_vacants, 0)),
    postes_total = A8b + postes_vacants,
    prevoit_recrutement = as.numeric(H2a == 1),
    prevoit_depart = as.numeric(H3a == 1),
    a_recrute = as.numeric(B19 > 0),
    # B20 n'est posée que si B19 > 0 (version 4) : sans recrutement, pas de primo-demandeur recruté
    a_recrute_primo = case_when(B19 == 0 ~ 0, TRUE ~ as.numeric(B20 > 0)),
    a_recrute_hors_primo = case_when(B19 == 0 ~ 0, TRUE ~ as.numeric(B19 - B20 > 0)),
    # Électricité : charge d'électricité déclarée en D3 (définition du pilote), parmi les UPI ayant répondu à D3
    a_electricite = as.numeric(D3__4 == 1),
    # Fiscalité
    paie_impot = case_when(A10 %in% 1:7 ~ 1, A10 == 8 ~ 0),
    pret_a_payer = as.numeric(H9a == 2),
    # Valeur ajoutée mensuelle (provisoire) : ventes du dernier mois moins consommations intermédiaires
    ca_mois = C1,
    ci_mois = coalesce(ci_matieres, 0) + coalesce(ci_services, 0) + coalesce(ci_elevage, 0) + coalesce(ci_charges, 0) +
      coalesce(ci_commerce, 0) + coalesce(ci_agricole, 0) + coalesce(ci_aquaculture, 0) + coalesce(ci_peche, 0),
    achats_incomplets = coalesce(achats_sans_valeur, 0L) + coalesce(intrants_sans_montant, 0L) > 0,
    va_aberrante = !is.na(ca_mois) & ci_mois > VA_RATIO_CI_MAX * ca_mois,
    va_mois = ifelse(va_aberrante | (VA_EXIGER_ACHATS_COMPLETS & achats_incomplets), NA, ca_mois - ci_mois),
    capital_depart = A9b
  )

visites <- base |> filter(UPI_2 %in% c(1, 2)) |> mutate(disparue = as.numeric(UPI_2 == 2))

statuts <- if (INCLURE_PARTIELS) c(1, 2) else 1
upi <- base |> filter(statut_upi %in% statuts)
if (EXCLURE_FORMELLES) upi <- upi |> filter(!UPI_secteur %in% 1)
# Une UPI enquêtée deux fois ne compte qu'une fois : on garde le premier entretien
n_doublons <- sum(duplicated(upi$id_upi) & !is.na(upi$id_upi))
upi <- upi |> arrange(interview__key) |> filter(is.na(id_upi) | !duplicated(id_upi))

# --------------------------------------------------------------------------- main-d'œuvre
contexte <- upi |> select(interview__key, poids, un, milieu3, secteur, taille, R3)
mo <- mo_brut |> inner_join(contexte, by = "interview__key") |>
  mutate(
    annee_entretien = suppressWarnings(as.numeric(substr(R3, 1, 4))),
    age = coalesce(as.numeric(B3a), ifelse(B3bA %in% c(8888, NA), NA, annee_entretien - B3bA)),
    moins_15 = as.numeric(age < 15),
    femme = as.numeric(B2 == 2),
    est_chef = B4 == 1,
    non_apparente = as.numeric(B4 == 5),
    type_emploi = factor(case_when(B7 == 1 ~ "Permanents", B7 == 2 ~ "Temporaires"), levels = c("Permanents", "Temporaires")),
    niveau = factor(case_when(B5 == 1 ~ "Aucun", B5 == 2 ~ "Primaire", B5 %in% 3:7 ~ "Secondaire", B5 %in% 8:11 ~ "Supérieur"),
                    levels = c("Aucun", "Primaire", "Secondaire", "Supérieur")),
    salaire_mois = B9 * unname(MENSUEL_SALAIRE[as.character(B9a)])
  )

# Effectif réellement listé, pour la valeur ajoutée par personne
upi <- upi |> left_join(count(mo, interview__key, name = "n_listes"), by = "interview__key") |>
  mutate(main_oeuvre = coalesce(n_listes, A8b))

# --------------------------------------------------------------------------- origine des achats
origines <- bind_rows(
  roster("matieres_premires_industrie") |> transmute(interview__key, origine = libelle(D1h_1)),
  roster("Dep_produits_commerce") |> transmute(interview__key, origine = libelle(D2h)),
  roster("Dep_produits_services") |> transmute(interview__key, origine = libelle(D3h))
) |> inner_join(contexte, by = "interview__key")
