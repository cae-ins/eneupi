# ENE-UPI — tabulation : indicateurs de la matrice (Matrice_Indicateurs_ENE-UPI.xlsx,
# feuilles INDICATEURS_ENE-UPI, INDICATEUR UPI 2 et Feuil2).
# Sortie : resultats (une ligne par indicateur x désagrégation x modalité) et non_produits.

ST <- c("secteur", "taille")   # désagrégations de la première partie de la matrice
r <- list()

# ---- 1. Effectif des responsables (chefs d'UPI), par sexe et par taille
r$i01a <- indicateur(upi, "I01", "Effectif des responsables : hommes", "chef_homme", den = NULL, par = "ensemble", unite = "effectif")
r$i01b <- indicateur(upi, "I01", "Effectif des responsables : femmes", "chef_femme", den = NULL, par = "ensemble", unite = "effectif")
r$i01c <- indicateur(upi, "I01", "Effectif des responsables", "un", den = NULL, par = "taille", unite = "effectif")

# ---- 2. Volume des emplois (personnes de la main-d'œuvre, chef compris)
r$i02a <- indicateur(mo, "I02", "Volume des emplois par type d'emploi", "un", den = NULL, par = "type_emploi", unite = "effectif")
r$i02b <- indicateur(mo, "I02", "Volume des emplois par secteur d'activité", "un", den = NULL, par = "secteur", unite = "effectif")

# ---- 3. Masse salariale mensuelle par niveau d'étude (hors chef d'UPI)
r$i03 <- indicateur(filter(mo, !est_chef), "I03", "Masse salariale mensuelle par niveau d'étude", "salaire_mois", den = NULL,
                    par = "niveau", unite = "FCFA par mois", note = "Hors chef d'UPI ; rémunération ramenée au mois d'après B9a.")

# ---- 4 et 5. UPI ayant recruté au cours des 12 derniers mois
r$i04 <- indicateur(upi, "I04", "Nombre d'UPI ayant recruté des primo-demandeurs", "a_recrute_primo", den = NULL, par = ST, unite = "effectif",
                    note = "B20 ; 12 derniers mois (la matrice dit 3 mois). B20 n'est posée correctement qu'à partir de la version 4.")
r$i05 <- indicateur(upi, "I05", "Nombre d'UPI ayant recruté hors primo-demandeurs", "a_recrute_hors_primo", den = NULL, par = ST, unite = "effectif",
                    note = "B19 - B20 ; 12 derniers mois.")
r$i05b <- indicateur(upi, "I05b", "Nombre d'UPI ayant recruté (tous recrutements)", "a_recrute", den = NULL, par = ST, unite = "effectif",
                     note = "B19 ; ajouté car B20 n'est pas renseignée.")

# ---- 6 et 7. Postes vacants
r$i06 <- indicateur(upi, "I06", "Taux de vacance d'emploi", "postes_vacants", den = "postes_total", par = ST,
                    note = "Postes vacants (H1e) / (effectif actuel A8b + postes vacants).")
r$i07 <- indicateur(upi, "I07", "Nombre de postes vacants", "postes_vacants", den = NULL, par = ST, unite = "effectif")

# ---- 8 et 9. Intentions
r$i08 <- indicateur(upi, "I08", "Proportion d'UPI prévoyant des recrutements", "prevoit_recrutement", par = ST, note = "H2a = Oui.")
r$i09 <- indicateur(upi, "I09", "Proportion d'UPI prévoyant des départs", "prevoit_depart", par = ST,
                    note = "Approximation : H3a = réduire le nombre de salariés en cas de baisse de la demande.")

# ---- Indicateurs par milieu de résidence
r$i10 <- indicateur(upi, "I10", "Effectif moyen des UPI au démarrage des activités", "effectif_depart", par = "milieu", unite = "personnes",
                    note = paste0("A8a ; valeurs au-delà de ", A8A_MAX, " écartées."))
r$i11 <- indicateur(upi, "I11", "Pourcentage d'UPI ayant de l'électricité", "a_electricite", par = "milieu",
                    note = "Définition du pilote : charge d'électricité déclarée en D3 (UPI qui paient l'électricité), parmi les UPI ayant répondu à D3.")
r$i12 <- indicateur(upi, "I12", "Pourcentage d'UPI travaillant à domicile", "a_domicile", par = "milieu", note = "A2a = 6 ou 7.")
r$i13 <- indicateur(upi, "I13", "Pourcentage d'UPI dirigées par des femmes", "chef_femme", par = "milieu")
r$i14 <- repartition(upi, "I14", "Pourcentage d'UPI par secteur", "secteur", par = "milieu",
                     note = "A1a quand elle est renseignée (version 4 du questionnaire) ; sinon branche à l'ENE-M ou type d'activité déclaré.")
r$i15 <- repartition(upi, "I15", "Deux principales sources du capital au démarrage", "A9a_lib", par = "milieu")
r$i16 <- indicateur(filter(mo, !est_chef), "I16", "Pourcentage de la main-d'œuvre non apparentée au chef d'UPI", "non_apparente", par = "milieu",
                    note = "B4 = 5, parmi la main-d'œuvre hors chef d'UPI.")
r$i17 <- indicateur(mo, "I17", "Pourcentage de jeunes de moins de 15 ans dans la main-d'œuvre", "moins_15", par = "milieu")
r$i18 <- indicateur(mo, "I18", "Pourcentage de femmes dans la main-d'œuvre", "femme", par = "milieu")
r$i19 <- indicateur(upi, "I19", "Capital moyen investi au démarrage", "capital_depart", par = "milieu", unite = "FCFA",
                    note = "A9b, montant déclaré, non actualisé.")
r$i20 <- repartition(origines, "I20", "Deux principales origines des matières premières et marchandises", "origine", par = "milieu",
                     note = "Une ligne par produit acheté (D1h, D2h, D3h).")

# ---- Valeur ajoutée (mensuelle, provisoire)
note_va <- paste("Provisoire. VA = ventes du dernier mois (C1) - achats de marchandises du commerce (D2f), matières premières,",
                 "intrants des services, de l'élevage, de l'aquaculture, de la pêche et de l'agriculture (D1A8_montant si D1A7 = Oui), charges d'exploitation,",
                 "ramenés au mois. Intrants de sylviculture non déduits (montant non collecté).",
                 if (VA_EXIGER_ACHATS_COMPLETS) "UPI écartées quand un achat n'a pas de valeur (entretiens des versions 1 et 2 du questionnaire)."
                 else "Achats sans valeur non déduits (entretiens des versions 1 et 2) : valeur ajoutée surestimée pour ces UPI.",
                 "UPI écartées aussi quand les consommations dépassent", VA_RATIO_CI_MAX, "fois les ventes.")
r$i21 <- indicateur(upi, "I21", "Valeur ajoutée totale", "va_mois", den = NULL, par = c("milieu", "secteur"), unite = "FCFA par mois", note = note_va)
r$i22 <- indicateur(upi, "I22", "Valeur ajoutée moyenne par personne de la main-d'œuvre", "va_mois", den = "main_oeuvre",
                    par = c("milieu", "secteur"), unite = "FCFA par mois", note = note_va)
r$i23 <- indicateur(filter(upi, capital_depart > 0), "I23", "Valeur ajoutée moyenne par unité de capital", "va_mois", den = "capital_depart",
                    par = "secteur", unite = "FCFA par FCFA de capital", note = paste(note_va, "Capital = A9b > 0."))

# ---- Enregistrement, impôts, crédit
r$i24 <- repartition(upi, "I24", "Deux principales raisons du non-enregistrement", "H8c_lib", par = "milieu", note = "H8c.")
r$i25 <- repartition(upi, "I25", "Deux principaux intérêts de se faire enregistrer", "H8d_lib", par = "milieu", note = "H8d.")
r$i26 <- indicateur(upi, "I26", "Pourcentage d'UPI qui paient des impôts ou taxes", "paie_impot", par = "milieu",
                    note = "A10 de 1 à 7 ; « ne sait pas » exclu.")
r$i27 <- indicateur(upi, "I27", "Pourcentage d'UPI prêtes à payer des impôts", "pret_a_payer", par = "milieu",
                    note = "H9a = Oui, rapporté à toutes les UPI (celles qui paient déjà comptent au dénominateur).")
r$i28 <- repartition(upi, "I28", "Deux principales utilisations d'un crédit potentiel", "G6_lib", par = "milieu", note = "G6, UPI souhaitant un crédit.")

# ---- UPI disparues (toutes les UPI visitées dont on connaît le sort)
r$i29 <- indicateur(visites, "I29", "Pourcentage d'UPI disparues", "disparue", par = "milieu", note = "UPI_2 = Non, parmi UPI_2 = Oui ou Non.")

resultats <- bind_rows(r) |>
  mutate(reponse = if ("reponse" %in% names(bind_rows(r))) reponse else NA_character_) |>
  select(code, indicateur, desagregation, modalite, reponse, any_of("rang"), unite, n, valeur_np, valeur_p, note)

non_produits <- tribble(
  ~indicateur, ~raison,
  "Pourcentage d'UPI ayant un WC ou des latrines", "Question absente du questionnaire 2026.",
  "Pourcentage d'UPI ayant accès à un système d'évacuation des déchets", "Question absente du questionnaire 2026.",
  "Durée moyenne d'années d'études réussies par la main-d'œuvre", "B5 donne un niveau, pas un nombre d'années : table de passage à fournir.",
  "Pourcentage de la main-d'œuvre formée dans un cadre formel", "Question absente au niveau de la personne (G1b porte sur l'UPI).",
  "Valeur actuelle du capital / investissements de l'année", "Seul le montant de départ (A9b) est collecté ; pas de module équipement.",
  "UPI ayant recruté des primo-demandeurs", "Calculé, mais B20 n'était pas posée dans les versions 1 et 2 du questionnaire (condition corrigée en version 4) : rappels à intégrer.",
  "Valeur ajoutée des UPI de sylviculture", "Le montant des intrants achetés (D1E8) n'est pas demandé ; aucune UPI concernée à ce jour.",
  "Feuilles Indicateurs_Clés et Stats Non Reponses", "Concernent l'enquête auprès des entreprises formelles (variables EMH, DE, FA), pas l'ENE-UPI."
)
