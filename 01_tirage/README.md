# 01 — Base de sondage et tirage des UPI

`UPI_SELECTION.do` (Stata 17, lancé depuis ce dossier) :

1. lit les entrées téléchargées de MinIO dans `../data/entrees/enem/T1_2026/` ;
2. classe la formalité de l'unité et de l'emploi avec `formalite_A1_production` (règle du 5/11/2026,
   EP14b conservée ; seule la syntaxe a été corrigée) ;
3. retient comme chefs d'UPI les employeurs et travailleurs à leur compte (CISE 1-2) dont l'unité est
   informelle (`A1_secteur == 2`), au titre de l'emploi principal ;
4. garde toutes les UPI non agricoles et tire 2 250 UPI agricoles (section A de la CIAP, code corrigé
   `codeciapactivit_`) par tirage systématique à probabilités égales, après tri par région, classe CIAP
   (7 caractères), milieu et ZD ; graine 20261208 ;
5. calcule le poids de base (`pmencor_ind` / taux de sondage) ;
6. ajoute contacts, GPS et adresse du lieu de travail (bases brutes de l'ENE-M) ;
7. écrit `Base_UPI_cadre.dta`, `Base_UPI_tiree.dta` et `UPI_tirees.xlsx` dans
   `../data/sorties/tirage/2026/`, à publier dans `staging/eneupi/2026/tirage/`.

Résultat du cycle 2026 : base de 8 438 UPI (3 788 non agricoles, 4 650 agricoles) ; 6 038 UPI tirées.
