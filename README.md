# ENE-UPI — Enquête Nationale sur l'Emploi auprès des Unités de Production Informelle

Code de l'ENE-UPI (ANStat, Cellule d'Analyses Économiques) : tirage, apurement, pondération,
tabulation et précision. Les données ne sont **jamais** versionnées : elles circulent par MinIO
(bucket `dom-ddi`, préfixe `eneupi`).

## Dispositif

- Enquête annuelle, en deux phases (schéma 1-2) : les chefs d'UPI sont repérés dans le module
  Emploi de l'ENE-M, puis leur unité est enquêtée une seule fois, en face-à-face (CAPI).
- Premier cycle (2026) : base = ménages de l'ENE-M du **T1 2026** ; collecte du 15 décembre 2026
  au 16 janvier 2027, 17 équipes.
- Chef d'UPI : employeur ou travailleur à son compte (CISE-18, groupes 1-2), emploi principal,
  dont l'unité est informelle selon la règle de formalité du 5/11/2026 (`formalite_A1_production`,
  EP14b, EP20, EP22, EP24).
- Échantillon : toutes les UPI non agricoles ; UPI agricoles (section A de la CIAP) tirées par
  tirage systématique à probabilités égales, après tri par région, classe CIAP, milieu et ZD.
- Pondération : poids ENE-M × inverse du taux de sondage, correction de la non-réponse
  (branche × statut), calage sur les effectifs de chefs d'UPI du module Emploi.

La note méthodologique détaillée est produite par `docs/note_methodologique/`.

## Structure

| Dossier | Contenu | État |
|---|---|---|
| `01_tirage/` | Base de sondage et tirage des UPI (`UPI_SELECTION.do`) | fait (cycle 2026) |
| `02_apurement/` | Apurement des données de collecte, qualité des interrogations | contrôles en place, corrections à valider |
| `03_ponderation/` | Poids de base, non-réponse, calage (ReGenesees CAE-INS) | essai sur la phase 1 |
| `04_tabulation/` | Indicateurs de la matrice (R) | fait sur le poids de base, valeur ajoutée provisoire |
| `05_precision/` | Erreurs types, CV, intervalles de confiance | essai sur la phase 1 |
| `questionnaire/` | Questions filtres ajoutées au CAPI (bloc A0, A10) | proposé |
| `docs/` | Générateur de la note méthodologique | fait |
| `contrats/eneupi.yaml` | Contrat de données : où se trouve chaque jeu dans MinIO | fait |
| `scripts/minio/` | Entrées-sorties MinIO | fait |

## Couches MinIO (`s3://dom-ddi/<couche>/eneupi/<cycle>/`)

| Couche | Sous-préfixes | Contenu |
|---|---|---|
| `staging` | `tirage/`, `brutes/` | base de sondage et liste tirée ; exports bruts de collecte |
| `bronze` | `upi/` | exports Survey Solutions normalisés |
| `silver` | `apure/`, `poids/` | données apurées ; poids |
| `gold` | `base_ponderee/`, `base_indicateurs/`, `indicateurs/`, `precision/` | produits finaux |

## Lancer le tirage

```powershell
# identifiants : .env à la racine (voir .env.example) ou ENE_MINIO_ENV=<chemin d'un .env existant>
python scripts/minio/eneupi_minio.py init            --cycle 2026 --dry-run   # préfixes
python scripts/minio/eneupi_minio.py download-tirage --cycle 2026             # entrées ENE-M
cd 01_tirage
& "<chemin>\StataMP-64.exe" /e do "UPI_SELECTION.do"                          # Stata 17
cd ..
python scripts/minio/eneupi_minio.py upload-tirage   --cycle 2026 --dry-run   # puis sans --dry-run
```

Entrées : `gold/enem/T1_2026/base_indicateurs/Traite_26T1.dta`,
`bronze/enem/T1_2026/menage/QM_S0_identification.dta`,
`bronze/enem/T1_2026/individu/INDIV_S3_emploi_principal.dta`.

Le tirage est reproductible (graine fixée 20261208) : **ne pas changer la graine une fois la liste
diffusée.**

## Clés de liaison avec l'ENE-M

`interview_key` + `membres_id` (passage du T1 2026, = `interview__key` / `membres__id` des bases
brutes) ; `v1interviewkey` + `membre_id_v1` (première interrogation du ménage). Ne pas utiliser
`HHKEY`, `INDKEY` ni `cle_individu`, qui ne suivent pas les mêmes unités d'un trimestre à l'autre.

## Données personnelles

La liste tirée contient des noms, téléphones et coordonnées GPS. Elle ne doit pas sortir de
MinIO et des postes de l'équipe ; le `.gitignore` exclut tout fichier de données.
