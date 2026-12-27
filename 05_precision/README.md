# 05 — Précision

Erreurs-types, intervalles de confiance, coefficients de variation et effets de plan des indicateurs de
`04_tabulation`, sur le modèle du dépôt `ENE_PRECISION_ESTIMATION`.

## Lancer

```powershell
python scripts/minio/eneupi_minio.py download-precision     # image de calage de l'ENE-M
& "C:\Program Files\R\R-4.5.3\bin\Rscript.exe" 05_precision/run.R
```

À lancer après `03_ponderation/run.R`, avec le même `ENEUPI_PERIMETRE` (`phase1` ou `national`).

| Script | Rôle |
|---|---|
| `00_parametres.R` | chemins, règles de fiabilité et de diffusion |
| `fonctions_variance.R` | variance d'un estimateur calé en deux phases |
| `01_plans.R` | objets de calage de l'ENE-UPI et de l'ENE-M, raccordement par `INDKEY` |
| `02_estimations.R` | indicateurs de `04_tabulation` avec les poids calés, erreurs-types, règles de diffusion |
| `03_sorties.R` | contrôles, tables, figure, manifeste |
| `tests/simulation_variance.R` | vérification de la formule par simulation |

## Méthode

Repris de l'ENE-M : objet `cal.analytic` exigé (jamais de plan simplifié), linéarisation de Taylor propre à chaque
domaine, résidus de calage, totaux par ZD, dispersion entre ZD dans chaque région, classes A, B, C selon le CV,
intervalles jamais tronqués.

**Différence avec l'ENE-M.** L'ENE-M est calée sur des projections de population, supposées connues. L'ENE-UPI est
calée sur les effectifs de chefs d'UPI, que l'ENE-M estime. Avec la formule de l'ENE-M, l'effectif total des chefs
d'UPI aurait une erreur-type nulle. La variance porte donc sur les deux phases : pour un total de `l`,

    v = x'B + (w2 / w1) e

où `x` désigne les variables de calage, `B` leurs coefficients, `e` le résidu (nul pour les UPI non répondantes),
`w1` le poids ENE-M et `w2` le poids calé. Le total de `v` sur les chefs d'UPI de l'ENE-M redonne l'estimation ; sa
variance se calcule avec l'objet de calage de l'ENE-M (180 contraintes, ZD, régions). Le tirage des UPI agricoles et
la non-réponse sont compris dans la dispersion entre ZD. `std_error_totaux_connus` garde la formule de l'ENE-M, pour comparaison.

**Personnes et produits.** Les indicateurs sur la main-d'œuvre ou les achats sont ramenés à l'UPI (sommes du
numérateur et du dénominateur), puis traités comme des rapports de totaux. Les seuils d'effectif portent sur les UPI.

**Options.** Plus strictes que les réglages par défaut de l'ENE-M, qui préservent des chiffres déjà publiés : loi de
Student, diffusion à partir de 30 UPI, 10 ZD et une fiabilité A ou B, estimations nulles déclarées non estimables.

## Limites

- Les probabilités de réponse estimées sont traitées comme fixes.
- Les ZD sont traitées comme tirées avec remise dans la région, comme à l'ENE-M ; le tirage préalable des
  sous-préfectures n'est pas pris en compte.
- Le pourcentage d'UPI disparues (I29) porte sur les UPI résolues ; dans `04_tabulation`, il compte aussi les
  entretiens partiels.

## Sorties

Dans `data/sorties/precision/<cycle>/<périmètre>/` : `precision_…parquet` et `.xlsx`, `qualite_…parquet`,
`cv_…png`, `manifest_…json`, `sessionInfo.txt`. À publier dans `gold/eneupi/<cycle>/precision/` quand les poids sont définitifs.
