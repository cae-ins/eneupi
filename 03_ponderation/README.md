# 03 — Pondération

Poids des UPI, calculés en R avec ReGenesees (version CAE-INS) et les pratiques de la pondération de
l'ENE-M (dépôt `enem_weight_nv`).

## Lancer

```powershell
& "C:\Program Files\R\R-4.5.3\bin\Rscript.exe" 03_ponderation/run.R
```

À lancer après l'apurement. Périmètre dans la variable d'environnement `ENEUPI_PERIMETRE` :

- `phase1` (défaut) : cinq régions de la première phase de collecte, totaux de ces cinq régions. Poids d'essai ;
- `national` : 33 régions, totaux nationaux. Refusé tant qu'une région n'a aucune UPI résolue.

## Installer ReGenesees (CAE-INS)

Version 2.5.1 ou plus de <https://github.com/cae-ins/ReGenesees>, dans une bibliothèque propre au projet
(`data/r_lib/<version de R>`, ou `ENEUPI_R_LIB`), pour ne pas remplacer la version de la bibliothèque personnelle :

```r
dir.create("data/r_lib/4.5", recursive = TRUE)
install.packages("<chemin>/ReGenesees_2.5.1.zip", lib = "data/r_lib/4.5", repos = NULL, type = "win.binary")
```

Cette version n'écrit rien dans `.GlobalEnv` : le statut du calage se lit dans `attr(objet, "ecal.status")`.

## Méthode

| Script | Étape |
|---|---|
| `00_parametres.R` | chemins, périmètre, choix de méthode |
| `01_poids_base.R` | poids de base (poids ENE-M / taux de sondage), résultat de collecte par UPI |
| `02_non_reponse.R` | correction de la non-réponse, deux méthodes |
| `03_calage.R` | plan de sondage, totaux connus, calage, `X_Summary_Table` |
| `04_sorties.R` | contrôles, fichiers, rapport |

1. **Poids de base** : `pmencor_ind / f_tirage` ; taux de 1 (non agricole) ou 2 250 / 4 650 (agricole).
2. **Non-réponse** : `d_weights` vient d'un modèle de propension en cinq classes, méthode de production de
   l'ENE-M depuis le T1 2026. Les cellules branche × statut du plan initial donnent la référence,
   `d_weights_cellules`. Les deux ne se cumulent jamais (`METHODE_NR`).
3. **Calage** : effectif des chefs d'UPI de la base de sondage par branche, plus l'effectif des employeurs ;
   un seul domaine, pas de croisement avec la région. Strates régionales, ZD unités primaires, ménages au second degré.

Règles :

- **UPI disparues** : unités résolues. Elles gardent leur part du total et sortent du champ des indicateurs ; la
  somme des poids des répondantes estime donc les UPI du T1 2026 encore en activité (`DISPARUES_RESOLUES`).
- **Petits effectifs** : une branche de moins de 30 UPI résolues rejoint son groupe parent (`PARENTS`) ; la
  contrainte sur les employeurs n'est posée qu'à partir de 30 employeurs résolus.
- **Entretiens multiples** : premier entretien complet, comme dans `04_tabulation`.
- **UPI non visitées** : traitées comme non-réponse ; tant qu'il en reste, les poids sont marqués `provisoire`.

## Sorties

Dans `data/sorties/ponderation/<cycle>/<périmètre>/` : `poids_…dta` (clé `id_upi`, toutes les UPI tirées ;
`FINAL_WEIGHT`, `FINAL_WEIGHT_cellules`), `base_ponderee_…dta` (répondantes), `calage_…rds` (objet calé, pour
`05_precision`), `Rapport_ponderation_…xlsx`. À publier dans `silver/eneupi/<cycle>/poids/` et
`gold/eneupi/<cycle>/base_ponderee/` quand les poids sont définitifs.