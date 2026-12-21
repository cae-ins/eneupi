# 04 — Tabulation

Indicateurs de la matrice `Matrice_Indicateurs_ENE-UPI.xlsx` (feuilles `INDICATEURS_ENE-UPI`,
`INDICATEUR UPI 2`, `Feuil2`), calculés en R sur la base apurée.

## Lancer

```powershell
& "C:\Program Files\R\R-4.5.3\bin\Rscript.exe" 04_tabulation/run.R
```

À lancer après l'apurement (`02_apurement/program/run.do`). Sortie :
`data/sorties/tabulation/Indicateurs_ENE_UPI_<export>.xlsx` (feuilles `lisez-moi`, `indicateurs`,
`milieu_pondere`, `milieu_non_pondere`, `milieu_n`, `non_produits`).

| Script | Rôle |
|---|---|
| `00_parametres.R` | chemins, conventions de méthode, fonctions `estimer`, `indicateur`, `repartition` |
| `01_base_analyse.R` | tables `upi`, `visites`, `mo` (main-d'œuvre), `origines` ; variables dérivées |
| `02_indicateurs.R` | un appel par indicateur ; liste des indicateurs non produits |
| `run.R` | enchaîne les trois scripts et écrit le classeur |

## Entrées

- `data/sorties/apurement/ENE_UPI_<cycle>_apure.dta` et les rosters de `data/apurement/brute` ;
- `data/sorties/tirage/<cycle>/Base_UPI_tiree.dta` : poids de base, milieu, branche, sexe du chef.

## Conventions (dans `00_parametres.R`, à valider)

- **Champ** : entretiens complets ; les unités formelles selon la règle du 05/11/2026 sont gardées
  tant que leur sort n'est pas décidé (`EXCLURE_FORMELLES`).
- **Poids** : `poids_base` de la liste tirée. Sans correction de la non-réponse ni calage
  (`03_ponderation`) : proportions et moyennes utilisables, totaux non extrapolables.
- **Milieu** : Abidjan = urbain du district d'Abidjan ; autres urbains ; rural.
- **Secteur** : réponse à A1a quand elle existe (version 4 du questionnaire) ; sinon branche de l'emploi
  principal à l'ENE-M (`SOURCE_SECTEUR`), à remplacer par la CIAP codée de A1.
- **Électricité** : définition du pilote, charge d'électricité déclarée en D3 (UPI qui paient l'électricité).
- **Taille** : d'après l'effectif actuel A8b (`SEUILS_TAILLE`) ; la matrice ne donne pas de seuils.
- **Valeur ajoutée** : mensuelle et provisoire. Ventes du dernier mois (C1) moins achats de marchandises
  du commerce (D2f), matières premières, intrants des services, de l'élevage et de l'agriculture
  (`D1A8_montant`, retenu seulement si D1A7 = Oui), charges d'exploitation. Les versions 1 et 2 du
  questionnaire ne donnent ni D2f ni `D1A8_montant` : les UPI dont un achat n'a pas de valeur sont
  écartées (`VA_EXIGER_ACHATS_COMPLETS`) tant que les rappels ne sont pas intégrés. Les intrants de
  sylviculture ne sont pas déduits (montant non demandé).
- **Valeurs aberrantes** : écartées par deux seuils (`A8A_MAX`, `VA_RATIO_CI_MAX`), comptées dans `lisez-moi`.

Reste à faire : formalité selon l'OIT (`UPI_FORMELLE_OIT`), précision des estimations
(`05_precision`), versement dans `gold/eneupi/<cycle>/indicateurs/`.
