# 02 — Apurement

Apurement des exports Survey Solutions de l'ENE-UPI, dans le style des do-files de l'ENE-M
(un do-file par section, quatre contrôles par question, rapports Excel gardés par `count if`).
Aucune donnée n'est corrigée à ce stade : les anomalies sont comptées, exportées et notées au bilan.

## Lancer

```powershell
python 02_apurement/tools/telecharger_export.py       # export frais (données Stata + paradonnées) depuis Survey Solutions
# l'export est dans data/entrees/survey_data/<export>/ ; le plus récent est pris par défaut
cd 02_apurement\program
& "<chemin>\StataMP-64.exe" /e do "run.do"      # Stata 17 ; log : run.log et 02_apurement/logs/
cd ..\..
python 02_apurement/tools/qualite_interrogations.py   # qualité des interrogations (données + paradonnées)
python 02_apurement/tools/rapport_erreurs.py          # rapport d'erreurs Word par équipe, pour les chefs d'équipe
python 02_apurement/tools/extraire_codification.py    # classeurs à coder (CIAP, CITP, produits, « autres ») dans data/sorties/codification
python 02_apurement/tools/envoyer_rapport.py          # aperçu du courriel ; --essai (à soi-même) ou --envoyer (paramètres MAIL_ dans .env)
python 02_apurement/tools/rejeter_entretiens.py       # classeur des rejets proposés (data/sorties/rejets), sans toucher au serveur
#   puis, après relecture du classeur : --verifier --fichier <classeur> (lecture seule), --executer --fichier <classeur> (rejet)
#   identifiants Survey Solutions dans .env (SUSO_URL, SUSO_WORKSPACE, SUSO_API_USER, SUSO_API_PASSWORD), jamais dans le code
python 02_apurement/tools/liste_rappels.py            # entretiens des versions 1 et 2 à compléter par rappel (data/sorties/rappels)
python docs/defauts_questionnaire/gen_defauts_questionnaire.py   # note Word des défauts du questionnaire (constats du 18/12/2026)
```

Variables d'environnement facultatives : `ENEUPI_BASE_DIR` (racine du dépôt), `ENEUPI_CYCLE` (2026),
`ENEUPI_EXPORT` (nom du dossier d'export), `ENEUPI_FICHIER_PRINCIPAL` (`ENE_UPI_2026.dta`).

## Ordre du pipeline (`program/apurement.do`)

| Étape | Do-file | Rôle |
|---|---|---|
| 1 | `00-initialisation_brute_depuis_staging.do` | copie l'export vers `data/apurement/brute`, efface les sorties précédentes |
| 2 | `00-protections_sauvegarde_brute.do`, `00-outils_apurement.do` | `save_brute_upi_safe`, `bilan_ajout`, `integrer_recodage_autre` |
| 3 | `00-formalite_upi.do` | **l'unité est-elle bien informelle ?** règle du 05/11/2026, secteur seul → `UPI_secteur` |
| 4 | `00-rattachement_liste_tiree.do` | `id_upi` de la liste tirée, doublons |
| 5 | `00-statut_entretien.do` | `statut_upi` (complet, partiel, UPI disparue, refus…) |
| 6 | `01-traitement_autres.do` | export des « Autre à préciser », intégration des recodages rendus |
| 7 | `standard_db.do` | une base par section, une copie par roster |
| 8 | `sections.do` → `01-UPI_S*.do` | contrôles par question, fichier principal puis rosters |
| 9 | `Fusion.do`, `99-bilan_anomalies.do` | base finale, bilan des anomalies |

`01-UPI_S*.do`, `01-traitement_autres.do`, `standard_db.do` et `sections.do` sont **générés** par
`tools/generer_sections.py` à partir du questionnaire de l'export (`Questionnaire/content.zip`) :
conditions d'activation, modalités, validations. Ne pas les modifier à la main ; les règles de
vraisemblance s'ajoutent dans le dictionnaire `REGLES` du générateur, avec leur source
(`questionnaire` ou `metier_propose`), puis on régénère. À refaire quand le questionnaire change de version.

## Versions du questionnaire

Un export Survey Solutions porte sur une seule version du questionnaire. Quand il est republié en cours
de collecte, les entretiens se répartissent entre les versions :

- `telecharger_export.py` exporte toutes les versions sous le même horodatage (un « lot ») et supprime
  du disque les exports précédents (`--garder-anciens` pour les conserver) ;
- `00-initialisation_brute_depuis_staging.do` empile les fichiers des versions du lot ; la variable
  `version_questionnaire` dit de quelle version vient chaque entretien ; une variable passée de texte à
  nombre prend le type de la version la plus récente ;
- `generer_sections.py` lit le questionnaire de chaque version du lot : un entretien n'est contrôlé
  qu'avec les conditions de sa version. **À relancer dès qu'une nouvelle version apparaît.**

**Contrôle de E2a dans les versions 1 à 4.** La validation du CAPI sur E2a (origine des fonds) y est
mal écrite : elle affiche un message d'erreur sur des réponses correctes. Une erreur Survey Solutions
sur E2a dans ces versions n'est donc pas forcément une erreur grave et ne justifie pas, à elle seule,
un rejet ni un rappel : aucune donnée n'est perdue. L'apurement refait le bon contrôle
(`Erreur_E2a_coh` : banque ou microfinance citée alors que E1a indique « rien reçu » ou « jamais
demandé ») et c'est lui qui fait foi. La validation est corrigée dans la « Vers 11 » de Designer
(20/12/2026), pas encore importée dans Headquarters à cette date.

Pour des exports faits à la main (horodatages différents), lister les dossiers dans `ENEUPI_EXPORT`
(et `ENEUPI_PARADATA`), séparés par des espaces.

## Points propres à l'ENE-UPI

- **Formalité.** Correspondance avec la règle de l'ENE-M : EP14b → `A4a0_1`, EP20 → `A4a0_3`,
  EP22 → `A4a0_4`, EP24_1/EP24_2 → `A4a0_7` ∈ {1, 2}. `A4a0_5` (compte contribuable) et `A4a0_6` (CNPS)
  ne sont pas retenus, comme dans la règle. Les unités formelles sont signalées, pas supprimées.
- **`cle_UPI` est la clé du ménage** de l'ENE-M, pas celle de l'UPI : plusieurs UPI tirées par ménage.
  Le rattachement à `id_upi` passe par le nom du chef d'UPI (`nom_upi` contre `m0` de la liste tirée).
  Les cas incertains se tranchent dans `data/entrees/codification/rattachement_manuel.xlsx`
  (colonnes `interview__key`, `id_upi`).
- **Recodage des « Autre à préciser »** : `data/entrees/codification/autres/<variable>_recode.xlsx`
  (colonnes `interview__key`, `code_valide`). Sans fichier, rien n'est recodé.

## Dossiers (tous sous `data/`, ignoré par git)

| Dossier | Contenu |
|---|---|
| `data/entrees/survey_data/<export>/` | export Survey Solutions, jamais modifié |
| `data/entrees/para_data/<export>/` | paradonnées |
| `data/entrees/codification/` | fichiers rendus par la supervision et les codeurs |
| `data/apurement/brute`, `standard` | copie de travail, bases intermédiaires |
| `data/sorties/apurement/` | `ENE_UPI_<cycle>_apure.dta`, `standard/`, `rosters/`, `bilan_anomalies.dta` |
| `data/sorties/apurement/document/` | rapports Excel par section, `bilan_anomalies.xlsx` |
| `data/sorties/qualite/` | classeur de qualité des interrogations |

## Reste à faire

Décider du sort des unités formelles et des doublons ; valider les règles `metier_propose` avant d'en
faire des corrections ; contrôles de cohérence avec les réponses de l'ENE-M ; versement dans MinIO
(`bronze/eneupi/<cycle>/upi/`, `silver/eneupi/<cycle>/apure/`).
