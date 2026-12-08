# 02 — Apurement (à faire)

Entrées : exports de collecte dans `staging/eneupi/<cycle>/brutes/`. Sorties : `bronze/eneupi/<cycle>/upi/`
(exports normalisés) puis `silver/eneupi/<cycle>/apure/`.

À prévoir : rattachement à la liste tirée par `id_upi` / `interview_key` + `membres_id` ; statut de
l'entretien (réalisé, refus, UPI disparue, non retrouvée) ; traitement des UPI avec `UPI_HORS_CHAMP = 1`
(hors champ ou erreur de déclaration) ; contrôles de cohérence avec les réponses de l'ENE-M.
