# Note méthodologique

`Note_Methodologique_ENE_UPI.tex` est la note en vigueur, sur le plan de la note de l'ENE-M. Elle succède à la
méthodologie du 8 décembre 2026 et décrit les traitements tels qu'ils sont programmés (étapes 01 à 05).
Compiler depuis ce dossier, trois passes, auxiliaires hors du dépôt, puis copier le PDF ici (les PDF sont ignorés par git) :
`xelatex -output-directory=<dossier temporaire> Note_Methodologique_ENE_UPI.tex`.

Police : Aptos, avec Fira Math pour les formules. Lancer une fois `preparer_polices.ps1`, qui copie Aptos du cache de
Microsoft 365 vers `polices/` (hors git, police non redistribuable). Sans ce dossier, la note se compile avec TeX Gyre Heros.

Note précédente : `gen_methodologie.py` part de la note V8 (`Methodologie_UPI_V8.docx`, non versionnée, dossier
`ENEUPI_NOTE_DIR`) et réécrit les sections 3 à 8 et l'annexe. Les effectifs sont lus dans
`data/sorties/tirage/2026/Base_UPI_cadre.dta` : lancer d'abord le tirage. Mettre ensuite à jour le
sommaire dans Word (Références > Mettre à jour la table) et exporter en PDF.
