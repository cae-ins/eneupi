************Lancement de tous les programmes d'apurement de l'ENE-UPI********************
* A lancer apres parentfile.do (ou par run.do, qui enchaine les deux).

*Initialisation*
include "$dofiles/00-initialisation_brute_depuis_staging.do"  // Copie de travail des donnees brutes, sorties precedentes effacees

include "$dofiles/00-protections_sauvegarde_brute.do" // Commande de sauvegarde securisee (save_brute_upi_safe)

include "$dofiles/00-outils_apurement.do" // Commandes bilan_ajout et integrer_recodage_autre

///////////////////////////////////////////////***CONTROLES GLOBAUX AVANT LES SECTIONS***************************************//////////////////////

include "$dofiles/00-formalite_upi.do" // PREMIER CONTROLE : l'unite est-elle bien informelle ? (regle du 05/11/2026, secteur seul)

include "$dofiles/00-rattachement_liste_tiree.do" // Rattachement de chaque entretien a une UPI tiree (id_upi), doublons

include "$dofiles/00-statut_entretien.do" // Resultat de la visite (complet, partiel, UPI disparue, refus...)

*** Dofiles prealables

include "$dofiles/01-traitement_autres.do" // Export des « Autre a preciser » et integration des recodages rendus

include "$dofiles/standard_db.do" // Standardisation : une base par section, une copie par roster

///////////////////////////////////////////////***DOFILES DES SECTIONS***************************************//////////////////////

include "$dofiles/sections.do" // S0, SA, SB, SC, SD, SE, SG, SH, SI, SJ, SDI, SK

///////////////////////////////////////////////***FUSION ET BILAN***************************************//////////////////////

include "$dofiles/Fusion.do" // Base finale (une ligne par entretien) et rosters annexes

include "$dofiles/99-bilan_anomalies.do" // Classeur recapitulatif des anomalies par section, variable et etape

*===============Finalisation des Logs=============*
display "Fin du processus d'apurement."
cap log close
