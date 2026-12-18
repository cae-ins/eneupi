* Lance l'apurement complet de l'ENE-UPI.
*   cd 02_apurement\program
*   & "<chemin>\StataMP-64.exe" /e do "run.do"
* Le log de Stata (run.log) reste dans ce dossier ; le log horodate est dans 02_apurement/logs.
include "parentfile.do"
include "$dofiles/apurement.do"
