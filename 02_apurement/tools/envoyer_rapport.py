"""Envoie par courriel le dernier rapport d'erreurs de l'ENE-UPI, en pièce jointe.

Sans option, le script n'envoie rien : il affiche le message tel qu'il partirait.

    python 02_apurement/tools/envoyer_rapport.py                 # aperçu, aucun envoi
    python 02_apurement/tools/envoyer_rapport.py --essai         # envoi à l'expéditeur seul
    python 02_apurement/tools/envoyer_rapport.py --envoyer       # envoi aux destinataires

Paramètres dans .env à la racine du dépôt (voir .env.example), jamais dans le code :
    MAIL_SMTP_HOST       serveur d'envoi (ex. smtp.gmail.com, smtp.office365.com)
    MAIL_SMTP_PORT       587 par défaut (connexion chiffrée par STARTTLS) ; 465 pour SSL direct
    MAIL_USER            compte d'envoi
    MAIL_PASSWORD        mot de passe du compte (pour Gmail : un « mot de passe d'application »)
    MAIL_EXPEDITEUR      adresse affichée, si différente de MAIL_USER
    MAIL_DESTINATAIRES   adresses séparées par des virgules
    MAIL_COPIE           facultatif, adresses en copie
"""
from __future__ import annotations

import argparse
import os
import smtplib
import ssl
import sys
from email.message import EmailMessage
from pathlib import Path

from docx import Document

RACINE = Path(__file__).resolve().parents[2]
DOCUMENT = RACINE / "data/sorties/apurement/document"
TYPE_DOCX = ("application", "vnd.openxmlformats-officedocument.wordprocessingml.document")


def lire_env() -> dict[str, str]:
    env: dict[str, str] = {}
    fichier = RACINE / ".env"
    if fichier.is_file():
        for ligne in fichier.read_text(encoding="utf-8").splitlines():
            ligne = ligne.strip()
            if ligne and not ligne.startswith("#") and "=" in ligne:
                k, v = ligne.split("=", 1)
                env[k.strip()] = v.strip().strip('"').strip("'")
    env.update({k: v for k, v in os.environ.items() if k.startswith("MAIL_")})
    return env


def adresses(texte: str) -> list[str]:
    return [a.strip() for a in texte.replace(";", ",").split(",") if a.strip()]


def composer(rapport: Path, expediteur: str, destinataires: list[str], copie: list[str]) -> EmailMessage:
    doc = Document(rapport)
    titre = doc.paragraphs[0].text.strip()
    resume = doc.paragraphs[1].text.strip()
    # tableau de synthèse du rapport : chef d'équipe, agent, entretiens réalisés, entretiens avec erreur, erreurs
    par_equipe: dict[str, int] = {}
    for ligne in doc.tables[0].rows[1:]:
        cellules = [c.text.strip() for c in ligne.cells]
        par_equipe[cellules[0]] = par_equipe.get(cellules[0], 0) + int(cellules[4] or 0)
    lignes = [f"  - {equipe} : {n} erreur(s)" for equipe, n in sorted(par_equipe.items(), key=lambda x: -x[1])]
    corps = "\n".join([
        "Bonjour,", "",
        "Veuillez trouver ci-joint le rapport d'erreurs de collecte de l'ENE-UPI.", "",
        resume, "",
        "Erreurs par équipe :", *lignes, "",
        "Chaque chef d'équipe trouvera dans le rapport le tableau de son équipe : numéro de l'entretien, agent, "
        "variable, valeur saisie et observation. Les entretiens concernés sont à corriger avec le chef d'UPI puis à renvoyer.", "",
        "Cordialement,",
    ])
    message = EmailMessage()
    message["Subject"] = f"{titre} ({rapport.stem[-14:-6]})"
    message["From"] = expediteur
    message["To"] = ", ".join(destinataires)
    if copie:
        message["Cc"] = ", ".join(copie)
    message.set_content(corps)
    message.add_attachment(rapport.read_bytes(), maintype=TYPE_DOCX[0], subtype=TYPE_DOCX[1], filename=rapport.name)
    return message


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--rapport", type=Path, help="fichier à envoyer (par défaut : le rapport d'erreurs le plus récent)")
    ap.add_argument("--envoyer", action="store_true", help="envoyer aux destinataires de MAIL_DESTINATAIRES")
    ap.add_argument("--essai", action="store_true", help="envoyer à l'expéditeur seul, pour vérifier la configuration")
    a = ap.parse_args()

    rapports = sorted(DOCUMENT.glob("Rapport_erreurs_*.docx"), key=lambda f: f.stat().st_mtime)
    rapport = a.rapport or (rapports[-1] if rapports else None)
    if rapport is None or not rapport.is_file():
        sys.exit("Aucun rapport d'erreurs : lancer d'abord rapport_erreurs.py.")
    env = lire_env()
    expediteur = env.get("MAIL_EXPEDITEUR") or env.get("MAIL_USER", "")
    destinataires, copie = adresses(env.get("MAIL_DESTINATAIRES", "")), adresses(env.get("MAIL_COPIE", ""))
    if a.essai:
        destinataires, copie = [expediteur], []
    message = composer(rapport, expediteur or "<MAIL_USER>", destinataires or ["<MAIL_DESTINATAIRES>"], copie)

    print(f"De      : {message['From']}\nÀ       : {message['To']}\nCopie   : {message.get('Cc', '')}\nObjet   : {message['Subject']}")
    print(f"Pièce   : {rapport.name} ({rapport.stat().st_size / 1024:.0f} Ko)\n\n{message.get_body().get_content()}")
    if not (a.envoyer or a.essai):
        print("Aperçu seulement : rien n'a été envoyé (--essai ou --envoyer pour envoyer).")
        return
    manquants = [k for k in ("MAIL_SMTP_HOST", "MAIL_USER", "MAIL_PASSWORD") if not env.get(k)]
    if not a.essai and not adresses(env.get("MAIL_DESTINATAIRES", "")):
        manquants.append("MAIL_DESTINATAIRES")
    if manquants:
        sys.exit(f"Paramètres de messagerie manquants dans .env : {', '.join(manquants)} (voir .env.example)")
    port = int(env.get("MAIL_SMTP_PORT", "587"))
    contexte = ssl.create_default_context()
    if port == 465:
        serveur = smtplib.SMTP_SSL(env["MAIL_SMTP_HOST"], port, context=contexte, timeout=60)
    else:
        serveur = smtplib.SMTP(env["MAIL_SMTP_HOST"], port, timeout=60)
        serveur.starttls(context=contexte)
    with serveur:
        serveur.login(env["MAIL_USER"], env["MAIL_PASSWORD"])
        serveur.send_message(message)
    print(f"Envoyé à {len(destinataires) + len(copie)} adresse(s).")


if __name__ == "__main__":
    main()
