#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Outil VENDEUR : creation des cles d'activation de Prime Import.

NE PAS DISTRIBUER cet outil avec le fichier PRIVE/licence_private.pem :
quiconque possede la cle privee peut fabriquer des licences.

Utilisation
-----------
1) Une seule fois, sur VOTRE PC :
       py gestion_licences.py init
   -> cree PRIVE/licence_private.pem (A GARDER SECRET, a sauvegarder sur une
      cle USB) et licence_public.txt (integre a l'application lors du build).

2) Pour chaque client (il vous envoie son « Code PC ») :
       py gestion_licences.py              (fenetre simple)
   ou  py gestion_licences.py cle --code ABCD-EFGH-IJKL-MNOP --nom "Papeterie X"
       py gestion_licences.py cle --code ... --nom ... --jours 365

3) Creer les cles depuis votre TELEPHONE (une seule fois) :
       py gestion_licences.py telephone
   -> affiche un QR code a photographier depuis la page « Cles Prime Import »
      ouverte sur le telephone (lien TELEPHONE_URL ci-dessous).
"""

import argparse
import base64
import datetime
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import licence  # noqa: E402

PRIVATE_DIR = os.path.join(HERE, "PRIVE")
PRIVATE_FILE = os.path.join(PRIVATE_DIR, "licence_private.pem")
PUBLIC_FILE = os.path.join(HERE, licence.PUBLIC_KEY_FILE)

# Page « Cles Prime Import » (privee, sur votre compte claude.ai) a ouvrir sur
# le telephone. Source : telephone/cles_prime_import.html
TELEPHONE_URL = "https://claude.ai/artifact/BjovxATTx4NydSJTxXV4ps"
PHONE_PREFIX = "PRIMEIMPORT-SECRET:"


def _crypto():
    from cryptography.hazmat.primitives import serialization
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
    return serialization, Ed25519PrivateKey


def cmd_init():
    serialization, Ed25519PrivateKey = _crypto()
    if os.path.exists(PRIVATE_FILE):
        sys.exit("Une cle privee existe deja (%s). Refus d'ecraser : toutes les "
                 "licences deja vendues deviendraient invalides." % PRIVATE_FILE)
    os.makedirs(PRIVATE_DIR, exist_ok=True)
    k = Ed25519PrivateKey.generate()
    with open(PRIVATE_FILE, "wb") as fh:
        fh.write(k.private_bytes(serialization.Encoding.PEM,
                                 serialization.PrivateFormat.PKCS8,
                                 serialization.NoEncryption()))
    pub = k.public_key().public_bytes(serialization.Encoding.Raw,
                                      serialization.PublicFormat.Raw)
    with open(PUBLIC_FILE, "w", encoding="ascii") as fh:
        fh.write(base64.b64encode(pub).decode("ascii") + "\n")
    print("Cle privee : %s   <-- SECRET, sauvegardez-la !" % PRIVATE_FILE)
    print("Cle publique : %s  (integree a l'application au build)" % PUBLIC_FILE)


def load_private():
    serialization, _ = _crypto()
    if not os.path.exists(PRIVATE_FILE):
        raise SystemExit("Cle privee introuvable (%s). Lancez d'abord : "
                         "py gestion_licences.py init" % PRIVATE_FILE)
    with open(PRIVATE_FILE, "rb") as fh:
        return serialization.load_pem_private_key(fh.read(), password=None)


def make_key(code, nom="", jours=0):
    exp = None
    if jours and int(jours) > 0:
        exp = datetime.date.today() + datetime.timedelta(days=int(jours))
    key = licence.build_key(load_private(), code, nom, exp)
    # auto-verification avec la cle publique correspondante
    info = licence.verify_key(key, public_key=load_private().public_key(),
                              mid=licence.parse_code_pc(code))
    if not info.ok:
        raise SystemExit("Erreur interne : la cle generee ne se verifie pas.")
    return key, info


def cmd_cle(args):
    key, info = make_key(args.code, args.nom, args.jours)
    print(info.resume())
    print()
    print(key)


def phone_secret():
    """(texte secret pour le telephone, empreinte de la cle publique)."""
    serialization, _ = _crypto()
    k = load_private()
    seed = k.private_bytes(serialization.Encoding.Raw, serialization.PrivateFormat.Raw,
                           serialization.NoEncryption())
    pub = k.public_key().public_bytes(serialization.Encoding.Raw,
                                      serialization.PublicFormat.Raw)
    return (PHONE_PREFIX + base64.b64encode(seed).decode("ascii"),
            base64.b64encode(pub).decode("ascii")[:8])


def show_phone_dialog(parent=None):
    """Fenetre avec le QR code a photographier depuis la page telephone."""
    import io
    from PySide6.QtCore import Qt
    from PySide6.QtGui import QFont, QPixmap
    from PySide6.QtWidgets import QDialog, QLabel, QPlainTextEdit, QPushButton, QVBoxLayout
    secret, fp = phone_secret()
    d = QDialog(parent); d.setWindowTitle("Configurer mon téléphone")
    v = QVBoxLayout(d); v.setSpacing(10)
    v.addWidget(QLabel("<b>1.</b> Sur votre téléphone, ouvrez la page « Clés Prime Import » :"))
    link = QLabel(TELEPHONE_URL)
    link.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
    v.addWidget(link)
    v.addWidget(QLabel("<b>2.</b> Touchez « Photographier le QR code » et prenez ce QR code en photo :"))
    qr = QLabel(); qr.setAlignment(Qt.AlignmentFlag.AlignCenter)
    try:
        import qrcode
        img = qrcode.make(secret, box_size=10, border=3)
        buf = io.BytesIO(); img.save(buf, format="PNG")
        pm = QPixmap(); pm.loadFromData(buf.getvalue()); qr.setPixmap(pm)
    except ImportError:
        qr.setText("(Pour afficher le QR code :  py -m pip install qrcode[pil] )")
    v.addWidget(qr)
    v.addWidget(QLabel("… ou collez ce code secret dans la page :"))
    t = QPlainTextEdit(secret, readOnly=True); t.setFont(QFont("Consolas", 11))
    t.setFixedHeight(60); v.addWidget(t)
    v.addWidget(QLabel("Empreinte attendue sur le téléphone : <b>%s</b>" % fp))
    warn = QLabel("⚠ Ce code permet de créer des clés : ne l'envoyez à personne, "
                  "ne le partagez pas par message. Fermez cette fenêtre après la photo.")
    warn.setWordWrap(True); warn.setStyleSheet("color:#92400e;")
    v.addWidget(warn)
    b = QPushButton("Fermer"); b.clicked.connect(d.accept); v.addWidget(b)
    return d.exec()


def cmd_telephone():
    from PySide6.QtGui import QFont
    from PySide6.QtWidgets import QApplication
    secret, fp = phone_secret()
    print("Page a ouvrir sur le telephone :", TELEPHONE_URL)
    print("Empreinte attendue :", fp)
    app = QApplication(sys.argv)
    app.setFont(QFont("Segoe UI", 11))
    show_phone_dialog()


def cmd_gui():
    from PySide6.QtWidgets import (QApplication, QWidget, QFormLayout, QLineEdit,
                                   QSpinBox, QPushButton, QPlainTextEdit, QLabel,
                                   QMessageBox, QVBoxLayout)
    from PySide6.QtGui import QFont, QGuiApplication
    app = QApplication(sys.argv)
    app.setFont(QFont("Segoe UI", 11))
    w = QWidget(); w.setWindowTitle("Prime Import — Créer une clé client")
    w.resize(620, 420)
    lay = QVBoxLayout(w)
    if not os.path.exists(PRIVATE_FILE):
        QMessageBox.critical(w, "Clé privée absente",
                             "Lancez d'abord :  py gestion_licences.py init")
        return 1
    f = QFormLayout()
    code = QLineEdit(); code.setPlaceholderText("ABCD-EFGH-IJKL-MNOP")
    nom = QLineEdit(); nom.setPlaceholderText("Nom du client (affiché dans l'application)")
    jours = QSpinBox(); jours.setRange(0, 36500); jours.setValue(0)
    jours.setSpecialValueText("À vie"); jours.setSuffix(" jours")
    f.addRow("Code PC du client", code); f.addRow("Nom du client", nom)
    f.addRow("Durée", jours)
    lay.addLayout(f)
    btn = QPushButton("Créer la clé"); btn.setMinimumHeight(40)
    lay.addWidget(btn)
    info_lbl = QLabel(""); lay.addWidget(info_lbl)
    out = QPlainTextEdit(readOnly=True); out.setFont(QFont("Consolas", 11))
    lay.addWidget(out, 1)
    copy = QPushButton("Copier la clé"); lay.addWidget(copy)
    phone = QPushButton("📱  Configurer mon téléphone (QR code)")
    phone.clicked.connect(lambda: show_phone_dialog(w))
    lay.addWidget(phone)

    def go():
        try:
            key, info = make_key(code.text(), nom.text(), jours.value())
        except (ValueError, SystemExit) as exc:
            QMessageBox.warning(w, "Erreur", str(exc)); return
        out.setPlainText(key); info_lbl.setText(info.resume())

    btn.clicked.connect(go)
    copy.clicked.connect(lambda: QGuiApplication.clipboard().setText(out.toPlainText()))
    w.show()
    return app.exec()


def main():
    ap = argparse.ArgumentParser(description="Cles d'activation Prime Import (outil vendeur)")
    sub = ap.add_subparsers(dest="cmd")
    sub.add_parser("init", help="Creer la paire de cles (une seule fois)")
    c = sub.add_parser("cle", help="Generer une cle pour un client")
    c.add_argument("--code", required=True, help="Code PC du client")
    c.add_argument("--nom", default="", help="Nom du client")
    c.add_argument("--jours", type=int, default=0, help="Duree en jours (0 = a vie)")
    sub.add_parser("telephone", help="Afficher le QR code pour creer les cles depuis le telephone")
    args = ap.parse_args()
    if args.cmd == "init":
        cmd_init()
    elif args.cmd == "cle":
        cmd_cle(args)
    elif args.cmd == "telephone":
        cmd_telephone()
    else:
        sys.exit(cmd_gui())


if __name__ == "__main__":
    main()
