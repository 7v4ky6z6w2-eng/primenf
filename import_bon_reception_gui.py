#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Prime Import — application Windows d'import des bons fournisseurs
================================================================

Interface (PySide6) qui pilote l'outil `import_bon_reception.py`, en 3 etapes :
  1. choisir (ou glisser) le bon du fournisseur, Excel ou PDF ;
  2. choisir le fournisseur ;
  3. verifier les articles, puis « Enregistrer le bon ».
Tous les reglages techniques (base de donnees, prix, outils) sont dans la
fenetre « Reglages ». L'application installee exige une cle d'activation
(voir licence.py / gestion_licences.py).

Conception
----------
La GUI ne reimplemente AUCUNE logique d'import :
  * l'apercu des lignes utilise `read_excel`/`read_pdf` de l'outil ;
  * l'execution relance le programme lui-meme en mode "--run-cli", qui appelle
    le `main()` de l'outil d'origine (identique a la ligne de commande, en
    script comme une fois empaquete).

Lancement (sources) : python import_bon_reception_gui.py
Construction de l'installeur Windows : voir build_exe.ps1.
"""

import contextlib
import importlib.util
import json
import os
import re
import sys
import tempfile
import traceback

import licence

APP_NAME = "Prime Import"
APP_VERSION = "2.2.1"

# Dossiers ou NetFact2 range ses bases (le premier qui existe est utilise).
DATA_DIRS = [r"C:\Oransof\NetFact2\Data", r"C:\Oransoft\NetFact2\Data",
             r"D:\Oransof\NetFact2\Data", r"D:\Oransoft\NetFact2\Data"]
DEFAULT_DATA_DIR = DATA_DIRS[0]


def data_dir():
    """Dossier des bases NetFact2 sur ce PC (ou le dossier par defaut)."""
    for d in DATA_DIRS:
        if os.path.isdir(d):
            return d
    return DEFAULT_DATA_DIR


def find_databases():
    """Bases .FDB du dossier NetFact2, la plus recemment modifiee d'abord."""
    d = data_dir()
    try:
        found = [os.path.join(d, n) for n in os.listdir(d)
                 if n.lower().endswith((".fdb", ".gdb"))]
    except OSError:
        return []
    return sorted(found, key=lambda p: os.path.getmtime(p), reverse=True)


def fbclient_candidates():
    """fbclient.dll installes pres de NetFact2 ou de Firebird : essayes un par
    un si la connexion echoue faute de librairie cliente."""
    roots = [os.path.dirname(d) for d in DATA_DIRS] + DATA_DIRS + [
        r"C:\Program Files\Firebird\Firebird_2_5\bin",
        r"C:\Program Files (x86)\Firebird\Firebird_2_5\bin",
        r"C:\Program Files\Firebird\Firebird_2_5",
        r"C:\Program Files (x86)\Firebird\Firebird_2_5"]
    out = []
    for r in roots:
        p = os.path.join(r, "fbclient.dll")
        if os.path.isfile(p) and p not in out:
            out.append(p)
    return out


def db_label(path):
    """« DIFA2 » pour C:\\...\\DIFA2.FDB (nom affiche a l'utilisateur)."""
    return os.path.splitext(os.path.basename(path.rstrip("\\/")))[0] or path
SCRIPT_NAME = "import_bon_reception.py"
CLEAN_SCRIPT_NAME = "nettoyer_articles.py"
REPAIR_SCRIPT_NAME = "reparer_encodage.py"
CHARSETS = ["WIN1256", "WIN1252", "ISO8859_1", "UTF8", "NONE", "DOS850"]
# (noms inchanges : on conserve les reglages deja enregistres sur les postes)
ORG, APP = "PrimeOffice", "ImportBonReception"

# --------------------------------------------------------------------------- #
#  Theme visuel (clair, gros caracteres, contrastes nets)
# --------------------------------------------------------------------------- #
APP_QSS = """
QWidget { color: #0f172a; }
QWidget#Main, QDialog { background: #f1f5f9; }
QFrame#Header { background: #ffffff; border-bottom: 1px solid #e2e8f0; }
QFrame#Footer { background: #ffffff; border-top: 1px solid #e2e8f0; }
QLabel#AppTitle { font-size: 21pt; font-weight: 700; color: #0f172a; }
QLabel#AppSubtitle { font-size: 11pt; color: #64748b; }
QLabel#Badge { background: #dcfce7; color: #166534; border-radius: 12px;
               padding: 5px 12px; font-size: 10.5pt; font-weight: 600; }
QFrame#Card { background: #ffffff; border: 1px solid #e2e8f0; border-radius: 14px; }
QLabel#StepNum { background: #2563eb; color: white; border-radius: 16px;
                 font-size: 13pt; font-weight: 700; }
QLabel#StepTitle { font-size: 14.5pt; font-weight: 700; }
QLabel#Hint { color: #64748b; }
QLabel#Totals { font-size: 14pt; font-weight: 700; color: #0f172a; padding-top: 4px; }
QLabel#Status { color: #334155; font-size: 11.5pt; }
QLabel#CodePC { font-family: Consolas, "Courier New", monospace; font-size: 22pt;
                font-weight: 700; letter-spacing: 2px; color: #1d4ed8;
                background: #eff6ff; border: 1px solid #bfdbfe; border-radius: 10px;
                padding: 10px 18px; }
QLabel#Warn { background: #fef3c7; color: #92400e; border-radius: 8px; padding: 8px 12px; }
QFrame#DropZone { background: #eff6ff; border: 2px dashed #93c5fd; border-radius: 14px; }
QFrame#DropZone[hover="true"] { background: #dbeafe; border-color: #2563eb; }
QFrame#DropZone[loaded="true"] { background: #f0fdf4; border: 2px solid #86efac; }
QLabel#DropIcon { font-size: 30pt; background: transparent; }
QLabel#DropTitle { font-size: 14.5pt; font-weight: 700; background: transparent; }
QLabel#DropSub { color: #64748b; background: transparent; }

QPushButton { background: #ffffff; border: 1px solid #cbd5e1; border-radius: 10px;
              padding: 9px 18px; font-size: 12pt; }
QPushButton:hover { background: #f8fafc; border-color: #94a3b8; }
QPushButton:pressed { background: #e2e8f0; }
QPushButton:disabled { color: #94a3b8; background: #f1f5f9; border-color: #e2e8f0; }
QPushButton#Primary { background: #2563eb; color: white; border: none; font-weight: 600; }
QPushButton#Primary:hover { background: #1d4ed8; }
QPushButton#Primary:disabled { background: #93c5fd; }
QPushButton#Save { background: #16a34a; color: white; border: none; font-size: 15pt;
                   font-weight: 700; padding: 13px 30px; border-radius: 12px; }
QPushButton#Save:hover { background: #15803d; }
QPushButton#Save:disabled { background: #86efac; }
QPushButton#Danger { background: #dc2626; color: white; border: none; font-weight: 600; }
QPushButton#Ghost { background: transparent; border: 1px solid transparent; color: #1e40af;
                    font-weight: 600; }
QPushButton#Ghost:hover { background: #eff6ff; border-color: #bfdbfe; }

QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox, QDateEdit, QPlainTextEdit {
    background: #ffffff; border: 1px solid #cbd5e1; border-radius: 8px;
    padding: 6px 10px; min-height: 26px; font-size: 12pt;
    selection-background-color: #bfdbfe; selection-color: #0f172a; }
QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus,
QDateEdit:focus, QPlainTextEdit:focus { border: 2px solid #2563eb; }
QDateEdit::drop-down { border: none; width: 30px; }
QDateEdit::down-arrow { image: url(@ASSETS@/chevron-down.png); width: 16px; height: 16px; }
QCalendarWidget QToolButton { font-size: 12pt; color: #0f172a; }
QCalendarWidget QAbstractItemView { font-size: 12pt; selection-background-color: #2563eb; }
QComboBox QAbstractItemView { font-size: 12pt; selection-background-color: #dbeafe;
                              selection-color: #0f172a; }
QComboBox::drop-down { border: none; width: 34px; }
QComboBox::down-arrow { image: url(@ASSETS@/chevron-down.png); width: 16px; height: 16px; }
QSpinBox::up-button, QDoubleSpinBox::up-button,
QSpinBox::down-button, QDoubleSpinBox::down-button { border: none; width: 26px; }
QSpinBox::up-arrow, QDoubleSpinBox::up-arrow { image: url(@ASSETS@/chevron-up.png);
                                               width: 12px; height: 12px; }
QSpinBox::down-arrow, QDoubleSpinBox::down-arrow { image: url(@ASSETS@/chevron-down.png);
                                                   width: 12px; height: 12px; }
QCheckBox { spacing: 8px; }
QCheckBox::indicator { width: 20px; height: 20px; }

QTableWidget { background: #ffffff; border: 1px solid #e2e8f0; border-radius: 10px;
               gridline-color: #eef2f7; font-size: 12pt; }
QTableWidget::item:selected { background: #bfdbfe; color: #0f172a; }
QHeaderView::section { background: #f8fafc; color: #334155; font-weight: 700;
                       border: none; border-bottom: 1px solid #e2e8f0; padding: 8px 6px; }
QTabWidget::pane { border: 1px solid #e2e8f0; border-radius: 10px; background: #ffffff;
                   top: -1px; }
QTabBar::tab { background: transparent; padding: 10px 18px; margin-right: 2px;
               font-size: 12pt; color: #475569; border-bottom: 3px solid transparent; }
QTabBar::tab:selected { color: #1d4ed8; font-weight: 700; border-bottom: 3px solid #2563eb; }
QProgressBar { background: #e2e8f0; border: none; border-radius: 3px; }
QProgressBar::chunk { background: #2563eb; border-radius: 3px; }
QScrollArea { border: none; background: transparent; }
QMessageBox QLabel { font-size: 12.5pt; }
"""


def resource_path(*parts):
    """Chemin d'une ressource livree avec l'application (icone, cle publique)."""
    if getattr(sys, "frozen", False):
        base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(sys.executable)))
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, *parts)


def _app_pixmap(size):
    from PySide6.QtGui import QPixmap
    from PySide6.QtCore import Qt
    p = resource_path("assets", "app.png")
    if not os.path.isfile(p):
        return None
    return QPixmap(p).scaled(size, size, Qt.AspectRatioMode.KeepAspectRatio,
                             Qt.TransformationMode.SmoothTransformation)


def _dpapi(data, encrypt):
    """Chiffre / dechiffre avec la protection Windows de l'utilisateur (DPAPI)."""
    import ctypes
    from ctypes import wintypes

    class BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]
    buf = ctypes.create_string_buffer(data, len(data))
    inp = BLOB(len(data), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    out = BLOB()
    fn = ctypes.windll.crypt32.CryptProtectData if encrypt else ctypes.windll.crypt32.CryptUnprotectData
    if not fn(ctypes.byref(inp), None, None, None, None, 0x1, ctypes.byref(out)):
        raise OSError("DPAPI")
    try:
        return ctypes.string_at(out.pbData, out.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(ctypes.cast(out.pbData, ctypes.c_void_p))


def protect_secret(text):
    """Mot de passe -> texte a enregistrer (chiffre DPAPI sous Windows)."""
    import base64
    if not text:
        return ""
    raw = text.encode("utf-8")
    if sys.platform.startswith("win"):
        try:
            return "dpapi:" + base64.b64encode(_dpapi(raw, True)).decode("ascii")
        except Exception:  # noqa: BLE001
            pass
    return "b64:" + base64.b64encode(raw).decode("ascii")


def unprotect_secret(stored):
    """Inverse de protect_secret ; '' si illisible (autre PC / autre compte)."""
    import base64
    try:
        kind, _, data = str(stored or "").partition(":")
        raw = base64.b64decode(data)
        if kind == "dpapi":
            raw = _dpapi(raw, False)
        elif kind != "b64":
            return ""
        return raw.decode("utf-8")
    except Exception:  # noqa: BLE001
        return ""


def fmt_money(v):
    """965750.5 -> '965 750,50' (format francais)."""
    try:
        s = "{:,.2f}".format(float(v))
    except (TypeError, ValueError):
        return str(v)
    return s.replace(",", " ").replace(".", ",")


# --------------------------------------------------------------------------- #
#  Fenetre d'activation (cle de licence)
# --------------------------------------------------------------------------- #
def _activation_dialog_class():
    from PySide6.QtCore import Qt
    from PySide6.QtGui import QFont, QGuiApplication
    from PySide6.QtWidgets import (QDialog, QLabel, QPushButton, QPlainTextEdit,
                                   QVBoxLayout, QHBoxLayout, QMessageBox)

    class ActivationDialog(QDialog):
        def __init__(self, parent=None, reason=""):
            super().__init__(parent)
            self.setWindowTitle("Activation — %s" % APP_NAME)
            self.setMinimumWidth(680)
            v = QVBoxLayout(self)
            v.setContentsMargins(30, 26, 30, 22); v.setSpacing(12)

            top = QHBoxLayout(); top.setSpacing(14)
            pix = _app_pixmap(56)
            if pix:
                lg = QLabel(); lg.setPixmap(pix); top.addWidget(lg)
            t = QLabel("Activer %s" % APP_NAME); t.setObjectName("AppTitle")
            top.addWidget(t); top.addStretch(1)
            v.addLayout(top)

            if reason:
                w = QLabel(reason); w.setObjectName("Warn"); w.setWordWrap(True)
                v.addWidget(w)

            v.addWidget(QLabel("<b>1.</b>  Envoyez ce code à votre vendeur "
                               "(WhatsApp, SMS, téléphone…) :"))
            row = QHBoxLayout()
            code = QLabel(licence.code_pc()); code.setObjectName("CodePC")
            code.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            row.addWidget(code); row.addSpacing(8)
            b_copy = QPushButton("📋  Copier le code")
            b_copy.clicked.connect(lambda: (QGuiApplication.clipboard().setText(code.text()),
                                            b_copy.setText("✔  Code copié")))
            row.addWidget(b_copy); row.addStretch(1)
            v.addLayout(row)

            v.addSpacing(6)
            v.addWidget(QLabel("<b>2.</b>  Collez ici la clé d'activation reçue :"))
            self.key_edit = QPlainTextEdit()
            self.key_edit.setPlaceholderText("La clé ressemble à : AEAAA-DSQMF-YGK5D-…")
            self.key_edit.setFont(QFont("Consolas", 11)); self.key_edit.setFixedHeight(96)
            v.addWidget(self.key_edit)
            b_paste = QPushButton("📥  Coller la clé")
            b_paste.clicked.connect(lambda: self.key_edit.setPlainText(
                QGuiApplication.clipboard().text().strip()))
            pr = QHBoxLayout(); pr.addWidget(b_paste); pr.addStretch(1); v.addLayout(pr)

            self.msg = QLabel(""); self.msg.setWordWrap(True)
            v.addWidget(self.msg)

            btns = QHBoxLayout(); btns.addStretch(1)
            b_quit = QPushButton("Quitter" if parent is None else "Annuler")
            b_quit.clicked.connect(self.reject)
            b_ok = QPushButton("Activer"); b_ok.setObjectName("Save")
            b_ok.clicked.connect(self._activate)
            btns.addWidget(b_quit); btns.addWidget(b_ok)
            v.addLayout(btns)

        def _activate(self):
            key = self.key_edit.toPlainText().strip()
            if not key:
                self.msg.setText("❌  Collez d'abord la clé reçue (bouton « Coller la clé »).")
                self.msg.setStyleSheet("color:#b91c1c; font-weight:600;")
                return
            info = licence.verify_key(key)
            if not info.ok:
                self.msg.setText("❌  " + info.message)
                self.msg.setStyleSheet("color:#b91c1c; font-weight:600;")
                return
            licence.save_key(key)
            QMessageBox.information(self, "Merci !", "✅  %s" % info.resume())
            self.accept()

    return ActivationDialog

try:
    GUI_SCRIPT = os.path.abspath(__file__)
except NameError:  # pragma: no cover
    GUI_SCRIPT = os.path.abspath(sys.argv[0])

DEFAULT_ARRONDI = [[200, 5], [1000, 10], [None, 50]]


def parse_arrondi(text):
    """\"200:5, 1000:10, *:50\"  ->  [[200,5],[1000,10],[None,50]]"""
    tiers = []
    for part in (text or "").split(","):
        part = part.strip()
        if not part or ":" not in part:
            continue
        seuil, pas = (x.strip() for x in part.split(":", 1))
        try:
            s = None if seuil in ("*", "", "null", "none") else int(float(seuil))
            p = float(pas)
            p = int(p) if p == int(p) else p
        except ValueError:
            continue
        tiers.append([s, p])
    return tiers or [list(t) for t in DEFAULT_ARRONDI]


def format_arrondi(tiers):
    """[[200,5],[1000,10],[None,50]]  ->  \"200:5, 1000:10, *:50\""""
    if isinstance(tiers, str):
        return tiers
    parts = []
    for t in tiers or []:
        try:
            seuil, pas = t[0], t[1]
        except (IndexError, TypeError):
            continue
        s = "*" if seuil is None else str(seuil)
        p = str(int(pas)) if float(pas) == int(pas) else str(pas)
        parts.append("%s:%s" % (s, p))
    return ", ".join(parts)


# --------------------------------------------------------------------------- #
#  Localisation / chargement de l'outil d'origine
# --------------------------------------------------------------------------- #
def app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(GUI_SCRIPT)


def resolve_named_script(name):
    """Trouve un script (import_bon_reception.py / nettoyer_articles.py) :
    dans le bundle PyInstaller (_MEIPASS) si gele, sinon a cote de ce fichier."""
    candidates = []
    if getattr(sys, "frozen", False):
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            candidates.append(os.path.join(meipass, name))
    candidates.append(os.path.join(app_dir(), name))
    for c in candidates:
        if os.path.isfile(c):
            return c
    return None


def resolve_script_path():
    return resolve_named_script(SCRIPT_NAME)


def load_tool_module(script_path):
    """Importe l'outil par chemin. Renvoie (module, erreur). L'outil fait
    `import fdb` / `import openpyxl` au chargement (sys.exit si absent) :
    on intercepte SystemExit pour ne pas tuer l'appelant."""
    if not script_path or not os.path.isfile(script_path):
        return None, "Script %s introuvable." % SCRIPT_NAME
    try:
        spec = importlib.util.spec_from_file_location("import_bon_reception", script_path)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        return mod, None
    except SystemExit as exc:
        return None, str(exc.code or "Dependance manquante (openpyxl/fdb).")
    except Exception as exc:  # noqa: BLE001
        return None, "%s: %s" % (type(exc).__name__, exc)


def friendly_error(raw):
    """Traduit les pannes courantes en francais lisible pour un debutant."""
    t = (raw or "").lower()
    # IMPORTANT : l'ordre compte. Les pannes RESEAU (hote/serveur) doivent etre
    # testees AVANT les identifiants : Firebird signale beaucoup d'erreurs
    # (reseau compris) avec le meme code generique -902, qu'il ne faut donc PAS
    # interpreter comme « mot de passe incorrect ».
    rules = [
        (("module manquant : fdb", "no module named 'fdb'", "import fdb"),
         "Le pilote Firebird « fdb » n'est pas installe sur ce poste "
         "(pip install fdb)."),
        (("module manquant : openpyxl", "no module named 'openpyxl'"),
         "Le module « openpyxl » (lecture Excel) n'est pas installe "
         "(pip install openpyxl)."),
        (("fbclient", "client library", "load_api", "libfbclient"),
         "Librairie cliente Firebird introuvable (fbclient.dll). Indiquez son "
         "chemin dans les options avancees."),
        # --- Reseau / serveur injoignable (teste AVANT les identifiants) ---
        (("unable to complete network request", "network request to host",
          "failed to establish a connection", "connection refused",
          "connection rejected", "unavailable database", "host unknown",
          "connection lost", "is not available", "network error",
          "winsock", "10060", "10061", "getaddrinfo"),
         "Serveur Firebird injoignable : verifiez l'hote et le port (3050), que "
         "le serveur Firebird tourne sur le poste serveur, et que le pare-feu "
         "autorise le port. Pour un acces local, laissez l'hote VIDE."),
        # --- Version/protocole client <-> serveur (frequent en reseau FB2.5) ---
        (("incompatible wire encryption", "missing security context",
          "error occurred during login", "srp", "authentication, client",
          "client plugin requires", "no matching authentication"),
         "Le client et le serveur Firebird ne sont pas compatibles (version ou "
         "methode d'authentification). Utilisez un fbclient.dll de la MEME "
         "version que le serveur (Firebird 2.5) — voir « Librairie cliente FB » "
         "dans les options."),
        # --- Identifiants : seulement des messages SPECIFIQUES ---
        (("are not defined", "user name and password",
          "incorrect user name or password", "invalid username or password",
          "password incorrect", "incorrect user"),
         "Identifiant ou mot de passe incorrect.\n"
         "Note : en acces LOCAL (hote vide), Firebird embedded ne verifie PAS "
         "le mot de passe ; en RESEAU, le serveur exige le vrai mot de passe "
         "SYSDBA du poste serveur (pas forcement « masterkey »)."),
        (("i/o error", "no such file", "cannot open", "unable to open",
          "error while trying to open file"),
         "Base de donnees introuvable : verifiez le chemin du .FDB. En reseau, "
         "le chemin doit etre celui vu PAR LE SERVEUR (ex. C:\\PRIME\\PR22.FDB) "
         "ou un alias Firebird."),
        (("malformed string", "transliteration", "charset"),
         "Probleme d'encodage : pour l'arabe choisissez le charset WIN1256."),
        (("excel introuvable", "fichier excel"),
         "Fichier Excel introuvable."),
        (("ligne d'en-tete", "ref. art", "colonne obligatoire", "colonne de prix"),
         "Format Excel non reconnu : il faut une colonne « Ref. Art. », une "
         "quantite et un prix."),
    ]
    for keys, msg in rules:
        if any(k in t for k in keys):
            return msg
    s = (raw or "").strip()
    if not s:
        return "Erreur inconnue."
    return s.splitlines()[-1][:300]


# --------------------------------------------------------------------------- #
#  Mode "--run-cli" : lance le main() de l'outil dans ce meme binaire
# --------------------------------------------------------------------------- #
def run_cli(argv):
    """Execute import_bon_reception.main() avec argv. Utilise par la GUI via
    un sous-processus (fonctionne en script ET en .exe gele)."""
    script = resolve_script_path()
    mod, err = load_tool_module(script)
    if not mod:
        print(err)
        return 1
    sys.argv = ["import_bon_reception"] + list(argv)
    try:
        mod.main()
        return 0
    except SystemExit as exc:
        code = exc.code
        if isinstance(code, str):
            print(code)
            return 1
        return int(code) if code else 0
    except Exception:  # noqa: BLE001
        traceback.print_exc()
        return 1


def _run_helper_script(script_name, mod_name, argv):
    """Charge un script auxiliaire (nettoyer/reparer) en lui rendant
    'import_bon_reception' importable, puis appelle son main(argv).
    Fonctionne en script ET en .exe gele."""
    path = resolve_named_script(script_name)
    if not path:
        print("Script %s introuvable." % script_name)
        return 1
    tool, err = load_tool_module(resolve_script_path())
    if not tool:
        print(err)
        return 1
    sys.modules["import_bon_reception"] = tool
    try:
        spec = importlib.util.spec_from_file_location(mod_name, path)
        helper = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(helper)
    except SystemExit as exc:
        print(str(exc.code or "Dependance manquante."))
        return 1
    except Exception:  # noqa: BLE001
        traceback.print_exc()
        return 1
    sys.argv = [mod_name] + list(argv)
    try:
        helper.main()
        return 0
    except SystemExit as exc:
        code = exc.code
        if isinstance(code, str):
            print(code)
            return 1
        return int(code) if code else 0
    except Exception:  # noqa: BLE001
        traceback.print_exc()
        return 1


def run_clean(argv):
    return _run_helper_script(CLEAN_SCRIPT_NAME, "nettoyer_articles", argv)


def run_repair(argv):
    return _run_helper_script(REPAIR_SCRIPT_NAME, "reparer_encodage", argv)


# --------------------------------------------------------------------------- #
#  Delegate combobox pour la colonne Famille de la table
# --------------------------------------------------------------------------- #
def _make_famille_delegate_class():
    from PySide6.QtWidgets import QStyledItemDelegate, QComboBox
    from PySide6.QtCore import QModelIndex

    class FamilleDelegate(QStyledItemDelegate):
        """Affiche un QComboBox dans la cellule Famille de la table."""
        def __init__(self, familles=None, parent=None):
            super().__init__(parent)
            self._familles = familles or []  # liste de {"code":..., "intitule":...}

        def set_familles(self, familles):
            self._familles = familles

        def createEditor(self, parent, option, index):
            cb = QComboBox(parent)
            cb.setEditable(True)
            for f in self._familles:
                cb.addItem(f["intitule"], f["code"])
            return cb

        def setEditorData(self, editor, index):
            val = index.data()
            idx = editor.findText(str(val or ""))
            if idx >= 0:
                editor.setCurrentIndex(idx)
            else:
                editor.setEditText(str(val or ""))

        def setModelData(self, editor, model, index):
            model.setData(index, editor.currentText())

    return FamilleDelegate


# --------------------------------------------------------------------------- #
#  GUI
# --------------------------------------------------------------------------- #
def _window_class():
    from PySide6.QtCore import Qt, QProcess, QSettings, QTimer
    from PySide6.QtGui import QFont, QTextCursor, QColor, QIcon
    from PySide6.QtWidgets import (
        QApplication, QWidget, QLabel, QLineEdit, QPushButton, QFileDialog,
        QCheckBox, QSpinBox, QDoubleSpinBox, QComboBox, QPlainTextEdit,
        QTableWidget, QTableWidgetItem, QFormLayout, QGridLayout,
        QVBoxLayout, QHBoxLayout, QMessageBox, QTabWidget,
        QHeaderView, QAbstractItemView, QProgressBar, QMenu, QFrame, QDialog,
        QScrollArea, QCompleter, QDateEdit, QListWidget, QListWidgetItem,
    )
    from PySide6.QtCore import QDate

    FamilleDelegate = _make_famille_delegate_class()
    ActivationDialog = _activation_dialog_class()

    # Couleurs pour le statut des lignes
    COLOR_EXACT   = QColor(0xdc, 0xfc, 0xe7)   # vert clair  : existe deja
    COLOR_MATCHED = QColor(0xfe, 0xf9, 0xc3)   # jaune clair : retrouve (a confirmer)
    COLOR_NEW     = QColor(0xfc, 0xe7, 0xf3)   # rose clair  : nouvel article
    COLOR_WARN    = QColor(0xfe, 0xd7, 0xaa)   # orange      : a verifier

    # Libelles d'etat affiches dans la colonne « Etat »
    LBL_EXACT, LBL_MATCHED, LBL_NEW, LBL_WARN = (
        "Existe déjà", "Retrouvé", "Nouveau", "À vérifier")
    STATUS_LABELS = {"exact": LBL_EXACT, "matched": LBL_MATCHED, "new": LBL_NEW}

    from PySide6.QtWidgets import QStyledItemDelegate

    class MiddleElideDelegate(QStyledItemDelegate):
        """Coupe le texte trop long au milieu plutot qu'a la fin."""
        def initStyleOption(self, option, index):
            super().initStyleOption(option, index)
            option.textElideMode = Qt.TextElideMode.ElideMiddle

    class DropZone(QFrame):
        """Zone « glissez le fichier ici » + bouton Choisir."""
        EXTS = (".xlsx", ".xlsm", ".pdf")

        def __init__(self, on_file, on_browse, parent=None):
            super().__init__(parent)
            self.setObjectName("DropZone")
            self.setAcceptDrops(True)
            self._on_file = on_file
            lay = QHBoxLayout(self)
            lay.setContentsMargins(22, 16, 22, 16); lay.setSpacing(16)
            self.icon = QLabel("📄"); self.icon.setObjectName("DropIcon")
            col = QVBoxLayout(); col.setSpacing(2)
            self.title = QLabel(); self.title.setObjectName("DropTitle")
            self.sub = QLabel(); self.sub.setObjectName("DropSub"); self.sub.setWordWrap(True)
            col.addWidget(self.title); col.addWidget(self.sub)
            self.btn = QPushButton(); self.btn.setObjectName("Primary")
            self.btn.clicked.connect(on_browse)
            lay.addWidget(self.icon); lay.addLayout(col, 1); lay.addWidget(self.btn)
            self.set_file(None)

        def _repolish(self, prop, val):
            self.setProperty(prop, val)
            self.style().unpolish(self); self.style().polish(self)

        def set_file(self, path, info=""):
            if path:
                self.icon.setText("✅")
                self.title.setText(os.path.basename(path))
                self.sub.setText(info or os.path.dirname(path))
                self.btn.setText("Changer de fichier…")
                self._repolish("loaded", True)
            else:
                self.icon.setText("📄")
                self.title.setText("Glissez ici le bon du fournisseur")
                self.sub.setText("Fichier Excel (.xlsx) ou PDF — ou cliquez sur le bouton")
                self.btn.setText("Choisir le fichier…")
                self._repolish("loaded", False)

        def _path(self, ev):
            md = ev.mimeData()
            if md.hasUrls():
                for u in md.urls():
                    p = u.toLocalFile()
                    if p.lower().endswith(self.EXTS):
                        return p
            return None

        def dragEnterEvent(self, ev):
            if self.isEnabled() and self._path(ev):
                ev.acceptProposedAction(); self._repolish("hover", True)

        def dragLeaveEvent(self, ev):
            self._repolish("hover", False)

        def dropEvent(self, ev):
            self._repolish("hover", False)
            p = self._path(ev)
            if p:
                ev.acceptProposedAction(); self._on_file(p)

    class MainWindow(QWidget):
        # --- indices des colonnes de la table ---
        COL_REF     = 0
        COL_DESIG   = 1
        COL_QTE     = 2
        COL_PA      = 3   # prix achat HT
        COL_PV      = 4   # prix vente HT
        COL_TVA     = 5
        COL_FAM     = 6
        COL_CB      = 7   # code-barres
        COL_MAJ_PA  = 8   # MAJ prix achat ? (checkbox)
        COL_STATUT  = 9   # lecture seule
        COL_MATCH   = 10  # article existant (match) — lecture seule
        COL_TOTAL   = 11  # lecture seule

        FIELD_KEYS = ("database", "code_tiers", "raison_sociale", "code_depot",
                      "host", "port", "user", "charset", "fb_client_library",
                      "code_type_piece", "default_famille", "default_famille_intitule",
                      "default_tva", "default_unite", "default_unite_intitule",
                      "colonne_prix", "reserved_id_threshold",
                      "refdoc", "maj_prix_achat_seuil_pct")
        BOOL_KEYS = ("create_missing_tiers", "match_famille_par_intitule",
                     "create_missing_familles", "calc_prix_achat_ttc",
                     "barcode_depuis_ref", "prix_vente_auto",
                     "match_par_designation", "ref_dans_designation",
                     "maj_code_barres")

        def __init__(self):
            super().__init__()
            self.setWindowTitle(APP_NAME)
            ico = resource_path("assets", "app.ico")
            if os.path.isfile(ico):
                self.setWindowIcon(QIcon(ico))
            self.resize(1220, 860)
            self.setMinimumSize(980, 680)
            self._row_status = {}   # etat « de base » de chaque ligne (hors alerte)

            self.script_path = resolve_script_path()
            self.tool_mod, self.tool_err = load_tool_module(self.script_path)
            self.proc = None
            self.tmp_config_path = None
            self.tmp_lines_path = None
            self.current_mode = None
            self._last_nopiece = None       # pour "Annuler le dernier import"

            # Suivi des lignes dont PV a ete saisie manuellement (index de ligne)
            self._pv_manual = set()
            # Rapprochements appliques : row -> {"orig":ref fournisseur, "match":ref trouvee}
            # pour pouvoir REFUSER un mauvais rapprochement et recreer l'article.
            self._match_rows = {}
            # Garde contre la recursion dans cellChanged
            self._cc_guard = False

            # Cache des familles chargees depuis la base
            self._familles_list = []
            self._fournisseurs = []      # [{code, raison}] charges depuis la base

            self._create_fields()
            self._build_ui()
            self._apply_defaults_from_tool()
            self._load_settings()
            self._sync_arrondi_widgets()      # cases d'arrondi <- reglage enregistre
            self._refresh_script_banner()

            # Repondu des signaux apres construction complete
            # (PV/arrondi/marge -> recomputer toutes les PV, PAS recharger l'Excel)
            self.f_prix_vente_auto.toggled.connect(self._recompute_all_pv)
            self.f_marge.valueChanged.connect(self._recompute_all_pv)
            self.f_arrondi.editingFinished.connect(self._recompute_all_pv)
            self.f_charset.currentTextChanged.connect(lambda *_: self._reload_preview())
            self.f_ref_designation.toggled.connect(lambda *_: self._reload_preview())

            # Au demarrage : premiere configuration, ou chargement des listes.
            QTimer.singleShot(300, self._on_startup)

        # ---- creation des widgets de saisie (noms stables) -------------- #
        def _create_fields(self):
            self.excel_edit = QLineEdit(readOnly=True)
            self.excel_edit.setPlaceholderText("Fichier .xlsx ou .pdf du fournisseur…")

            self.f_database = QLineEdit()
            self.f_database.setPlaceholderText("C:\\PRIME\\PR22.FDB")

            # Fournisseur / depot : QComboBox editable (rempli par "Charger les listes")
            self.f_code_tiers = QComboBox(); self.f_code_tiers.setEditable(True)
            self.f_code_tiers.lineEdit().setPlaceholderText("Tapez ou choisissez le fournisseur…")
            # Recherche « contient » dans la liste (taper « hip » trouve « HIPPONE »)
            comp = self.f_code_tiers.completer()
            comp.setFilterMode(Qt.MatchFlag.MatchContains)
            comp.setCompletionMode(QCompleter.CompletionMode.PopupCompletion)
            # Nom long : toujours afficher le DEBUT (le nom), pas la fin.
            self.f_code_tiers.currentIndexChanged.connect(
                lambda *_: self.f_code_tiers.lineEdit().setCursorPosition(0))
            self.f_raison = QLineEdit()
            self.f_raison.setPlaceholderText("Nom du fournisseur (si creation)")
            self.f_code_depot = QComboBox(); self.f_code_depot.setEditable(True)
            self.f_code_depot.lineEdit().setPlaceholderText("Aucun (par défaut)")

            self.f_host = QLineEdit()
            self.f_host.setPlaceholderText("Laisser vide si la base est sur ce PC")
            self.f_port = QSpinBox(); self.f_port.setRange(0, 65535); self.f_port.setValue(3050)
            self.f_user = QLineEdit()
            self.f_password = QLineEdit(); self.f_password.setEchoMode(QLineEdit.EchoMode.Password)
            self.f_charset = QComboBox(); self.f_charset.addItems(CHARSETS); self.f_charset.setEditable(True)
            self.f_fbclient = QLineEdit()
            self.f_fbclient.setPlaceholderText("Chemin de fbclient.dll (optionnel)")

            self.f_code_type_piece = QLineEdit("PC_AC_B")
            # Date du bon : calendrier sur l'ecran principal (lue dans le PDF si possible)
            self.f_bon_date = QDateEdit(QDate.currentDate())
            self.f_bon_date.setCalendarPopup(True)
            self.f_bon_date.setDisplayFormat("dd/MM/yyyy")
            # Liste des bases NetFact2 trouvees (Reglages > Base de donnees)
            self.db_choice = QComboBox()
            self.db_choice.activated.connect(self._on_db_chosen)
            self.f_refdoc = QLineEdit()
            self.f_refdoc.setPlaceholderText("ex. 2463 (facultatif)")
            self.f_create_tiers = QCheckBox("Creer le fournisseur / depot s'ils manquent")
            self.f_create_tiers.setChecked(True)

            # Famille par defaut : QComboBox editable (rempli par "Charger les listes")
            self.f_default_famille = QComboBox(); self.f_default_famille.setEditable(True)
            self.f_default_famille.addItem("TOUS")
            self.f_default_famille_int = QLineEdit("Tous")
            self.f_match_famille = QCheckBox("Rapprocher la colonne « Famille » d'une famille existante (par nom)")
            self.f_match_famille.setChecked(True)
            self.f_create_familles = QCheckBox("Creer la famille (par son nom) si aucune ne correspond")
            self.f_create_familles.setChecked(False)
            self.f_default_tva = QDoubleSpinBox(); self.f_default_tva.setRange(0, 100)
            self.f_default_tva.setDecimals(2); self.f_default_tva.setValue(19); self.f_default_tva.setSuffix(" %")
            self.f_calc_ttc = QCheckBox("Renseigner aussi le prix d'achat TTC")
            self.f_calc_ttc.setChecked(True)
            self.f_colonne_prix = QComboBox(); self.f_colonne_prix.addItems(["prix"]); self.f_colonne_prix.setEditable(True)
            self.f_default_unite = QLineEdit(); self.f_default_unite.setPlaceholderText("Vide = aucune unite")
            self.f_default_unite_int = QLineEdit("Unite")
            self.f_barcode_ref = QCheckBox("Recopier la reference dans CODE_BARRES")
            self.f_maj_code_barres = QCheckBox(
                "Importer les codes-barres (visibles dans la fiche article), y compris sur les articles existants")
            self.f_maj_code_barres.setChecked(True)
            self.f_reserved = QSpinBox(); self.f_reserved.setRange(0, 2_000_000_000); self.f_reserved.setValue(1_000_000)
            self.f_maj_seuil = QDoubleSpinBox(); self.f_maj_seuil.setRange(0, 1000)
            self.f_maj_seuil.setDecimals(0); self.f_maj_seuil.setValue(40); self.f_maj_seuil.setSuffix(" %")
            self.f_match_par_desig = QCheckBox("Retrouver les articles existants par le numero dans la designation")
            self.f_match_par_desig.setChecked(True)
            self.f_ref_designation = QCheckBox(
                "Ajouter la reference a la designation si absente (sauf si c'est un code-barres)")
            self.f_ref_designation.setChecked(True)

            # --- prix de vente automatique ---
            self.f_prix_vente_auto = QCheckBox("Calculer un prix de vente automatique (nouveaux articles)")
            self.f_prix_vente_auto.setChecked(True)
            self.f_marge = QDoubleSpinBox(); self.f_marge.setRange(0, 1000); self.f_marge.setDecimals(2)
            self.f_marge.setValue(50); self.f_marge.setSuffix(" %")
            self.f_arrondi = QLineEdit("200:5, 1000:10, *:50")
            self.f_arrondi.setPlaceholderText("seuil:pas, ... (ex. 200:5, 1000:10, *:50 ; * = au-dela)")

        # ---- assemblage ------------------------------------------------- #
        def _build_ui(self):
            self.setObjectName("Main")
            root = QVBoxLayout(self)
            root.setContentsMargins(0, 0, 0, 0); root.setSpacing(0)

            # --- bandeau d'en-tete ---
            header = QFrame(); header.setObjectName("Header")
            hl = QHBoxLayout(header)
            hl.setContentsMargins(24, 14, 18, 14); hl.setSpacing(14)
            pix = _app_pixmap(48)
            if pix:
                logo = QLabel(); logo.setPixmap(pix); hl.addWidget(logo)
            tcol = QVBoxLayout(); tcol.setSpacing(0)
            t = QLabel(APP_NAME); t.setObjectName("AppTitle")
            st = QLabel("Enregistrez un bon de livraison fournisseur en 3 étapes")
            st.setObjectName("AppSubtitle")
            tcol.addWidget(t); tcol.addWidget(st)
            hl.addLayout(tcol, 1)
            self.licence_badge = QLabel(""); self.licence_badge.setObjectName("Badge")
            self.licence_badge.setVisible(False)
            hl.addWidget(self.licence_badge)
            self.btn_help = QPushButton("❓  Aide"); self.btn_help.setObjectName("Ghost")
            self.btn_help.clicked.connect(self.show_help)
            self.btn_settings = QPushButton("⚙  Réglages"); self.btn_settings.setObjectName("Ghost")
            self.btn_settings.clicked.connect(lambda: self.open_settings())
            hl.addWidget(self.btn_help); hl.addWidget(self.btn_settings)
            root.addWidget(header)

            body = QWidget()
            bl = QVBoxLayout(body)
            bl.setContentsMargins(24, 18, 24, 14); bl.setSpacing(14)
            root.addWidget(body, 1)

            # Bandeau d'alerte (visible seulement en cas de probleme d'installation)
            self.script_banner = QLabel(wordWrap=True); self.script_banner.setObjectName("Warn")
            self.script_banner.setTextFormat(Qt.TextFormat.RichText)
            self.script_banner.linkActivated.connect(self.locate_script)
            self.script_banner.setVisible(False)
            bl.addWidget(self.script_banner)

            # --- Etapes 1 et 2, cote a cote (laisse la place au tableau) ---
            steps = QHBoxLayout(); steps.setSpacing(14)
            c1, l1 = self._card(1, "Le bon du fournisseur")
            self.drop = DropZone(self._on_file_chosen, self.pick_excel)
            l1.addWidget(self.drop)
            steps.addWidget(c1, 3)

            c2, l2 = self._card(2, "Fournisseur")
            f2 = QFormLayout(); f2.setVerticalSpacing(8); f2.setHorizontalSpacing(10)
            f2.setLabelAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            f2.addRow("Fournisseur :", self.f_code_tiers)
            nd = QHBoxLayout(); nd.setSpacing(10)
            nd.addWidget(self.f_refdoc, 1)
            nd.addWidget(QLabel("Date :")); nd.addWidget(self.f_bon_date)
            f2.addRow("N° du bon :", self._wrap(nd))
            l2.addLayout(f2)
            steps.addWidget(c2, 2)
            bl.addLayout(steps)

            # --- Etape 3 : verification ---
            c3, l3 = self._card(3, "Vérifiez les articles")
            top = QHBoxLayout(); top.setSpacing(8)
            for color, label in ((COLOR_EXACT, LBL_EXACT), (COLOR_MATCHED, LBL_MATCHED),
                                 (COLOR_NEW, LBL_NEW), (COLOR_WARN, LBL_WARN)):
                top.addWidget(self._legend_chip(color, label))
            top.addStretch(1)
            self.chk_details = QCheckBox("Toutes les colonnes")
            self.chk_details.toggled.connect(self._apply_column_mode)
            top.addWidget(self.chk_details)
            self.btn_match = QPushButton("🔍  Rechercher les articles existants")
            self.btn_match.setToolTip("Retrouve dans votre base les articles déjà connus "
                                      "(fait automatiquement au chargement du fichier).")
            self.btn_match.clicked.connect(self.run_match_action)
            top.addWidget(self.btn_match)
            l3.addLayout(top)

            self.preview_count = QLabel("Commencez par choisir le bon du fournisseur (étape 1).")
            self.preview_count.setObjectName("Hint"); self.preview_count.setWordWrap(True)
            l3.addWidget(self.preview_count)

            self.preview_table = QTableWidget(0, 12)
            self.preview_table.setHorizontalHeaderLabels([
                "Référence", "Désignation", "Quantité", "Prix d'achat", "Prix de vente",
                "TVA %", "Famille", "Code-barres", "MAJ prix achat",
                "État", "Article dans votre logiciel", "Total"])
            self.preview_table.setEditTriggers(
                QAbstractItemView.EditTrigger.DoubleClicked |
                QAbstractItemView.EditTrigger.EditKeyPressed |
                QAbstractItemView.EditTrigger.AnyKeyPressed)
            self.preview_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
            self.preview_table.verticalHeader().setDefaultSectionSize(38)
            # Colonne « Article dans votre logiciel » : texte trop long coupe au
            # MILIEU (debut du nom ET prix visibles) ; texte complet au survol.
            self._match_delegate = MiddleElideDelegate(self.preview_table)
            self.preview_table.setItemDelegateForColumn(self.COL_MATCH, self._match_delegate)
            self.preview_table.horizontalHeaderItem(self.COL_MATCH).setToolTip(
                "L'article de votre logiciel auquel la ligne correspond, "
                "avec son prix d'achat actuel.")
            self.preview_table.setWordWrap(False)
            hh = self.preview_table.horizontalHeader()
            hh.setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
            hh.setSectionResizeMode(self.COL_DESIG, QHeaderView.ResizeMode.Stretch)
            hh.setSectionResizeMode(self.COL_MATCH, QHeaderView.ResizeMode.Stretch)
            hh.setMinimumSectionSize(90)
            self._famille_delegate = FamilleDelegate(parent=self.preview_table)
            self.preview_table.setItemDelegateForColumn(self.COL_FAM, self._famille_delegate)
            self.preview_table.cellChanged.connect(self._on_cell_changed)
            # Clic droit sur une ligne : refuser / accepter un rapprochement.
            self.preview_table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
            self.preview_table.customContextMenuRequested.connect(self._show_table_menu)
            l3.addWidget(self.preview_table, 1)

            self.totals_lbl = QLabel(""); self.totals_lbl.setObjectName("Totals")
            l3.addWidget(self.totals_lbl)
            bl.addWidget(c3, 1)

            # --- barre d'actions ---
            footer = QFrame(); footer.setObjectName("Footer")
            fl = QHBoxLayout(footer)
            fl.setContentsMargins(24, 12, 24, 14); fl.setSpacing(12)
            sc = QVBoxLayout(); sc.setSpacing(6)
            self.status = QLabel("Prêt."); self.status.setObjectName("Status")
            self.status.setWordWrap(True)
            self.busy = QProgressBar(); self.busy.setRange(0, 0)
            self.busy.setTextVisible(False); self.busy.setFixedHeight(6)
            self.busy.setVisible(False)
            sc.addWidget(self.status); sc.addWidget(self.busy)
            fl.addLayout(sc, 1)

            self.btn_undo = QPushButton("↩  Annuler le dernier bon")
            self.btn_undo.setToolTip("Annule le bon que vous venez d'enregistrer "
                                     "(le stock est remis comme avant).")
            self.btn_undo.setEnabled(False)
            self.btn_undo.clicked.connect(self.cancel_last_import)
            self.btn_cancel = QPushButton("Arrêter"); self.btn_cancel.setObjectName("Danger")
            self.btn_cancel.setVisible(False)
            self.btn_cancel.clicked.connect(self.cancel_run)
            self.btn_preview = QPushButton("Tester sans enregistrer")
            self.btn_preview.setToolTip("Vérifie tout sans rien écrire dans votre base.")
            self.btn_preview.clicked.connect(lambda: self.run_import(True))
            self.btn_import = QPushButton("✔  Enregistrer le bon"); self.btn_import.setObjectName("Save")
            self.btn_import.clicked.connect(lambda: self.run_import(False))
            for b in (self.btn_undo, self.btn_cancel, self.btn_preview, self.btn_import):
                fl.addWidget(b)
            root.addWidget(footer)

            # --- fenetre Reglages (base, prix, outils, journal, licence) ---
            self._build_settings_dialog()
            self._apply_column_mode(False)
            self._update_totals()

        def _card(self, n, title):
            card = QFrame(); card.setObjectName("Card")
            lay = QVBoxLayout(card)
            lay.setContentsMargins(18, 14, 18, 16); lay.setSpacing(10)
            h = QHBoxLayout(); h.setSpacing(10)
            num = QLabel(str(n)); num.setObjectName("StepNum")
            num.setAlignment(Qt.AlignmentFlag.AlignCenter); num.setFixedSize(32, 32)
            tl = QLabel(title); tl.setObjectName("StepTitle")
            h.addWidget(num); h.addWidget(tl); h.addStretch(1)
            lay.addLayout(h)
            return card, lay

        @staticmethod
        def _legend_chip(color, text):
            lbl = QLabel(text)
            lbl.setStyleSheet("background:%s; border-radius:8px; padding:4px 10px; "
                              "font-size:10.5pt; color:#1f2937;" % color.name())
            return lbl

        @staticmethod
        def _wrap(layout):
            w = QWidget(); layout.setContentsMargins(0, 0, 0, 0); w.setLayout(layout)
            return w

        def _apply_column_mode(self, show_all):
            simple = {self.COL_REF, self.COL_DESIG, self.COL_QTE, self.COL_PA,
                      self.COL_PV, self.COL_STATUT, self.COL_MATCH}
            for c in range(self.preview_table.columnCount()):
                self.preview_table.setColumnHidden(c, not show_all and c not in simple)

        # ---- fenetre Reglages ------------------------------------------ #
        def _build_settings_dialog(self):
            d = QDialog(self)
            d.setWindowTitle("Réglages — %s" % APP_NAME)
            d.resize(900, 680)
            lay = QVBoxLayout(d); lay.setContentsMargins(16, 16, 16, 12)
            self.settings_tabs = tabs = QTabWidget()
            lay.addWidget(tabs, 1)

            # 1) Base de donnees
            w = QWidget(); v = QVBoxLayout(w); v.setContentsMargins(18, 16, 18, 16); v.setSpacing(12)
            intro = QLabel("En général, il suffit de cliquer sur <b>« Trouver ma base "
                           "automatiquement »</b>. Le logiciel cherche dans :<br>"
                           "<b>%s</b>"
                           "<br>Base sur un autre ordinateur (serveur) : indiquez le nom "
                           "ou l'adresse du serveur, et le chemin de la base <b>tel qu'il "
                           "est sur le serveur</b>." % DEFAULT_DATA_DIR)
            intro.setWordWrap(True); intro.setObjectName("Hint")
            v.addWidget(intro)
            arow = QHBoxLayout()
            self.btn_auto_db = QPushButton("🔎  Trouver ma base automatiquement")
            self.btn_auto_db.setObjectName("Primary")
            self.btn_auto_db.clicked.connect(lambda: self.auto_setup_database())
            arow.addWidget(self.btn_auto_db); arow.addStretch(1)
            v.addLayout(arow)
            f = QFormLayout(); f.setVerticalSpacing(10); f.setHorizontalSpacing(14)
            f.setLabelAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            f.addRow("Dossier (société)", self.db_choice)
            dbrow = QHBoxLayout(); dbrow.addWidget(self.f_database, 1)
            b = QPushButton("Parcourir…"); b.clicked.connect(self.pick_fdb); dbrow.addWidget(b)
            f.addRow("Chemin de la base", self._wrap(dbrow))
            f.addRow("Serveur (vide = ce PC)", self.f_host)
            t = self._tech_section(f)
            t.addRow("Port", self.f_port)
            t.addRow("Utilisateur", self.f_user)
            t.addRow("Mot de passe", self.f_password)
            t.addRow("Encodage (arabe : WIN1256)", self.f_charset)
            rc = QHBoxLayout(); rc.addWidget(self.f_fbclient, 1)
            bb = QPushButton("…"); bb.setFixedWidth(48); bb.clicked.connect(self.pick_fbclient)
            rc.addWidget(bb)
            t.addRow("Librairie Firebird", self._wrap(rc))
            v.addLayout(f)
            trow = QHBoxLayout()
            self.btn_test = QPushButton("Tester la connexion"); self.btn_test.setObjectName("Primary")
            self.btn_test.clicked.connect(self.test_connection)
            self.btn_load_lists = QPushButton("Recharger fournisseurs et familles")
            self.btn_load_lists.clicked.connect(self.load_lists)
            trow.addWidget(self.btn_test); trow.addWidget(self.btn_load_lists); trow.addStretch(1)
            v.addLayout(trow)
            self.conn_result = QLabel(""); self.conn_result.setWordWrap(True)
            self.conn_result.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            v.addWidget(self.conn_result)
            v.addStretch(1)
            tabs.addTab(w, "Base de données")

            # 2) Bon et articles (l'essentiel visible, le technique replie)
            sa = QScrollArea(); sa.setWidgetResizable(True); sa.setWidget(self._tab_bon_articles())
            tabs.addTab(sa, "Bon et articles")

            # 4) Outils
            tabs.addTab(self._tab_outils(), "Outils")

            # 5) Dernier import (resume + details techniques)
            jw = QWidget(); jl = QVBoxLayout(jw); jl.setContentsMargins(14, 14, 14, 14)
            jl.addWidget(self._build_summary_widget())
            jl.addWidget(QLabel("Détails techniques :"))
            self.log = QPlainTextEdit(readOnly=True)
            self.log.setFont(QFont("Consolas", 10))
            jl.addWidget(self.log, 1)
            tabs.addTab(jw, "Dernier import")

            # 6) Licence
            tabs.addTab(self._tab_licence(), "Licence")

            brow = QHBoxLayout(); brow.addStretch(1)
            close = QPushButton("Fermer"); close.setObjectName("Primary")
            close.clicked.connect(d.accept)
            brow.addWidget(close); lay.addLayout(brow)
            d.finished.connect(lambda *_: self._on_settings_closed())
            self.settings_dlg = d

        def open_settings(self, tab=None):
            if tab is not None:
                self.settings_tabs.setCurrentIndex(tab)
            self.settings_dlg.exec()

        def _on_settings_closed(self):
            self._save_settings()
            self._refresh_licence_ui()

        def _tech_section(self, form):
            """Ajoute a 'form' une section « Reglages techniques » repliee ;
            renvoie le QFormLayout ou ranger les reglages techniques."""
            btn = QPushButton("▸  Réglages techniques"); btn.setObjectName("Ghost")
            btn.setCheckable(True)
            box = QWidget(); t = QFormLayout(box)
            t.setContentsMargins(0, 4, 0, 0); t.setVerticalSpacing(10); t.setHorizontalSpacing(14)
            t.setLabelAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            note = QLabel("À ne modifier que si votre installateur vous le demande.")
            note.setObjectName("Warn"); note.setWordWrap(True)
            t.addRow(note)
            box.setVisible(False)

            def toggle(on):
                box.setVisible(on)
                btn.setText(("▾  " if on else "▸  ") + "Réglages techniques")
            btn.toggled.connect(toggle)
            form.addRow(btn)
            form.addRow(box)
            return t

        def _tab_bon_articles(self):
            w = QWidget(); f = QFormLayout(w)
            f.setLabelAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            f.setContentsMargins(18, 16, 18, 16); f.setVerticalSpacing(12)
            intro = QLabel("Les prix de vente proposés restent modifiables dans le tableau, "
                           "ligne par ligne, avant d'enregistrer.")
            intro.setObjectName("Hint"); intro.setWordWrap(True)
            f.addRow(intro)
            f.addRow("Marge sur le prix d'achat", self.f_marge)
            f.addRow("Famille des nouveaux articles", self.f_default_famille)
            f.addRow("Dépôt", self.f_code_depot)

            t = self._tech_section(f)
            t.addRow(QLabel("<b>Prix de vente</b>"))
            t.addRow("", self.f_prix_vente_auto)
            t.addRow(QLabel("Arrondi du prix de vente (vers le haut) :"))
            t.addRow(self._arrondi_widget())
            t.addRow(QLabel("<b>Articles et familles</b>"))
            t.addRow("TVA par défaut", self.f_default_tva)
            t.addRow("Nom de la famille par défaut", self.f_default_famille_int)
            t.addRow("", self.f_match_famille)
            t.addRow("", self.f_create_familles)
            t.addRow("", self.f_calc_ttc)
            t.addRow("", self.f_maj_code_barres)
            t.addRow("", self.f_barcode_ref)
            t.addRow("", self.f_ref_designation)
            t.addRow("", self.f_match_par_desig)
            t.addRow("Alerte si le prix d'achat change de plus de", self.f_maj_seuil)
            t.addRow(QLabel("<b>Fournisseur et bon</b>"))
            t.addRow("Nom d'un nouveau fournisseur", self.f_raison)
            t.addRow("", self.f_create_tiers)
            t.addRow("Type de pièce", self.f_code_type_piece)
            t.addRow(QLabel("<b>Avancé</b>"))
            t.addRow("Colonne prix (Excel)", self.f_colonne_prix)
            t.addRow("Unité par défaut — code", self.f_default_unite)
            t.addRow("Unité par défaut — nom", self.f_default_unite_int)
            t.addRow("Seuil ID réservés", self.f_reserved)
            return w

        # ---- arrondi en 3 lignes claires (stocke dans f_arrondi) -------- #
        def _arrondi_widget(self):
            def spin(maxi):
                sp = QSpinBox(); sp.setRange(1, maxi); sp.setSuffix(" DA")
                sp.valueChanged.connect(self._arrondi_changed)
                return sp
            self.arr_s1, self.arr_p1 = spin(1000000), spin(100000)
            self.arr_s2, self.arr_p2 = spin(1000000), spin(100000)
            self.arr_p3 = spin(100000)
            g = QGridLayout(); g.setHorizontalSpacing(8); g.setVerticalSpacing(8)
            rows = [("Moins de", self.arr_s1, self.arr_p1),
                    ("Jusqu'à", self.arr_s2, self.arr_p2),
                    ("Au-delà", None, self.arr_p3)]
            for i, (lab, seuil, pas) in enumerate(rows):
                g.addWidget(QLabel(lab), i, 0)
                if seuil is not None:
                    g.addWidget(seuil, i, 1)
                g.addWidget(QLabel("→ arrondir à"), i, 2)
                g.addWidget(pas, i, 3)
            g.setColumnStretch(4, 1)
            return self._wrap(g)

        def _sync_arrondi_widgets(self):
            """f_arrondi (texte « 200:5, 1000:10, *:50 ») -> les 5 cases."""
            if not hasattr(self, "arr_s1"):
                return
            tiers = parse_arrondi(self.f_arrondi.text())
            fixed = [t for t in tiers if t[0] is not None][:2]
            while len(fixed) < 2:
                fixed.append([fixed[-1][0] * 5 if fixed else 200, 10])
            last = next((t[1] for t in tiers if t[0] is None), tiers[-1][1])
            vals = (fixed[0][0], fixed[0][1], fixed[1][0], fixed[1][1], last)
            for sp, v in zip((self.arr_s1, self.arr_p1, self.arr_s2, self.arr_p2, self.arr_p3), vals):
                sp.blockSignals(True); sp.setValue(int(v)); sp.blockSignals(False)

        def _arrondi_changed(self, *_):
            """Les 5 cases -> f_arrondi, puis recalcul des prix de vente."""
            s1, s2 = self.arr_s1.value(), self.arr_s2.value()
            if s2 <= s1:
                s2 = s1 + 1
            self.f_arrondi.setText("%d:%d, %d:%d, *:%d" % (
                s1, self.arr_p1.value(), s2, self.arr_p2.value(), self.arr_p3.value()))
            self._recompute_all_pv()

        def _tab_outils(self):
            w = QWidget(); g = QGridLayout(w)
            g.setContentsMargins(18, 16, 18, 16)
            g.setColumnStretch(1, 1); g.setVerticalSpacing(14); g.setHorizontalSpacing(16)
            self.btn_template = QPushButton("Créer un modèle Excel")
            self.btn_template.clicked.connect(self.make_template_action)
            self.btn_apply_bc = QPushButton("Appliquer les codes-barres")
            self.btn_apply_bc.clicked.connect(self.run_apply_barcodes_action)
            self.btn_sync_bc = QPushButton("Synchroniser les codes-barres")
            self.btn_sync_bc.clicked.connect(self.run_sync_barcodes_action)
            self.btn_repair = QPushButton("Réparer l'arabe")
            self.btn_repair.clicked.connect(self.run_repair_action)
            self.btn_clean = QPushButton("Nettoyer les articles « ? »")
            self.btn_clean.clicked.connect(self.run_clean_action)
            items = [
                (self.btn_template, "Fichier Excel vide, avec les bonnes colonnes, à donner "
                                    "à un fournisseur."),
                (self.btn_apply_bc, "Ajoute les codes-barres du fichier chargé aux articles "
                                    "déjà existants. Ne crée pas de bon, ne touche pas au stock."),
                (self.btn_sync_bc, "Rend visibles dans la fiche article les codes-barres "
                                   "d'anciens imports."),
                (self.btn_repair, "Corrige les noms arabes déformés par un ancien import."),
                (self.btn_clean, "Supprime les articles dont le nom contient « ? » "
                                 "(ancien import mal encodé). Demande confirmation."),
            ]
            for i, (btn, desc) in enumerate(items):
                btn.setMinimumWidth(300)
                g.addWidget(btn, i, 0)
                lbl = QLabel(desc); lbl.setWordWrap(True); lbl.setObjectName("Hint")
                g.addWidget(lbl, i, 1)
            note = QLabel("Conseil : faites une sauvegarde de votre base avant d'utiliser "
                          "ces outils.")
            note.setObjectName("Warn"); note.setWordWrap(True)
            g.addWidget(note, len(items), 0, 1, 2)
            g.setRowStretch(len(items) + 1, 1)
            return w

        def _tab_licence(self):
            w = QWidget(); v = QVBoxLayout(w)
            v.setContentsMargins(18, 16, 18, 16); v.setSpacing(12)
            self.lic_state = QLabel(""); self.lic_state.setWordWrap(True)
            self.lic_state.setStyleSheet("font-size:14pt; font-weight:600;")
            v.addWidget(self.lic_state)
            v.addWidget(QLabel("Code de cet ordinateur (à donner au vendeur) :"))
            code = QLabel(licence.code_pc()); code.setObjectName("CodePC")
            code.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            row = QHBoxLayout(); row.addWidget(code); row.addStretch(1)
            v.addLayout(row)
            b = QPushButton("Saisir une nouvelle clé…"); b.clicked.connect(self._change_licence)
            row2 = QHBoxLayout(); row2.addWidget(b); row2.addStretch(1)
            v.addLayout(row2)
            ver = QLabel("%s — version %s" % (APP_NAME, APP_VERSION)); ver.setObjectName("Hint")
            v.addStretch(1); v.addWidget(ver)
            return w

        def _refresh_licence_ui(self):
            info = licence.current_licence()
            if info.ok:
                self.lic_state.setText("✅  " + info.resume())
                self.licence_badge.setText("✔  " + (info.nom or "Licence active"))
            else:
                txt = "Non activé : " + info.message
                if not licence.licence_required():
                    txt += "\n(Version de développement : la licence n'est pas exigée.)"
                self.lic_state.setText(txt)
            self.licence_badge.setVisible(info.ok)

        def _change_licence(self):
            if ActivationDialog(self).exec():
                self._refresh_licence_ui()

        def show_help(self):
            QMessageBox.information(
                self, "Aide — %s" % APP_NAME,
                "<h3>Enregistrer un bon en 3 étapes</h3>"
                "<p><b>1.</b> Cliquez sur <b>Choisir le fichier</b> (ou glissez le fichier) : "
                "le bon Excel ou PDF envoyé par le fournisseur.</p>"
                "<p><b>2.</b> Choisissez le <b>fournisseur</b> dans la liste "
                "(tapez quelques lettres pour le trouver).</p>"
                "<p><b>3.</b> Regardez les articles, puis cliquez sur "
                "<b>✔ Enregistrer le bon</b>.</p>"
                "<h3>Les couleurs</h3>"
                "<p>🟩 <b>Existe déjà</b> : l'article est déjà dans votre base.<br>"
                "🟨 <b>Retrouvé</b> : un article qui semble identique a été trouvé. "
                "Si ce n'est pas le bon, <b>clic droit</b> sur la ligne → "
                "« Ce n'est pas le même article ».<br>"
                "🟪 <b>Nouveau</b> : l'article sera créé.<br>"
                "🟧 <b>À vérifier</b> : quantité ou prix à 0, ou prix très différent.</p>"
                "<p>Pour corriger une valeur, double-cliquez dans la case.</p>"
                "<p>En cas d'erreur, le bouton <b>↩ Annuler le dernier bon</b> "
                "remet le stock comme avant.</p>")

        def _build_summary_widget(self):
            w = QWidget(); grid = QGridLayout(w); grid.setColumnStretch(1, 1)
            self.summary_state = QLabel("—")
            sf = QFont(); sf.setPointSize(13); sf.setBold(True); self.summary_state.setFont(sf)
            self.summary_state.setWordWrap(True)
            grid.addWidget(self.summary_state, 0, 0, 1, 2)
            self.sum_fields = {}
            rows = [("piece", "Bon de réception"), ("tiers", "Fournisseur / dépôt"),
                    ("lus", "Lignes lues"), ("crees", "Articles créés"),
                    ("existants", "Articles existants"), ("maj", "Prix d'achat mis à jour"),
                    ("barcodes", "Codes-barres renseignés"),
                    ("ht", "Total HT"), ("tva", "Total TVA"), ("ttc", "Total TTC")]
            for i, (k, lab) in enumerate(rows, start=1):
                grid.addWidget(QLabel("<b>%s</b>" % lab), i, 0,
                               Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignTop)
                v = QLabel("—"); v.setWordWrap(True)
                v.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
                self.sum_fields[k] = v; grid.addWidget(v, i, 1)
            return w

        # ---- demarrage ------------------------------------------------- #
        def _db_configured(self):
            return bool(self._settings().value("database"))

        def _on_startup(self):
            self._refresh_licence_ui()
            self._refresh_db_choices()
            if not self._db_configured():
                # 1re utilisation : on cherche et on branche la base tout seul.
                if self.auto_setup_database(quiet=True):
                    self.status.setText("✔ Base « %s » trouvée et connectée. Choisissez "
                                        "le bon du fournisseur." % db_label(self.f_database.text()))
                    return
                QMessageBox.information(
                    self, "Bienvenue dans %s" % APP_NAME,
                    "Première utilisation : la base de données de NetFact2 n'a pas été "
                    "trouvée automatiquement dans %s.\n\n"
                    "Dans la fenêtre suivante, choisissez le fichier de la base avec "
                    "« Parcourir… », puis cliquez sur « Tester la connexion »." % data_dir())
                self.open_settings(0)
                return
            self.status.setText("Connexion à la base…")
            QApplication.processEvents()
            self.load_lists()
            ok = self.conn_result.text().startswith("✓")
            self.status.setText("Prêt. Choisissez le bon du fournisseur." if ok else
                                "⚠ Base de données injoignable — vérifiez dans Réglages.")

        def _on_file_chosen(self, path):
            self.excel_edit.setText(path)
            self.load_preview(path)

        def _update_totals(self):
            n = self.preview_table.rowCount()
            if n == 0:
                self.totals_lbl.setText("")
                return
            tof = getattr(self.tool_mod, "to_float", None) if self.tool_mod else None
            total, counts = 0.0, {}
            for r in range(n):
                q = self.preview_table.item(r, self.COL_QTE)
                p = self.preview_table.item(r, self.COL_PA)
                if tof:
                    total += tof(q.text() if q else "0", 0.0) * tof(p.text() if p else "0", 0.0)
                s = self.preview_table.item(r, self.COL_STATUT)
                key = (s.text() if s else "").split(" ")[0]
                if key:
                    counts[key] = counts.get(key, 0) + 1
            parts = ["%d article%s" % (n, "s" if n > 1 else ""),
                     "Total : %s DA" % fmt_money(total)]
            detail = []
            for lbl, one, many in ((LBL_NEW, "nouveau", "nouveaux"),
                                   (LBL_EXACT, "déjà existant", "déjà existants"),
                                   (LBL_MATCHED, "retrouvé", "retrouvés"),
                                   (LBL_WARN, "à vérifier", "à vérifier")):
                c = counts.get(lbl.split(" ")[0], 0)
                if c:
                    detail.append("%d %s" % (c, one if c == 1 else many))
            txt = "   ·   ".join(parts)
            if detail:
                txt += "      (" + ", ".join(detail) + ")"
            self.totals_lbl.setText(txt)

        # ---- defaults / settings --------------------------------------- #
        def _apply_defaults_from_tool(self):
            if not self.tool_mod:
                return
            dc = getattr(self.tool_mod, "DEFAULT_CONFIG", {})
            # Base par defaut : celle trouvee dans le dossier NetFact2.
            dbs = find_databases()
            self.f_database.setText(dbs[0] if dbs else data_dir() + "\\")
            self.f_user.setText(dc.get("user", "SYSDBA"))
            self.f_password.setText(dc.get("password", "masterkey"))
            cs = dc.get("charset", "WIN1256")
            if cs and self.f_charset.findText(cs) < 0:
                self.f_charset.insertItem(0, cs)
            self.f_charset.setCurrentText(cs)
            if "prix_vente_auto" in dc:
                self.f_prix_vente_auto.setChecked(bool(dc["prix_vente_auto"]))
            if "marge_pct" in dc:
                try: self.f_marge.setValue(float(dc["marge_pct"]))
                except (TypeError, ValueError): pass
            if dc.get("arrondi_paliers"):
                self.f_arrondi.setText(format_arrondi(dc["arrondi_paliers"]))

        def _settings(self):
            return QSettings(ORG, APP)

        def _load_settings(self):
            s = self._settings()
            if s.value("database"):
                cfg = {}
                for k in self.FIELD_KEYS:
                    val = s.value(k)
                    if val is not None and val != "":
                        cfg[k] = val
                for b in self.BOOL_KEYS:
                    v = s.value(b)
                    if v is not None:
                        cfg[b] = str(v).lower() in ("true", "1")
                self._apply_config_dict(cfg)
                pw = unprotect_secret(s.value("password_enc"))
                if pw:
                    self.f_password.setText(pw)
                mv = s.value("marge_pct")
                if mv is not None:
                    try: self.f_marge.setValue(float(mv))
                    except (TypeError, ValueError): pass
                at = s.value("arrondi_paliers_text")
                if at:
                    self.f_arrondi.setText(str(at))
            last_excel = s.value("last_excel")
            if last_excel and os.path.isfile(last_excel):
                self.excel_edit.setText(last_excel)
                self.load_preview(last_excel)

        def _save_settings(self):
            s = self._settings(); cfg = self._build_config_dict()
            for k in self.FIELD_KEYS:
                s.setValue(k, cfg.get(k, ""))
            for b in self.BOOL_KEYS:
                s.setValue(b, bool(cfg.get(b)))
            # Mot de passe de la base : chiffre (jamais en clair)
            s.setValue("password_enc", protect_secret(self.f_password.text()))
            s.setValue("marge_pct", float(cfg.get("marge_pct", 50)))
            s.setValue("arrondi_paliers_text", self.f_arrondi.text())
            if self.excel_edit.text().strip():
                s.setValue("last_excel", self.excel_edit.text().strip())

        def closeEvent(self, ev):
            try:
                self._save_settings()
            finally:
                super().closeEvent(ev)

        def _refresh_script_banner(self):
            """Bandeau visible UNIQUEMENT en cas de probleme d'installation."""
            if self.script_path and not self.tool_err:
                self.script_banner.setVisible(False)
                return
            if self.script_path:
                msg = ("⚠  Installation incomplète : %s Réinstallez l'application."
                       % friendly_error(self.tool_err))
            else:
                msg = ("⚠  <b>Fichier %s introuvable.</b> Réinstallez l'application, "
                       "ou <a href='#'>cliquez ici pour le localiser</a>." % SCRIPT_NAME)
            self.script_banner.setText(msg)
            self.script_banner.setVisible(True)

        # ---- selecteurs ------------------------------------------------- #
        def locate_script(self, *_):
            path, _f = QFileDialog.getOpenFileName(self, "Localiser %s" % SCRIPT_NAME, "", "Python (*.py)")
            if path:
                self.script_path = path
                self.tool_mod, self.tool_err = load_tool_module(path)
                self._apply_defaults_from_tool(); self._refresh_script_banner()

        def pick_excel(self):
            path, _f = QFileDialog.getOpenFileName(
                self, "Choisir le fichier fournisseur (Excel ou PDF)", "",
                "Fournisseur (*.xlsx *.xlsm *.pdf);;Excel (*.xlsx *.xlsm);;PDF (*.pdf)")
            if path:
                self.excel_edit.setText(path); self.load_preview(path)

        def _read_source(self, path, cfg, infos=None):
            """Lit le fichier fournisseur selon son extension (PDF ou Excel).
            Pour un PDF, 'infos' recoit le N°, la date et le texte de l'en-tete."""
            if path.lower().endswith(".pdf"):
                return self.tool_mod.read_pdf(path, cfg, infos)
            return self.tool_mod.read_excel(path, cfg)

        def _apply_doc_infos(self, infos):
            """Remplit N° du bon, date et fournisseur a partir de l'en-tete du PDF."""
            notes = []
            num = infos.get("numero")
            if num:
                self.f_refdoc.setText(num); notes.append("n° %s" % num)
            iso = infos.get("date")
            d = QDate.fromString(iso, "yyyy-MM-dd") if iso else QDate()
            if d.isValid():
                self.f_bon_date.setDate(d); notes.append("du %s" % d.toString("dd/MM/yyyy"))
            else:
                self.f_bon_date.setDate(QDate.currentDate())
            four = self._guess_supplier(infos.get("texte") or "")
            if four:
                notes.append("fournisseur %s" % four)
            return notes

        def _guess_supplier(self, text):
            """Si le nom d'UN SEUL fournisseur connu apparait sur le bon, on le
            pre-selectionne (sans jamais ecraser un choix deja fait)."""
            if not text or not self._fournisseurs or self.f_code_tiers.currentText().strip():
                return None
            norm = self.tool_mod.norm
            # on ignore la ligne « Client : » (c'est VOTRE nom, pas le fournisseur)
            body = " ".join(l for l in text.splitlines()
                            if not norm(l).startswith("client"))
            t = " %s " % re.sub(r"[^0-9a-z]+", " ", norm(body))
            hits = []
            for f in self._fournisseurs:
                nr = re.sub(r"[^0-9a-z]+", " ", norm(f.get("raison") or "")).strip()
                if len(nr) >= 4 and (" %s " % nr) in t:
                    hits.append(f)
            if len(hits) != 1:
                return None
            code = hits[0]["code"]
            for i in range(self.f_code_tiers.count()):
                if self.f_code_tiers.itemData(i) == code:
                    self.f_code_tiers.setCurrentIndex(i)
                    return hits[0].get("raison") or code
            return None

        def pick_fdb(self):
            path, _f = QFileDialog.getOpenFileName(
                self, "Choisir la base", data_dir(), "Base NetFact (*.fdb *.FDB *.gdb);;Tous (*)")
            if path:
                self.f_database.setText(os.path.normpath(path))
                self._refresh_db_choices()

        # ---- base NetFact2 : detection et connexion automatiques ------- #
        def _refresh_db_choices(self):
            self.db_choice.clear()
            dbs = find_databases()
            if not dbs:
                self.db_choice.addItem("(aucune base trouvée dans %s)" % data_dir(), "")
                return
            cur = os.path.normcase(os.path.normpath(self.f_database.text().strip() or "-"))
            for p in dbs:
                self.db_choice.addItem(db_label(p), p)
                if os.path.normcase(os.path.normpath(p)) == cur:
                    self.db_choice.setCurrentIndex(self.db_choice.count() - 1)

        def _on_db_chosen(self, idx):
            path = self.db_choice.itemData(idx)
            if path:
                self.f_database.setText(path)
                self.f_host.setText(self.f_host.text() or "localhost")
                self.test_connection()

        def _try_connect(self, cfg):
            """Essaie de se connecter. Si la librairie cliente Firebird manque,
            essaie les fbclient.dll installes pres de NetFact2 / Firebird.
            Renvoie (ok, fb_client_library_utilisee, message_erreur)."""
            libs = [cfg.get("fb_client_library") or None]
            if not cfg.get("fb_client_library"):
                libs += fbclient_candidates()
            err = ""
            for lib in libs:
                c = dict(cfg); c["fb_client_library"] = lib
                try:
                    self.tool_mod.connect(c).close()
                    return True, lib, ""
                except SystemExit as exc:
                    err = str(exc.code)
                except Exception as exc:  # noqa: BLE001
                    err = str(exc)
                low = err.lower()
                if not any(k in low for k in ("fbclient", "client library", "load_api",
                                              "could not find", ".dll", "cannot load")):
                    break      # autre probleme qu'une librairie : inutile d'insister
            return False, None, err

        def _choose_database(self, dbs):
            """Plusieurs bases NetFact2 : l'utilisateur choisit la sienne."""
            d = QDialog(self); d.setWindowTitle("Choisissez votre dossier")
            d.setMinimumWidth(520)
            v = QVBoxLayout(d); v.setContentsMargins(22, 18, 22, 16); v.setSpacing(10)
            v.addWidget(QLabel("<b>Plusieurs dossiers NetFact2 ont été trouvés.</b><br>"
                               "Choisissez celui dans lequel enregistrer les bons :"))
            lst = QListWidget(); lst.setStyleSheet("QListWidget{font-size:13pt;} "
                                                   "QListWidget::item{padding:10px;}")
            import datetime as _dt
            for p in dbs:
                when = _dt.datetime.fromtimestamp(os.path.getmtime(p)).strftime("%d/%m/%Y")
                it = QListWidgetItem("%s      (modifié le %s)" % (db_label(p), when))
                it.setData(Qt.ItemDataRole.UserRole, p)
                lst.addItem(it)
            lst.setCurrentRow(0)            # la plus recemment utilisee
            lst.itemDoubleClicked.connect(lambda *_: d.accept())
            v.addWidget(lst, 1)
            row = QHBoxLayout(); row.addStretch(1)
            no = QPushButton("Annuler"); no.clicked.connect(d.reject)
            ok = QPushButton("Choisir"); ok.setObjectName("Save"); ok.clicked.connect(d.accept)
            row.addWidget(no); row.addWidget(ok); v.addLayout(row)
            if d.exec() and lst.currentItem():
                return lst.currentItem().data(Qt.ItemDataRole.UserRole)
            return None

        def auto_setup_database(self, quiet=False):
            """Trouve la base NetFact2 du PC, s'y connecte et enregistre le
            reglage. Renvoie True si la base est prete."""
            dbs = find_databases()
            if not dbs:
                if not quiet:
                    self._set_conn(False, "Aucune base trouvée dans %s. Choisissez-la "
                                          "avec « Parcourir… »." % data_dir())
                return False
            path = dbs[0] if len(dbs) == 1 else self._choose_database(dbs)
            if not path:
                return False
            self.f_database.setText(path)
            if not self.f_host.text().strip():
                self.f_host.setText("localhost")
            self._set_conn(None, "Connexion à « %s »…" % db_label(path))
            self.status.setText("Connexion à la base « %s »…" % db_label(path))
            QApplication.processEvents()
            ok, lib, err = self._try_connect(self._build_config_dict())
            if not ok:
                self._report_conn_error(err)
                self.status.setText("⚠ Connexion impossible à « %s » — voir Réglages."
                                    % db_label(path))
                return False
            if lib:
                self.f_fbclient.setText(lib)
            self._refresh_db_choices()
            self._set_conn(True, "Connexion réussie à « %s »." % db_label(path))
            self._save_settings()
            self.load_lists()
            self.status.setText("✔ Connecté à la base « %s »." % db_label(path))
            return True

        def pick_fbclient(self):
            path, _f = QFileDialog.getOpenFileName(self, "Choisir fbclient", "", "Librairies (*.dll *.so *.dylib);;Tous (*)")
            if path:
                self.f_fbclient.setText(path)

        # ---- apercu hors-ligne ----------------------------------------- #
        def load_preview(self, path):
            self.preview_table.setRowCount(0)
            self._pv_manual.clear()
            self._match_rows = {}
            self._row_status = {}
            self._update_totals()
            if not self.tool_mod:
                self.preview_count.setText("Lecture impossible : installation incomplète.")
                return
            is_pdf = path.lower().endswith(".pdf")
            self.preview_count.setStyleSheet("")
            self.preview_count.setText("Lecture du fichier en cours…")
            self.drop.set_file(path, "Lecture en cours…")
            QApplication.processEvents()
            try:
                base = json.loads(json.dumps(getattr(self.tool_mod, "DEFAULT_CONFIG", {})))
                base.update(self._build_config_dict())
                infos = {}
                lines = self._read_source(path, base, infos)
            except Exception as exc:  # noqa: BLE001
                self.drop.set_file(None)
                self.preview_count.setText("❌  Ce fichier n'a pas pu être lu : %s"
                                           % friendly_error(str(exc)))
                self.preview_count.setStyleSheet("color:#b91c1c; font-weight:600;")
                return
            if not lines:
                self.drop.set_file(None)
                self.preview_count.setText("❌  Aucun article trouvé dans ce fichier.")
                self.preview_count.setStyleSheet("color:#b91c1c; font-weight:600;")
                return
            self._fill_table_from_lines(lines, base)
            bad = self._flag_recon(lines)
            notes = self._apply_doc_infos(infos)
            self.drop.set_file(path, "%d article(s) lu(s)%s%s" % (
                len(lines), (" — %d ligne(s) à vérifier" % bad) if bad else "",
                (" · Bon " + ", ".join(notes)) if notes else ""))
            msg = ("Double-cliquez sur une case pour la corriger. "
                   "Clic droit sur une ligne jaune si l'article retrouvé n'est pas le bon.")
            charset = str(base.get("charset", "")).upper()
            desigs = [ln.get("designation") or "" for ln in lines]

            def _nonlatin(s):
                try:
                    s.encode("latin-1"); return False
                except UnicodeEncodeError:
                    return True

            has_q = any("?" in d for d in desigs)
            has_arabic = any(_nonlatin(d) for d in desigs)
            warn = ""
            if has_q and charset not in ("WIN1256", "UTF8", "UNICODE_FSS"):
                warn = ("⚠  Le texte arabe deviendra « ? » : dans Réglages > Base de données, "
                        "choisissez l'encodage WIN1256.")
            elif has_arabic and charset in ("UTF8", "UNICODE_FSS"):
                warn = ("⚠  Le texte arabe sera déformé : dans Réglages > Base de données, "
                        "choisissez l'encodage WIN1256.")
            self.preview_count.setStyleSheet("color:#b45309; font-weight:600;" if warn else "")
            self.preview_count.setText(warn or msg)
            self._update_totals()
            # Recherche automatique des articles deja existants dans la base.
            if self._db_configured() and self.script_path:
                QTimer.singleShot(150, self._auto_match)

        def _auto_match(self):
            if self.proc is None and self.preview_table.rowCount():
                self.run_match_action()

        def _fill_table_from_lines(self, lines, base):
            """Remplit la table depuis une liste de lignes (sans effacer les edits precedents)."""
            auto = bool(base.get("prix_vente_auto"))
            marge = float(base.get("marge_pct", 50) or 0)
            tiers = base.get("arrondi_paliers") or [[200, 5], [1000, 10], [None, 50]]
            round_fn = getattr(self.tool_mod, "round_price_up", None) if self.tool_mod else None

            with self._suspend_cellchanged():
                self.preview_table.setRowCount(len(lines))
                for r, ln in enumerate(lines):
                    pa = float(ln["prix"])
                    if auto and round_fn:
                        pv = round_fn(pa * (1 + marge / 100.0), tiers)
                    else:
                        pv = 0.0
                    ht = float(ln["qte"]) * pa

                    vals = [
                        ln["ref_art"],
                        ln["designation"],
                        self._fmt(ln["qte"]),
                        self._fmt(pa),
                        self._fmt(pv) if pv else "",
                        self._fmt(ln["tva"]),
                        ln.get("famille") or "",
                        ln.get("code_barres") or "",
                        "",           # MAJ PA? — vide au depart
                        "",           # Statut
                        "",           # Match
                        self._fmt(ht),
                    ]
                    for c, txt in enumerate(vals):
                        it = QTableWidgetItem(str(txt))
                        # Colonnes lecture-seule : Statut, Match, Total HT
                        if c in (self.COL_STATUT, self.COL_MATCH, self.COL_TOTAL):
                            it.setFlags(it.flags() & ~Qt.ItemFlag.ItemIsEditable)
                        elif c == self.COL_MAJ_PA:
                            it.setFlags(Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled)
                            it.setCheckState(Qt.CheckState.Unchecked)
                        else:
                            it.setFlags(it.flags() | Qt.ItemFlag.ItemIsEditable)
                        if c in (self.COL_QTE, self.COL_PA, self.COL_PV,
                                 self.COL_TVA, self.COL_TOTAL):
                            it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                        self.preview_table.setItem(r, c, it)
            self._flag_ocr_anomalies()

        @contextlib.contextmanager
        def _suspend_cellchanged(self):
            """Gestionnaire de contexte qui suspend le handler cellChanged."""
            old = self._cc_guard
            self._cc_guard = True
            try:
                yield
            finally:
                self._cc_guard = old

        def _on_cell_changed(self, row, col):
            """Recompute prix vente / total quand une cellule est editee."""
            if self._cc_guard:
                return
            with self._suspend_cellchanged():
                self._recompute_row(row, col)
            self._flag_ocr_anomalies()

        def _recompute_row(self, row, col):
            """Recalcule PV et/ou Total pour la ligne 'row' apres edition de 'col'."""
            def cell(c):
                it = self.preview_table.item(row, c)
                return it.text() if it else ""

            def set_cell(c, v):
                it = self.preview_table.item(row, c)
                if it:
                    it.setText(v)
                else:
                    nit = QTableWidgetItem(v)
                    nit.setFlags(nit.flags() & ~Qt.ItemFlag.ItemIsEditable)
                    self.preview_table.setItem(row, c, nit)

            if self.tool_mod:
                tof = getattr(self.tool_mod, "to_float", float)
            else:
                tof = lambda v, d=0.0: float(str(v).replace(",", ".") or d)

            pa  = tof(cell(self.COL_PA), 0.0)
            qte = tof(cell(self.COL_QTE), 0.0)
            tva = tof(cell(self.COL_TVA), 0.0)

            if col == self.COL_PV:
                # Utilisateur a edite PV manuellement -> marquer
                self._pv_manual.add(row)
            elif col == self.COL_PA and row not in self._pv_manual:
                # Recalculer PV depuis PA
                if self.f_prix_vente_auto.isChecked() and pa > 0:
                    marge = float(self.f_marge.value())
                    paliers = parse_arrondi(self.f_arrondi.text())
                    if self.tool_mod:
                        round_fn = getattr(self.tool_mod, "round_price_up", None)
                        if round_fn:
                            pv = round_fn(pa * (1 + marge / 100.0), paliers)
                            set_cell(self.COL_PV, self._fmt(pv))

            # Total HT = PA * Qte (sans TVA dans la colonne Total, coherent avec l'outil)
            total = pa * qte
            set_cell(self.COL_TOTAL, self._fmt(total))

        def _recompute_all_pv(self):
            """Recalcule les PV de toutes les lignes NON saisies manuellement."""
            if not self.tool_mod:
                return
            auto = self.f_prix_vente_auto.isChecked()
            marge = float(self.f_marge.value())
            paliers = parse_arrondi(self.f_arrondi.text())
            round_fn = getattr(self.tool_mod, "round_price_up", None)
            tof = getattr(self.tool_mod, "to_float", None)
            if not tof:
                return

            with self._suspend_cellchanged():
                for r in range(self.preview_table.rowCount()):
                    if r in self._pv_manual:
                        continue
                    pa_it = self.preview_table.item(r, self.COL_PA)
                    if not pa_it:
                        continue
                    pa = tof(pa_it.text(), 0.0)
                    qte_it = self.preview_table.item(r, self.COL_QTE)
                    qte = tof(qte_it.text() if qte_it else "0", 0.0)
                    if auto and round_fn and pa > 0:
                        pv = round_fn(pa * (1 + marge / 100.0), paliers)
                        pv_it = self.preview_table.item(r, self.COL_PV)
                        if pv_it:
                            pv_it.setText(self._fmt(pv))
                    # Recalcule aussi le total
                    tot_it = self.preview_table.item(r, self.COL_TOTAL)
                    if tot_it:
                        tot_it.setText(self._fmt(pa * qte))

        def _flag_ocr_anomalies(self):
            """Colore en orange les lignes avec qte<=0 ou prix<=0."""
            seuil_pct = float(getattr(self, "f_maj_seuil", None) and self.f_maj_seuil.value() or 40)
            warnings = 0
            tof = getattr(self.tool_mod, "to_float", None) if self.tool_mod else None
            if not tof:
                return
            nb = self.preview_table.rowCount()
            for r in range(nb):
                pa_it = self.preview_table.item(r, self.COL_PA)
                qte_it = self.preview_table.item(r, self.COL_QTE)
                stat_it = self.preview_table.item(r, self.COL_STATUT)
                match_it = self.preview_table.item(r, self.COL_MATCH)
                pa  = tof(pa_it.text() if pa_it else "0", 0.0)
                qte = tof(qte_it.text() if qte_it else "0", 0.0)
                # Prix d'achat actuel de l'article retrouve (donnee cachee de la cellule)
                match_pa = None
                if match_it is not None:
                    try:
                        v = match_it.data(Qt.ItemDataRole.UserRole)
                        match_pa = float(v) if v else None
                    except (TypeError, ValueError):
                        match_pa = None
                bad_ocr = (qte <= 0 or pa <= 0)
                bad_prix = False
                if match_pa and pa > 0 and seuil_pct > 0:
                    diff_pct = abs(pa - match_pa) / match_pa * 100 if match_pa else 0
                    bad_prix = diff_pct > seuil_pct
                if not stat_it:
                    continue
                with self._suspend_cellchanged():
                    if bad_ocr or bad_prix:
                        warnings += 1
                        stat_it.setText(LBL_WARN if bad_ocr else "%s (prix)" % LBL_WARN)
                        stat_it.setBackground(COLOR_WARN)
                    elif stat_it.text() in (LBL_WARN, "%s (prix)" % LBL_WARN):
                        # Ligne corrigee : on remet son etat normal.
                        stat_it.setText(self._row_status.get(r, ""))
                        ref_it = self.preview_table.item(r, self.COL_DESIG)
                        if ref_it:
                            stat_it.setBackground(ref_it.background())
            self._update_totals()

        def _flag_recon(self, lines):
            """Colore (orange) les lignes d'un PDF dont Qte x Prix != Montant —
            signe d'une lecture douteuse a verifier. Retourne le nombre."""
            bad = 0
            with self._suspend_cellchanged():
                for r, ln in enumerate(lines):
                    if r >= self.preview_table.rowCount():
                        break
                    if ln.get("recon") is False:
                        bad += 1
                        for c in range(self.preview_table.columnCount()):
                            it = self.preview_table.item(r, c)
                            if it:
                                it.setBackground(COLOR_WARN)
                        st = self.preview_table.item(r, self.COL_STATUT)
                        if st:
                            st.setText("%s (montant)" % LBL_WARN)
            self._update_totals()
            return bad

        # ---- collecte des lignes depuis la table ------------------------ #
        def _collect_lines_from_table(self):
            """Lit chaque ligne de la table et retourne la liste de dicts."""
            tof = getattr(self.tool_mod, "to_float", None) if self.tool_mod else None
            if not tof:
                def tof(v, d=0.0):
                    try: return float(str(v).replace(",", "."))
                    except (TypeError, ValueError): return d

            rows = []
            nb = self.preview_table.rowCount()
            for r in range(nb):
                def cell(c):
                    it = self.preview_table.item(r, c)
                    return (it.text() if it else "").strip()

                ref = cell(self.COL_REF)
                if not ref:
                    continue
                d = {
                    "ref_art":     ref,
                    "designation": cell(self.COL_DESIG) or ref,
                    "qte":         tof(cell(self.COL_QTE), 0.0),
                    "prix":        tof(cell(self.COL_PA), 0.0),
                    "tva":         tof(cell(self.COL_TVA), 0.0),
                    "famille":     cell(self.COL_FAM),
                    "code_barres": cell(self.COL_CB),
                }
                # PV saisi manuellement
                if r in self._pv_manual:
                    pv = tof(cell(self.COL_PV), None)
                    if pv and pv > 0:
                        d["prix_vente"] = pv
                # MAJ prix achat (colonne checkable)
                maj_it = self.preview_table.item(r, self.COL_MAJ_PA)
                if maj_it and maj_it.checkState() == Qt.CheckState.Checked:
                    d["maj_prix_achat"] = True
                rows.append(d)
            return rows

        @staticmethod
        def _fmt(v):
            try:
                f = float(v)
            except (TypeError, ValueError):
                return str(v)
            return str(int(f)) if f == int(f) else ("%.2f" % f)

        # ---- config <-> formulaire ------------------------------------- #
        def _code_tiers_text(self):
            cb = self.f_code_tiers
            t = cb.currentText().strip()
            # La donnee de l'element courant ne vaut que si le texte affiche est
            # bien le sien (sinon l'utilisateur a tape autre chose par-dessus).
            data = cb.currentData()
            if data and cb.itemText(cb.currentIndex()).strip() == t:
                return str(data)
            idx = cb.findText(t)
            if t and idx >= 0 and cb.itemData(idx):
                return str(cb.itemData(idx))
            m = re.search(r"\(([^()]+)\)\s*$", t)        # « Nom  (CODE) »
            if m:
                return m.group(1).strip()
            return t.split(" — ")[0].strip()

        def _code_depot_text(self):
            data = self.f_code_depot.currentData()
            if data:
                return str(data)
            t = self.f_code_depot.currentText().strip()
            return t.split(" — ")[0].strip()

        def _default_famille_text(self):
            data = self.f_default_famille.currentData()
            if data:
                return str(data)
            return self.f_default_famille.currentText().strip() or "TOUS"

        def _build_config_dict(self):
            return {
                "host": self.f_host.text().strip(),
                "port": int(self.f_port.value()),
                "database": self.f_database.text().strip(),
                "user": self.f_user.text().strip(),
                "password": self.f_password.text(),
                "charset": self.f_charset.currentText().strip(),
                "fb_client_library": self.f_fbclient.text().strip() or None,
                "code_type_piece": self.f_code_type_piece.text().strip() or "PC_AC_B",
                "etat": None,
                "code_tiers": self._code_tiers_text(),
                "raison_sociale": self.f_raison.text().strip(),
                "code_depot": self._code_depot_text(),
                "create_missing_tiers": self.f_create_tiers.isChecked(),
                "default_famille": self._default_famille_text(),
                "default_famille_intitule": self.f_default_famille_int.text().strip() or "Tous",
                "default_unite": self.f_default_unite.text().strip(),
                "default_unite_intitule": self.f_default_unite_int.text().strip() or "Unite",
                "default_tva": float(self.f_default_tva.value()),
                "match_famille_par_intitule": self.f_match_famille.isChecked(),
                "create_missing_familles": self.f_create_familles.isChecked(),
                "calc_prix_achat_ttc": self.f_calc_ttc.isChecked(),
                "reserved_id_threshold": int(self.f_reserved.value()),
                "barcode_depuis_ref": self.f_barcode_ref.isChecked(),
                "colonne_prix": self.f_colonne_prix.currentText().strip() or "prix",
                "prix_vente_auto": self.f_prix_vente_auto.isChecked(),
                "marge_pct": float(self.f_marge.value()),
                "arrondi_paliers": parse_arrondi(self.f_arrondi.text()),
                "refdoc": self.f_refdoc.text().strip(),
                "match_par_designation": self.f_match_par_desig.isChecked(),
                "ref_dans_designation": self.f_ref_designation.isChecked(),
                "maj_code_barres": self.f_maj_code_barres.isChecked(),
                "maj_prix_achat_seuil_pct": float(self.f_maj_seuil.value()),
            }

        def _apply_config_dict(self, cfg):
            def s(key, widget):
                if key in cfg and cfg[key] is not None:
                    widget.setText(str(cfg[key]))

            def sc(key, widget):
                """setText sur un QComboBox editable."""
                if key in cfg and cfg[key] is not None:
                    widget.setCurrentText(str(cfg[key]))

            s("database", self.f_database); s("host", self.f_host)
            if "port" in cfg:
                try: self.f_port.setValue(int(cfg["port"]))
                except (TypeError, ValueError): pass
            s("user", self.f_user); s("password", self.f_password)
            if "charset" in cfg: self.f_charset.setCurrentText(str(cfg["charset"]))
            if "fb_client_library" in cfg:
                self.f_fbclient.setText(str(cfg.get("fb_client_library") or ""))
            s("code_type_piece", self.f_code_type_piece)
            sc("code_tiers", self.f_code_tiers); s("raison_sociale", self.f_raison)
            sc("code_depot", self.f_code_depot)
            if "create_missing_tiers" in cfg: self.f_create_tiers.setChecked(bool(cfg["create_missing_tiers"]))
            sc("default_famille", self.f_default_famille)
            s("default_famille_intitule", self.f_default_famille_int)
            if "default_unite" in cfg:
                self.f_default_unite.setText(str(cfg.get("default_unite") or ""))
            s("default_unite_intitule", self.f_default_unite_int)
            if "default_tva" in cfg:
                try: self.f_default_tva.setValue(float(cfg["default_tva"]))
                except (TypeError, ValueError): pass
            if "match_famille_par_intitule" in cfg: self.f_match_famille.setChecked(bool(cfg["match_famille_par_intitule"]))
            if "create_missing_familles" in cfg: self.f_create_familles.setChecked(bool(cfg["create_missing_familles"]))
            if "calc_prix_achat_ttc" in cfg: self.f_calc_ttc.setChecked(bool(cfg["calc_prix_achat_ttc"]))
            if "reserved_id_threshold" in cfg:
                try: self.f_reserved.setValue(int(cfg["reserved_id_threshold"]))
                except (TypeError, ValueError): pass
            if "barcode_depuis_ref" in cfg: self.f_barcode_ref.setChecked(bool(cfg["barcode_depuis_ref"]))
            if "colonne_prix" in cfg: self.f_colonne_prix.setCurrentText(str(cfg["colonne_prix"]))
            if "prix_vente_auto" in cfg: self.f_prix_vente_auto.setChecked(bool(cfg["prix_vente_auto"]))
            if "marge_pct" in cfg:
                try: self.f_marge.setValue(float(cfg["marge_pct"]))
                except (TypeError, ValueError): pass
            if cfg.get("arrondi_paliers"):
                self.f_arrondi.setText(format_arrondi(cfg["arrondi_paliers"]))
            if "refdoc" in cfg:
                self.f_refdoc.setText(str(cfg.get("refdoc") or ""))
            if "match_par_designation" in cfg:
                self.f_match_par_desig.setChecked(bool(cfg["match_par_designation"]))
            if "ref_dans_designation" in cfg:
                self.f_ref_designation.setChecked(bool(cfg["ref_dans_designation"]))
            if "maj_code_barres" in cfg:
                self.f_maj_code_barres.setChecked(bool(cfg["maj_code_barres"]))
            if "maj_prix_achat_seuil_pct" in cfg:
                try: self.f_maj_seuil.setValue(float(cfg["maj_prix_achat_seuil_pct"]))
                except (TypeError, ValueError): pass

        # ---- test connexion / chargement des listes -------------------- #
        def test_connection(self):
            cfg = self._build_config_dict()
            if not cfg["database"]:
                self._set_conn(False, "Renseignez le chemin de la base."); return
            if not self.tool_mod:
                self._set_conn(False, friendly_error(self.tool_err)); return
            if cfg.get("host"):
                self._set_conn(None, "Connexion au serveur en cours (peut figer "
                                     "quelques secondes si l'hote ne repond pas)…")
            else:
                self._set_conn(None, "Connexion en cours…")
            QApplication.processEvents()
            ok, lib, err = self._try_connect(cfg)
            if not ok:
                self._report_conn_error(err)
                return
            if lib and not self.f_fbclient.text().strip():
                self.f_fbclient.setText(lib)
            self._set_conn(True, "Connexion réussie.")
            self.conn_result.setToolTip("")
            self._save_settings()          # base desormais configuree
            self._refresh_db_choices()
            self.load_lists()              # remplit fournisseurs / familles

        def _report_conn_error(self, raw):
            """Affiche le message lisible ET conserve l'erreur brute Firebird
            (infobulle + Journal) pour pouvoir diagnostiquer la vraie cause."""
            self._set_conn(False, friendly_error(raw))
            self.conn_result.setToolTip(raw or "")
            self._append_log("\n[Test connexion] ECHEC — message brut Firebird :\n"
                             "%s\n" % (raw or "(vide)"))

        def load_lists(self):
            """Charge les listes de familles/fournisseurs/depots depuis la base."""
            cfg = self._build_config_dict()
            if not cfg["database"]:
                QMessageBox.warning(self, "A corriger", "Renseignez le chemin de la base."); return
            if not self.script_path:
                QMessageBox.warning(self, "A corriger", "Outil introuvable."); return

            self._set_conn(None, "Chargement en cours…")
            QApplication.processEvents()
            try:
                fd, tmp_cfg = tempfile.mkstemp(suffix=".json", prefix="primenf_cfg_")
                with os.fdopen(fd, "w", encoding="utf-8") as fh:
                    json.dump(cfg, fh, indent=2, ensure_ascii=False)
                _, tmp_fam = tempfile.mkstemp(suffix=".json", prefix="primenf_fam_")
                _, tmp_tiers = tempfile.mkstemp(suffix=".json", prefix="primenf_tiers_")

                mod, err = load_tool_module(self.script_path)
                if not mod:
                    self._set_conn(False, friendly_error(err)); return

                import argparse
                # Charger familles
                _args_fam = argparse.Namespace(
                    config=tmp_cfg, db=None, code_tiers=None, refdoc=None,
                    cancel_piece=None, list_familles=True, list_tiers=False,
                    match=False, check_dup=False, make_template=None,
                    excel=None, lines=None, out=tmp_fam, dry_run=False, date=None)
                mod.mode_list_familles(cfg, tmp_fam)
                mod.mode_list_tiers(cfg, tmp_tiers)

                fam_data = json.load(open(tmp_fam, encoding="utf-8"))
                tiers_data = json.load(open(tmp_tiers, encoding="utf-8"))

                self._familles_list = fam_data
                # Mettre a jour le delegate Famille de la table
                self._famille_delegate.set_familles(fam_data)

                # Remplir la combo famille par defaut
                cur_fam = self._default_famille_text()
                self.f_default_famille.clear()
                for f in fam_data:
                    prefix = "  " * f.get("depth", 0)
                    self.f_default_famille.addItem(prefix + f["intitule"], f["code"])
                # Ré-selectionner la valeur precedente
                idx = self.f_default_famille.findText(cur_fam)
                if idx >= 0:
                    self.f_default_famille.setCurrentIndex(idx)
                elif cur_fam:
                    self.f_default_famille.setCurrentText(cur_fam)

                # Remplir fournisseurs
                cur_tiers = self._code_tiers_text()
                self.f_code_tiers.clear()
                self.f_code_tiers.addItem("")
                self._fournisseurs = tiers_data.get("fournisseurs", [])
                for t in tiers_data.get("fournisseurs", []):
                    # Le NOM d'abord (c'est ce que l'on cherche), le code entre parentheses.
                    self.f_code_tiers.addItem("%s  (%s)" % (t["raison"] or t["code"], t["code"]),
                                              t["code"])
                if cur_tiers:
                    # Chercher par code
                    found = False
                    for i in range(self.f_code_tiers.count()):
                        if self.f_code_tiers.itemData(i) == cur_tiers:
                            self.f_code_tiers.setCurrentIndex(i); found = True; break
                    if not found:
                        self.f_code_tiers.setCurrentText(cur_tiers)

                # Remplir depots
                cur_depot = self._code_depot_text()
                self.f_code_depot.clear()
                self.f_code_depot.addItem("")
                for t in tiers_data.get("depots", []):
                    self.f_code_depot.addItem("%s — %s" % (t["code"], t["raison"][:40]), t["code"])
                if cur_depot:
                    found = False
                    for i in range(self.f_code_depot.count()):
                        if self.f_code_depot.itemData(i) == cur_depot:
                            self.f_code_depot.setCurrentIndex(i); found = True; break
                    if not found:
                        self.f_code_depot.setCurrentText(cur_depot)

                self._set_conn(True, "Listes chargees : %d familles, %d fournisseurs, %d depots" % (
                    len(fam_data), len(tiers_data.get("fournisseurs", [])),
                    len(tiers_data.get("depots", []))))
            except Exception as exc:  # noqa: BLE001
                self._set_conn(False, "Chargement echoue : %s" % friendly_error(str(exc)))
            finally:
                for p in (tmp_cfg, tmp_fam, tmp_tiers):
                    try:
                        if os.path.isfile(p): os.remove(p)
                    except OSError:
                        pass

        def _set_conn(self, ok, msg):
            color = {True: "#1f7a33", False: "#7a1f1f", None: "#555"}[ok]
            mark = {True: "✓ ", False: "✗ ", None: ""}[ok]
            self.conn_result.setStyleSheet("color:%s;" % color)
            self.conn_result.setText(mark + msg)

        # ---- execution -------------------------------------------------- #
        def _validate(self):
            p = []
            if not self.script_path:
                p.append("Installation incomplète : réinstallez l'application.")
            if self.preview_table.rowCount() == 0:
                p.append("Choisissez d'abord le bon du fournisseur (étape 1).")
            if not self.f_database.text().strip():
                p.append("La base de données n'est pas configurée (bouton « Réglages »).")
            return p

        def _write_tmp_config_and_lines(self):
            """Ecrit les fichiers temporaires config.json et lines.json.
            Retourne (cfg_path, lines_path) ou leve une exception."""
            lines = self._collect_lines_from_table()
            if not lines:
                raise ValueError("Aucune ligne dans la table.")
            cfg = self._build_config_dict()
            # Integrer le nom du fichier Excel dans refdoc si disponible
            excel = self.excel_edit.text().strip()
            if excel:
                base = os.path.basename(excel)
                refdoc = cfg.get("refdoc") or ""
                if refdoc:
                    cfg["refdoc"] = "%s (%s)" % (refdoc, base)
                # sinon on laisse vide ou on utilise juste le nom de fichier
                # selon preference (ne pas forcer le nom seul)
            fd, tmp_cfg = tempfile.mkstemp(suffix=".json", prefix="primenf_cfg_")
            with os.fdopen(fd, "w", encoding="utf-8") as fh:
                json.dump(cfg, fh, indent=2, ensure_ascii=False)
            fd2, tmp_lines = tempfile.mkstemp(suffix=".json", prefix="primenf_lines_")
            with os.fdopen(fd2, "w", encoding="utf-8") as fh:
                json.dump(lines, fh, indent=2, ensure_ascii=False)
            return tmp_cfg, tmp_lines

        def run_import(self, dry_run):
            if self.proc is not None:
                return
            probs = self._validate()
            if probs:
                QMessageBox.warning(self, "Il manque quelque chose",
                                    "\n\n".join("•  " + x for x in probs))
                return
            if not dry_run:
                bad = self._charset_arabic_problem()
                if bad and not self._ask("Texte arabe",
                                         bad + "<br><br>Enregistrer quand même ?",
                                         "Enregistrer quand même", warn=True):
                    return
                n_warn = self._count_ocr_warnings()
                if n_warn and not self._ask(
                        "Lignes à vérifier",
                        "<b>%d ligne(s)</b> sont en <b>orange</b> (« À vérifier ») : "
                        "quantité ou prix à 0, ou prix très différent de "
                        "l'habitude.<br><br>Voulez-vous les enregistrer quand même ?" % n_warn,
                        "Enregistrer quand même", warn=True):
                    return
                # Ce bon a-t-il deja ete enregistre ?
                if not self._confirm_no_dup():
                    return
                n, total = self.preview_table.rowCount(), self._table_total()
                four = self.f_code_tiers.currentText().strip()
                if not four and not self._ask(
                        "Aucun fournisseur",
                        "Vous n'avez pas choisi de <b>fournisseur</b> (étape 2).<br><br>"
                        "Enregistrer le bon sans fournisseur ?",
                        "Continuer sans fournisseur", warn=True):
                    return
                extra = ""
                if four and not self._supplier_known():
                    extra = ("<br><br>⚠ « <b>%s</b> » n'est pas dans votre liste de "
                             "fournisseurs : <b>il sera créé</b>." % four)
                if not self._ask(
                        "Enregistrer le bon ?",
                        "<b>Fournisseur :</b> %s<br><b>Bon n° :</b> %s du %s<br>"
                        "<b>Articles :</b> %d<br><b>Total :</b> %s DA<br><br>"
                        "Le stock de ces articles sera augmenté dans votre logiciel.%s"
                        % (four or "(aucun)", self.f_refdoc.text().strip() or "—",
                           self.f_bon_date.date().toString("dd/MM/yyyy"), n,
                           fmt_money(total), extra),
                        "✔  Oui, enregistrer"):
                    return
            try:
                self.tmp_config_path, self.tmp_lines_path = self._write_tmp_config_and_lines()
            except Exception as exc:  # noqa: BLE001
                QMessageBox.critical(self, "Erreur", "Preparation : %s" % exc); return

            cli = ["--run-cli", "--config", self.tmp_config_path,
                   "--lines", self.tmp_lines_path]
            cli += ["--date", self.f_bon_date.date().toString("yyyy-MM-dd")]
            if dry_run:
                cli.append("--dry-run")
            if getattr(sys, "frozen", False):
                program, args = sys.executable, cli
            else:
                program, args = sys.executable, [GUI_SCRIPT] + cli

            self.current_mode = "dry" if dry_run else "real"
            self.log.clear()
            self._append_log("$ %s\n" % " ".join(self._q(a) for a in [program] + args))
            self._reset_summary(dry_run)

            self.proc = QProcess(self)
            self.proc.setProcessChannelMode(QProcess.ProcessChannelMode.MergedChannels)
            self.proc.readyReadStandardOutput.connect(self._on_output)
            self.proc.finished.connect(self._on_finished)
            self.proc.errorOccurred.connect(self._on_proc_error)
            self._set_running(True)
            self.status.setText("Test en cours (rien n'est enregistré)…" if dry_run
                                else "Enregistrement du bon en cours…")
            self.proc.setProgram(program); self.proc.setArguments(args); self.proc.start()

        def _count_ocr_warnings(self):
            """Compte les lignes marquees « A verifier » (orange)."""
            count = 0
            for r in range(self.preview_table.rowCount()):
                it = self.preview_table.item(r, self.COL_STATUT)
                if it and it.text().startswith(LBL_WARN):
                    count += 1
            return count

        def _supplier_known(self):
            """Le fournisseur choisi existe-t-il deja dans la base ?"""
            if not self._fournisseurs:
                return True          # liste non chargee : on ne peut pas savoir
            code = self._code_tiers_text()
            return any(f.get("code") == code for f in self._fournisseurs)

        def _table_total(self):
            tof = getattr(self.tool_mod, "to_float", None) if self.tool_mod else None
            if not tof:
                return 0.0
            tot = 0.0
            for r in range(self.preview_table.rowCount()):
                q = self.preview_table.item(r, self.COL_QTE)
                p = self.preview_table.item(r, self.COL_PA)
                tot += tof(q.text() if q else "0", 0.0) * tof(p.text() if p else "0", 0.0)
            return tot

        def _ask(self, title, html, yes_text, warn=False):
            """Question Oui/Non avec de gros boutons explicites."""
            box = QMessageBox(self)
            box.setWindowTitle(title)
            box.setIcon(QMessageBox.Icon.Warning if warn else QMessageBox.Icon.Question)
            box.setTextFormat(Qt.TextFormat.RichText)
            box.setText(html)
            yes = box.addButton(yes_text, QMessageBox.ButtonRole.AcceptRole)
            no = box.addButton("Non, revenir", QMessageBox.ButtonRole.RejectRole)
            yes.setObjectName("Danger" if warn else "Save")
            box.setDefaultButton(no if warn else yes)
            box.exec()
            return box.clickedButton() is yes

        def _clear_bon(self):
            """Remet l'ecran a zero pour le bon suivant."""
            with self._suspend_cellchanged():
                self.preview_table.setRowCount(0)
            self._pv_manual.clear(); self._match_rows = {}; self._row_status = {}
            self.excel_edit.clear(); self.f_refdoc.clear()
            self.f_code_tiers.setCurrentIndex(-1); self.f_code_tiers.clearEditText()
            self.f_bon_date.setDate(QDate.currentDate())
            self.drop.set_file(None)
            self.preview_count.setStyleSheet("")
            self.preview_count.setText("Choisissez le bon suivant (étape 1).")
            self._update_totals()

        def _confirm_no_dup(self):
            """Lance --check-dup. Si doublons trouves, demande confirmation.
            Retourne True si on peut continuer, False si annule."""
            if not self.script_path:
                return True
            tmp_cfg = tmp_lines = tmp_out = None
            try:
                tmp_cfg, tmp_lines = self._write_tmp_config_and_lines()
                _, tmp_out = tempfile.mkstemp(suffix=".json", prefix="primenf_dup_")
                mod, err = load_tool_module(self.script_path)
                if not mod:
                    return True
                cfg = json.load(open(tmp_cfg, encoding="utf-8"))
                lines = json.load(open(tmp_lines, encoding="utf-8"))
                mod.mode_check_dup(cfg, lines, tmp_out)
                result = json.load(open(tmp_out, encoding="utf-8"))
                dups = result.get("duplicates", [])
                if not dups:
                    return True
                # Afficher les doublons
                detail = "<br>".join(
                    "•  Bon n° %s du %s — %s DA%s" % (
                        d.get("ref_piece") or d.get("nopiece"),
                        "/".join(reversed(str(d.get("date") or "")[:10].split("-"))),
                        fmt_money(d.get("montant_ht") or 0),
                        (" (n° fournisseur %s)" % d["refdoc"]) if d.get("refdoc") else "")
                    for d in dups[:5])
                return self._ask(
                    "Ce bon est peut-être déjà enregistré",
                    "Un bon semblable existe déjà dans votre logiciel :<br><br>%s<br><br>"
                    "L'enregistrer une deuxième fois <b>doublerait le stock</b>.<br><br>"
                    "Enregistrer quand même ?" % detail,
                    "Enregistrer quand même", warn=True)
            except Exception:  # noqa: BLE001
                return True  # en cas d'erreur, ne pas bloquer
            finally:
                for p in [v for v in (tmp_cfg, tmp_lines, tmp_out) if v]:
                    try:
                        if os.path.isfile(p): os.remove(p)
                    except OSError:
                        pass

        def _charset_arabic_problem(self):
            """Message si le fichier contient de l'arabe mais que le charset
            choisi va le deformer ; '' sinon."""
            path = self.excel_edit.text().strip()
            if not path or not os.path.isfile(path) or not self.tool_mod:
                return ""
            try:
                cfg = json.loads(json.dumps(getattr(self.tool_mod, "DEFAULT_CONFIG", {})))
                cfg.update(self._build_config_dict()); cfg["charset"] = "UTF8"
                lines = self._read_source(path, cfg)
            except Exception:  # noqa: BLE001
                return ""
            has_arabic = any(any(ord(c) >= 0x100 for c in (ln.get("designation") or ""))
                             for ln in lines)
            cs = self.f_charset.currentText().strip().upper()
            if not has_arabic or cs == "WIN1256":
                return ""
            if cs in ("UTF8", "UNICODE_FSS"):
                return ("Ce fichier contient de l'ARABE et le charset est « %s » : l'apercu "
                        "affiche l'arabe, mais votre logiciel l'affichera DEFORME (lettres "
                        "accentuees). Choisissez WIN1256." % cs)
            return ("Ce fichier contient de l'ARABE mais le charset « %s » ne le gere pas "
                    "(il deviendra « ? »). Choisissez WIN1256." % cs)

        @staticmethod
        def _q(a):
            return '"%s"' % a if " " in a else a

        def cancel_run(self):
            if self.proc is not None:
                self.proc.kill(); self.status.setText("Arret demande…")

        def _on_proc_error(self, _e):
            self._append_log("\n[ERREUR] Lancement du processus impossible.\n")

        def _on_output(self):
            if self.proc is None:
                return
            self._append_log(bytes(self.proc.readAllStandardOutput()).decode("utf-8", "replace"))

        def _append_log(self, text):
            self.log.moveCursor(QTextCursor.MoveOperation.End)
            self.log.insertPlainText(text)
            self.log.moveCursor(QTextCursor.MoveOperation.End)

        def _on_finished(self, code, _st):
            text = self.log.toPlainText()
            self._parse_summary(text, code)
            # Nettoyer les fichiers temporaires
            for p in (self.tmp_config_path, self.tmp_lines_path):
                if p and os.path.isfile(p):
                    try: os.remove(p)
                    except OSError: pass
            self.tmp_config_path = None
            self.tmp_lines_path = None
            self.proc = None
            self._set_running(False)
            self._show_result(text, code)

        def _show_result(self, text, code):
            """Message clair apres un enregistrement (ou un test)."""
            def num(key):
                v = self.sum_fields[key].text()
                return v if v and v != "—" else "0"
            committed = "Import termine" in text and "commit" in text.lower()
            if code != 0 or (self.current_mode == "real" and not committed):
                self.status.setText("❌ Rien n'a été enregistré.")
                QMessageBox.critical(
                    self, "Le bon n'a pas été enregistré",
                    "Rien n'a été modifié dans votre logiciel.\n\n"
                    "Raison : %s\n\n(Détails : Réglages > Dernier import)"
                    % friendly_error(text))
                return
            resume = ("%s nouvel(s) article(s) créé(s), %s déjà existant(s)\n"
                      "Total : %s DA" % (num("crees"), num("existants"),
                                         fmt_money(num("ht"))))
            if self.current_mode != "real":
                self.status.setText("✔ Test réussi — rien n'a été enregistré.")
                QMessageBox.information(
                    self, "Test réussi",
                    "Tout est prêt : le bon peut être enregistré sans problème.\n\n"
                    "%s\n\n(Rien n'a été enregistré pendant ce test.)" % resume)
                return
            if self._last_nopiece:
                self.btn_undo.setEnabled(True)
            self.status.setText("✔ Bon enregistré. Vous pouvez passer au bon suivant.")
            QMessageBox.information(
                self, "Bon enregistré",
                "✅  Le bon de réception est enregistré dans votre logiciel.\n\n%s\n\n"
                "En cas d'erreur : bouton « Annuler le dernier bon »." % resume)
            self._clear_bon()

        # ----- Rapprochement (--match) -----
        def run_match_action(self):
            """Lance le rapprochement des lignes de la table contre la base."""
            if self.proc is not None:
                return
            if self.preview_table.rowCount() == 0:
                QMessageBox.information(self, "Aucun article",
                                        "Choisissez d'abord le bon du fournisseur (étape 1).")
                return
            if not self._db_configured():
                QMessageBox.information(self, "Base non configurée",
                                        "Indiquez d'abord votre base de données "
                                        "(bouton « Réglages »).")
                return
            if not self.script_path:
                return
            try:
                self.tmp_config_path, self.tmp_lines_path = self._write_tmp_config_and_lines()
            except Exception as exc:  # noqa: BLE001
                QMessageBox.critical(self, "Erreur", "Préparation impossible : %s" % exc); return

            fd, self._match_out_path = tempfile.mkstemp(suffix=".json", prefix="primenf_match_")
            os.close(fd)
            cli = ["--run-cli", "--config", self.tmp_config_path,
                   "--lines", self.tmp_lines_path, "--match", "--out", self._match_out_path]
            if getattr(sys, "frozen", False):
                program, args = sys.executable, cli
            else:
                program, args = sys.executable, [GUI_SCRIPT] + cli

            self.log.clear()
            self._append_log("$ %s\n" % " ".join(self._q(a) for a in [program] + args))
            self.proc = QProcess(self)
            self.proc.setProcessChannelMode(QProcess.ProcessChannelMode.MergedChannels)
            self.proc.readyReadStandardOutput.connect(self._on_output)
            self.proc.finished.connect(self._on_match_finished)
            self.proc.errorOccurred.connect(self._on_proc_error)
            self._set_running(True)
            self.status.setText("Recherche des articles déjà présents dans votre base…")
            self.proc.setProgram(program); self.proc.setArguments(args); self.proc.start()

        def _on_match_finished(self, code, _st):
            self.proc = None
            self._set_running(False)
            for p in (self.tmp_config_path, self.tmp_lines_path):
                if p and os.path.isfile(p):
                    try: os.remove(p)
                    except OSError: pass
            self.tmp_config_path = None; self.tmp_lines_path = None

            if code != 0:
                self.status.setText("⚠ Impossible de rechercher les articles existants : %s"
                                    % friendly_error(self.log.toPlainText()))
                return

            try:
                with open(self._match_out_path, encoding="utf-8") as fh:
                    result = json.load(fh)
                self._apply_match_results(result)
                st = [r.get("status") for r in result]
                n_new, n_ex, n_m = st.count("new"), st.count("exact"), st.count("matched")
                msg = "✔ Recherche terminée : %d déjà existant(s), %d nouveau(x)" % (n_ex, n_new)
                if n_m:
                    msg += (", %d retrouvé(s) en jaune — vérifiez-les (clic droit si ce "
                            "n'est pas le bon article)" % n_m)
                self.status.setText(msg + ".")
            except Exception as exc:  # noqa: BLE001
                self.status.setText("Erreur de lecture des résultats : %s" % exc)
            finally:
                if os.path.isfile(self._match_out_path):
                    try: os.remove(self._match_out_path)
                    except OSError: pass

        def _apply_match_results(self, result):
            """Colore la table et remplit la colonne Statut/Match."""
            tof = getattr(self.tool_mod, "to_float", float) if self.tool_mod else float
            self._match_rows = {}

            with self._suspend_cellchanged():
                nb = self.preview_table.rowCount()
                for r in range(nb):
                    if r >= len(result):
                        break
                    row = result[r]
                    status = row.get("status", "new")
                    match_ref = row.get("match_ref") or ""
                    match_desig = row.get("match_designation") or ""
                    match_pa = row.get("match_prix_achat")
                    score = row.get("match_score", 0)

                    # Colorer la ligne
                    if status == "exact":
                        bg = COLOR_EXACT
                    elif status == "matched":
                        bg = COLOR_MATCHED
                        # Auto-remplir la ref avec la ref trouvee, en MEMORISANT la
                        # ref fournisseur d'origine pour pouvoir refuser le match.
                        ref_it = self.preview_table.item(r, self.COL_REF)
                        if ref_it and match_ref:
                            orig_ref = ref_it.text()
                            self._match_rows[r] = {"orig": orig_ref, "match": match_ref,
                                                   "state": "accepted"}
                            ref_it.setText(match_ref)
                    else:
                        bg = COLOR_NEW

                    for c in range(self.preview_table.columnCount()):
                        it = self.preview_table.item(r, c)
                        if it:
                            it.setBackground(bg)

                    # Colonne Etat (libelle simple)
                    label = STATUS_LABELS.get(status, LBL_NEW)
                    self._row_status[r] = label
                    stat_it = self.preview_table.item(r, self.COL_STATUT)
                    if stat_it:
                        stat_it.setText(label)

                    # Colonne « Article dans votre logiciel » : NOM de l'article
                    # retrouve + son prix d'achat actuel (le prix est aussi garde
                    # en donnee cachee pour l'alerte d'ecart de prix).
                    match_it = self.preview_table.item(r, self.COL_MATCH)
                    if match_it:
                        match_it.setData(Qt.ItemDataRole.UserRole, match_pa)
                        if match_ref:
                            txt = match_desig or match_ref
                            tip = "%s\nRéférence : %s" % (txt, match_ref)
                            if match_pa:
                                txt += "  ·  %s DA" % fmt_money(match_pa)
                                tip += "\nPrix d'achat actuel : %s DA" % fmt_money(match_pa)
                            match_it.setText(txt)
                            match_it.setToolTip(tip)
                        else:
                            match_it.setText("")
                            match_it.setToolTip("")

            # Alerte (orange) : quantite/prix a 0 ou prix tres different de l'habitude.
            self._flag_ocr_anomalies()

        # ----- Refuser / accepter un rapprochement (clic droit) -----
        def _show_table_menu(self, pos):
            idx = self.preview_table.indexAt(pos)
            if not idx.isValid():
                return
            r = idx.row()
            info = self._match_rows.get(r)
            menu = QMenu(self)
            if info and info.get("state") == "accepted":
                a = menu.addAction("✖  Ce n'est pas le même article — créer un nouvel article")
                a.triggered.connect(lambda _=False, row=r: self._reject_match(row))
            elif info and info.get("state") == "rejected":
                a = menu.addAction("✔  Finalement, c'est bien l'article existant (%s)"
                                   % info["match"])
                a.triggered.connect(lambda _=False, row=r: self._accept_match(row))
            else:
                a = menu.addAction("Rien à changer sur cette ligne")
                a.setEnabled(False)
            menu.exec(self.preview_table.viewport().mapToGlobal(pos))

        def _set_row_color(self, r, color):
            with self._suspend_cellchanged():
                for c in range(self.preview_table.columnCount()):
                    it = self.preview_table.item(r, c)
                    if it:
                        it.setBackground(color)

        def _reject_match(self, row):
            """Refuse le rapprochement : on remet la REFERENCE FOURNISSEUR d'origine
            (un nouvel article sera cree) sans avoir a la ressaisir."""
            info = self._match_rows.get(row)
            if not info:
                return
            with self._suspend_cellchanged():
                ref_it = self.preview_table.item(row, self.COL_REF)
                if ref_it:
                    ref_it.setText(info["orig"])
                stat_it = self.preview_table.item(row, self.COL_STATUT)
                if stat_it:
                    stat_it.setText(LBL_NEW)
            self._row_status[row] = LBL_NEW
            info["state"] = "rejected"
            self._set_row_color(row, COLOR_NEW)
            self._flag_ocr_anomalies()
            self.status.setText("Ligne %d : ce sera un nouvel article (référence %s)."
                                % (row + 1, info["orig"]))

        def _accept_match(self, row):
            """Re-applique le rapprochement (revient sur un refus)."""
            info = self._match_rows.get(row)
            if not info:
                return
            with self._suspend_cellchanged():
                ref_it = self.preview_table.item(row, self.COL_REF)
                if ref_it:
                    ref_it.setText(info["match"])
                stat_it = self.preview_table.item(row, self.COL_STATUT)
                if stat_it:
                    stat_it.setText(LBL_MATCHED)
            self._row_status[row] = LBL_MATCHED
            info["state"] = "accepted"
            self._set_row_color(row, COLOR_MATCHED)
            self._flag_ocr_anomalies()
            self.status.setText("Ligne %d : l'article existant sera utilisé (référence %s)."
                                % (row + 1, info["match"]))

        # ----- Annuler le dernier import -----
        def cancel_last_import(self):
            if not self._last_nopiece:
                QMessageBox.information(self, "Rien à annuler",
                                        "Aucun bon n'a été enregistré depuis l'ouverture "
                                        "du logiciel.")
                return
            if not self._ask("Annuler le dernier bon ?",
                             "Le dernier bon enregistré sera marqué <b>annulé</b> dans "
                             "votre logiciel, et le stock remis comme avant.<br><br>"
                             "Les articles créés restent dans votre liste d'articles.",
                             "Oui, annuler ce bon", warn=True):
                return
            if not self.script_path:
                QMessageBox.warning(self, "Erreur", "Outil introuvable."); return
            try:
                fd, tmp_cfg = tempfile.mkstemp(suffix=".json", prefix="primenf_cfg_")
                with os.fdopen(fd, "w", encoding="utf-8") as fh:
                    json.dump(self._build_config_dict(), fh, indent=2, ensure_ascii=False)
            except Exception as exc:  # noqa: BLE001
                QMessageBox.critical(self, "Erreur", "Config temporaire : %s" % exc); return

            cli = ["--run-cli", "--config", tmp_cfg, "--cancel-piece", self._last_nopiece]
            if getattr(sys, "frozen", False):
                program, args = sys.executable, cli
            else:
                program, args = sys.executable, [GUI_SCRIPT] + cli

            self.log.clear()
            self._append_log("$ %s\n" % " ".join(self._q(a) for a in [program] + args))
            self._undo_tmp_cfg = tmp_cfg

            self.proc = QProcess(self)
            self.proc.setProcessChannelMode(QProcess.ProcessChannelMode.MergedChannels)
            self.proc.readyReadStandardOutput.connect(self._on_output)
            self.proc.finished.connect(self._on_undo_finished)
            self.proc.errorOccurred.connect(self._on_proc_error)
            self._set_running(True)
            self.status.setText("Annulation en cours…")
            self.proc.setProgram(program); self.proc.setArguments(args); self.proc.start()

        def _on_undo_finished(self, code, _st):
            self.proc = None
            self._set_running(False)
            if hasattr(self, "_undo_tmp_cfg") and self._undo_tmp_cfg:
                try:
                    if os.path.isfile(self._undo_tmp_cfg): os.remove(self._undo_tmp_cfg)
                except OSError: pass
                self._undo_tmp_cfg = None
            if code == 0:
                self.status.setText("✔ Le dernier bon a été annulé, le stock est remis comme avant.")
                QMessageBox.information(self, "Bon annulé",
                                        "Le dernier bon a été annulé.\n"
                                        "Le stock est remis comme avant.")
                self._last_nopiece = None
                self.btn_undo.setEnabled(False)
            else:
                self.status.setText("❌ L'annulation n'a pas pu être faite.")
                QMessageBox.critical(self, "Annulation impossible",
                                     "Le bon n'a pas pu être annulé : %s"
                                     % friendly_error(self.log.toPlainText()))

        # ----- Creer un modele Excel -----
        def make_template_action(self):
            path, _ = QFileDialog.getSaveFileName(
                self, "Creer un modele Excel", "MODELE_IMPORT.xlsx", "Excel (*.xlsx)")
            if not path:
                return
            if not self.script_path:
                QMessageBox.warning(self, "Erreur", "Outil introuvable."); return
            try:
                fd, tmp_cfg = tempfile.mkstemp(suffix=".json", prefix="primenf_cfg_")
                with os.fdopen(fd, "w", encoding="utf-8") as fh:
                    json.dump(self._build_config_dict(), fh, indent=2, ensure_ascii=False)
            except Exception as exc:  # noqa: BLE001
                QMessageBox.critical(self, "Erreur", "Config temporaire : %s" % exc); return

            cli = ["--run-cli", "--make-template", path]
            if getattr(sys, "frozen", False):
                program, args = sys.executable, cli
            else:
                program, args = sys.executable, [GUI_SCRIPT] + cli

            self.log.clear()
            self._append_log("$ %s\n" % " ".join(self._q(a) for a in [program] + args))
            self._template_tmp_cfg = tmp_cfg

            self.proc = QProcess(self)
            self.proc.setProcessChannelMode(QProcess.ProcessChannelMode.MergedChannels)
            self.proc.readyReadStandardOutput.connect(self._on_output)
            self.proc.finished.connect(self._on_template_finished)
            self.proc.errorOccurred.connect(self._on_proc_error)
            self._set_running(True)
            self.proc.setProgram(program); self.proc.setArguments(args); self.proc.start()

        def _on_template_finished(self, code, _st):
            self.proc = None
            self._set_running(False)
            if hasattr(self, "_template_tmp_cfg") and self._template_tmp_cfg:
                try:
                    if os.path.isfile(self._template_tmp_cfg): os.remove(self._template_tmp_cfg)
                except OSError: pass
                self._template_tmp_cfg = None
            if code == 0:
                self.status.setText("Modele Excel cree.")
                QMessageBox.information(self, "Modele cree", "Le modele a ete cree avec succes.")
            else:
                self.status.setText("Erreur creation modele — voir Journal.")

        # ----- Synchroniser les codes-barres (articles deja importes) -----
        def run_sync_barcodes_action(self):
            if self.proc is not None:
                return
            if not self.f_database.text().strip():
                QMessageBox.warning(self, "A corriger", "Renseignez la base Firebird (.FDB)."); return
            if not self.script_path:
                QMessageBox.warning(self, "A corriger", "Outil introuvable."); return
            ok = QMessageBox.question(
                self, "Synchroniser les codes-barres",
                "Rendre visibles dans la fiche article les codes-barres des "
                "articles deja importes : lit les DEUX champs (CODE_BARRES et "
                "CODE_BARRE) et les recopie vers EQUIV_CBARRES.\n\n"
                "Operation sans risque (aucune suppression, rien sur le stock) et "
                "repetable. Sauvegardez tout de meme la base au prealable.\n\nLancer ?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No)
            if ok != QMessageBox.StandardButton.Yes:
                return
            try:
                fd, tmp_cfg = tempfile.mkstemp(suffix=".json", prefix="primenf_cfg_")
                with os.fdopen(fd, "w", encoding="utf-8") as fh:
                    json.dump(self._build_config_dict(), fh, indent=2, ensure_ascii=False)
            except Exception as exc:  # noqa: BLE001
                QMessageBox.critical(self, "Erreur", "Config temporaire : %s" % exc); return

            cli = ["--run-cli", "--config", tmp_cfg, "--sync-barcodes"]
            if getattr(sys, "frozen", False):
                program, args = sys.executable, cli
            else:
                program, args = sys.executable, [GUI_SCRIPT] + cli

            self.log.clear()
            self._append_log("$ %s\n" % " ".join(self._q(a) for a in [program] + args))
            self._sync_tmp_cfg = tmp_cfg

            self.proc = QProcess(self)
            self.proc.setProcessChannelMode(QProcess.ProcessChannelMode.MergedChannels)
            self.proc.readyReadStandardOutput.connect(self._on_output)
            self.proc.finished.connect(self._on_sync_barcodes_finished)
            self.proc.errorOccurred.connect(self._on_proc_error)
            self._set_running(True)
            self.status.setText("Synchronisation des codes-barres…")
            self.proc.setProgram(program); self.proc.setArguments(args); self.proc.start()

        def _on_sync_barcodes_finished(self, code, _st):
            text = self.log.toPlainText()
            self.proc = None
            self._set_running(False)
            if hasattr(self, "_sync_tmp_cfg") and self._sync_tmp_cfg:
                try:
                    if os.path.isfile(self._sync_tmp_cfg): os.remove(self._sync_tmp_cfg)
                except OSError: pass
                self._sync_tmp_cfg = None
            if code == 0:
                m = re.search(r"(\d+)\s+ajoute", text)
                n = m.group(1) if m else "?"
                self.status.setText("Codes-barres synchronises (%s ajoute(s))." % n)
                QMessageBox.information(
                    self, "Codes-barres synchronises",
                    "%s code(s)-barres rendu(s) visible(s) dans la fiche article." % n)
            else:
                self.status.setText("Synchronisation echouee (code %s) — voir Journal." % code)

        # ----- Appliquer les codes-barres du fichier/table (sans bon, sans stock) -----
        def run_apply_barcodes_action(self):
            if self.proc is not None:
                return
            if not self.f_database.text().strip():
                QMessageBox.warning(self, "A corriger", "Renseignez la base Firebird (.FDB)."); return
            if self.preview_table.rowCount() == 0:
                QMessageBox.warning(self, "Table vide",
                                    "Chargez d'abord le fichier Excel fournisseur (avec ses codes-barres)."); return
            if not self.script_path:
                QMessageBox.warning(self, "A corriger", "Outil introuvable."); return
            ok = QMessageBox.question(
                self, "Appliquer les codes-barres",
                "Appliquer les codes-barres de la table aux articles EXISTANTS "
                "(EQUIV_CBARRES + CODE_BARRES/CODE_BARRE).\n\n"
                "AUCUN bon de reception n'est cree et le STOCK n'est PAS touche : "
                "c'est l'outil pour corriger d'anciens imports sans rien dupliquer.\n\n"
                "Sauvegardez la base au prealable. Lancer ?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No)
            if ok != QMessageBox.StandardButton.Yes:
                return
            try:
                self.tmp_config_path, self.tmp_lines_path = self._write_tmp_config_and_lines()
            except Exception as exc:  # noqa: BLE001
                QMessageBox.critical(self, "Erreur", "Preparation : %s" % exc); return

            cli = ["--run-cli", "--config", self.tmp_config_path,
                   "--lines", self.tmp_lines_path, "--apply-barcodes"]
            if getattr(sys, "frozen", False):
                program, args = sys.executable, cli
            else:
                program, args = sys.executable, [GUI_SCRIPT] + cli

            self.log.clear()
            self._append_log("$ %s\n" % " ".join(self._q(a) for a in [program] + args))

            self.proc = QProcess(self)
            self.proc.setProcessChannelMode(QProcess.ProcessChannelMode.MergedChannels)
            self.proc.readyReadStandardOutput.connect(self._on_output)
            self.proc.finished.connect(self._on_apply_barcodes_finished)
            self.proc.errorOccurred.connect(self._on_proc_error)
            self._set_running(True)
            self.status.setText("Application des codes-barres (sans stock)…")
            self.proc.setProgram(program); self.proc.setArguments(args); self.proc.start()

        def _on_apply_barcodes_finished(self, code, _st):
            text = self.log.toPlainText()
            self.proc = None
            self._set_running(False)
            for p in (self.tmp_config_path, self.tmp_lines_path):
                if p and os.path.isfile(p):
                    try: os.remove(p)
                    except OSError: pass
            self.tmp_config_path = None; self.tmp_lines_path = None
            if code == 0:
                m = re.search(r"appliques\s*:\s*(\d+)", text)
                nf = re.search(r"introuvables\s*:\s*(\d+)", text)
                n = m.group(1) if m else "?"
                extra = (" — %s article(s) introuvable(s)" % nf.group(1)) if (nf and nf.group(1) != "0") else ""
                self.status.setText("Codes-barres appliques : %s%s." % (n, extra))
                QMessageBox.information(
                    self, "Codes-barres appliques",
                    "%s code(s)-barres appliques aux articles existants%s.\n\n"
                    "Aucun bon cree, stock inchange." % (n, extra))
            else:
                self.status.setText("Application echouee (code %s) — voir Journal." % code)

        # ----- Nettoyage des articles corrompus « ? » -----
        def run_clean_action(self):
            if self.proc is not None:
                return
            if not self.f_database.text().strip():
                QMessageBox.warning(self, "A corriger", "Renseignez la base Firebird (.FDB)."); return
            if not self.script_path:
                QMessageBox.warning(self, "A corriger", "Outil import_bon_reception.py introuvable."); return
            try:
                fd, self.tmp_config_path = tempfile.mkstemp(suffix=".json", prefix="primenf_cfg_")
                with os.fdopen(fd, "w", encoding="utf-8") as fh:
                    json.dump(self._build_config_dict(), fh, indent=2, ensure_ascii=False)
            except Exception as exc:  # noqa: BLE001
                QMessageBox.critical(self, "Erreur", "Config temporaire : %s" % exc); return
            self.log.clear()
            self._start_clean(apply=False)

        def _start_clean(self, apply):
            cli = ["--run-clean", "--config", self.tmp_config_path]
            if apply:
                cli += ["--apply", "--purge-pieces", "--purge-familles"]
            if getattr(sys, "frozen", False):
                program, args = sys.executable, cli
            else:
                program, args = sys.executable, [GUI_SCRIPT] + cli
            self.clean_apply = apply
            self._append_log("$ %s\n" % " ".join(self._q(a) for a in [program] + args))
            self.proc = QProcess(self)
            self.proc.setProcessChannelMode(QProcess.ProcessChannelMode.MergedChannels)
            self.proc.readyReadStandardOutput.connect(self._on_output)
            self.proc.finished.connect(self._on_clean_finished)
            self.proc.errorOccurred.connect(self._on_proc_error)
            self._set_running(True)
            self.status.setText("Nettoyage : suppression…" if apply else "Nettoyage : simulation…")
            self.proc.setProgram(program); self.proc.setArguments(args); self.proc.start()

        def _on_clean_finished(self, code, _st):
            text = self.log.toPlainText()
            self.proc = None
            self._set_running(False)
            if self.clean_apply:
                self.status.setText("Nettoyage termine (code 0)." if code == 0
                                    else "Nettoyage : erreur (code %s) — voir Journal." % code)
                self._cleanup_tmp()
                return
            # fin de la simulation
            if code != 0:
                self.status.setText("Nettoyage : erreur (voir Journal).")
                self._cleanup_tmp(); return
            m = re.search(r"corrompus[^:]*:\s*(\d+)", text)
            n = int(m.group(1)) if m else 0
            if n == 0:
                QMessageBox.information(self, "Nettoyage", "Aucun article corrompu (« ? ») trouve.")
                self.status.setText("Nettoyage : rien a supprimer."); self._cleanup_tmp(); return
            ok = QMessageBox.question(
                self, "Confirmer la suppression",
                "%d article(s) corrompu(s) trouve(s).\n\n"
                "Les supprimer DEFINITIVEMENT, avec leurs lignes liees (ITEM, TARIF…), "
                "les bons devenus vides et les familles « ? » sans article ?\n\n"
                "Sauvegardez la base au prealable." % n,
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No)
            if ok == QMessageBox.StandardButton.Yes:
                self._start_clean(apply=True)
            else:
                self.status.setText("Nettoyage annule."); self._cleanup_tmp()

        # ----- Reparation de l'encodage (import UTF-8 -> WIN1256) -----
        def run_repair_action(self):
            if self.proc is not None:
                return
            if not self.f_database.text().strip():
                QMessageBox.warning(self, "A corriger", "Renseignez la base Firebird (.FDB)."); return
            if not self.script_path:
                QMessageBox.warning(self, "A corriger", "Outil import_bon_reception.py introuvable."); return
            try:
                fd, self.tmp_config_path = tempfile.mkstemp(suffix=".json", prefix="primenf_cfg_")
                with os.fdopen(fd, "w", encoding="utf-8") as fh:
                    json.dump(self._build_config_dict(), fh, indent=2, ensure_ascii=False)
            except Exception as exc:  # noqa: BLE001
                QMessageBox.critical(self, "Erreur", "Config temporaire : %s" % exc); return
            self.log.clear()
            self._start_repair(apply=False)

        def _start_repair(self, apply):
            cli = ["--run-repair", "--config", self.tmp_config_path]
            if apply:
                cli += ["--apply"]
            if getattr(sys, "frozen", False):
                program, args = sys.executable, cli
            else:
                program, args = sys.executable, [GUI_SCRIPT] + cli
            self.repair_apply = apply
            self._append_log("$ %s\n" % " ".join(self._q(a) for a in [program] + args))
            self.proc = QProcess(self)
            self.proc.setProcessChannelMode(QProcess.ProcessChannelMode.MergedChannels)
            self.proc.readyReadStandardOutput.connect(self._on_output)
            self.proc.finished.connect(self._on_repair_finished)
            self.proc.errorOccurred.connect(self._on_proc_error)
            self._set_running(True)
            self.status.setText("Reparation : ecriture…" if apply else "Reparation : analyse…")
            self.proc.setProgram(program); self.proc.setArguments(args); self.proc.start()

        def _on_repair_finished(self, code, _st):
            text = self.log.toPlainText()
            self.proc = None
            self._set_running(False)
            if self.repair_apply:
                self.status.setText("Reparation terminee (code 0)." if code == 0
                                    else "Reparation : erreur (code %s) — voir Journal." % code)
                self._cleanup_tmp()
                return
            if code != 0:
                self.status.setText("Reparation : erreur (voir Journal)."); self._cleanup_tmp(); return
            m = re.search(r"A_TRAITER:\s*(\d+)", text)
            n = int(m.group(1)) if m else 0
            if n == 0:
                QMessageBox.information(self, "Reparation",
                                        "Aucun texte arabe deforme (UTF-8) trouve.")
                self.status.setText("Reparation : rien a corriger."); self._cleanup_tmp(); return
            ok = QMessageBox.question(
                self, "Confirmer la reparation",
                "%d texte(s) arabe(s) deforme(s) detecte(s).\n\n"
                "Les corriger sur place (ré-encodage en WIN1256) ? Les prix, le stock "
                "et les bons ne sont PAS touches.\n\nSauvegardez la base au prealable." % n,
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No)
            if ok == QMessageBox.StandardButton.Yes:
                self._start_repair(apply=True)
            else:
                self.status.setText("Reparation annulee."); self._cleanup_tmp()

        def _cleanup_tmp(self):
            for p in (self.tmp_config_path, self.tmp_lines_path):
                if p and os.path.isfile(p):
                    try: os.remove(p)
                    except OSError: pass
            self.tmp_config_path = None
            self.tmp_lines_path = None

        def _reload_preview(self):
            path = self.excel_edit.text().strip()
            if path and os.path.isfile(path):
                self.load_preview(path)

        def _set_running(self, running):
            self.busy.setVisible(running)
            for b in (self.btn_preview, self.btn_import, self.btn_test, self.btn_load_lists,
                      self.btn_match, self.btn_clean, self.btn_repair, self.btn_template,
                      self.btn_sync_bc, self.btn_apply_bc, self.drop, self.btn_settings):
                b.setEnabled(not running)
            self.btn_cancel.setVisible(running)
            self.btn_cancel.setEnabled(running)
            QApplication.setOverrideCursor(Qt.CursorShape.BusyCursor) if running \
                else QApplication.restoreOverrideCursor()

        def _reset_summary(self, dry):
            self.summary_state.setText("Apercu en cours…" if dry else "Import en cours…")
            self.summary_state.setStyleSheet("color:#555;")
            for v in self.sum_fields.values():
                v.setText("—")

        def _parse_summary(self, text, code):
            def grab(pat):
                m = re.search(pat, text); return m.group(1).strip() if m else None
            nopiece = grab(r"NOPIECE=(\S+)")
            ref_piece = grab(r"REF_PIECE=(\S+)")
            type_piece = grab(r"\(type\s+([^)]+)\)")
            four = grab(r"Fournisseur\s*:\s*(.+?)\s{2,}Depot")
            depot = grab(r"Depot\s*:\s*(.+)")
            for key, pat in (("lus",      r"Lignes lues dans l'Excel\s*:\s*(\d+)"),
                             ("crees",    r"Articles crees\s*:\s*(\d+)"),
                             ("existants",r"Articles existants\s*:\s*(\d+)"),
                             ("maj",      r"Articles mis a jour \(prix achat\)\s*:\s*(\d+)"),
                             ("barcodes", r"Codes-barres renseignes\s*:\s*(\d+)"),
                             ("ht",       r"Total HT\s*:\s*([\d.,]+)"),
                             ("tva",      r"Total TVA\s*:\s*([\d.,]+)"),
                             ("ttc",      r"Total TTC\s*:\s*([\d.,]+)")):
                val = grab(pat)
                if val is not None:
                    self.sum_fields[key].setText(val)
            if nopiece:
                self.sum_fields["piece"].setText(
                    "NOPIECE %s · REF_PIECE %s · type %s" % (nopiece, ref_piece or "?", type_piece or "?"))
                # Memoiser pour "Annuler le dernier import"
                self._last_nopiece = nopiece
            self.sum_fields["tiers"].setText("%s  /  %s" % (four or "(aucun)", depot or "(aucun)"))

            committed = "Import termine" in text and "commit" in text.lower()
            rolled = "DRY-RUN" in text or "rollback" in text.lower()
            if code != 0:
                self.summary_state.setText("Echec — aucune ecriture. %s" % friendly_error(text))
                self.summary_state.setStyleSheet("color:#7a1f1f;")
            elif self.current_mode == "real" and committed:
                self.summary_state.setText("Import enregistre (commit)")
                self.summary_state.setStyleSheet("color:#1f7a33;")
            elif rolled:
                self.summary_state.setText("Apercu (dry-run) — rien n'a ete ecrit (rollback)")
                self.summary_state.setStyleSheet("color:#235;")
            else:
                self.summary_state.setText("Termine"); self.summary_state.setStyleSheet("color:#555;")

    return MainWindow


def _setup_app():
    from PySide6.QtCore import Qt
    from PySide6.QtGui import QFont, QIcon
    from PySide6.QtWidgets import QApplication
    if sys.platform.startswith("win"):
        # Icone propre dans la barre des taches (sinon : icone de Python).
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
                "PrimeOffice.PrimeImport")
        except Exception:  # noqa: BLE001
            pass
    app = QApplication.instance() or QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(APP_VERSION)
    app.setStyle("Fusion")
    # Theme CLAIR force (le mode sombre de Windows rendrait le texte illisible).
    try:
        app.styleHints().setColorScheme(Qt.ColorScheme.Light)
    except Exception:  # noqa: BLE001
        pass
    app.setPalette(app.style().standardPalette())
    app.setFont(QFont("Segoe UI", 12))
    app.setStyleSheet(APP_QSS.replace(
        "@ASSETS@", resource_path("assets").replace("\\", "/")))
    ico = resource_path("assets", "app.ico")
    if os.path.isfile(ico):
        app.setWindowIcon(QIcon(ico))
    return app


def build_gui():
    app = _setup_app()
    if licence.licence_required():
        info = licence.current_licence()
        if not info.ok:
            reason = "" if not licence.saved_key() else info.message
            if not _activation_dialog_class()(None, reason).exec():
                return 0
    win = _window_class()()
    win.show()
    return app.exec()


def main():
    return build_gui()


def _cli_licence_ok():
    """Les modes internes (--run-*) sont aussi proteges par la licence."""
    if not licence.licence_required():
        return True
    info = licence.current_licence()
    if not info.ok:
        print("Licence : %s" % info.message)
        return False
    return True


if __name__ == "__main__":
    for flag, runner in (("--run-cli", run_cli), ("--run-clean", run_clean),
                         ("--run-repair", run_repair)):
        if flag in sys.argv:
            if not _cli_licence_ok():
                sys.exit(3)
            sys.exit(runner([a for a in sys.argv[1:] if a != flag]))
    sys.exit(main())
