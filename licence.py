# -*- coding: utf-8 -*-
"""
Licence / activation hors-ligne de Prime Import.

Principe
--------
* Chaque PC a un « Code PC » (16 caracteres, ex. 7KQ2-M9XA-...) derive de
  l'identifiant Windows de la machine (MachineGuid).
* Le client envoie ce code au vendeur, qui genere une CLE avec l'outil
  `gestion_licences.py` (et la cle privee qu'il est seul a posseder).
* La cle est SIGNEE (Ed25519) : l'application ne contient que la cle PUBLIQUE,
  elle peut verifier une cle mais pas en fabriquer. Une cle ne marche que sur
  le PC dont elle porte le code.

Format de la cle (base32, groupes de 5) :
    version(1) | expiration(2, jours depuis 2024-01-01, 0 = a vie)
    | longueur_nom(1) | nom (utf-8) | signature(64)
La signature porte sur : b"PI1" + code_pc(10 octets) + expiration + nom.
"""

import base64
import datetime
import hashlib
import os
import struct
import sys

APP_ID = "PrimeImport"
_EPOCH = datetime.date(2024, 1, 1)
_SIG_PREFIX = b"PI1"
_KEY_VERSION = 1
PUBLIC_KEY_FILE = "licence_public.txt"


# --------------------------------------------------------------------------- #
#  Identifiant de la machine
# --------------------------------------------------------------------------- #
def _raw_machine_id():
    """Identifiant stable de la machine (MachineGuid sous Windows)."""
    if sys.platform.startswith("win"):
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                                r"SOFTWARE\Microsoft\Cryptography", 0,
                                winreg.KEY_READ | winreg.KEY_WOW64_64KEY) as k:
                guid, _ = winreg.QueryValueEx(k, "MachineGuid")
                return str(guid)
        except OSError:
            pass
    for p in ("/etc/machine-id", "/var/lib/dbus/machine-id"):
        try:
            with open(p) as fh:
                v = fh.read().strip()
                if v:
                    return v
        except OSError:
            pass
    import uuid
    return "mac-%012x" % uuid.getnode()


def machine_bytes(raw=None):
    """10 octets derives de l'identifiant machine."""
    raw = raw if raw is not None else _raw_machine_id()
    return hashlib.sha256(("%s|%s" % (APP_ID, raw)).encode("utf-8")).digest()[:10]


def format_code_pc(b):
    s = base64.b32encode(b).decode("ascii").rstrip("=")      # 16 caracteres
    return "-".join(s[i:i + 4] for i in range(0, len(s), 4))


def code_pc():
    """Code PC a communiquer au vendeur (ex. 'ABCD-EFGH-IJKL-MNOP')."""
    return format_code_pc(machine_bytes())


def parse_code_pc(code):
    s = "".join(c for c in (code or "").upper() if c.isalnum())
    if len(s) != 16:
        raise ValueError("Le code PC doit contenir 16 caractères.")
    return base64.b32decode(s + "=" * (-len(s) % 8))


# --------------------------------------------------------------------------- #
#  Encodage de la cle
# --------------------------------------------------------------------------- #
def _b32(b):
    s = base64.b32encode(b).decode("ascii").rstrip("=")
    return "-".join(s[i:i + 5] for i in range(0, len(s), 5))


def _unb32(s):
    s = "".join(c for c in (s or "").upper() if c.isalnum())
    s = s.replace("0", "O").replace("1", "I").replace("8", "B")  # erreurs de saisie
    return base64.b32decode(s + "=" * (-len(s) % 8))


def _days(d):
    return 0 if d is None else (d - _EPOCH).days


def signed_message(mid, expiry_days, name_bytes):
    return _SIG_PREFIX + mid + struct.pack(">H", expiry_days) + name_bytes


def build_key(private_key, code, nom="", expire_le=None):
    """Genere une cle (cote VENDEUR). private_key : Ed25519PrivateKey."""
    mid = parse_code_pc(code)
    nb = (nom or "").strip().encode("utf-8")[:60]
    exp = _days(expire_le)
    if expire_le is not None and exp <= 0:
        raise ValueError("Date d'expiration invalide.")
    sig = private_key.sign(signed_message(mid, exp, nb))
    payload = struct.pack(">BHB", _KEY_VERSION, exp, len(nb)) + nb + sig
    return _b32(payload)


# --------------------------------------------------------------------------- #
#  Verification (cote APPLICATION)
# --------------------------------------------------------------------------- #
class LicenceInfo:
    def __init__(self, ok, message, nom="", expire_le=None):
        self.ok = ok
        self.message = message
        self.nom = nom
        self.expire_le = expire_le

    def resume(self):
        if not self.ok:
            return self.message
        fin = ("à vie" if self.expire_le is None
               else "jusqu'au %s" % self.expire_le.strftime("%d/%m/%Y"))
        return "Licence valide%s — %s" % ((" pour « %s »" % self.nom) if self.nom else "", fin)


def _resource_dir():
    if getattr(sys, "frozen", False):
        return getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def load_public_key():
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
    path = os.path.join(_resource_dir(), PUBLIC_KEY_FILE)
    with open(path, "r", encoding="ascii") as fh:
        raw = base64.b64decode(fh.read().strip())
    return Ed25519PublicKey.from_public_bytes(raw)


def verify_key(key, public_key=None, mid=None, today=None):
    """Verifie une cle pour CE PC. Renvoie un LicenceInfo."""
    from cryptography.exceptions import InvalidSignature
    try:
        payload = _unb32(key)
        ver, exp, nlen = struct.unpack(">BHB", payload[:4])
        nb = payload[4:4 + nlen]
        sig = payload[4 + nlen:]
        if ver != _KEY_VERSION or len(sig) != 64:
            raise ValueError
    except Exception:  # noqa: BLE001
        return LicenceInfo(False, "Clé mal recopiée. Collez-la à nouveau en entier.")
    try:
        pub = public_key or load_public_key()
    except Exception:  # noqa: BLE001
        return LicenceInfo(False, "Système de licence non configuré (clé publique absente). Réinstallez l'application.")
    mid = mid if mid is not None else machine_bytes()
    try:
        pub.verify(sig, signed_message(mid, exp, nb))
    except InvalidSignature:
        return LicenceInfo(False, "Cette clé n'est pas valable pour cet ordinateur.")
    nom = nb.decode("utf-8", "replace")
    expire_le = None if exp == 0 else _EPOCH + datetime.timedelta(days=exp)
    today = today or datetime.date.today()
    if expire_le is not None and today > expire_le:
        return LicenceInfo(False, "Licence expirée le %s. Contactez votre vendeur."
                           % expire_le.strftime("%d/%m/%Y"), nom, expire_le)
    return LicenceInfo(True, "OK", nom, expire_le)


# --------------------------------------------------------------------------- #
#  Stockage de la cle sur le PC
# --------------------------------------------------------------------------- #
def _store_path():
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    d = os.path.join(base, APP_ID)
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, "licence.key")


def saved_key():
    try:
        with open(_store_path(), "r", encoding="ascii") as fh:
            return fh.read().strip()
    except OSError:
        return ""


def save_key(key):
    with open(_store_path(), "w", encoding="ascii") as fh:
        fh.write(key.strip())


def current_licence():
    """Licence installee sur ce PC (LicenceInfo)."""
    k = saved_key()
    if not k:
        return LicenceInfo(False, "Aucune licence installée.")
    return verify_key(k)


def licence_required():
    """La licence est exigee dans l'application installee (.exe). En lancant
    les sources Python, elle ne l'est que si PRIME_FORCE_LICENCE=1."""
    return bool(getattr(sys, "frozen", False)) or os.environ.get("PRIME_FORCE_LICENCE") == "1"
