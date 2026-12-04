import tkinter as tk
from tkinter import ttk, messagebox, filedialog, Toplevel, Label, Button, StringVar
from datetime import datetime, timedelta
import sqlite3
import tkcalendar
from tkcalendar import DateEntry
import win32print
import shutil
import sys
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas
import hashlib
import hmac
import uuid
import time
import json, os
import functools
import traceback
import base64
import platform
from cryptography.fernet import Fernet
from cryptography.hazmat.primitives.asymmetric import rsa as _rsa_module, padding as _rsa_padding
from cryptography.hazmat.primitives import serialization as _rsa_serial, hashes as _rsa_hashes

# Shared v5 licensing used by the Universal Key Generator (Tkinter integration).
from licensing import LicenseManager as SharedLicenseManager, get_machine_id as shared_get_machine_id

# ═══════════════════════════════════════════════════════════════
#  IMPORT EXCEL_DB3 FUNCTIONS (All Excel operations are here)
# ═══════════════════════════════════════════════════════════════
from excel_db3 import (
    save_inventory_excel,
    load_inventory_excel,
    append_sale_to_excel,
    rebuild_sales_month,
    rebuild_sales_month_full,
    INVENTORY_FILE,
    SALES_FILE,
    LICENSE_FILE,
    _HIDDEN_DIR,
    _managed_file_access,
    initialize_hidden_storage,
    ensure_license,
)

# ═══════════════════════════════════════════════════════════════
#  HIDDEN DIRECTORY SETUP — All auto-created files go here
# ═══════════════════════════════════════════════════════════════
def _get_app_base_path():
    """Get the base directory of the running app (works for EXE and script)."""
    try:
        if getattr(sys, 'frozen', False):
            return os.path.dirname(sys.executable)
        else:
            return os.path.dirname(os.path.abspath(__file__))
    except Exception:
        return os.getcwd()

# Central hidden data directory
_APP_HIDDEN_DIR = _HIDDEN_DIR

# New shared license files are isolated from BillSoft's previous license.dat.
BILLSOFT_LICENSE_DIR = os.path.join(_APP_HIDDEN_DIR, 'license_v5')
BILLSOFT_LICENSE = SharedLicenseManager(
    # BillSoft accepts ALL-PRODUCTS bundle keys only.
    product_id='BILLSOFT',
    display_name='BillSoft',
    data_dir=BILLSOFT_LICENSE_DIR,
    accepted_product_ids=('ALL-PRODUCTS',),
    secret_tag='billsoft',
)

def _set_hidden(path: str):
    """
    Apply Windows hidden attribute to a file or folder.
    Folders  -> HIDDEN + SYSTEM  (disappears from Explorer completely)
    Files    -> HIDDEN only      (NO system flag - system flag causes
                                  write permission errors on files)
    """
    try:
        import ctypes
        FILE_ATTRIBUTE_HIDDEN = 0x02
        FILE_ATTRIBUTE_SYSTEM = 0x04
        FILE_ATTRIBUTE_NORMAL = 0x80
        attrs = ctypes.windll.kernel32.GetFileAttributesW(path)
        if attrs == -1:
            attrs = 0
        if os.path.isdir(path):
            new_attrs = attrs | FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM
        else:
            new_attrs = (attrs | FILE_ATTRIBUTE_HIDDEN) & ~FILE_ATTRIBUTE_SYSTEM
        if new_attrs == 0:
            new_attrs = FILE_ATTRIBUTE_NORMAL
        ctypes.windll.kernel32.SetFileAttributesW(path, new_attrs)
    except Exception as e:
        print(f"[Hidden] Could not set hidden attribute on '{path}': {e}")

def _unhide_file(path: str):
    """Remove hidden/system attributes from a file so it can be written."""
    try:
        import ctypes
        FILE_ATTRIBUTE_HIDDEN = 0x02
        FILE_ATTRIBUTE_SYSTEM = 0x04
        FILE_ATTRIBUTE_NORMAL = 0x80
        if not os.path.exists(path):
            return
        attrs = ctypes.windll.kernel32.GetFileAttributesW(path)
        if attrs == -1:
            attrs = 0
        new_attrs = attrs & ~(FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM)
        if new_attrs == 0:
            new_attrs = FILE_ATTRIBUTE_NORMAL
        ctypes.windll.kernel32.SetFileAttributesW(path, new_attrs)
    except Exception as e:
        print(f"[Unhide] Could not unhide '{path}': {e}")

def _ensure_hidden_dir(path: str = None) -> str:
    """Create hidden data directory if it doesn't exist, apply hidden attribute."""
    if path is None:
        path = _APP_HIDDEN_DIR
    if not os.path.exists(path):
        os.makedirs(path, exist_ok=True)
    _set_hidden(path)
    return path

def _hidden_path(filename: str) -> str:
    """Return the full path for a file inside the hidden directory."""
    _ensure_hidden_dir()
    return os.path.join(_APP_HIDDEN_DIR, filename)

def _hidden_file(filename: str) -> str:
    """Get path and ensure the hidden dir exists. After writing, call _set_hidden on the file."""
    return _hidden_path(filename)


# ═══════════════════════════════════════════════════════════════
#  ALL AUTO-CREATED FILE PATHS — centralised here
# ═══════════════════════════════════════════════════════════════
CONFIG_FILE          = _hidden_path("printer_config.json")
SESSION_FILE         = _hidden_path("billing_sessions.json")
DB_FILE              = _hidden_path("BillSoft_retaildata.db")
AUTH_DB_FILE         = _hidden_path("users.db")
EXCEL_REPORT_FILE    = _hidden_path("sales_report.xlsx")


# ═══════════════════════════════════════════════════════════════
#  FIX: Get absolute path for license file to work with EXE
# ═══════════════════════════════════════════════════════════════
def get_absolute_license_path():
    """Get absolute path for license file that works with EXE"""
    license_path = os.path.join(_APP_HIDDEN_DIR, "license.dat")
    return license_path

LICENSE_FILE = get_absolute_license_path()

WINDOWS_PRINT_AVAILABLE = True

ESC_INIT          = b"\x1b@"
ESC_CUT           = b"\x1dV\x00"
ESC_BOLD_ON       = b"\x1bE\x01"
ESC_BOLD_OFF      = b"\x1bE\x00"
ESC_ALIGN_CENTER  = b"\x1ba\x01"
ESC_ALIGN_LEFT    = b"\x1ba\x00"
ESC_ALIGN_RIGHT   = b"\x1ba\x02"
ESC_DOUBLE_HEIGHT = b"\x1b!\x10"
ESC_DOUBLE_WIDTH  = b"\x1b!\x20"
ESC_NORMAL_SIZE   = b"\x1b!\x00"
ESC_UNDERLINE_ON  = b"\x1b-\x01"
ESC_UNDERLINE_OFF = b"\x1b-\x00"
ESC_FEED_LINES    = lambda n: bytes([0x1b, 0x64, n])

LOW_STOCK_THRESHOLD = 15  # Items below this count trigger a warning


# ═══════════════════════════════════════════════════════════════
#  LICENSE SYSTEM
# ═══════════════════════════════════════════════════════════════
def _get_machine_id() -> str:
    raw = str(uuid.getnode())
    return hashlib.sha256(raw.encode()).hexdigest()[:24].upper()


_KF1 = "Zn9kfm4dA3YWfBBiYx0UBhFrGQwKbnJrHHI4fXt/HRElEwUQLjgyNy1YGAtHAnQeCQoUChMGEAIOfnASe3lwdTgTDBMaFwgnexd/d2dxQEo="
_KF2 = "agVsCSYtDAMcDXJYGCEZXWExBRoNMzp3CwMMEDExMil9aCQ3Ayh3EDMRYhMKJXMEM3p0KXMbbjEwDRcaOXAEKAFuW14IJzoaKhkP"
_KF3 = "aUMaYzYLBTlpAgEBHgQycGEqA3U1Hh0gZgsxdipwKhQbSnYfeQAACzUxD3MTKG1mcDByIC0WNRY5di0UDG43bzQrSUkHDA=="
_KF4 = "AnF3E2EjamcJORRhKzNpXmMDHQl9CTEyPiAsGCIAJWUbdSsBFQEFFQoWPQMJGT4cXV0NLi8rDCEhDhoOH0sBNhhnWwY4IwAAIxw2JQYxGwQ2Okh0AA=="
_KF5 = "Mj0ZIHAyBCw9AzQ4Vw0RJTtwGzUzFictKwQJPg16TDMzNAx3HCMdFXBHAQ4zPgFTNAoXDB0YHSk6CDVlAiQHfW84HzALBwMB"
_KF6 = "fAMZNDcoDy8RFhE4FgwAfE43KzVtBBQZK2ciL24CLR5bQVkvNBwWBA4HEEtqcn5kdXV4F2UTABAJFgVyCgIGfmR1HRtZ"

_DK1 = "Ea20XB0Xy8Y5yvi4fISPCwFuK1P6dSzrLcNT8fZGxhRz+tHeEfEBHdQU/VGrR1k2ITSWCcv0iPQ8Y3qn"
_DK2 = "5PzM3pCURO9OW0munJi4bNbyLPyZjhc6KvOkqSzvXKpPgX5C+sG0R/ADFm4apXF6nEkgR14t+9P8g6Xs"
_DK3 = "k7+dvzVU7MNXbFUqVYGqmEiGnBoDBqdYRaI5a5pGbFhI/So9jw/7A0ChemM0ngHvYYNrVkDvr4UDKmQ0"
_DK4 = "SplfV7FR/z9n8KBY+eQijpRlpualfr/H8XamtThIitQHx+yEmL4+T/YOUjis1sE1MJFkpB1kPUAjho4n"

_KS = [
    b'KRISC_F1_2026_XOR',
    b'ABU_DHABI_FRAG_02',
    b'BILLSOFT_KEY_SEC3',
    b'LICENSE_GUARD_004',
    b'ANTI_TAMPER_05_KS',
    b'SECURE_FRAG_SIX06',
]
_KO = [2, 0, 4, 1, 5, 3]
_KI = "0DFF0AC1CBB2F0F6FC1163A66F78D438254A21958F1A1C6BE7A2CFFECEC702E3"
_KB = [_KF1, _KF2, _KF3, _KF4, _KF5, _KF6]


def bill() -> bytes:
    import hashlib as _hl
    raw = []
    for o in _KO:
        xored = base64.b64decode(_KB[o])
        salt  = _KS[o]
        orig  = bytes(xored[j] ^ salt[j % len(salt)] for j in range(len(xored)))
        raw.append((o, orig))
    raw.sort(key=lambda x: x[0])
    pem = b''.join(p for _, p in raw)
    if _hl.sha256(pem).hexdigest().upper() != _KI:
        raise RuntimeError(
            "Security: License key integrity check failed. "
            "The application cannot start."
        )
    return pem


def Bill_load():
    pub_pem = bill()
    return _rsa_serial.load_pem_public_key(pub_pem)

def verify_renewal_key(serial, machine_id, expiry_date, renewal_key):
    try:
        payload   = f"{serial.upper()}|{machine_id.upper()}|{expiry_date}".encode("utf-8")
        signature = base64.b64decode(renewal_key.strip())
        pub_key   = Bill_load()
        pub_key.verify(
            signature, payload,
            _rsa_padding.PSS(mgf=_rsa_padding.MGF1(_rsa_hashes.SHA256()),
                             salt_length=_rsa_padding.PSS.MAX_LENGTH),
            _rsa_hashes.SHA256()
        )
        return True
    except Exception:
        return False

def parse_activation_key(activation_key):
    activation_key = activation_key.strip()
    if ":" not in activation_key:
        raise ValueError("Invalid activation key format.")
    expiry_date, _, sig_b64 = activation_key.partition(":")
    expiry_date = expiry_date.strip()
    sig_b64     = sig_b64.strip()
    try:
        datetime.strptime(expiry_date, "%Y-%m-%d")
    except ValueError:
        raise ValueError("Activation key contains invalid date.")
    return expiry_date, sig_b64


def verify_activation_key(machine_id, activation_key):
    try:
        expiry_date, sig_b64 = parse_activation_key(activation_key)
        payload   = f"{machine_id.upper()}|{expiry_date}".encode("utf-8")
        signature = base64.b64decode(sig_b64)
        pub_key   = Bill_load()
        pub_key.verify(
            signature, payload,
            _rsa_padding.PSS(mgf=_rsa_padding.MGF1(_rsa_hashes.SHA256()),
                             salt_length=_rsa_padding.PSS.MAX_LENGTH),
            _rsa_hashes.SHA256()
        )
        return True, expiry_date
    except Exception:
        return False, ""

def _build_preact_secret_key() -> str:
    machine_id = _get_machine_id()
    salt   = b"KRISC_ACT_2026"
    raw    = machine_id.encode("utf-8")
    salted = bytes(raw[i] ^ salt[i % len(salt)] for i in range(len(raw)))
    return base64.b64encode(salted).decode()

def _decode_preact_secret_key(secret_key: str) -> str:
    try:
        salt   = b"KRISC_ACT_2026"
        salted = base64.b64decode(secret_key.strip())
        raw    = bytes(salted[i] ^ salt[i % len(salt)] for i in range(len(salted)))
        return raw.decode("utf-8")
    except Exception:
        raise ValueError("Invalid Secret Key.")


def _derive_fernet_key():
    machine_id = _get_machine_id()
    raw = hashlib.sha256(f"KRISC_BILL_FERNET::{machine_id}".encode()).digest()
    return base64.urlsafe_b64encode(raw)

_REG_PATH = r"Software\KriscSystems\BillSoft"

def _compute_expiry_seal(serial: str, machine_id: str, expiry_date: str) -> str:
    fernet_key = _derive_fernet_key()
    hmac_key   = hashlib.sha256(fernet_key).digest()
    payload    = f"{serial.upper()}|{machine_id.upper()}|{expiry_date}".encode("utf-8")
    seal       = hmac.new(hmac_key, payload, hashlib.sha256).hexdigest().upper()
    return seal

def _verify_expiry_seal(data: dict) -> bool:
    seal_stored = data.get("expiry_seal", "")
    if not seal_stored:
        print("[ExpirySeal] No seal found in record — blocking")
        return False
    serial      = data.get("serial", "")
    machine_id  = data.get("machine_id", "")
    expiry_date = data.get("expiry_date", "")
    expected    = _compute_expiry_seal(serial, machine_id, expiry_date)
    if seal_stored.upper() != expected.upper():
        print("[ExpirySeal] SEAL MISMATCH — expiry_date was tampered!")
        return False
    return True

def _reg_write(name: str, value: str):
    try:
        import winreg
        fernet    = Fernet(_derive_fernet_key())
        encrypted = fernet.encrypt(value.encode()).decode()
        key = winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, _REG_PATH, 0,
                                  winreg.KEY_SET_VALUE)
        winreg.SetValueEx(key, name, 0, winreg.REG_SZ, encrypted)
        winreg.CloseKey(key)
    except Exception as e:
        print(f"[RegVault] write error: {e}")

def _reg_read(name: str):
    try:
        import winreg
        fernet    = Fernet(_derive_fernet_key())
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, _REG_PATH, 0,
                              winreg.KEY_READ)
        encrypted, _ = winreg.QueryValueEx(key, name)
        winreg.CloseKey(key)
        return fernet.decrypt(encrypted.encode()).decode()
    except Exception:
        return None

def _reg_delete(name: str):
    try:
        import winreg
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, _REG_PATH, 0,
                              winreg.KEY_SET_VALUE)
        winreg.DeleteValue(key, name)
        winreg.CloseKey(key)
    except Exception:
        pass

def _compute_file_hash(file_path: str) -> str:
    try:
        file_path = os.path.abspath(file_path)
        with open(file_path, "rb") as f:
            return hashlib.sha256(f.read()).hexdigest()
    except Exception:
        return ""

def _save_file_hash(file_path: str):
    file_path = os.path.abspath(file_path)
    h = _compute_file_hash(file_path)
    if h:
        _reg_write("license_hash", h)
        print(f"[LicenseHash] Saved hash: {h[:16]}...")

def _verify_file_hash(file_path: str) -> bool:
    stored_hash = _reg_read("license_hash")
    if stored_hash is None:
        return True
    if not os.path.exists(file_path):
        return True
    current_hash = _compute_file_hash(file_path)
    if current_hash != stored_hash:
        print(f"[LicenseHash] Hash MISMATCH — file modified!")
        return False
    return True


class LicenseDB:
    def __init__(self, file_path=None):
        if file_path is None:
            self.file_path = get_absolute_license_path()
        else:
            self.file_path = file_path
        self._fernet = Fernet(_derive_fernet_key())
        dir_path = os.path.dirname(self.file_path)
        if dir_path and not os.path.exists(dir_path):
            try:
                os.makedirs(dir_path, exist_ok=True)
                _set_hidden(dir_path)
            except Exception as e:
                print(f"[LicenseDB] Warning: Could not create directory: {e}")

    def save(self, data):
        with _managed_file_access():
            clean = {k: v for k, v in data.items() if k != "id"}
            try:
                encrypted = self._fernet.encrypt(json.dumps(clean).encode("utf-8"))
                dir_path = os.path.dirname(self.file_path)
                if dir_path and not os.path.exists(dir_path):
                    os.makedirs(dir_path, exist_ok=True)
                    _set_hidden(dir_path)
                with open(self.file_path, "wb") as f:
                    f.write(encrypted)
                _set_hidden(self.file_path)
                _save_file_hash(self.file_path)
                _reg_write("serial",      clean.get("serial", ""))
                _reg_write("machine_id",  clean.get("machine_id", ""))
                _reg_write("expiry_date", clean.get("expiry_date", ""))
                _reg_write("expiry_seal", clean.get("expiry_seal", ""))
                _reg_write("first_login", clean.get("first_login", ""))
                _reg_write("status",      clean.get("status", ""))
                print(f"[LicenseDB] Saved to: {self.file_path}")
            except Exception as e:
                print(f"[LicenseDB] save error: {e}")
                traceback.print_exc()
                raise

    def load(self):
        if not os.path.exists(self.file_path):
            return None
        try:
            with open(self.file_path, "rb") as f:
                encrypted = f.read()
            decrypted = self._fernet.decrypt(encrypted)
            return json.loads(decrypted.decode("utf-8"))
        except Exception as e:
            print(f"[LicenseDB] load error (tampered?): {e}")
            return None


class LicenseManager:
    def __init__(self):
        self._db = LicenseDB()

    def _vault_serial(self):
        return _reg_read("serial")

    def _vault_expiry(self):
        return _reg_read("expiry_date")

    def _vault_activated(self):
        registry_has_data = _reg_read("serial") is not None
        file_exists       = os.path.exists(self._db.file_path)

        if not registry_has_data:
            return False

        if not file_exists:
            print("[License] BLOCKED: registry exists but license file is missing")
            return "blocked"

        expiry_str = _reg_read("expiry_date")
        if expiry_str:
            try:
                expiry = datetime.fromisoformat(expiry_str)
                if datetime.now() > expiry:
                    print("[License] Registry shows EXPIRED")
                    return "expired"
            except Exception:
                pass

        stored_hash = _reg_read("license_hash")
        if stored_hash is not None:
            current_hash = _compute_file_hash(self._db.file_path)
            if current_hash != stored_hash:
                print("[License] BLOCKED: license file hash mismatch (modified)")
                return "blocked"

        reg_serial      = _reg_read("serial")
        reg_machine_id  = _reg_read("machine_id")
        reg_expiry_date = _reg_read("expiry_date")
        reg_expiry_seal = _reg_read("expiry_seal")
        if all([reg_serial, reg_machine_id, reg_expiry_date, reg_expiry_seal]):
            expected_seal = _compute_expiry_seal(reg_serial, reg_machine_id, reg_expiry_date)
            if reg_expiry_seal.upper() != expected_seal.upper():
                print("[License] BLOCKED: registry expiry_date tampered (seal mismatch)")
                return "blocked"

        return True

    def _vault_restore(self):
        serial      = _reg_read("serial")
        machine_id  = _reg_read("machine_id")
        expiry_date = _reg_read("expiry_date")
        expiry_seal = _reg_read("expiry_seal")
        first_login = _reg_read("first_login")
        last_seen   = _reg_read("last_seen")
        status      = _reg_read("status")
        if not all([serial, machine_id, expiry_date, first_login]):
            return None
        return {
            "serial":      serial,
            "machine_id":  machine_id,
            "expiry_date": expiry_date,
            "expiry_seal": expiry_seal or "",
            "first_login": first_login,
            "last_seen":   last_seen or datetime.now().isoformat(),
            "status":      status or "active",
            "private_key": "",
        }

    def get_serial(self):
        data = self._db.load()
        if data: return data["serial"]
        vault = self._vault_restore()
        if vault: return vault["serial"]
        return ""

    def get_machine_id(self):
        return _get_machine_id()

    def get_expiry_date(self):
        data = self._db.load()
        if data: return data["expiry_date"]
        vault = self._vault_restore()
        if vault: return vault["expiry_date"]
        return ""

    def get_secret_key(self):
        serial     = self.get_serial()
        machine_id = self.get_machine_id()
        if not serial:
            combined = f"{machine_id}:{machine_id}"
        else:
            combined = f"{serial}:{machine_id}"
        return base64.b64encode(combined.encode()).decode()

    @staticmethod
    def decode_secret_key(secret_key):
        try:
            decoded = base64.b64decode(secret_key.strip()).decode()
            parts   = decoded.split(":")
            if len(parts) != 2:
                raise ValueError("Invalid format")
            return parts[0], parts[1]
        except Exception:
            raise ValueError("Invalid Secret Key.")

    def get_first_login_date(self):
        data = self._db.load()
        if data:
            try:
                return datetime.fromisoformat(data["first_login"])
            except Exception:
                pass
        return None

    def is_activated(self):
        if _reg_read("serial") is None:
            return False
        if not os.path.exists(self._db.file_path):
            return False
        data = self._db.load()
        return data is not None

    def activate_license(self, activation_key):
        machine_id = _get_machine_id()

        is_valid, expiry_date = verify_activation_key(machine_id, activation_key)
        if not is_valid:
            return False, "Invalid activation key."

        today  = datetime.now()
        serial = uuid.uuid4().hex[:16].upper()
        private_key = hashlib.sha256(
            f"{serial}{machine_id}{today.isoformat()}".encode()
        ).hexdigest().upper()

        expiry_seal = _compute_expiry_seal(serial, machine_id, expiry_date)
        record = {
            "serial":      serial,
            "machine_id":  machine_id,
            "private_key": private_key,
            "first_login": today.isoformat(),
            "expiry_date": expiry_date,
            "expiry_seal": expiry_seal,
            "last_seen":   today.isoformat(),
            "status":      "active",
        }
        try:
            self._db.save(record)
            _reg_write("last_seen", today.isoformat())
            print(f"[License] Activated: serial={serial[:8]}... expiry={expiry_date}")
            return True, f"License activated successfully!\nExpiry: {expiry_date}"
        except Exception as e:
            return False, f"Activation failed: {e}"

    def check_license(self):
        today = datetime.now()

        reg_last_seen = _reg_read("last_seen")
        if reg_last_seen:
            try:
                last_seen_dt = datetime.fromisoformat(reg_last_seen)
                if today < last_seen_dt:
                    print(f"[License] CLOCK TAMPERED: now={today.isoformat()} "
                          f"< last_seen={reg_last_seen}")
                    return "tampered", 0
            except Exception:
                pass

        _reg_write("last_seen", today.isoformat())

        vault_status = self._vault_activated()
        if vault_status == "blocked":
            return "blocked", 0
        if vault_status == "expired":
            return "expired", 0
        if vault_status is False:
            return "not_activated", 0

        data = self._db.load()
        if data is None:
            return "blocked", 0

        file_last_seen = data.get("last_seen", "")
        if file_last_seen:
            try:
                file_last_seen_dt = datetime.fromisoformat(file_last_seen)
                if today < file_last_seen_dt:
                    print(f"[License] CLOCK TAMPERED (file): now={today.isoformat()} "
                          f"< last_seen={file_last_seen}")
                    return "tampered", 0
            except Exception:
                pass

        reg_serial = _reg_read("serial")
        if reg_serial and data.get("serial", "").upper() != reg_serial.upper():
            return "blocked", 0
        if data.get("machine_id", "") != _get_machine_id():
            return "blocked", 0
        if not _verify_expiry_seal(data):
            return "blocked", 0

        try:
            expiry    = datetime.fromisoformat(data["expiry_date"])
            remaining = (expiry - today).days
            data["last_seen"] = today.isoformat()
            self._db.save(data)
            if remaining <= 0:
                return "expired", 0
            elif remaining <= 7:
                return "warning", remaining
            else:
                return "ok", remaining
        except Exception:
            return "expired", 0

    def _fallback_save(self, record):
        clean     = {k: v for k, v in record.items() if k != "id"}
        encrypted = self._db._fernet.encrypt(json.dumps(clean).encode("utf-8"))
        dir_path  = os.path.dirname(self._db.file_path)
        if dir_path and not os.path.exists(dir_path):
            os.makedirs(dir_path, exist_ok=True)
            _set_hidden(dir_path)
        with open(self._db.file_path, "wb") as f:
            f.write(encrypted)
        _set_hidden(self._db.file_path)
        _save_file_hash(self._db.file_path)
        _reg_write("serial",      clean.get("serial", ""))
        _reg_write("machine_id",  clean.get("machine_id", ""))
        _reg_write("expiry_date", clean.get("expiry_date", ""))
        _reg_write("expiry_seal", clean.get("expiry_seal", ""))
        _reg_write("first_login", clean.get("first_login", ""))
        _reg_write("status",      clean.get("status", ""))

    def renew_license(self, renewal_key):
        data = self._db.load()
        if not data:
            data = self._vault_restore()
            if not data:
                return False, "License record not found. Cannot renew."

        serial     = data["serial"]
        machine_id = data["machine_id"]
        new_expiry = (datetime.now() + timedelta(days=365)).strftime("%Y-%m-%d")

        if not verify_renewal_key(serial, machine_id, new_expiry, renewal_key):
            return False, (
                "Invalid renewal key.\n"
                f"Serial    : {serial}\n"
                f"Machine ID: {machine_id}"
            )
        today = datetime.now()
        data["first_login"] = today.isoformat()
        data["expiry_date"] = new_expiry
        data["expiry_seal"] = _compute_expiry_seal(
            data["serial"], data["machine_id"], new_expiry)
        data["last_seen"]   = today.isoformat()
        data["status"]      = "active"
        self._db.save(data)
        _reg_write("last_seen", today.isoformat())
        return True, f"License renewed successfully!\nNew expiry: {new_expiry}"


# ═══════════════════════════════════════════════════════════════
#  ACTIVATION DIALOG
# ═══════════════════════════════════════════════════════════════
def show_activation_dialog(parent=None):
    lm     = LicenseManager()
    result = {"activated": False}

    win = tk.Toplevel(parent) if parent else tk.Tk()
    win.title("Product Activation")
    win.resizable(False, False)
    win.configure(bg="#080808")
    W, H = 520, 510
    win.geometry(f"{W}x{H}")
    win.update_idletasks()
    x = (win.winfo_screenwidth()  - W) // 2
    y = (win.winfo_screenheight() - H) // 2
    win.geometry(f"{W}x{H}+{x}+{y}")
    win.lift(); win.focus_force()
    if parent:
        win.after(50, win.grab_set)

    header = tk.Frame(win, bg="#1565C0", pady=18)
    header.pack(fill="x")
    tk.Label(header, text="🔑  Product Activation",
             font=("Segoe UI", 16, "bold"), bg="#1565C0", fg="#ffffff").pack()
    tk.Label(header,
             text="Enter your Activation Key to continue.",
             font=("Segoe UI", 10), bg="#1565C0", fg="#BBDEFB",
             justify="center").pack(pady=(4, 0))

    body = tk.Frame(win, bg="#0d1117", padx=30, pady=20)
    body.pack(fill="both", expand=True)

    secret_key = _build_preact_secret_key()

    tk.Label(body, text="Your Secret Key",
            font=("Segoe UI", 10, "bold"), bg="#0d1117", fg="#e6edf3").pack(anchor="w", pady=(0, 2))
    tk.Label(body, text="Send this to the developer to receive your Activation Key.",
            font=("Segoe UI", 9), bg="#0d1117", fg="#8b949e").pack(anchor="w", pady=(0, 6))

    sk_row = tk.Frame(body, bg="#0d1117")
    sk_row.pack(fill="x", pady=(0, 18))
    sk_var = tk.StringVar(value=secret_key)
    tk.Entry(sk_row, textvariable=sk_var, font=("Courier", 10),
             bg="#21262d", fg="#e6edf3", insertbackground="#e6edf3",
             bd=1, relief="solid", state="readonly", readonlybackground="#21262d"
    ).pack(side=tk.LEFT, ipady=8, fill="x", expand=True, padx=(0, 6))

    def copy_sk():
        win.clipboard_clear(); win.clipboard_append(secret_key)
        copy_sk_btn.config(text="✓ Copied", bg="#2ea043")
        win.after(1500, lambda: copy_sk_btn.config(text="Copy", bg="#2383E2"))

    copy_sk_btn = tk.Button(sk_row, text="Copy", command=copy_sk,
        bg="#2383E2", fg="#ffffff", font=("Segoe UI", 9, "bold"),
        bd=0, padx=12, pady=6, cursor="hand2")
    copy_sk_btn.pack(side=tk.LEFT)

    tk.Label(body, text="Activation Key",
            font=("Segoe UI", 10, "bold"), bg="#0d1117", fg="#e6edf3").pack(anchor="w", pady=(0, 2))
    tk.Label(body, text="Paste the Activation Key provided by the developer.",
            font=("Segoe UI", 9), bg="#0d1117", fg="#8b949e").pack(anchor="w", pady=(0, 6))

    key_var   = tk.StringVar()
    key_entry = tk.Entry(body, textvariable=key_var, font=("Courier", 11),
        bg="#21262d", fg="#e6edf3", insertbackground="#e6edf3",
        bd=1, relief="solid", justify="center")
    key_entry.pack(fill="x", ipady=10, pady=(0, 4))
    key_entry.focus_set()

    expiry_info = tk.Label(body, text="", font=("Segoe UI", 9, "italic"),
        bg="#0d1117", fg="#58a6ff")
    expiry_info.pack(anchor="w", pady=(0, 6))

    contact_frame = tk.Frame(body, bg="#161b22")
    contact_frame.pack(fill="x", pady=(0, 16))
    tk.Label(contact_frame,
        text="📞 (+91) 75 98 70 90 83   |   💬 WhatsApp: (+91) 75 98 70 90 83",
        font=("Segoe UI", 9), bg="#161b22", fg="#8b949e").pack(pady=8)

    def on_key_change(*_):
        val = key_var.get().strip()
        if ":" in val:
            try:
                expiry_date, _ = parse_activation_key(val)
                expiry_info.config(text=f"  📅  Expiry date: {expiry_date}", fg="#1565C0")
            except Exception:
                expiry_info.config(text="  ⚠  Key format not recognised", fg="#E65100")
        else:
            expiry_info.config(text="")

    key_var.trace("w", on_key_change)

    msg_label = tk.Label(body, text="", font=("Segoe UI", 10),
                         bg="#131212", fg="#C62828", wraplength=440)
    msg_label.pack(pady=(0, 8))

    def attempt_activate(event=None):
        key = key_var.get().strip()
        if not key:
            msg_label.config(text="⚠  Please paste the activation key.", fg="#E65100"); return
        success, message = lm.activate_license(key)
        if success:
            result["activated"] = True
            try: messagebox.showinfo("✅  Activated", message, parent=win)
            except Exception: pass
            try: win.destroy()
            except Exception: pass
        else:
            msg_label.config(text="✗  " + message.split("\n")[0], fg="#C62828")
            key_var.set(""); expiry_info.config(text=""); key_entry.focus_set()

    key_entry.bind("<Return>", attempt_activate)

    btn_row = tk.Frame(body, bg="#101010"); btn_row.pack(fill="x", pady=(4, 0))
    tk.Button(btn_row, text="Activate", command=attempt_activate,
              bg="#1565C0", fg="#ffffff", font=("Segoe UI", 12, "bold"),
              bd=0, padx=24, pady=10, cursor="hand2", relief="flat",
              activebackground="#0D47A1", activeforeground="#ffffff").pack(
        side=tk.LEFT, expand=True, fill=tk.X, padx=(0, 6))
    tk.Button(btn_row, text="Exit App", command=lambda: [win.destroy()],
              bg="#E53935", fg="#ffffff", font=("Segoe UI", 12, "bold"),
              bd=0, padx=24, pady=10, cursor="hand2", relief="flat",
              activebackground="#B71C1C", activeforeground="#ffffff").pack(
        side=tk.LEFT, expand=True, fill=tk.X)

    tk.Label(win, text="Krisc_soft Pvt Ltd  —  📞 (+91) 75 98 70 90 83",
             font=("Segoe UI", 8), bg="#F5F5F5", fg="#757575").pack(
        side="bottom", fill="x", pady=6)

    if parent is None: win.mainloop()
    else: win.wait_window()
    return result["activated"]


def show_renewal_dialog(parent=None):
    lm         = LicenseManager()
    secret_key = lm.get_secret_key()
    expiry     = lm.get_expiry_date()
    win = tk.Toplevel(parent) if parent else tk.Tk()
    win.title("License Renewal")
    win.resizable(False, False)
    win.configure(bg="#1a1a2e")
    W, H = 500, 400
    win.geometry(f"{W}x{H}")
    win.update_idletasks()
    x = (win.winfo_screenwidth()  - W) // 2
    y = (win.winfo_screenheight() - H) // 2
    win.geometry(f"{W}x{H}+{x}+{y}")
    win.lift(); win.focus_force()
    if parent: win.after(50, win.grab_set)
    tk.Label(win, text="License Renewal", font=("Segoe UI", 15, "bold"),
             bg="#1a1a2e", fg="#00d4ff").pack(pady=(22, 4))
    tk.Label(win, text="Send your Secret Key to the developer to receive a Renewal Key.",
             font=("Segoe UI", 10), bg="#1a1a2e", fg="#aaaaaa",
             wraplength=440, justify="center").pack(pady=(0, 14))
    sk_frame = tk.Frame(win, bg="#1a1a2e")
    sk_frame.pack(pady=(0, 6), padx=30, fill="x")
    tk.Label(sk_frame, text="Your Secret Key:", font=("Segoe UI", 10, "bold"),
             bg="#1a1a2e", fg="#ffcc00").pack(anchor="w", pady=(0, 4))
    sk_var   = tk.StringVar(value=secret_key)
    sk_entry = tk.Entry(sk_frame, textvariable=sk_var, font=("Courier", 11, "bold"),
                        bg="#0d1117", fg="#00ff99", bd=0, justify="left",
                        state="readonly", readonlybackground="#0d1117")
    sk_entry.pack(side=tk.LEFT, ipady=8, fill="x", expand=True, padx=(0, 6))
    def copy_sk():
        win.clipboard_clear(); win.clipboard_append(secret_key)
        copy_btn.config(text="✓ Copied")
        win.after(1500, lambda: copy_btn.config(text="Copy"))
    copy_btn = tk.Button(sk_frame, text="Copy", command=copy_sk,
                         bg="#333355", fg="#fff", font=("Segoe UI", 9),
                         bd=0, padx=10, pady=4, cursor="hand2")
    copy_btn.pack(side=tk.LEFT)
    tk.Label(win, text="Enter Renewal Key:", font=("Segoe UI", 10, "bold"),
             bg="#1a1a2e", fg="#aaaaaa").pack(pady=(16, 4))
    key_var   = tk.StringVar()
    key_entry = tk.Entry(win, textvariable=key_var, font=("Courier", 11),
                         width=44, bg="#16213e", fg="#00ff99",
                         insertbackground="#00ff99", bd=0, justify="center")
    key_entry.pack(ipady=10, padx=20, fill="x")
    key_entry.focus_set()
    msg_label = tk.Label(win, text="", font=("Segoe UI", 10),
                         bg="#1a1a2e", fg="#ff4444", wraplength=440)
    msg_label.pack(pady=6)
    def attempt_renew(event=None):
        key = key_var.get().strip()
        if not key:
            msg_label.config(text="Please enter the renewal key.", fg="#ff8800"); return
        success, message = lm.renew_license(key)
        if success:
            try: messagebox.showinfo("Renewed", message, parent=win)
            except Exception: pass
            try: win.destroy()
            except Exception: pass
        else:
            msg_label.config(text=message.split("\n")[0], fg="#ff4444"); key_var.set("")
    key_entry.bind("<Return>", attempt_renew)
    btn_frame = tk.Frame(win, bg="#1a1a2e"); btn_frame.pack(pady=6)
    tk.Button(btn_frame, text="Activate", command=attempt_renew,
              bg="#00d4ff", fg="#000", font=("Segoe UI", 11, "bold"),
              bd=0, padx=20, pady=8, cursor="hand2").pack(side=tk.LEFT, padx=8)
    tk.Button(btn_frame, text="Cancel", command=win.destroy,
              bg="#333355", fg="#fff", font=("Segoe UI", 11),
              bd=0, padx=20, pady=8, cursor="hand2").pack(side=tk.LEFT, padx=8)
    if parent is None: win.mainloop()
    return win

# ═══════════════════════════════════════════════════════════════
#  SESSION TRACKER  — uses hidden path
# ═══════════════════════════════════════════════════════════════
class SessionTracker:
    def __init__(self, session_file=None):
        # Use hidden path by default
        self.session_file    = session_file if session_file else SESSION_FILE
        self.current_session = {
            "start_time": datetime.now().isoformat(),
            "functions":  {}, "status": "in_progress", "user": None
        }

    def get_success_stats(self):
        sessions   = self._load_sessions()
        successful = [s for s in sessions if s.get("status") == "successful"]
        if not successful: return 0, None
        return len(successful), successful[-1].get("end_time")

    def set_user(self, username): self.current_session["user"] = username

    def track_function(self, function_name, success=True, error_msg=None, details=None):
        self.current_session["functions"][function_name] = {
            "success":   success,
            "timestamp": datetime.now().isoformat(),
            "error":     error_msg,
            "details":   details
        }

    def is_session_successful(self):
        if not self.current_session["functions"]: return True
        return all(f["success"] for f in self.current_session["functions"].values())

    def end_session(self):
        self.current_session["end_time"] = datetime.now().isoformat()
        self.current_session["status"]   = "successful" if self.is_session_successful() else "failed"
        start = datetime.fromisoformat(self.current_session["start_time"])
        end   = datetime.fromisoformat(self.current_session["end_time"])
        self.current_session["duration_seconds"] = (end - start).total_seconds()
        self._save_session()
        return self.current_session["status"] == "successful"

    def _save_session(self):
        sessions = self._load_sessions()
        sessions.append(self.current_session)
        if len(sessions) > 1000: sessions = sessions[-1000:]
        try:
            _ensure_hidden_dir()
            _unhide_file(self.session_file)
            with open(self.session_file, 'w') as f:
                json.dump(sessions, f, indent=2)
        except Exception as e:
            print(f"Error saving session: {e}")

    def _load_sessions(self):
        if not os.path.exists(self.session_file): return []
        try:
            _unhide_file(self.session_file)
            with open(self.session_file, 'r') as f: return json.load(f)
        except Exception: return []

    def get_last_session(self):
        sessions = self._load_sessions()
        return sessions[-1] if sessions else None

# ═══════════════════════════════════════════════════════════════
#  LOW STOCK WARNING DIALOG
# ═══════════════════════════════════════════════════════════════
def show_low_stock_warning(parent, low_stock_items):
    if not low_stock_items:
        return

    win = tk.Toplevel(parent)
    win.title("⚠ Low Stock Warning")
    win.resizable(False, False)
    win.configure(bg="#ffffff")
    W, H = 480, min(120 + len(low_stock_items) * 28 + 100, 520)
    win.geometry(f"{W}x{H}")
    win.update_idletasks()
    x = (win.winfo_screenwidth()  - W) // 2
    y = (win.winfo_screenheight() - H) // 2
    win.geometry(f"{W}x{H}+{x}+{y}")
    win.lift(); win.focus_force()
    win.after(50, win.grab_set)

    hdr = tk.Frame(win, bg="#E65100", pady=14)
    hdr.pack(fill="x")
    tk.Label(hdr, text="⚠  Low Stock Alert",
             font=("Segoe UI", 14, "bold"), bg="#E65100", fg="#ffffff").pack()
    tk.Label(hdr, text=f"The following items are below {LOW_STOCK_THRESHOLD} units.",
             font=("Segoe UI", 9), bg="#E65100", fg="#FFE0B2").pack(pady=(2, 0))

    list_frame = tk.Frame(win, bg="#ffffff")
    list_frame.pack(fill="both", expand=True, padx=20, pady=12)
    scrollbar = tk.Scrollbar(list_frame)
    scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    listbox = tk.Listbox(list_frame, font=("Consolas", 11), bg="#FFF8E1",
                         fg="#212121", selectbackground="#FFE0B2",
                         yscrollcommand=scrollbar.set, bd=1, relief="solid",
                         highlightthickness=0)
    listbox.pack(fill="both", expand=True)
    scrollbar.config(command=listbox.yview)

    for name, stock in sorted(low_stock_items, key=lambda x: x[1]):
        status = "OUT OF STOCK" if stock == 0 else f"{stock} left"
        listbox.insert(tk.END, f"  {'⛔' if stock == 0 else '⚠'}  {name:<35}  {status}")

    for i, (name, stock) in enumerate(sorted(low_stock_items, key=lambda x: x[1])):
        if stock == 0:
            listbox.itemconfig(i, bg="#FFCDD2", fg="#B71C1C")
        elif stock <= 5:
            listbox.itemconfig(i, bg="#FFE0B2", fg="#BF360C")

    foot = tk.Frame(win, bg="#F5F5F5")
    foot.pack(fill="x", pady=(0, 0))
    tk.Label(foot, text=f"Total items low on stock: {len(low_stock_items)}",
             font=("Segoe UI", 9), bg="#F5F5F5", fg="#757575").pack(side=tk.LEFT, padx=16, pady=10)
    tk.Button(foot, text="OK", command=win.destroy,
              bg="#1565C0", fg="#ffffff", font=("Segoe UI", 10, "bold"),
              bd=0, padx=30, pady=6, cursor="hand2", relief="flat").pack(side=tk.RIGHT, padx=16, pady=8)

    win.wait_window()


# ═══════════════════════════════════════════════════════════════
#  SPLASH
# ═══════════════════════════════════════════════════════════════
def show_splash():
    # Ensure hidden directory exists and is hidden before anything else
    _ensure_hidden_dir()
    initialize_hidden_storage()

    tracker = SessionTracker()
    splash  = tk.Tk()
    splash.overrideredirect(True)
    sw = splash.winfo_screenwidth()
    sh = splash.winfo_screenheight()
    splash.geometry(f"{sw}x{sh}+0+0")
    splash.configure(bg="#2C3E50")
    frame = tk.Frame(splash, bg="#2C3E50")
    frame.place(relx=0.5, rely=0.5, anchor="center")
    tk.Label(frame, text="Bill Soft", font=("Yu Gothic UI semibold", 180, "bold"),
             fg="#1ABC9C", bg="#2C3E50").pack(pady=10)
    tk.Label(frame, text="Ver 2.0", font=("Yu Gothic UI semibold", 80, "bold"),
             fg="#1ABC9C", bg="#2C3E50").pack(pady=12)
    loading_lbl = tk.Label(frame, text="Loading...", font=("Arial", 24), fg="white", bg="#2C3E50")
    loading_lbl.pack(pady=10)
    style = ttk.Style()
    style.theme_use('clam')
    style.configure("custom.Horizontal.TProgressbar", troughcolor="#34495E",
                    bordercolor="#34495E", background="#1ABC9C", thickness=30)
    progress = ttk.Progressbar(frame, style="custom.Horizontal.TProgressbar",
                               orient='horizontal', length=sw // 2, mode='determinate')
    progress.pack(pady=20)
    pct_lbl = tk.Label(frame, text="0%", font=("Arial", 24), fg="white", bg="#2C3E50")
    pct_lbl.pack()
    for i in range(101):
        progress['value'] = i
        pct_lbl.config(text=f"{i}%")
        r = int(44 + (26 - 44) * i / 100)
        g = int(62 + (188 - 62) * i / 100)
        b = int(80 + (156 - 80) * i / 100)
        color = f"#{r:02x}{g:02x}{b:02x}"
        for w in [splash, frame, loading_lbl, pct_lbl]:
            w.configure(bg=color)
        for w in frame.winfo_children():
            try: w.configure(bg=color)
            except Exception: pass
        splash.update()
        time.sleep(0.02)
    splash.destroy()
    LoginWindow()

# ═══════════════════════════════════════════════════════════════
#  DATABASE MANAGER  — uses hidden DB path
# ═══════════════════════════════════════════════════════════════
class DatabaseManager:
    def __init__(self, db_name=None):
        # Use hidden path by default
        if db_name is None:
            db_name = DB_FILE
        _ensure_hidden_dir()
        _unhide_file(db_name)
        self.conn = sqlite3.connect(db_name)
        self.create_tables()
        self.last_receipt_table()

    def create_tables(self):
        c = self.conn.cursor()
        c.execute("""CREATE TABLE IF NOT EXISTS inventory (
            id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT UNIQUE,
            price REAL, stock INTEGER, barcode TEXT UNIQUE);""")
        c.execute("""CREATE TABLE IF NOT EXISTS sales (
            id INTEGER PRIMARY KEY AUTOINCREMENT, item_name TEXT,
            quantity INTEGER, price REAL, total REAL, date_time TEXT,
            billing_type TEXT DEFAULT 'REGULAR');""")
        self.conn.commit()

    def last_receipt_table(self):
        self.conn.cursor().execute("""CREATE TABLE IF NOT EXISTS last_receipt (
            id INTEGER PRIMARY KEY, cart_data TEXT, total REAL, timestamp TEXT);""")
        self.conn.commit()

    def add_inventory_item(self, name, price, stock, barcode):
        self.conn.cursor().execute(
            "INSERT INTO inventory (name, price, stock, barcode) VALUES (?, ?, ?, ?)",
            (name, price, stock, barcode))
        self.conn.commit()

    def update_inventory_item(self, name, price, stock):
        self.conn.cursor().execute(
            "UPDATE inventory SET price=?, stock=? WHERE name=?", (price, stock, name))
        self.conn.commit()

    def delete_inventory_item(self, name):
        self.conn.cursor().execute("DELETE FROM inventory WHERE name=?", (name,))
        self.conn.commit()

    def fetch_inventory(self):
        c = self.conn.cursor()
        c.execute("SELECT name, price, stock, barcode FROM inventory")
        return c.fetchall()

    def add_sale(self, item_name, quantity, price, billing_type='REGULAR'):
        total = quantity * price
        dt    = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        self.conn.cursor().execute(
            "INSERT INTO sales (item_name, quantity, price, total, date_time, billing_type) "
            "VALUES (?, ?, ?, ?, ?, ?)",
            (item_name, quantity, price, total, dt, billing_type))
        self.conn.commit()
        try:
            append_sale_to_excel(item_name, quantity, price, total, billing_type)
        except Exception as e:
            print(f"[ExcelDB] sales append error: {e}")

    def update_stock(self, item_name, new_stock):
        self.conn.cursor().execute(
            "UPDATE inventory SET stock=? WHERE name=?", (new_stock, item_name))
        self.conn.commit()

    def save_last_receipt(self, cart_data, total):
        c         = self.conn.cursor()
        timestamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        c.execute("DELETE FROM last_receipt")
        c.execute("INSERT INTO last_receipt (id, cart_data, total, timestamp) VALUES (1, ?, ?, ?)",
                  (json.dumps(cart_data), total, timestamp))
        self.conn.commit()

    def get_last_receipt(self):
        c = self.conn.cursor()
        c.execute("SELECT cart_data, total, timestamp FROM last_receipt WHERE id=1")
        row = c.fetchone()
        if row: return json.loads(row[0]), row[1], row[2]
        return None, None, None

    def backup_database(self):
        if not os.path.exists(DB_FILE):
            messagebox.showerror("Error", "Database file not found!"); return
        path = filedialog.asksaveasfilename(
            defaultextension=".db", filetypes=[("Database Backup", "*.db")],
            title="Save Backup As")
        if not path: return
        try:
            _unhide_file(DB_FILE)
            shutil.copy(DB_FILE, path)
            messagebox.showinfo("Backup Successful", f"Backup saved:\n{path}")
        except Exception as e:
            messagebox.showerror("Backup Failed", str(e))

    def restore_database(self, on_success=None):
        path = filedialog.askopenfilename(
            filetypes=[("Database Backup", "*.db")], title="Select Backup File")
        if not path: return

        if not messagebox.askyesno("Confirm Restore",
                                "Restoring will OVERWRITE current data.\n\nContinue?"):
            return

        try:
            # Close existing connection before overwriting
            try:
                self.conn.close()
            except Exception:
                pass

            _ensure_hidden_dir()
            _unhide_file(DB_FILE)
            shutil.copy(path, DB_FILE)
            _set_hidden(DB_FILE)

            # Reopen connection after restore
            _unhide_file(DB_FILE)
            self.conn = sqlite3.connect(DB_FILE)
            self.create_tables()
            self.last_receipt_table()

        except Exception as e:
            messagebox.showerror("Restore Failed", f"Could not restore database:\n{e}")
            # Attempt to reopen connection even if restore failed
            try:
                _unhide_file(DB_FILE)
                self.conn = sqlite3.connect(DB_FILE)
                self.create_tables()
                self.last_receipt_table()
            except Exception:
                pass
            return

        messagebox.showinfo("Restore Successful",
                            "Database restored successfully. Inventory has been reloaded.")
        if on_success:
            on_success()

    
# ═══════════════════════════════════════════════════════════════
#  AUTH DB  — uses hidden DB path
# ═══════════════════════════════════════════════════════════════
class AuthDB:
    def __init__(self, db_name=None):
        if db_name is None:
            db_name = AUTH_DB_FILE
        _ensure_hidden_dir()
        _unhide_file(db_name)
        self.conn = sqlite3.connect(db_name)
        self.conn.cursor().execute("""CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT UNIQUE, password TEXT)""")
        self.conn.commit()

    def hash_password(self, password):
        return hashlib.sha256(password.encode()).hexdigest()

    def signup(self, username, password):
        try:
            self.conn.cursor().execute(
                "INSERT INTO users (username, password) VALUES (?, ?)",
                (username, self.hash_password(password)))
            self.conn.commit(); return True
        except sqlite3.IntegrityError:
            return False

    def login(self, username, password):
        c = self.conn.cursor()
        c.execute("SELECT * FROM users WHERE username=? AND password=?",
                  (username, self.hash_password(password)))
        return c.fetchone()

# ═══════════════════════════════════════════════════════════════
#  MAIN APP
# ═══════════════════════════════════════════════════════════════
class ClothingShopApp:
    def __init__(self, root):
        self.root = root
        self.root.title("BILLSOFT")
        self.root.state("zoomed")
        # Reassert maximized state after the main screen has been created.
        self.root.after_idle(
            lambda: self.root.state("zoomed") if self.root.winfo_exists() else None
        )
        # Keep standard Windows window management for reliable redraws.
        # The login window may already have been maximized by LoginWindow.
        self.db              = DatabaseManager()
        self.session_tracker = SessionTracker()
        self._excel_info_lbl = None

        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        self.root.bind("<Control-Shift-R>", lambda e: show_renewal_dialog(self.root))

        self.inventory = {}
        try:
            for name, price, stock, barcode in self.db.fetch_inventory():
                self.inventory[name] = {"price": price, "stock": stock, "barcode": barcode}
        except Exception as e:
            messagebox.showerror("Database Error", f"Failed to load inventory: {e}")

        try:
            save_inventory_excel(self.inventory)
        except Exception as e:
            print(f"[ExcelDB] startup inventory sync error: {e}")

        self.cart        = []
        self.manual_qty  = tk.IntVar(value=1)
        self.create_navigation()
        self.create_shop_page()
        self.create_inventory_page()
        self.show_frame("shop")
        self.last_report_rows = []
        self.last_report_date = ""

        self.root.after(800, self._check_low_stock_on_startup)

    def _get_low_stock_items(self):
        return [
            (name, data["stock"])
            for name, data in self.inventory.items()
            if data["stock"] < LOW_STOCK_THRESHOLD
        ]

    def _check_low_stock_on_startup(self):
        low = self._get_low_stock_items()
        if low:
            show_low_stock_warning(self.root, low)

    def get_company_name(self) -> str:
        cfg  = self.get_printing_config()
        name = cfg.get("company_name", "").strip()
        return name if name else "COMPANY NAME"

    def format_enhanced_receipt(self, cart, total, receipt_width=42):
        lines        = []
        company_name = self.get_company_name()
        lines.append("=" * receipt_width)
        lines.append(company_name.center(receipt_width))
        lines.append("=" * receipt_width)
        lines.append(datetime.now().strftime("%Y-%m-%d %H:%M:%S").center(receipt_width))
        lines.append("-" * receipt_width)
        lines.append("")
        lines.append(f"{'ITEM':<20} {'QTY':>4} {'PRICE':>7} {'TOTAL':>8}")
        lines.append("-" * receipt_width)
        subtotal = 0
        for entry in cart:
            item_name  = entry['item'][:20]
            qty        = entry['qty']; price = entry['price']
            item_total = qty * price; subtotal += item_total
            lines.append(f"{item_name:<20} {qty:>4} {price:>7.2f} {item_total:>8.2f}")
        lines.append("-" * receipt_width)
        lines.append("")
        lines.append(f"{'SUBTOTAL:':<30} {subtotal:>10.2f}")
        lines.append(f"{'TAX (0%):':<30} {0:>10.2f}")
        lines.append("=" * receipt_width)
        lines.append(f"{'TOTAL:':<30} {total:>9.2f}")
        lines.append("=" * receipt_width)
        lines.append("")
        lines.append("Thank you for shopping with us!".center(receipt_width))
        lines.append("Visit us again soon!".center(receipt_width))
        lines.append("")
        lines.append("-" * receipt_width)
        lines.append("")
        return lines

    def resource_path(self, relative_path):
        try: base_path = sys._MEIPASS
        except Exception: base_path = os.path.abspath(".")
        return os.path.join(base_path, relative_path)

    def _rounded_popup(self, width, height, bg_color="#1e1e1e", radius=12,
                       border_color="#FFD700", border_width=2):
        from PIL import Image, ImageDraw, ImageTk
        popup = tk.Toplevel(self.root)
        popup.overrideredirect(True)
        popup.attributes("-transparentcolor", "#010101")
        popup.configure(bg="#010101")
        image = Image.new("RGB", (width, height), "#010101")
        draw  = ImageDraw.Draw(image)
        draw.rounded_rectangle([0, 0, width-1, height-1], radius=radius, fill=border_color)
        draw.rounded_rectangle(
            [border_width, border_width, width-1-border_width, height-1-border_width],
            radius=radius-border_width, fill=bg_color)
        photo = ImageTk.PhotoImage(image)
        canvas_w = tk.Canvas(popup, width=width, height=height,
                             bg="#010101", highlightthickness=0)
        canvas_w.pack(fill="both", expand=True)
        canvas_w.create_image(0, 0, anchor="nw", image=photo)
        canvas_w.image = photo
        def start_drag(event):
            popup._drag_x = event.x; popup._drag_y = event.y
        def do_drag(event):
            dx = event.x - popup._drag_x; dy = event.y - popup._drag_y
            popup.geometry(f"+{popup.winfo_x()+dx}+{popup.winfo_y()+dy}")
        canvas_w.bind("<ButtonPress-1>", start_drag)
        canvas_w.bind("<B1-Motion>",     do_drag)
        frame = tk.Frame(canvas_w, bg=bg_color)
        canvas_w.create_window(width//2, height//2, window=frame,
                               width=width-40, height=height-40)
        x = (popup.winfo_screenwidth()  - width)  // 2
        y = (popup.winfo_screenheight() - height) // 2
        popup.geometry(f"{width}x{height}+{x}+{y}")
        popup.lift(); popup.focus_force(); popup.grab_set()
        def close_popup():
            popup.destroy(); self.root.focus_force(); self.root.lift()
        popup.protocol("WM_DELETE_WINDOW", close_popup)
        return popup, frame, close_popup

    def create_navigation(self):
        # Modern navy / electric-blue navigation matching the approved demo.
        C = {"nav": "#071a35", "nav2": "#0b2b55", "blue": "#087ce0",
             "blue2": "#0757c8", "cyan": "#20c5ff", "green": "#079b48",
             "red": "#d91e32", "text": "#f4f8ff", "muted": "#b8cbe3"}
        nav_frame = tk.Frame(self.root, bg=C["nav"], height=94,
                             highlightthickness=1, highlightbackground="#123d70")
        nav_frame.pack(side=tk.TOP, fill=tk.X)
        nav_frame.pack_propagate(False)
        brand = tk.Frame(nav_frame, bg=C["nav"])
        brand.pack(side=tk.LEFT, fill=tk.Y, padx=(22, 12))
        tk.Label(brand, text="🛒", font=("Segoe UI Emoji", 31),
                 bg=C["nav"], fg=C["cyan"]).pack(side=tk.LEFT, padx=(0, 12))
        tk.Label(brand, text="BillSoft", font=("Segoe UI", 29, "bold"),
                 bg=C["nav"], fg=C["text"]).pack(side=tk.LEFT)
        tk.Label(brand, text="Ver 2.0", font=("Segoe UI", 12, "bold"),
                 bg=C["nav"], fg="#b9d9ff").pack(side=tk.LEFT, padx=(15, 18), pady=(16, 0))
        tk.Frame(nav_frame, bg="#1765a8", width=2).pack(side=tk.LEFT, fill=tk.Y, pady=18, padx=8)

        btn_frame = tk.Frame(nav_frame, bg=C["nav"])
        btn_frame.pack(side=tk.RIGHT, padx=14, pady=12)
        def nav_button(parent, text, command, bg, width=None):
            btn = tk.Button(parent, text=text, command=command,
                            bg=bg, fg="white", activebackground="#1598f5",
                            activeforeground="white", font=("Segoe UI", 10, "bold"),
                            padx=13, pady=11, relief=tk.FLAT, bd=0,
                            cursor="hand2", width=width)
            btn.pack(side=tk.LEFT, padx=4)
            return btn

        self.Daily_sales = nav_button(btn_frame, "▥  Daily Sales Report",
                                      self.show_sales_report, C["blue"], 16)
        self.shop_btn = nav_button(btn_frame, "🛒  Shopping",
                                   lambda: self.show_frame("shop"), C["green"], 11)
        self.inv_btn = nav_button(btn_frame, "⬡  Inventory",
                                  lambda: self.show_frame("inventory"), C["nav2"], 11)
        self.Helper = nav_button(btn_frame, "?  Help", self.open_help_popup, C["nav2"], 7)

        self.container = tk.Frame(self.root, bg="#06162b")
        self.container.pack(fill=tk.BOTH, expand=True)
        self.frames = {}

        from PIL import Image, ImageTk
        try:
            settings_img = Image.open(self.resource_path("settings.webp")).resize((27, 27))
            self.settings_icon = ImageTk.PhotoImage(settings_img)
            self.settings_text = ""
        except Exception:
            self.settings_icon = None
            self.settings_text = "⚙"
        tk.Button(btn_frame, image=self.settings_icon, compound="left",
                  text=self.settings_text, command=self.select_printer_gui,
                  bg=C["nav2"], fg="white", activebackground=C["blue"],
                  font=("Segoe UI", 12, "bold"), padx=12, pady=9,
                  relief=tk.FLAT, bd=0, cursor="hand2").pack(side=tk.LEFT, padx=4)
        try:
            backup_img = Image.open(self.resource_path("Backup.png")).resize((30, 28))
            self.backup_icon = ImageTk.PhotoImage(backup_img)
            self.backup_text = ""
        except Exception:
            self.backup_icon = None
            self.backup_text = "▣"
        tk.Button(btn_frame, image=self.backup_icon, text=self.backup_text,
                  font=("Segoe UI", 13, "bold"), bg=C["nav2"], fg="white",
                  activebackground=C["blue"], bd=0, padx=12, pady=8,
                  cursor="hand2", command=self.open_backup_popup).pack(side=tk.LEFT, padx=4)
        self.exitbutton = nav_button(btn_frame, "⏻  EXIT", self.on_closing, C["red"], 8)


    def show_frame(self, page_name):
        self.frames[page_name].tkraise()
        if page_name == "shop":
            self.shop_btn.config(bg="#4CAF50"); self.inv_btn.config(bg="#555555")
            self.update_cart_display(); self.item_entry.focus_set()
        else:
            self.shop_btn.config(bg="#555555"); self.inv_btn.config(bg="#4CAF50")
            self.update_inventory_display()

    def open_backup_popup(self):
        popup, frame, close_popup = self._rounded_popup(420, 390, bg_color="#1e1e1e",
                                                         border_color="#4CAF50")
        tk.Label(frame, text="Backup & Restore", font=("Arial", 14, "bold"),
                bg="#1e1e1e", fg="white").pack(pady=(15, 5))
        tk.Frame(frame, bg="#4CAF50", height=1).pack(fill=tk.X, padx=20, pady=(0, 10))
        note_frame = tk.Frame(frame, bg="#2a2a00", bd=0)
        note_frame.pack(fill=tk.X, padx=20, pady=(0, 12))
        tk.Label(note_frame, text="\u26a0  Important", font=("Arial", 10, "bold"),
                 bg="#2a2a00", fg="#FFD700").pack(anchor="w", padx=10, pady=(8, 2))
        tk.Label(note_frame,
                 text="• Always backup before making any changes.\n"
                      "• Restore will overwrite all current data.\n"
                      "• Keep your backup file in a safe location.",
                 font=("Arial", 9), bg="#2a2a00", fg="#cccccc",
                 justify="left").pack(anchor="w", padx=10, pady=(0, 8))
        def backup_w():
            try: self.db.backup_database(); self.session_tracker.track_function("backup_database", success=True)
            except Exception as e: self.session_tracker.track_function("backup_database", success=False, error_msg=str(e))
        def restore_w():
            try:
                self.db.restore_database(on_success=self.reload_inventory_from_db)
                self.session_tracker.track_function("restore_database", success=True)
            except Exception as e:
                self.session_tracker.track_function("restore_database", success=False, error_msg=str(e))
        tk.Button(frame, text="\u2b06  Backup Database", font=("Arial", 11, "bold"),
                  bg="#4CAF50", fg="white", pady=10, command=backup_w).pack(fill=tk.X, padx=20, pady=5)
        tk.Button(frame, text="\u2b07  Restore Database", font=("Arial", 11, "bold"),
                  bg="#F44336", fg="white", pady=10, command=restore_w).pack(fill=tk.X, padx=20, pady=5)
        tk.Frame(frame, bg="#333333", height=1).pack(fill=tk.X, padx=20, pady=(10, 5))
        tk.Button(frame, text="Close", font=("Arial", 11, "bold"),
                  bg="#555555", fg="white", pady=8, command=close_popup).pack(fill=tk.X, padx=20, pady=(0, 10))
        
    def reload_inventory_from_db(self):
        """Reload inventory dict from DB after restore."""
        self.inventory.clear()
        try:
            for name, price, stock, barcode in self.db.fetch_inventory():
                self.inventory[name] = {"price": price, "stock": stock, "barcode": barcode}
            save_inventory_excel(self.inventory)
            self.update_inventory_display()
            self.update_cart_display()
            messagebox.showinfo("Reloaded", "Inventory reloaded from restored database.")
        except Exception as e:
            messagebox.showerror("Reload Error", f"Failed to reload inventory: {e}")

    def open_help_popup(self):
        popup, frame, close_popup = self._rounded_popup(560, 680, bg_color="#1e1e1e",
                                                         border_color="#2196F3")
        title_frame = tk.Frame(frame, bg="#2196F3", height=55)
        title_frame.pack(fill=tk.X); title_frame.pack_propagate(False)
        tk.Label(title_frame, text="\u2753  BillSoft Help",
                 font=("Arial", 15, "bold"), bg="#2196F3", fg="white").pack(pady=12)
        tips_label_frame = tk.Frame(frame, bg="#001a33")
        tips_label_frame.pack(fill=tk.X, padx=15, pady=(10, 0))
        tk.Label(tips_label_frame, text="\u2139  Quick Tips",
                 font=("Arial", 10, "bold"), bg="#001a33", fg="#2196F3").pack(anchor="w", padx=10, pady=(8, 2))
        tips_scroll_frame = tk.Frame(frame, bg="#001a33")
        tips_scroll_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 5))
        tips_scrollbar = tk.Scrollbar(tips_scroll_frame, bg="#001a33")
        tips_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        tips_widget = tk.Text(tips_scroll_frame, wrap=tk.WORD, yscrollcommand=tips_scrollbar.set,
                              font=("Arial", 10), bg="#001a33", fg="#cccccc",
                              relief="flat", cursor="arrow", state=tk.NORMAL,
                              insertbackground="#001a33", height=12)
        tips_widget.pack(fill=tk.BOTH, expand=True, padx=(10, 0), pady=(0, 8))
        tips_scrollbar.config(command=tips_widget.yview)
        tips_text = (
            "BASIC BILLING\n"
            "  \u2022 Stock Billing: Use for items already added to stock\n"
            "  \u2022 Fast Billing: Use ONLY for non-stock/manual items\n\n"
            "BILL CREATION\n"
            "  \u2022 Add items, check quantity, then click BILL\n"
            "  \u2022 Use Remove Selected Item to fix mistakes\n\n"
            "DAILY SALES REPORT\n"
            "  \u2022 Select a date and click Generate Report\n"
            "  \u2022 Save as PDF to keep a printed record\n\n"
            "EXCEL DATABASES (Auto-saved)\n"
            "  \u2022 inventory_data.xlsx \u2014 updates on every stock change\n"
            "  \u2022 sales_report.xlsx  \u2014 one sheet per month, grouped by date\n\n"
            "PRINTER SETTINGS\n"
            "  \u2022 Always select the correct printer before billing\n\n"
            "BACKUP DATABASE\n"
            "  \u2022 Backup regularly to avoid data loss\n\n"
            "BARCODE SCANNING\n"
            "  \u2022 Scan barcode directly in the Enter Item field\n\n"
            "LOW STOCK ALERT\n"
            f"  \u2022 Items below {LOW_STOCK_THRESHOLD} units trigger a warning on login & exit\n"
        )
        tips_widget.insert(tk.END, tips_text)
        tips_widget.config(state=tk.DISABLED)

        # License details are read from the existing BillSoft v5 license file.
        # No dates are hardcoded; missing values are shown as "Not available".
        license_status_text = "Unknown"
        license_status_color = "#FFD700"
        launched_date_text = "Not available"
        expiry_date_text = "Not available"
        try:
            current_license_status = BILLSOFT_LICENSE.check_license_status()
            if current_license_status.get("valid"):
                license_status_text = "Active"
                license_status_color = "#4CAF50"
            elif current_license_status.get("expired"):
                license_status_text = "Expired"
                license_status_color = "#F44336"
            elif "no license" in str(current_license_status.get("message", "")).lower():
                license_status_text = "Not Activated"
                license_status_color = "#FF9800"
            else:
                license_status_text = "Attention Required"
                license_status_color = "#F44336"

            license_record = {}
            if os.path.exists(BILLSOFT_LICENSE.license_file):
                with open(BILLSOFT_LICENSE.license_file, "r", encoding="utf-8") as license_file_handle:
                    license_record = json.load(license_file_handle)

            activated_at = license_record.get("activated_at")
            if activated_at:
                try:
                    launched_date_text = datetime.fromisoformat(activated_at).strftime("%d-%m-%Y")
                except (TypeError, ValueError):
                    launched_date_text = str(activated_at)

            expiry_value = current_license_status.get("expiry") or license_record.get("expiry")
            if expiry_value:
                try:
                    expiry_date_text = datetime.strptime(str(expiry_value), "%Y-%m-%d").strftime("%d-%m-%Y")
                except ValueError:
                    expiry_date_text = str(expiry_value)
        except Exception as license_display_error:
            print("[Help] Could not load license details:", license_display_error)

        license_frame = tk.LabelFrame(
            frame, text="License Details", font=("Arial", 10, "bold"),
            padx=10, pady=5, bg="#001a33", fg="#FFD700",
            highlightthickness=1, highlightbackground="#FFD700"
        )
        license_frame.pack(fill=tk.X, padx=15, pady=(0, 5))

        tk.Label(license_frame, text="✔  License Status :",
                 font=("Arial", 10), bg="#001a33", fg="white").grid(
                     row=0, column=0, sticky="w", padx=(2, 8), pady=2)
        tk.Label(license_frame, text=license_status_text,
                 font=("Arial", 10, "bold"), bg="#001a33",
                 fg=license_status_color).grid(row=0, column=1, sticky="w", pady=2)
        tk.Label(license_frame, text="📅  Launched Date :",
                 font=("Arial", 10), bg="#001a33", fg="white").grid(
                     row=1, column=0, sticky="w", padx=(2, 8), pady=2)
        tk.Label(license_frame, text=launched_date_text,
                 font=("Arial", 10), bg="#001a33", fg="white").grid(
                     row=1, column=1, sticky="w", pady=2)
        tk.Label(license_frame, text="⌛  Expiry Date :",
                 font=("Arial", 10), bg="#001a33", fg="white").grid(
                     row=2, column=0, sticky="w", padx=(2, 8), pady=2)
        tk.Label(license_frame, text=expiry_date_text,
                 font=("Arial", 10), bg="#001a33", fg="white").grid(
                     row=2, column=1, sticky="w", pady=2)

        contact_frame = tk.LabelFrame(frame, text="Developer Contact",
                                      font=("Arial", 10, "bold"), padx=10, pady=6,
                                      bg="#1e1e1e", fg="#FFD700")
        contact_frame.pack(fill=tk.X, padx=15, pady=5)
        tk.Label(contact_frame, text="Developer: krisc_soft  Pvt Ltd",
                 font=("Arial", 10), bg="#1e1e1e", fg="white").pack(anchor="w")
        tk.Label(contact_frame, text="Phone \U0001f4de: (+91)  75 98 70 90 83",
                 font=("Arial", 10), bg="#1e1e1e", fg="white").pack(anchor="w")
        tk.Label(contact_frame, text="Whatsapp \U0001f7e2: (+91)  75 98 70 90 83",
                 font=("Arial", 10), bg="#1e1e1e", fg="white").pack(anchor="w")
        tk.Frame(frame, bg="#333333", height=1).pack(fill=tk.X, padx=15, pady=(8, 5))
        btn_row = tk.Frame(frame, bg="#1e1e1e")
        btn_row.pack(fill=tk.X, padx=15, pady=(0, 10))
        tk.Button(btn_row, text="Close", font=("Arial", 11, "bold"), pady=8,
                  bg="#f44336", fg="white", cursor="hand2",
                  command=close_popup).pack(side=tk.LEFT, expand=True, fill=tk.X)

    def show_sales_report(self):
        self.Daily_sales.config(bg="#4CAF50")
        popup, frame, close_popup = self._rounded_popup(520, 520, bg_color="#1e1e1e",
                                                         border_color="#FF9800")
        tk.Label(frame, text="Select Date:", font=("Arial", 12, "bold"),
                bg="#1e1e1e", fg="#FF9800").pack(pady=10)
        date_var  = tk.StringVar()
        date_entry = DateEntry(frame, textvariable=date_var, date_pattern='yyyy-mm-dd',
                               font=("Arial", 12), width=15)
        date_entry.pack(pady=5)
        btn_frame_top = tk.Frame(frame, bg="#1e1e1e")
        btn_frame_top.pack(pady=5)
        tk.Button(btn_frame_top, text="Generate Report", command=lambda: generate_report(),
                  bg="#4CAF50", fg="white", font=("Arial", 11, "bold"),
                  padx=10, pady=5).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame_top, text="Save as PDF",
                  command=lambda: self.save_sales_report_pdf(self.last_report_date, self.last_report_rows),
                  bg="#FF9800", fg="white", font=("Arial", 11, "bold"),
                  padx=10, pady=5).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame_top, text="Close", command=close_popup,
                  bg="#f44336", fg="white", font=("Arial", 11, "bold"),
                  padx=10, pady=5).pack(side=tk.LEFT, padx=5)
        info_frame = tk.Frame(frame, bg="#0d1117")
        info_frame.pack(fill=tk.X, padx=5, pady=(0, 4))
        report_box = tk.Text(frame, width=62, height=12, bg="#2b2b2b", fg="white",
                             font=("Courier", 9), relief="flat", insertbackground="white")
        report_box.pack(pady=4, fill=tk.BOTH, expand=True)

        def generate_report():
            try:
                date_str = date_var.get().strip()
                if not date_str:
                    messagebox.showwarning("Input Required", "Please select a date!"); return
                cursor = self.db.conn.cursor()
                cursor.execute(
                    "SELECT item_name, quantity, price, total, date_time, billing_type "
                    "FROM sales WHERE date(date_time) = ? ORDER BY date_time",
                    (date_str,))
                rows = cursor.fetchall()
                report_box.delete("1.0", tk.END)
                regular_sales, fast_sales = [], []
                regular_total = fast_total = 0
                for item_name, quantity, price, total, dt, billing_type in rows:
                    if billing_type == 'FAST':
                        fast_sales.append((item_name, quantity, price, total, dt))
                        fast_total += total
                    else:
                        regular_sales.append((item_name, quantity, price, total, dt))
                        regular_total += total
                report_box.insert(tk.END, f"{'='*60}\n  DAILY SALES REPORT - {date_str}\n{'='*60}\n\n")
                if regular_sales:
                    report_box.insert(tk.END, "  REGULAR BILLING (Stock Items)\n\n")
                    for item_name, quantity, price, total, dt in regular_sales:
                        report_box.insert(tk.END,
                            f"  {item_name[:30]:<30} {quantity:>3} x Rs:{price:>6.2f} = Rs:{total:>7.2f}\n")
                    report_box.insert(tk.END, f"\n  Regular Subtotal: Rs:{regular_total:.2f}\n\n")
                if fast_sales:
                    report_box.insert(tk.END, "  FAST BILLING (Manual Entry)\n\n")
                    for item_name, quantity, price, total, dt in fast_sales:
                        report_box.insert(tk.END,
                            f"  {item_name[:30]:<30} {quantity:>3} x Rs:{price:>6.2f} = Rs:{total:>7.2f}\n")
                    report_box.insert(tk.END, f"\n  Fast Billing Subtotal: Rs:{fast_total:.2f}\n\n")
                grand_total = regular_total + fast_total
                report_box.insert(tk.END,
                    f"{'='*60}\n  TOTAL SALES: Rs:{grand_total:.2f}\n{'='*60}\n")
                self.last_report_rows = rows
                self.last_report_date = date_str
                if rows:
                    month_str = date_str[:7]
                    try:
                        cursor2 = self.db.conn.cursor()
                        cursor2.execute(
                            "SELECT item_name, quantity, price, total, date_time, billing_type "
                            "FROM sales WHERE strftime('%Y-%m', date_time) = ? "
                            "ORDER BY date_time",
                            (month_str,))
                        month_rows = cursor2.fetchall()
                        from excel_db3 import rebuild_sales_month_full
                        rebuild_sales_month_full(month_str, month_rows)
                    except Exception as ex:
                        print(f"[ExcelDB] rebuild error: {ex}")
                        traceback.print_exc()
                self.Daily_sales.config(bg="#555555")
            except Exception as e:
                messagebox.showerror("Error", f"Report failed: {e}")

    def save_sales_report_pdf(self, date_str, rows):
        try:
            if not rows:
                messagebox.showinfo("No Data", f"No sales found for {date_str}"); return
            file_path = filedialog.asksaveasfilename(
                defaultextension=".pdf", filetypes=[("PDF files", "*.pdf")],
                title="Save Sales Report As")
            if not file_path: return
            c = canvas.Canvas(file_path, pagesize=letter)
            width, height = letter
            c.setFont("Helvetica-Bold", 16)
            c.drawString(200, height - 50, "Daily Sales Report")
            c.setFont("Helvetica", 12)
            c.drawString(50, height - 80, f"Date: {date_str}")
            c.line(50, height - 90, width - 50, height - 90)
            y = height - 120; total_sum = 0
            for item_name, quantity, price, total, dt, billing_type in rows:
                tag = " [FAST]" if billing_type == "FAST" else ""
                c.drawString(50, y, f"{item_name}{tag}: {quantity} x Rs:{price:.2f} = Rs:{total:.2f}")
                total_sum += total; y -= 20
                if y < 50: c.showPage(); y = height - 50
            c.line(50, y - 10, width - 50, y - 10)
            c.drawString(50, y - 30, f"TOTAL SALES: Rs:{total_sum:.2f}")
            c.save()
            messagebox.showinfo("Success", f"Report saved as {file_path}")
        except Exception as e:
            messagebox.showerror("PDF Error", str(e))

    def create_shop_page(self):
        # Layout and callbacks are retained; only the visual presentation is refreshed.
        palette = {
            "bg": "#06162b", "panel": "#0c2547", "panel_inner": "#081d38",
            "panel_top": "#0b3c78", "cyan": "#20c5ff", "blue": "#087ce0",
            "blue_dark": "#0757c8", "green": "#079b48", "red": "#df2435",
            "gold": "#ffbf00", "white": "#f5f8ff", "muted": "#b9cce5",
            "line": "#147ac7"
        }
        shop_frame = tk.Frame(self.container, bg=palette["bg"])
        shop_frame.grid(row=0, column=0, sticky="nsew")
        self.frames["shop"] = shop_frame
        self.container.rowconfigure(0, weight=1)
        self.container.columnconfigure(0, weight=1)

        content_frame = tk.Frame(shop_frame, bg=palette["bg"])
        content_frame.place(relx=0, rely=0, relwidth=1.0, relheight=0.965)
        footer_frame = tk.Frame(self.root, bg="#0a2040", height=36,
                                highlightthickness=1, highlightbackground="#174b80")
        footer_frame.pack(side="bottom", fill="x")
        footer_frame.pack_propagate(False)

        # Item entry card
        manual_frame = tk.LabelFrame(
            content_frame, text="  🏷  ENTER ITEM  ",
            font=("Segoe UI", 15, "bold"), padx=16, pady=14,
            bg=palette["panel"], fg=palette["cyan"], labelanchor="nw",
            bd=2, relief="ridge", highlightbackground=palette["line"])
        manual_frame.place(relx=0.012, rely=0.035, relwidth=0.47, relheight=0.355)
        tk.Label(manual_frame, text="ENTER ITEM:", fg=palette["white"],
                 bg=palette["panel"], font=("Segoe UI", 15, "bold")).pack(
                     anchor="w", pady=(6, 7))
        self.item_entry = tk.Entry(
            manual_frame, font=("Segoe UI", 16), bg="#071a31", fg=palette["white"],
            insertbackground="white", relief=tk.FLAT, bd=0,
            highlightbackground="#286aa8", highlightcolor=palette["cyan"],
            highlightthickness=2)
        self.item_entry.pack(fill="x", pady=(0, 9), ipady=8)
        self.item_entry.bind("<Return>", self.on_item_entered)
        tk.Button(manual_frame, text="🛒  Add to Cart", command=self.on_item_entered,
                  bg=palette["green"], fg="white", activebackground="#0cbd5a",
                  activeforeground="white", font=("Segoe UI", 13, "bold"),
                  padx=28, pady=8, relief=tk.FLAT, bd=0,
                  cursor="hand2").pack(pady=(7, 0))

        # Fast billing card
        fast_frame = tk.LabelFrame(
            content_frame, text="  ⚡  FAST BILLING  ",
            font=("Segoe UI", 15, "bold"), padx=16, pady=14,
            bg=palette["panel"], fg=palette["cyan"], labelanchor="nw",
            bd=2, relief="ridge", highlightbackground=palette["line"])
        fast_frame.place(relx=0.012, rely=0.435, relwidth=0.47, relheight=0.455)
        fast_inner_frame = tk.Frame(fast_frame, bg=palette["panel"])
        fast_inner_frame.place(relx=0.015, rely=0.035, relwidth=0.97, relheight=0.95)
        tk.Label(fast_inner_frame, text="ENTER ITEM:", fg=palette["white"],
                 bg=palette["panel"], font=("Segoe UI", 15, "bold")).pack(
                     anchor="w", pady=(5, 7))
        self.fast_item_entry = tk.Entry(
            fast_inner_frame, font=("Segoe UI", 16), bg="#071a31", fg=palette["white"],
            insertbackground="white", relief=tk.FLAT, bd=0,
            highlightbackground="#286aa8", highlightcolor=palette["cyan"],
            highlightthickness=2)
        self.fast_item_entry.pack(fill="x", pady=(0, 8), ipady=8)
        self.fast_item_entry.bind("<Return>", self.fast_item_entered)
        warning_frame = tk.Frame(fast_inner_frame, bg=palette["panel"])
        warning_frame.pack(fill="x", pady=(0, 5))
        tk.Label(warning_frame, text="⚠  Manual entry only - No stock tracking",
                 fg="#ffd22e", bg=palette["panel"],
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 5))
        info_button = tk.Label(warning_frame, text="ⓘ", fg="#cfeaff",
                               bg=palette["panel_top"], font=("Segoe UI", 10, "bold"),
                               width=2, cursor="hand2", relief="flat", bd=0)
        info_button.pack(side="left", padx=5)
        tk.Button(fast_inner_frame, text="🛒  Add to Cart", command=self.fast_item_entered,
                  bg=palette["green"], fg="white", activebackground="#0cbd5a",
                  activeforeground="white", font=("Segoe UI", 13, "bold"),
                  padx=26, pady=7, relief=tk.FLAT, bd=0,
                  cursor="hand2").pack(pady=(2, 2))

        # Cart card
        cart_frame = tk.LabelFrame(
            content_frame, text="  🛒  Cart Items  ",
            font=("Segoe UI", 15, "bold"), padx=12, pady=12,
            bg=palette["panel"], fg=palette["cyan"], labelanchor="nw",
            bd=2, relief="ridge", highlightbackground=palette["line"])
        cart_frame.place(relx=0.515, rely=0.035, relwidth=0.473, relheight=0.55)
        list_frame = tk.Frame(cart_frame, bg=palette["panel_inner"],
                              highlightthickness=1, highlightbackground="#276ba7")
        list_frame.pack(fill=tk.BOTH, expand=True)
        self.cart_listbox = tk.Listbox(
            list_frame, font=("Segoe UI", 15), height=5, selectmode=tk.SINGLE,
            bd=0, bg=palette["panel_inner"], fg=palette["white"],
            highlightthickness=0, selectbackground=palette["blue"],
            selectforeground="white", activestyle="none")
        self.cart_listbox.pack(fill=tk.BOTH, expand=True, side=tk.LEFT, padx=5, pady=5)
        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL,
                                  command=self.cart_listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.cart_listbox.configure(yscrollcommand=scrollbar.set)
        tk.Button(cart_frame, text="▣  Remove Selected Item", command=self.remove_from_cart,
                  bg=palette["red"], fg="white", activebackground="#ff3d4f",
                  activeforeground="white", font=("Segoe UI", 11, "bold"),
                  pady=9, cursor="hand2", relief=tk.FLAT, bd=0).pack(
                      fill=tk.X, pady=(7, 0))

        self.total_label = tk.Label(
            content_frame, text="Total: Rs:0.00", font=("Segoe UI", 18, "bold"),
            bg=palette["gold"], fg="#07162b", pady=10,
            relief=tk.FLAT, bd=0)
        self.total_label.place(relx=0.515, rely=0.625, relwidth=0.473, relheight=0.085)
        tk.Button(content_frame, text="▣  REPRINT LAST RECEIPT",
                  command=self.reprint_last_receipt, bg=palette["blue"], fg="white",
                  activebackground="#1599ff", activeforeground="white",
                  font=("Segoe UI", 13, "bold"), cursor="hand2",
                  relief=tk.FLAT, bd=0).place(
                      relx=0.515, rely=0.735, relwidth=0.473, relheight=0.085)
        tk.Button(content_frame, text="▤   BILL", command=self.checkout,
                  bg=palette["blue_dark"], fg="white", activebackground="#167cff",
                  activeforeground="white", font=("Segoe UI", 17, "bold"),
                  cursor="hand2", relief=tk.FLAT, bd=0).place(
                      relx=0.27, rely=0.865, relwidth=0.47, relheight=0.105)

        tracker = SessionTracker()
        success_count, last_success_time = tracker.get_success_stats()
        extra_text = ""
        if last_success_time:
            try:
                dt = datetime.fromisoformat(last_success_time)
                extra_text = (f"  |  Successfully run {success_count} times"
                              f"  |  Last run: {dt.strftime('%Y-%m-%d %H:%M')}")
            except Exception:
                extra_text = f"  |  Successfully run {success_count} times"
        footer_row = tk.Frame(footer_frame, bg="#0a2040")
        footer_row.pack(fill=tk.BOTH, expand=True, padx=12)
        tk.Label(footer_row,
                 text=f"ⓘ  Krisc_soft © 2026 Bill_Soft. All rights reserved.{extra_text}",
                 font=("Segoe UI", 9), fg=palette["muted"], bg="#0a2040",
                 justify="center").pack(expand=True)

        _tip_win = [None]
        def show_tip(event):
            _tip_win[0] = tk.Toplevel(fast_frame)
            _tip_win[0].wm_overrideredirect(True)
            _tip_win[0].wm_geometry(
                f"+{event.widget.winfo_rootx()+20}+{event.widget.winfo_rooty()+20}")
            tk.Label(_tip_win[0],
                     text="FAST BILLING is for MANUAL items only.\n"
                          "• No barcode scanning\n• No stock tracking\n"
                          "• Price & quantity entered manually\n• Stock will NOT be reduced",
                     justify="left", bg="#0b2b55", fg="#eaf5ff",
                     relief="solid", borderwidth=1,
                     font=("Segoe UI", 9)).pack(ipadx=8, ipady=7)
        def hide_tip(event):
            if _tip_win[0]:
                _tip_win[0].destroy()
                _tip_win[0] = None
        info_button.bind("<Enter>", show_tip)
        info_button.bind("<Leave>", hide_tip)


    def create_inventory_page(self):
        inv_frame = tk.Frame(self.container, bg="#06162b")
        inv_frame.grid(row=0, column=0, sticky="nsew")
        self.frames["inventory"] = inv_frame
        tk.Label(inv_frame, text="⬡  INVENTORY MANAGEMENT",
                 font=("Segoe UI", 20, "bold"), bg="#06162b", fg="#20c5ff").place(
            relx=0.5, rely=0.025, anchor="n")
        table_frame = tk.Frame(inv_frame, bg="#0c2547", bd=2, relief="ridge",
                               highlightthickness=1, highlightbackground="#147ac7")
        table_frame.place(relx=0.015, rely=0.105, relwidth=0.97, relheight=0.70)
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("Treeview", font=("Segoe UI", 11), rowheight=34,
                        background="#081d38", fieldbackground="#081d38",
                        foreground="#f5f8ff", bordercolor="#147ac7", relief="flat")
        style.configure("Treeview.Heading", font=("Segoe UI", 11, "bold"),
                        background="#0b3c78", foreground="#ffffff",
                        relief="flat", borderwidth=0)
        style.map("Treeview", background=[("selected", "#087ce0")],
                  foreground=[("selected", "#ffffff")])
        columns = ("Item", "Price", "Stock", "Barcode")
        self.inv_tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=15)
        for col in columns:
            self.inv_tree.heading(col, text=col, anchor="center")
            self.inv_tree.column(col, anchor="w", minwidth=80, stretch=True)
        scrollbar = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.inv_tree.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y, padx=(0, 4))
        self.inv_tree.configure(yscrollcommand=scrollbar.set)
        self.inv_tree.pack(fill=tk.BOTH, expand=True, padx=9, pady=9)
        btn_params = {"font": ("Segoe UI", 11, "bold"), "padx": 22,
                      "pady": 10, "width": 13, "relief": tk.FLAT,
                      "bd": 0, "cursor": "hand2"}
        tk.Button(inv_frame, text="＋  Add Item", command=self.add_inventory_item,
                  bg="#079b48", fg="white", activebackground="#0cbd5a",
                  activeforeground="white", **btn_params).place(
                      relx=0.30, rely=0.85, anchor="n")
        tk.Button(inv_frame, text="✎  Update Item", command=self.update_inventory_item,
                  bg="#087ce0", fg="white", activebackground="#1599ff",
                  activeforeground="white", **btn_params).place(
                      relx=0.50, rely=0.85, anchor="n")
        tk.Button(inv_frame, text="✕  Delete Item", command=self.delete_inventory_item,
                  bg="#df2435", fg="white", activebackground="#ff3d4f",
                  activeforeground="white", **btn_params).place(
                      relx=0.70, rely=0.85, anchor="n")
        self.update_inventory_display()


    @staticmethod
    def _center(win, w, h):
        win.update_idletasks()
        x = (win.winfo_screenwidth()  - w) // 2
        y = (win.winfo_screenheight() - h) // 2
        win.geometry(f"{w}x{h}+{x}+{y}")

    def fast_quantity_price_popup(self, item):
        popup, frame, close_popup = self._rounded_popup(320, 290, bg_color="#1e1e1e",
                                                         border_color="#FF9800")
        tk.Label(frame, text=f"Item: {item}", font=("Arial", 12, "bold"),
                bg="#1e1e1e", fg="white").pack(pady=10)
        qty_var   = tk.IntVar(value=1)
        price_var = tk.DoubleVar(value=self.inventory.get(item, {}).get("price", ""))
        tk.Label(frame, text="Quantity", bg="#1e1e1e", fg="#FF9800",
                font=("Arial", 11, "bold")).pack()
        tk.Entry(frame, textvariable=qty_var, font=("Arial", 12), width=10,
                bg="#2b2b2b", fg="white", insertbackground="white").pack(pady=5)
        tk.Label(frame, text="Price", bg="#1e1e1e", fg="#FF9800",
                font=("Arial", 11, "bold")).pack()
        tk.Entry(frame, textvariable=price_var, font=("Arial", 12), width=10,
                bg="#2b2b2b", fg="white", insertbackground="white").pack(pady=5)
        def confirm():
            try:
                qty = qty_var.get(); price = price_var.get()
                if qty <= 0 or price <= 0:
                    messagebox.showwarning("Invalid", "Quantity & Price must be positive!", parent=popup); return
                for entry in self.cart:
                    if entry["item"] == item and entry["price"] == price:
                        entry["qty"] += qty; break
                else:
                    self.cart.append({"item": item, "qty": qty, "price": price, "billing_type": "FAST"})
                self.update_cart_display()
                self.session_tracker.track_function("fast_billing_add", success=True,
                    details={"item": item, "qty": qty, "price": price})
                close_popup(); self.fast_item_entry.focus_set()
            except Exception as e:
                self.session_tracker.track_function("fast_billing_add", success=False, error_msg=str(e))
                messagebox.showerror("Error", f"Fast billing failed: {e}", parent=popup)
        tk.Button(frame, text="Add to Cart", command=confirm,
                  bg="#2196F3", fg="white", font=("Arial", 14, "bold")).pack(pady=12)
        tk.Button(frame, text="Cancel", command=close_popup,
                  bg="#f44336", fg="white", font=("Arial", 14, "bold")).pack()

    def on_item_entered(self, event=None):
        try:
            value = self.item_entry.get().strip()
            if not value:
                messagebox.showwarning("Input Required", "Please enter an item name or scan a barcode!")
                self.item_entry.focus_set(); return
            for name, data in self.inventory.items():
                if data.get("barcode") == value:
                    self.manual_quantity_popup(name)
                    self.item_entry.delete(0, tk.END); return
            if value in self.inventory:
                self.manual_quantity_popup(value)
                self.item_entry.delete(0, tk.END); return
            messagebox.showerror("Not Found", "Item or barcode not found!")
            self.item_entry.delete(0, tk.END)
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def fast_item_entered(self, event=None):
        try:
            item = self.fast_item_entry.get().strip()
            if not item:
                messagebox.showwarning("Input Required", "Scan or enter item!"); return
            self.fast_quantity_price_popup(item)
            self.fast_item_entry.delete(0, tk.END)
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def manual_quantity_popup(self, item):
        if item not in self.inventory:
            messagebox.showerror("Error", f"'{item}' not found in inventory!"); return
        popup, frame, close_popup = self._rounded_popup(350, 290, bg_color="#1e1e1e",
                                                         border_color="#4CAF50")
        tk.Label(frame, text=f"Quantity and price for '{item}':",
                 font=("Arial", 12, "bold"), bg="#1e1e1e", fg="white").pack(pady=10)
        qty_var   = tk.IntVar(value=1)
        price_var = tk.DoubleVar(value=self.inventory[item]["price"])
        tk.Label(frame, text="Quantity", bg="#1e1e1e", fg="#4CAF50",
                font=("Arial", 11, "bold")).pack()
        tk.Entry(frame, textvariable=qty_var, width=10, font=("Arial", 12),
                bg="#2b2b2b", fg="white", insertbackground="white").pack(pady=5)
        tk.Label(frame, text="Price", bg="#1e1e1e", fg="#4CAF50",
                font=("Arial", 11, "bold")).pack()
        tk.Entry(frame, textvariable=price_var, width=10, font=("Arial", 12),
                bg="#2b2b2b", fg="white", insertbackground="white").pack(pady=5)
        def confirm():
            try:
                qty = qty_var.get(); price = price_var.get()
                if qty <= 0:
                    messagebox.showwarning("Warning", "Quantity must be > 0!", parent=popup); return
                if price < 0:
                    messagebox.showwarning("Warning", "Price cannot be negative!", parent=popup); return
                if self.inventory[item]["stock"] < qty:
                    messagebox.showerror("Stock Error", "Not enough stock!", parent=popup); return
                self.add_manual_item_with_price(item, qty, price)
                close_popup()
            except Exception as e:
                messagebox.showerror("Error", str(e), parent=popup)
        tk.Button(frame, text="Add to Cart", command=confirm,
                  bg="#2196F3", fg="white", font=("Arial", 14, "bold")).pack(pady=10)
        tk.Button(frame, text="Cancel", command=close_popup,
                  bg="#f44336", fg="white", font=("Arial", 14, "bold")).pack()

    def add_manual_item_with_price(self, item, qty, price):
        try:
            for entry in self.cart:
                if entry["item"] == item and entry["price"] == price:
                    entry["qty"] += qty; self.update_cart_display(); return
            self.cart.append({"item": item, "qty": qty, "price": price, "billing_type": "REGULAR"})
            self.update_cart_display()
        except Exception as e:
            messagebox.showerror("Error", f"Failed to add item: {e}")

    def update_cart_display(self):
        self.cart_listbox.delete(0, "end")
        total = 0
        for entry in self.cart:
            subtotal = entry["qty"] * entry["price"]; total += subtotal
            marker   = " \u26a1" if entry.get("billing_type") == "FAST" else ""
            self.cart_listbox.insert("end",
                f"{entry['qty']}x {entry['item']}{marker} - Rs:{subtotal:.2f}")
        self.total_label.config(text=f"Total: Rs:{total:.2f}")

    def remove_from_cart(self):
        try:
            sel = self.cart_listbox.curselection()
            if not sel:
                messagebox.showwarning("Warning", "Select item to remove!"); return
            self.cart.pop(sel[0]); self.update_cart_display()
        except Exception as e:
            messagebox.showerror("Error", f"Failed to remove: {e}")

    def get_printing_config(self):
        if not os.path.exists(CONFIG_FILE):
            return {"method": "Browser", "printer_name": "", "company_name": ""}
        try:
            _unhide_file(CONFIG_FILE)
            with open(CONFIG_FILE, "r") as f:
                cfg = json.load(f)
            if "company_name" not in cfg:
                cfg["company_name"] = ""
            return cfg
        except Exception:
            return {"method": "Browser", "printer_name": "", "company_name": ""}

    def is_printer_online(self, printer_name):
        if not WINDOWS_PRINT_AVAILABLE: return False
        try:
            h = win32print.OpenPrinter(printer_name)
            win32print.ClosePrinter(h); return True
        except Exception: return False

    def select_printer_gui(self):
        popup, frame, close_popup = self._rounded_popup(500, 670, bg_color="#1e1e1e",
                                                         border_color="#2196F3")
        title_frame = tk.Frame(frame, bg="#2196F3", height=60)
        title_frame.pack(fill=tk.X); title_frame.pack_propagate(False)
        tk.Label(title_frame, text="Printer Configuration",
                 font=("Arial", 16, "bold"), bg="#2196F3", fg="white").pack(pady=15)
        content = tk.Frame(frame, bg="#1e1e1e", padx=30, pady=20)
        content.pack(fill=tk.BOTH, expand=True)

        tk.Label(content, text="Company Name:", font=("Arial", 12, "bold"),
                 bg="#1e1e1e", fg="#FFD700").pack(anchor="w", pady=(0, 5))
        company_var = tk.StringVar(value=self.get_printing_config().get("company_name", ""))
        company_entry = tk.Entry(content, textvariable=company_var, font=("Arial", 11), width=35,
                                  bg="#2b2b2b", fg="white", insertbackground="white")
        company_entry.pack(fill=tk.X, pady=(0, 15))
        tk.Label(content, text="This name will appear at the top of all receipts",
                 font=("Arial", 9), bg="#1e1e1e", fg="#888888").pack(anchor="w", pady=(0, 20))
        tk.Frame(content, bg="#333333", height=1).pack(fill=tk.X, pady=(0, 15))

        tk.Label(content, text="Select Printing Method:", font=("Arial", 12, "bold"),
                 bg="#1e1e1e", fg="#FFD700").pack(anchor="w", pady=(0, 5))
        method_var   = tk.StringVar(value=self.get_printing_config().get("method", "Browser"))
        method_frame = tk.Frame(content, bg="#1e1e1e"); method_frame.pack(fill=tk.X, pady=(0, 20))
        for method in ["Browser", "Thermal Printer", "Windows Printer"]:
            tk.Radiobutton(method_frame, text=method, variable=method_var, value=method,
                           font=("Arial", 11), bg="#1e1e1e", fg="white",
                           selectcolor="#2196F3", activebackground="#1e1e1e",
                           activeforeground="white").pack(anchor="w", pady=2)
        tk.Label(content, text="Select Printer:", font=("Arial", 12, "bold"),
                 bg="#1e1e1e", fg="#FFD700").pack(anchor="w", pady=(0, 5))
        printer_var = tk.StringVar(value=self.get_printing_config().get("printer_name", ""))
        if WINDOWS_PRINT_AVAILABLE:
            try: printers = [p[2] for p in win32print.EnumPrinters(2)]
            except Exception: printers = ["No printers found"]
        else:
            printers = ["Install pywin32 for printer support"]
        printer_combo = ttk.Combobox(content, textvariable=printer_var,
                                     values=printers, font=("Arial", 11), width=35)
        printer_combo.pack(fill=tk.X, pady=(0, 20))
        tk.Label(content, text="Thermal Paper Size (mm):", font=("Arial", 12, "bold"),
                 bg="#1e1e1e", fg="#FFD700").pack(anchor="w", pady=(0, 5))
        size_frame = tk.Frame(content, bg="#1e1e1e"); size_frame.pack(fill=tk.X, pady=(0, 20))
        cfg       = self.get_printing_config()
        width_var = tk.IntVar(value=cfg.get("paper_width", 80))
        chars_var = tk.IntVar(value=cfg.get("chars_per_line", 42))
        tk.Label(size_frame, text="Width:", font=("Arial", 10), bg="#1e1e1e",
                 fg="white").grid(row=0, column=0, sticky="w", padx=(0, 10))
        width_spin = tk.Spinbox(size_frame, from_=50, to=120, textvariable=width_var,
                                font=("Arial", 10), width=10)
        width_spin.grid(row=0, column=1, padx=(0, 5))
        tk.Label(size_frame, text="mm", font=("Arial", 10), bg="#1e1e1e",
                 fg="#aaa").grid(row=0, column=2, sticky="w")
        tk.Label(size_frame, text="Chars/Line:", font=("Arial", 10), bg="#1e1e1e",
                 fg="white").grid(row=1, column=0, sticky="w", padx=(0, 10), pady=(10, 0))
        chars_spin = tk.Spinbox(size_frame, from_=32, to=64, textvariable=chars_var,
                                font=("Arial", 10), width=10)
        chars_spin.grid(row=1, column=1, padx=(0, 5), pady=(10, 0))
        tk.Label(size_frame, text="characters", font=("Arial", 10), bg="#1e1e1e",
                 fg="#aaa").grid(row=1, column=2, sticky="w", pady=(10, 0))
        preset_frame = tk.Frame(size_frame, bg="#1e1e1e")
        preset_frame.grid(row=2, column=0, columnspan=3, pady=(10, 0), sticky="w")
        tk.Label(preset_frame, text="Presets:", font=("Arial", 9), bg="#1e1e1e",
                 fg="#aaa").pack(side=tk.LEFT, padx=(0, 5))
        for lbl, w, ch in [("58mm", 58, 32), ("80mm", 80, 42), ("112mm", 112, 56)]:
            tk.Button(preset_frame, text=lbl,
                      command=lambda ww=w, cc=ch: (width_var.set(ww), chars_var.set(cc)),
                      bg="#555", fg="white", font=("Arial", 8),
                      padx=8, pady=2).pack(side=tk.LEFT, padx=2)
        def on_method_change(*_):
            m = method_var.get()
            if m == "Browser":
                printer_combo.config(state="disabled")
                width_spin.config(state="disabled"); chars_spin.config(state="disabled")
            elif m == "Thermal Printer":
                printer_combo.config(state="readonly")
                width_spin.config(state="normal"); chars_spin.config(state="normal")
            else:
                printer_combo.config(state="readonly")
                width_spin.config(state="disabled"); chars_spin.config(state="disabled")
        method_var.trace('w', on_method_change); on_method_change()

        def save_settings():
            method       = method_var.get()
            printer_name = printer_var.get() if method != "Browser" else ""
            company_name = company_var.get().strip()
            if method != "Browser" and not printer_name:
                messagebox.showwarning("Select Printer", "Please select a printer!", parent=popup); return
            pw  = width_var.get(); cpl = chars_var.get()
            if not (50 <= pw <= 120):
                messagebox.showwarning("Invalid", "Paper width must be 50–120mm", parent=popup); return
            if not (32 <= cpl <= 64):
                messagebox.showwarning("Invalid", "Characters per line must be 32–64", parent=popup); return
            if not company_name:
                messagebox.showwarning("Invalid", "Please enter a company name!", parent=popup); return
            c = {"method": method, "printer_name": printer_name,
                 "paper_width": pw, "chars_per_line": cpl,
                 "company_name": company_name}
            try:
                _ensure_hidden_dir()
                _unhide_file(CONFIG_FILE)
                with open(CONFIG_FILE, "w") as f: json.dump(c, f, indent=4)
                messagebox.showinfo("Saved",
                    f"Settings saved successfully!\n\n"
                    f"Company: {company_name}\n"
                    f"Method: {method}\n"
                    f"Printer: {printer_name or 'N/A'}\n"
                    f"Paper: {pw}mm ({cpl} chars/line)", parent=popup)
                close_popup()
            except Exception as e:
                messagebox.showerror("Save Error", str(e), parent=popup)

        btn_row = tk.Frame(frame, bg="#1e1e1e")
        btn_row.pack(fill=tk.X, padx=30, pady=(0, 10))
        tk.Button(btn_row, text="Save & Apply", command=save_settings,
                  bg="#4CAF50", fg="white", font=("Arial", 12, "bold"),
                  padx=20, pady=10, cursor="hand2").pack(side=tk.LEFT, expand=True, fill=tk.X, padx=(0, 5))
        tk.Button(btn_row, text="Cancel", command=close_popup,
                  bg="#f44336", fg="white", font=("Arial", 12, "bold"),
                  padx=20, pady=10, cursor="hand2").pack(side=tk.LEFT, expand=True, fill=tk.X)

    def get_saved_printer(self):
        if not os.path.exists(CONFIG_FILE): return None
        _unhide_file(CONFIG_FILE)
        with open(CONFIG_FILE, "r") as f: return json.load(f).get("printer_name")

    def get_printing_method(self):
        if os.path.exists(CONFIG_FILE):
            _unhide_file(CONFIG_FILE)
            with open(CONFIG_FILE, "r") as f:
                data = json.load(f)
                return data.get("method", "Thermal Printer"), data.get("printer_name")
        return "Thermal Printer", None

    def print_thermal_receipt_enhanced(self, printer_name, cart, total):
        company_name = self.get_company_name()
        try:
            hPrinter = win32print.OpenPrinter(printer_name)
            try:
                win32print.StartDocPrinter(hPrinter, 1, ("Receipt", None, "RAW"))
                win32print.StartPagePrinter(hPrinter)
                win32print.WritePrinter(hPrinter, ESC_INIT)
                win32print.WritePrinter(hPrinter, ESC_ALIGN_CENTER + ESC_BOLD_ON + ESC_DOUBLE_HEIGHT)
                win32print.WritePrinter(hPrinter, company_name.encode("utf-8") + b"\n")
                win32print.WritePrinter(hPrinter, ESC_NORMAL_SIZE + ESC_BOLD_OFF + ESC_ALIGN_CENTER)
                win32print.WritePrinter(hPrinter, b"=" * 42 + b"\n")
                win32print.WritePrinter(hPrinter, datetime.now().strftime("%Y-%m-%d %H:%M:%S").encode() + b"\n")
                win32print.WritePrinter(hPrinter, b"-" * 42 + b"\n\n")
                win32print.WritePrinter(hPrinter, ESC_ALIGN_LEFT + ESC_BOLD_ON)
                win32print.WritePrinter(hPrinter,
                    f"{'ITEM':<20} {'QTY':>4} {'PRICE':>7} {'TOTAL':>8}\n".encode())
                win32print.WritePrinter(hPrinter, ESC_BOLD_OFF)
                win32print.WritePrinter(hPrinter, b"-" * 42 + b"\n")
                for entry in cart:
                    item_name  = entry['item'][:20]; qty = entry['qty']; price = entry['price']
                    item_total = qty * price
                    win32print.WritePrinter(hPrinter,
                        f"{item_name:<20} {qty:>4} {price:>7.2f} {item_total:>8.2f}\n".encode())
                win32print.WritePrinter(hPrinter, b"-" * 42 + b"\n\n")
                win32print.WritePrinter(hPrinter, ESC_ALIGN_LEFT)
                win32print.WritePrinter(hPrinter, f"{'SUBTOTAL:':<30} {total:>10.2f}\n".encode())
                win32print.WritePrinter(hPrinter, b"=" * 42 + b"\n")
                win32print.WritePrinter(hPrinter, ESC_BOLD_ON + ESC_DOUBLE_WIDTH)
                win32print.WritePrinter(hPrinter, f"TOTAL: Rs:{total:>10.2f}\n".encode())
                win32print.WritePrinter(hPrinter, ESC_NORMAL_SIZE + ESC_BOLD_OFF)
                win32print.WritePrinter(hPrinter, b"=" * 42 + b"\n\n")
                win32print.WritePrinter(hPrinter, ESC_ALIGN_CENTER)
                win32print.WritePrinter(hPrinter, b"Thank you for shopping with us!\n")
                win32print.WritePrinter(hPrinter, b"Visit us again soon!\n\n")
                win32print.WritePrinter(hPrinter, ESC_FEED_LINES(3) + ESC_CUT)
                win32print.EndPagePrinter(hPrinter); win32print.EndDocPrinter(hPrinter)
                return True
            finally:
                win32print.ClosePrinter(hPrinter)
        except Exception as e:
            messagebox.showerror("Printing Error", str(e)); return False

    def show_print_preview(self, cart, total):
        popup, frame, close_popup = self._rounded_popup(500, 700, bg_color="#ffffff",
                                                         border_color="#2196F3")
        tk.Label(frame, text="Receipt Preview",
                 font=("Arial", 14, "bold"), bg="#ffffff", fg="#1e1e1e").pack(pady=10)
        text_widget = tk.Text(frame, font=("Courier", 10),
                              bg="#f5f5f5", wrap=tk.NONE, width=50, height=28)
        text_widget.pack(fill=tk.BOTH, expand=True, pady=10)
        sb = tk.Scrollbar(text_widget, command=text_widget.yview)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        text_widget.configure(yscrollcommand=sb.set)
        text_widget.insert("1.0", "\n".join(self.format_enhanced_receipt(cart, total)))
        text_widget.configure(state="disabled")
        btn_frame = tk.Frame(frame, bg="#ffffff"); btn_frame.pack(fill=tk.X, pady=8)
        tk.Button(btn_frame, text="Print",
                  command=lambda: [self.print_receipt(cart, total), close_popup()],
                  bg="#4CAF50", fg="white", font=("Arial", 12, "bold"),
                  padx=20, pady=8).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="Cancel", command=close_popup,
                  bg="#f44336", fg="white", font=("Arial", 12, "bold"),
                  padx=20, pady=8).pack(side=tk.LEFT, padx=5)

    def print_receipt(self, cart, total):
        try:
            if not cart:
                messagebox.showwarning("Empty Cart", "Cart is empty!"); return False
            method, printer_name = self.get_printing_method()
            if method == "Browser":
                import tempfile, webbrowser
                lines = self.format_enhanced_receipt(cart, total)
                html  = (f"<html><head><title>Receipt</title>"
                         f"<style>body{{font-family:'Courier New',monospace;max-width:400px;"
                         f"margin:20px auto;padding:20px;}}pre{{font-size:12px;line-height:1.4;}}"
                         f"@media print{{body{{margin:0;padding:10px;}}}}</style></head>"
                         f"<body><pre>{chr(10).join(lines)}</pre>"
                         f"<script>window.onload=function(){{window.print();}}</script></body></html>")
                tf = tempfile.NamedTemporaryFile(delete=False, suffix=".html", mode="w", encoding="utf-8")
                tf.write(html); tf.close()
                webbrowser.open(f"file://{tf.name}"); return True
            if not printer_name:
                messagebox.showerror("No Printer", "No printer selected."); return False
            if not self.is_printer_online(printer_name):
                messagebox.showerror("Printer Offline", f"Printer '{printer_name}' is offline")
                return False
            if method == "Thermal Printer":
                return self.print_thermal_receipt_enhanced(printer_name, cart, total)
            else:
                hPrinter = win32print.OpenPrinter(printer_name)
                try:
                    win32print.StartDocPrinter(hPrinter, 1, ("Receipt", None, "RAW"))
                    win32print.StartPagePrinter(hPrinter)
                    win32print.WritePrinter(hPrinter,
                        "\n".join(self.format_enhanced_receipt(cart, total)).encode("utf-8"))
                    win32print.EndPagePrinter(hPrinter); win32print.EndDocPrinter(hPrinter)
                finally:
                    win32print.ClosePrinter(hPrinter)
            return True
        except Exception as e:
            messagebox.showerror("Printing Error", str(e)); return False

    def reprint_last_receipt(self):
        try:
            cart_data, total, timestamp = self.db.get_last_receipt()
            if not cart_data:
                messagebox.showinfo("No Receipt", "No previous receipt found to reprint."); return
            if messagebox.askyesno("Reprint Receipt",
                                   f"Reprint receipt from {timestamp}?\nTotal: Rs:{total:.2f}"):
                self.show_print_preview(cart_data, total)
        except Exception as e:
            messagebox.showerror("Error", f"Reprint failed: {e}")

    def checkout(self):
        try:
            if not self.cart:
                messagebox.showwarning("Warning", "Cart is empty!"); return
            total = sum(e["qty"] * e["price"] for e in self.cart)
            for entry in self.cart:
                item         = entry['item']
                qty          = entry['qty']
                billing_type = entry.get('billing_type', 'REGULAR')
                if item in self.inventory and billing_type == 'REGULAR':
                    self.inventory[item]['stock'] -= qty
                    self.db.update_stock(item, self.inventory[item]['stock'])
                self.db.add_sale(item, qty, entry['price'], billing_type)
            try:
                save_inventory_excel(self.inventory)
            except Exception as e:
                print(f"[ExcelDB] inventory sync error in checkout: {e}")
            cart_copy = self.cart.copy()
            self.db.save_last_receipt(cart_copy, total)
            self.show_print_preview(cart_copy, total)
            self.cart.clear(); self.update_cart_display()
            self.session_tracker.track_function("checkout", success=True, details={"total": total})
        except Exception as e:
            self.session_tracker.track_function("checkout", success=False, error_msg=str(e))
            messagebox.showerror("Error", f"Checkout failed: {e}")

    def add_inventory_item(self):
        popup, frame, close_popup = self._rounded_popup(500, 500, bg_color="#1e1e1e",
                                                         border_color="#4CAF50")
        tk.Label(frame, text="Enter Item Details", font=("Arial", 14, "bold"),
                bg="#1e1e1e", fg="white").pack(pady=10)
        item_var    = tk.StringVar(); price_var = tk.DoubleVar(value="")
        stock_var   = tk.IntVar(value=""); barcode_var = tk.StringVar()
        tk.Label(frame, text="Barcode:",   bg="#1e1e1e", fg="#4CAF50", font=("Arial", 12, "bold")).place(x=20, y=70)
        tk.Entry(frame, textvariable=barcode_var, width=30, font=("Arial", 15),
                bg="#1e1e1e", fg="#ffffff", highlightthickness=2, bd=0,
                insertbackground="white").place(x=120, y=70)
        tk.Label(frame, text="Item Name:", bg="#1e1e1e", fg="#4CAF50", font=("Arial", 12, "bold")).place(x=20, y=140)
        tk.Entry(frame, textvariable=item_var, width=30, font=("Arial", 15),
                bg="#1e1e1e", fg="#ffffff", highlightthickness=2,
                insertbackground="white").place(x=120, y=140)
        tk.Label(frame, text="Price:",     bg="#1e1e1e", fg="#4CAF50", font=("Arial", 12, "bold")).place(x=20, y=210)
        tk.Entry(frame, textvariable=price_var, width=30, font=("Arial", 15),
                bg="#1e1e1e", fg="#ffffff", highlightthickness=2,
                insertbackground="white").place(x=120, y=210)
        tk.Label(frame, text="Stock:",     bg="#1e1e1e", fg="#4CAF50", font=("Arial", 12, "bold")).place(x=20, y=280)
        tk.Entry(frame, textvariable=stock_var, width=30, font=("Arial", 15),
                bg="#1e1e1e", fg="#ffffff", highlightthickness=2,
                insertbackground="white").place(x=120, y=280)
        def confirm_add():
            try:
                item    = item_var.get().strip(); price = price_var.get()
                stock   = stock_var.get(); barcode = barcode_var.get().strip() or None
                if not item:
                    messagebox.showwarning("Warning", "Please fill in all fields!", parent=popup); return
                if price <= 0 or stock < 0:
                    messagebox.showwarning("Warning",
                        "Price must be positive and stock non-negative!", parent=popup); return
                if item in self.inventory:
                    messagebox.showerror("Error", "Item already exists! Use Update Item instead.",
                                         parent=popup); return
                self.inventory[item] = {"price": price, "stock": stock, "barcode": barcode}
                self.db.add_inventory_item(item, price, stock, barcode)
                try:
                    save_inventory_excel(self.inventory)
                except Exception as e:
                    print(f"[ExcelDB] inventory sync error: {e}")
                self.update_inventory_display()
                self.session_tracker.track_function("add_inventory_item", success=True,
                    details={"item": item, "price": price, "stock": stock})
                messagebox.showinfo("Success", f"{item} added to inventory!", parent=popup)
                item_var.set(""); price_var.set(""); stock_var.set(""); barcode_var.set("")
            except Exception as e:
                self.session_tracker.track_function("add_inventory_item", success=False, error_msg=str(e))
                messagebox.showerror("Error", f"Failed to add item: {e}", parent=popup)
        tk.Button(frame, text="Add Item", command=confirm_add,
                 bg="#4CAF50", fg="white", font=("Arial", 12, "bold"),
                 width=30, pady=5).place(x=100, y=350)
        tk.Button(frame, text="Cancel", command=close_popup,
                 bg="#f44336", fg="white", font=("Arial", 12, "bold"),
                 width=30, pady=5).place(x=100, y=400)

    def update_inventory_item(self):
        popup, frame, close_popup = self._rounded_popup(550, 500, bg_color="#1e1e1e",
                                                         border_color="#39a9ea")
        tk.Label(frame, text="Search Here:", font=("Arial", 12, "bold"),
                bg="#1e1e1e", fg="#39a9ea").pack(pady=10)
        search_var  = tk.StringVar()
        search_entry = tk.Entry(frame, textvariable=search_var, width=30, font=("Arial", 15),
                               bg="#1e1e1e", fg="#ffffff", highlightthickness=2,
                               insertbackground="white")
        search_entry.pack(pady=5); search_entry.focus_set()
        tk.Label(frame, text="Item Name:", bg="#1e1e1e", fg="#39a9ea",
                font=("Arial", 12, "bold")).place(x=20, y=120)
        name_var = tk.StringVar()
        tk.Entry(frame, textvariable=name_var, width=28, font=("Arial", 15),
                bg="#1e1e1e", fg="#ffffff", highlightthickness=2,
                insertbackground="white").place(x=180, y=120)
        tk.Label(frame, text="Price:", bg="#1e1e1e", fg="#39a9ea",
                font=("Arial", 12, "bold")).place(x=20, y=200)
        price_var = tk.DoubleVar()
        tk.Entry(frame, textvariable=price_var, width=28, font=("Arial", 15),
                bg="#1e1e1e", fg="#ffffff", highlightthickness=2,
                insertbackground="white").place(x=180, y=200)
        tk.Label(frame, text="Stock Change (+/-):", bg="#1e1e1e", fg="#39a9ea",
                font=("Arial", 12, "bold")).place(x=20, y=280)
        PLACEHOLDER = "e.g. +10 or -5"
        stock_var = tk.StringVar()
        stock_entry = tk.Entry(frame, textvariable=stock_var, width=28, font=("Arial", 15),
                bg="#1e1e1e", fg="#aaaaaa", highlightthickness=2,
                insertbackground="white")
        stock_entry.place(x=180, y=280)
        stock_var.set(PLACEHOLDER)
        def on_stock_focus_in(e):
            if stock_var.get() == PLACEHOLDER:
                stock_var.set(""); stock_entry.config(fg="#ffffff")
        def on_stock_focus_out(e):
            if not stock_var.get().strip():
                stock_var.set(PLACEHOLDER); stock_entry.config(fg="#aaaaaa")
        stock_entry.bind("<FocusIn>",  on_stock_focus_in)
        stock_entry.bind("<FocusOut>", on_stock_focus_out)
        current_item = {"name": "", "price": "", "stock": "", "barcode": ""}
        def find_item(value):
            value = value.strip()
            if not value: return None
            if value in self.inventory: return value
            for name, details in self.inventory.items():
                if details.get("barcode") == value: return name
            return None
        def load_item(event=None):
            item = find_item(search_var.get())
            if not item:
                messagebox.showerror("Not Found", f"'{search_var.get()}' not found!", parent=popup)
                name_var.set(""); price_var.set("")
                stock_var.set(PLACEHOLDER); stock_entry.config(fg="#aaaaaa"); return
            current_item.update({"name": item, "price": self.inventory[item]["price"],
                "stock": self.inventory[item]["stock"],
                "barcode": self.inventory[item].get("barcode", "")})
            name_var.set(current_item["name"]); price_var.set(current_item["price"])
            stock_var.set(PLACEHOLDER); stock_entry.config(fg="#aaaaaa")
        def save_changes():
            try:
                item = current_item["name"]
                if not item:
                    messagebox.showerror("Error", "Load an item first!", parent=popup); return
                new_name  = name_var.get().strip(); new_price = price_var.get()
                raw = stock_var.get().strip()
                stock_change = 0 if raw == PLACEHOLDER or raw == "" else int(raw)
                if new_price < 0:
                    messagebox.showwarning("Invalid", "Price cannot be negative!", parent=popup); return
                new_stock = self.inventory[item]["stock"] + stock_change
                self.inventory[item]["price"] = new_price
                self.inventory[item]["stock"] = new_stock
                if new_name != item:
                    self.inventory[new_name] = self.inventory.pop(item)
                    self.inventory[new_name]["barcode"] = current_item["barcode"]
                self.db.update_inventory_item(new_name, new_price, self.inventory[new_name]["stock"])
                try:
                    save_inventory_excel(self.inventory)
                except Exception as e:
                    print(f"[ExcelDB] inventory sync error: {e}")
                self.session_tracker.track_function("update_inventory_item", success=True,
                    details={"item": new_name, "price": new_price, "stock_change": stock_change})
                messagebox.showinfo("Success", f"'{new_name}' updated successfully!", parent=popup)
                search_var.set(""); name_var.set(""); price_var.set("")
                stock_var.set(PLACEHOLDER); stock_entry.config(fg="#aaaaaa")
                self.update_inventory_display()
            except ValueError:
                messagebox.showerror("Invalid Input",
                    "Stock change must be a number like +10 or -5", parent=popup)
            except Exception as e:
                self.session_tracker.track_function("update_inventory_item", success=False, error_msg=str(e))
                messagebox.showerror("Error", f"Update failed: {e}", parent=popup)
        search_entry.bind("<Return>", load_item)
        tk.Button(frame, text="Save Changes", command=save_changes, bg="#2196F3", width=30, pady=5,
                 fg="white", font=("Arial", 12, "bold")).place(x=120, y=350)
        tk.Button(frame, text="Cancel", command=close_popup, bg="#f44336", width=30, pady=5,
                 fg="white", font=("Arial", 12, "bold")).place(x=120, y=400)

    def delete_inventory_item(self):
        popup, frame, close_popup = self._rounded_popup(400, 280, bg_color="#060606",
                                                         border_color="#ff4d4d")
        tk.Label(frame, text="Enter Item Name or Barcode to Delete:",
                 font=("Arial", 12, "bold"), bg="#060606", fg="#ff4d4d").pack(pady=20)
        item_var  = tk.StringVar()
        item_entry = tk.Entry(frame, textvariable=item_var, font=("Arial", 12), width=30,
                             bg="#1e1e1e", fg="white", insertbackground="white")
        item_entry.pack(pady=5); item_entry.focus_set()
        def confirm_delete():
            value = item_var.get().strip()
            if not value:
                messagebox.showerror("Error", "Please enter item name or barcode!", parent=popup); return
            item_to_delete = value if value in self.inventory else next(
                (n for n, d in self.inventory.items() if d.get("barcode") == value), None)
            if not item_to_delete:
                messagebox.showerror("Not Found", f"'{value}' not found!", parent=popup); return
            if messagebox.askyesno("Confirm", f"Delete '{item_to_delete}'?", parent=popup):
                del self.inventory[item_to_delete]
                self.db.delete_inventory_item(item_to_delete)
                try:
                    save_inventory_excel(self.inventory)
                except Exception as e:
                    print(f"[ExcelDB] inventory sync error: {e}")
                self.update_inventory_display()
                messagebox.showinfo("Deleted", f"'{item_to_delete}' deleted!", parent=popup)
                item_var.set(""); item_entry.focus_set()
        tk.Button(frame, text="Delete Item", command=confirm_delete,
                  bg="#d50000", fg="white", font=("Arial", 12, "bold")).pack(pady=20)
        tk.Button(frame, text="Cancel", command=close_popup,
                  bg="#333333", fg="white", font=("Arial", 12, "bold")).pack(pady=5)

    def update_inventory_display(self):
        self.inv_tree.delete(*self.inv_tree.get_children())
        for item, details in self.inventory.items():
            row_id = self.inv_tree.insert("", "end", values=(
                item, details['price'], details['stock'], details.get('barcode', '')))
            if details['stock'] == 0:
                self.inv_tree.item(row_id, tags=("out_of_stock",))
            elif details['stock'] < LOW_STOCK_THRESHOLD:
                self.inv_tree.item(row_id, tags=("low_stock",))
        self.inv_tree.tag_configure("low_stock",    background="#FFF3E0", foreground="#E65100")
        self.inv_tree.tag_configure("out_of_stock", background="#FFEBEE", foreground="#B71C1C")

    def on_closing(self):
        low = self._get_low_stock_items()
        if low:
            show_low_stock_warning(self.root, low)
        try: self.session_tracker.end_session()
        except Exception: pass
        finally: self.root.destroy()




# ═══════════════════════════════════════════════════════════════
#  SHARED V5 LICENSE ACTIVATION — MUST COMPLETE BEFORE LOGIN
# ═══════════════════════════════════════════════════════════════
def show_billsoft_v5_activation(parent):
    """Show activation UI and return True only after shared license validation."""
    
    lm = BILLSOFT_LICENSE
    status = lm.check_license_status()
    if status.get("valid"):
        return True

    # Initialize machine and activation information
    machine_id = status.get("machine_id") or shared_get_machine_id()
    system_code = lm.system_code(machine_id)
    verified = {"ok": False}

    win = tk.Toplevel(parent)
    win.title("BillSoft | Software Activation")
    win.configure(bg="#061a3a")
    win.resizable(False, False)

    # Fit common Windows displays while retaining the full activation workflow.
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()

    width = min(940, sw - 60)
    height = min(700, sh - 100)

    width = max(700, width)
    height = max(560, height)

    x = max(0, (sw - width) // 2)
    y = max(0, (sh - height) // 2)

    win.geometry(f"{width}x{height}+{x}+{y}")
    win.minsize(700, 560)
    win.resizable(True, True)

    # Main shell and header.
    shell = tk.Frame(win, bg="#071d43", highlightthickness=2,
                     highlightbackground="#168cff")
    shell.pack(fill="both", expand=True, padx=5, pady=5)

    header = tk.Frame(shell, bg="#082b63", height=105)
    header.pack(fill="x")
    header.pack_propagate(False)

    logo_row = tk.Frame(header, bg="#082b63")
    logo_row.pack(pady=(7, 2))
    tk.Label(logo_row, text="▤", font=("Segoe UI Symbol", 43, "bold"),
             bg="#082b63", fg="#53cfff").pack(side="left", padx=(0, 12))
    brand = tk.Frame(logo_row, bg="#082b63")
    brand.pack(side="left")
    tk.Label(brand, text="BillSoft", font=("Segoe UI", 30, "bold"),
             bg="#082b63", fg="white").pack(anchor="w")
    tk.Label(brand, text="Billing Software for All Shops",
             font=("Segoe UI", 11), bg="#082b63", fg="#dbeafe").pack(anchor="w")

    tk.Frame(header, bg="#149cff", height=3).pack(fill="x", side="bottom")
    tk.Label(shell, text="🔒  Software Activation Required",
             font=("Segoe UI", 19, "bold"), bg="#071d43",
             fg="#48c8ff").pack(pady=(9, 4))
    tk.Label(shell,
             text="Send your System Code to the developer to receive an activation key.",
             font=("Segoe UI", 11), bg="#071d43", fg="#e5efff").pack(pady=(0, 7))

    content = tk.Frame(shell, bg="#071d43")
    content.pack(fill="both", expand=True, padx=28, pady=(0, 20))

    def section(parent_frame, title, subtitle=None):
        card = tk.Frame(parent_frame, bg="#102f60", highlightthickness=1,
                        highlightbackground="#397fce")
        card.pack(fill="x", pady=(0, 7))
        heading = tk.Frame(card, bg="#102f60")
        heading.pack(fill="x", padx=18, pady=(7, 7))
        tk.Label(heading, text=title, font=("Segoe UI", 11, "bold"),
                 bg="#102f60", fg="#ffffff").pack(side="left")
        if subtitle:
            tk.Label(heading, text=subtitle, font=("Segoe UI", 9),
                     bg="#102f60", fg="#c5ddff").pack(side="left", padx=(10, 0))
        return card

    def make_entry(parent_frame, textvariable=None, readonly=False, show=None):
        entry = tk.Entry(parent_frame, textvariable=textvariable,
                         font=("Consolas", 12), bg="#061832", fg="#f8fbff",
                         insertbackground="white", relief="flat",
                         highlightthickness=1, highlightbackground="#5796e8",
                         highlightcolor="#25c4ff", show=show)
        if readonly:
            entry.configure(state="readonly", readonlybackground="#061832",
                            fg="#ffe45c")
        entry.pack(fill="x", padx=18, ipady=7)
        return entry

    # Step 1 — System code.
    c1 = section(content, "▣  YOUR SYSTEM CODE", "(send this to the developer)")
    system_var = tk.StringVar(value=system_code)
    make_entry(c1, system_var, readonly=True)

    copy_row = tk.Frame(c1, bg="#102f60")
    copy_row.pack(fill="x", padx=18, pady=(9, 7))
    copy_btn = tk.Button(copy_row, text="▣  Copy System Code",
                         command=lambda: copy_system_code(),
                         font=("Segoe UI", 10, "bold"), bg="#075bd7",
                         activebackground="#0878ed", fg="white",
                         activeforeground="white", relief="flat",
                         padx=22, pady=5, cursor="hand2")
    copy_btn.pack()

    def copy_system_code():
        try:
            win.clipboard_clear()
            win.clipboard_append(system_code)
            win.update()
            copy_btn.config(text="✓  System Code Copied")
            win.after(1500, lambda: copy_btn.config(text="▣  Copy System Code"))
        except Exception as exc:
            message_var.set("Could not copy the System Code: " + str(exc))
            message_label.config(fg="#ffb4b4")

    # Step 2 — OTP verification.
    c2 = section(content, "⬟  SECURITY CODE [OTP]",
                 "(4 characters given by the developer)")
    otp_row = tk.Frame(c2, bg="#102f60")
    otp_row.pack(fill="x", padx=18, pady=(0, 10))
    otp_var = tk.StringVar()
    otp_entry = tk.Entry(otp_row, textvariable=otp_var, font=("Consolas", 14, "bold"),
                         justify="center", bg="#061832", fg="white",
                         insertbackground="white", relief="flat",
                         highlightthickness=1, highlightbackground="#5796e8",
                         highlightcolor="#25c4ff")
    otp_entry.pack(side="left", fill="x", expand=True, pady=7, padx=(0, 12))

    # Step 3 — Activation key, unavailable until OTP succeeds.
    c3 = section(content, "▣  ACTIVATION KEY")
    key_var = tk.StringVar()
    key_entry = tk.Entry(c3, textvariable=key_var, font=("Consolas", 11),
                         bg="#061832", fg="white", insertbackground="white",
                         relief="flat", highlightthickness=1,
                         highlightbackground="#5796e8",
                         highlightcolor="#25c4ff", state="disabled")
    key_entry.pack(fill="x", padx=18, pady=(0, 12), ipady=8)

    message_var = tk.StringVar(
        value="Verify the Security Code before entering the activation key.")
    message_label = tk.Label(content, textvariable=message_var,
                             font=("Segoe UI", 9), bg="#071d43",
                             fg="#ffdf75", anchor="w", justify="left",
                             wraplength=width - 110)
    message_label.pack(fill="x", pady=(0, 10))

    def verify_security_code():
        ok, message = lm.verify_otp(otp_var.get(), machine_id)
        message_var.set(message)
        if ok:
            verified["ok"] = True
            key_entry.config(state="normal")
            verify_btn.config(
                state="disabled",
                text="✓  Security Code Verified",
                bg="#16a34a",
                activebackground="#15803d",
                fg="#ffffff",
                disabledforeground="#ffffff",
            )
            message_label.config(fg="#75f0ac")
            key_entry.focus_set()
        else:
            verified["ok"] = False
            key_entry.config(state="disabled")
            key_var.set("")
            message_label.config(fg="#ffaaaa")

    verify_btn = tk.Button(otp_row, text="🔑  Verify Security Code [OTP]",
                           command=verify_security_code,
                           font=("Segoe UI", 10, "bold"), bg="#087bd3",
                           activebackground="#079ee8", fg="white",
                           activeforeground="white", relief="flat",
                           padx=16, pady=10, cursor="hand2")
    verify_btn.pack(side="left")

    def activate():
        if not verified["ok"] or not lm.otp_is_verified():
            message_var.set("Please verify the Security Code first.")
            message_label.config(fg="#ffaaaa")
            return
        key = key_var.get().strip()
        if not key:
            message_var.set("Please paste the activation key.")
            message_label.config(fg="#ffaaaa")
            return
        ok, message = lm.activate_license(machine_id, key)
        if ok:
            check = lm.check_license_status()
            if check.get("valid"):
                message_var.set("Activation successful. You can now sign in.")
                message_label.config(fg="#75f0ac")
                try:
                    lm.startup()
                except Exception:
                    pass
                win.after(900, win.destroy)
                return
            message_var.set("Activation saved, but validation failed: " +
                            check.get("message", "Unknown error"))
        else:
            message_var.set(message)
        message_label.config(fg="#ffaaaa")

    actions = tk.Frame(content, bg="#071d43")
    actions.pack(fill="x", pady=(2, 0))
    tk.Button(actions, text="✓  Activate BillSoft",
              command=activate, font=("Segoe UI", 13, "bold"),
              bg="#12b85b", activebackground="#0e9d4d", fg="white",
              activeforeground="white", relief="flat", padx=30, pady=12,
              cursor="hand2").pack(fill="x", padx=6)

    win.protocol("WM_DELETE_WINDOW", win.destroy)
    parent.wait_window(win)
    return bool(lm.check_license_status().get("valid"))



# ═══════════════════════════════════════════════════════════════
#  LOGIN / SIGNUP
# ═══════════════════════════════════════════════════════════════
class LoginWindow:
    def __init__(self):
        self.db              = AuthDB()
        self.session_tracker = SessionTracker()
        self.root = tk.Tk()
        self.root.title("BILLSOFT Login")
        self.root.configure(bg="#0a0a15")
        self.root.state('zoomed')
        self.root.withdraw()
        # New shared licensing is checked before the login screen is displayed.
        try:
            license_status = BILLSOFT_LICENSE.check_license_status()
            if not license_status.get("valid"):
                if not show_billsoft_v5_activation(self.root):
                    try:
                        self.root.destroy()
                    except tk.TclError:
                        pass
                    return
            else:
                BILLSOFT_LICENSE.startup()
        except Exception as e:
            import traceback
            traceback.print_exc()

            try:
                messagebox.showerror(
                    "BillSoft License Error",
                        "Could not verify the BillSoft license.\n\n" + str(e),
                        parent=self.root
                )
            except Exception:
                print("License error:", repr(e))

            try:
                self.root.destroy()
            except tk.TclError:
                pass

            return

        # Show the maximized login window with normal Windows decorations.
        # Applying overrideredirect(True) to a zoomed Tk root can leave a blank
        # or partially repainted window on some Windows systems.
        self.root.deiconify()
        # Reapply maximize AFTER deiconify. On some Windows PCs, Tkinter can
        # restore a withdrawn root as a small normal window even if it was
        # maximized before withdraw(). Apply it again after the window is shown.
        self.root.state("zoomed")
        self.root.update_idletasks()
        self.root.after(
            150,
            lambda: self.root.state("zoomed") if self.root.winfo_exists() else None
        )
        self.marquee_label = tk.Label(self.root, text="Bill_Soft_Ver2.0",
                                      font=("HP Simplified", 68, "bold"),
                                      fg="#00d4ff", bg="#0a0a15")
        self.marquee_label.place(relx=0.5, rely=0.08, anchor="center")
        self.container = tk.Frame(self.root, bg="#1a1a2e", bd=0)
        self.container.place(relx=0.5, rely=0.55, anchor="center", width=450, height=540)
        self.show_login()
        self.root.mainloop()

    def clear(self):
        for w in self.container.winfo_children(): w.destroy()

    def _build_auth_form(self, title, subtitle, btn_text, btn_cmd, btn_color, link_text, link_cmd):
        self.clear()
        tk.Label(self.container, text=title, font=("Segoe UI", 24, "bold"),
                 bg="#1a1a2e", fg="#00d4ff").pack(pady=(40, 10))
        tk.Label(self.container, text=subtitle, font=("Segoe UI", 11),
                 bg="#1a1a2e", fg="#888").pack(pady=(0, 30))
        for field_label, show in [("Username", ""), ("Password", "\u25cf")]:
            tk.Label(self.container, text=field_label, font=("Segoe UI", 10),
                     bg="#1a1a2e", fg="#fff", anchor="w").pack(fill="x", padx=50, pady=(10, 5))
            entry = tk.Entry(self.container, font=("Segoe UI", 13),
                             bg="#16213e", fg="white", insertbackground="#00d4ff",
                             bd=0, show=show if show else "", relief=tk.FLAT)
            entry.pack(ipady=12, fill="x", padx=50, pady=5)
            if field_label == "Username": self.username = entry
            else: self.password = entry
        tk.Button(self.container, text=btn_text, command=btn_cmd,
                  bg=btn_color, fg="#000" if btn_color == "#00d4ff" else "#fff",
                  font=("Segoe UI", 13, "bold"), bd=0, cursor="hand2",
                  relief=tk.FLAT).pack(fill="x", padx=50, pady=(30, 10), ipady=12)
        tk.Button(self.container, text=link_text, command=link_cmd,
                  bg="#1a1a2e", fg="#00d4ff", font=("Segoe UI", 11),
                  bd=0, cursor="hand2", relief=tk.FLAT).pack(pady=10)
        tk.Button(self.container, text="Exit", command=self.root.destroy,
                  bg="#1a1a2e", fg="#00d4ff", font=("Segoe UI", 18, "bold"),
                  bd=0, cursor="hand2", relief=tk.FLAT).pack()

    def show_login(self):
        self._build_auth_form("LOGIN", "Welcome back! Please login to continue",
                              "LOGIN", self.login, "#00d4ff",
                              "Create new account", self.show_signup)

    def show_signup(self):
        self._build_auth_form("CREATE ACCOUNT", "Sign up to get started",
                              "SIGN UP", self.signup, "#4CAF50",
                              "Back to login", self.show_login)

    def signup(self):
        try:
            user = self.username.get().strip(); pwd = self.password.get().strip()
            if not user or not pwd:
                messagebox.showerror("Error", "All fields required"); return
            if self.db.signup(user, pwd):
                messagebox.showinfo("Success", "Account created!"); self.show_login()
            else:
                messagebox.showerror("Error", "Username already exists")
        except Exception as e:
            messagebox.showerror("Error", f"Signup failed: {e}")

    def login(self):
        try:
            user = self.username.get().strip()
            pwd = self.password.get().strip()
            if not user or not pwd:
                messagebox.showwarning("Input Required", "Please enter username and password.")
                return
            if not self.db.login(user, pwd):
                messagebox.showerror("Error", "Invalid username or password")
                return

            self.session_tracker.set_user(user)
            self.container.destroy()
            self.marquee_label.destroy()
            app = ClothingShopApp(self.root)
            app.session_tracker = self.session_tracker
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("Login Error", f"An error occurred during login:\\n\\n{e}")

    def _show_blocked_dialog(self):
        lm         = LicenseManager()
        secret_key = lm.get_secret_key()
        W, H = 500, 480
        dlg = tk.Toplevel(self.root)
        dlg.title("License File Removed"); dlg.resizable(False, False); dlg.configure(bg="#1a1a2e")
        sw = dlg.winfo_screenwidth(); sh = dlg.winfo_screenheight()
        dlg.geometry(f"{W}x{H}+{(sw-W)//2}+{(sh-H)//2}")
        dlg.lift(); dlg.focus_force(); dlg.after(50, dlg.grab_set)
        tk.Label(dlg, text="\U0001f6ab  License File Tampered",
                 font=("Segoe UI", 18, "bold"), bg="#1a1a2e", fg="#ff4444").pack(pady=(22, 4))
        tk.Label(dlg,
                 text="The license file has been deleted or modified.\n"
                      "Access is blocked.\n\n"
                      "Enter a valid Renewal Key below to restore access,\n"
                      "or contact the developer with your Secret Key.",
                 font=("Segoe UI", 10), bg="#1a1a2e", fg="#cccccc",
                 justify="center").pack(pady=(0, 10))
        sk_frame = tk.Frame(dlg, bg="#1a1a2e"); sk_frame.pack(pady=(0, 4), padx=30, fill="x")
        tk.Label(sk_frame, text="Your Secret Key:", font=("Segoe UI", 10, "bold"),
                 bg="#1a1a2e", fg="#ffcc00").pack(anchor="w", pady=(0, 4))
        sk_row = tk.Frame(sk_frame, bg="#1a1a2e"); sk_row.pack(fill="x")
        sk_var = tk.StringVar(value=secret_key)
        tk.Entry(sk_row, textvariable=sk_var, font=("Courier", 10, "bold"),
                 bg="#0d1117", fg="#00ff99", bd=0, justify="left",
                 state="readonly", readonlybackground="#0d1117").pack(
            side=tk.LEFT, ipady=8, fill="x", expand=True, padx=(0, 6))
        def copy_sk():
            dlg.clipboard_clear(); dlg.clipboard_append(secret_key)
            copy_btn.config(text="\u2713 Copied")
            dlg.after(1500, lambda: copy_btn.config(text="Copy"))
        copy_btn = tk.Button(sk_row, text="Copy", command=copy_sk,
                             bg="#333355", fg="#fff", font=("Segoe UI", 9),
                             bd=0, padx=10, pady=4, cursor="hand2")
        copy_btn.pack(side=tk.LEFT)
        tk.Frame(dlg, bg="#2a2a4a", height=1).pack(fill="x", padx=30, pady=(12, 10))
        tk.Label(dlg, text="Enter Renewal Key to restore access:",
                 font=("Segoe UI", 10, "bold"), bg="#1a1a2e", fg="#aaaaaa").pack(pady=(0, 6))
        key_var   = tk.StringVar()
        key_entry = tk.Entry(dlg, textvariable=key_var, font=("Courier", 11),
                             width=44, bg="#16213e", fg="#00ff99",
                             insertbackground="#00ff99", bd=0, justify="center")
        key_entry.pack(ipady=10, padx=20, fill="x"); key_entry.focus_set()
        msg_label = tk.Label(dlg, text="", font=("Segoe UI", 10),
                             bg="#1a1a2e", fg="#ff4444", wraplength=440)
        msg_label.pack(pady=(6, 0))
        def attempt_renew(event=None):
            key = key_var.get().strip()
            if not key:
                msg_label.config(text="Please enter your renewal key.", fg="#ff8800"); return
            success, message = lm.renew_license(key)
            if success:
                try: messagebox.showinfo("\u2705 Access Restored",
                        f"{message}\n\nThe app will close now. Please Restart to continue.", parent=dlg)
                except Exception: pass
                try: dlg.destroy()
                except Exception: pass
            else:
                msg_label.config(text="\u274c  " + message.split("\n")[0], fg="#ff4444")
                key_var.set(""); key_entry.focus_set()
        key_entry.bind("<Return>", attempt_renew)
        btn_frame = tk.Frame(dlg, bg="#1a1a2e"); btn_frame.pack(pady=12)
        tk.Button(btn_frame, text="Restore Access", command=attempt_renew,
                  bg="#00d4ff", fg="#000", font=("Segoe UI", 12, "bold"),
                  bd=0, padx=22, pady=10, cursor="hand2").pack(side=tk.LEFT, padx=8)
        tk.Button(btn_frame, text="Close", command=dlg.destroy,
                  bg="#333355", fg="#fff", font=("Segoe UI", 11),
                  bd=0, padx=22, pady=10, cursor="hand2").pack(side=tk.LEFT, padx=8)

    def _show_expired_dialog(self):
        lm         = LicenseManager()
        secret_key = lm.get_secret_key()
        expiry     = lm.get_expiry_date()
        W, H = 500, 460
        dlg = tk.Toplevel(self.root)
        dlg.title("License Expired"); dlg.resizable(False, False); dlg.configure(bg="#1a1a2e")
        sw = dlg.winfo_screenwidth(); sh = dlg.winfo_screenheight()
        dlg.geometry(f"{W}x{H}+{(sw-W)//2}+{(sh-H)//2}")
        dlg.lift(); dlg.focus_force(); dlg.after(50, dlg.grab_set)
        tk.Label(dlg, text="\U0001f512  License Expired",
                 font=("Segoe UI", 18, "bold"), bg="#1a1a2e", fg="#ff4444").pack(pady=(22, 4))
        tk.Label(dlg,
                 text="Your license has expired.\n"
                      "Send your Secret Key to the developer to get a Renewal Key\n"
                      " Phone \U0001f4de: (+91)  75 98 70 90 83\n"
                      " Whatsapp \U0001f7e2: (+91)  75 98 70 90 83",
                 font=("Segoe UI", 10), bg="#1a1a2e", fg="#cccccc",
                 justify="center").pack(pady=(0, 12))
        sk_frame = tk.Frame(dlg, bg="#1a1a2e"); sk_frame.pack(pady=(0, 4), padx=30, fill="x")
        tk.Label(sk_frame, text="Your Secret Key:", font=("Segoe UI", 10, "bold"),
                 bg="#1a1a2e", fg="#ffcc00").pack(anchor="w", pady=(0, 4))
        sk_row = tk.Frame(sk_frame, bg="#1a1a2e"); sk_row.pack(fill="x")
        sk_var = tk.StringVar(value=secret_key)
        tk.Entry(sk_row, textvariable=sk_var, font=("Courier", 10, "bold"),
                 bg="#0d1117", fg="#00ff99", bd=0, justify="left",
                 state="readonly", readonlybackground="#0d1117").pack(
            side=tk.LEFT, ipady=8, fill="x", expand=True, padx=(0, 6))
        def copy_sk():
            dlg.clipboard_clear(); dlg.clipboard_append(secret_key)
            copy_btn.config(text="\u2713 Copied"); dlg.after(1500, lambda: copy_btn.config(text="Copy"))
        copy_btn = tk.Button(sk_row, text="Copy", command=copy_sk,
                             bg="#333355", fg="#fff", font=("Segoe UI", 9),
                             bd=0, padx=10, pady=4, cursor="hand2")
        copy_btn.pack(side=tk.LEFT)
        tk.Label(dlg, text=f"Expired on: {expiry}",
                 font=("Segoe UI", 9), bg="#1a1a2e", fg="#888888").pack(pady=(4, 0))
        tk.Frame(dlg, bg="#2a2a4a", height=1).pack(fill="x", padx=30, pady=(14, 10))
        tk.Label(dlg, text="Already have a Renewal Key? Enter it below:",
                 font=("Segoe UI", 10, "bold"), bg="#1a1a2e", fg="#aaaaaa").pack(pady=(0, 6))
        key_var   = tk.StringVar()
        key_entry = tk.Entry(dlg, textvariable=key_var, font=("Courier", 11),
                             width=44, bg="#16213e", fg="#00ff99",
                             insertbackground="#00ff99", bd=0, justify="center")
        key_entry.pack(ipady=10, padx=20, fill="x"); key_entry.focus_set()
        msg_label = tk.Label(dlg, text="", font=("Segoe UI", 10),
                             bg="#1a1a2e", fg="#ff4444", wraplength=440)
        msg_label.pack(pady=(6, 0))
        def attempt_renew(event=None):
            key = key_var.get().strip()
            if not key:
                msg_label.config(text="Please enter your renewal key.", fg="#ff8800"); return
            success, message = lm.renew_license(key)
            if success:
                try: messagebox.showinfo("\u2705 License Renewed",
                        f"{message}\n\nThe app will close now. Please Restart to continue.", parent=dlg)
                except Exception: pass
                try: dlg.destroy()
                except Exception: pass
            else:
                msg_label.config(text="\u274c  " + message.split("\n")[0], fg="#ff4444")
                key_var.set(""); key_entry.focus_set()
        key_entry.bind("<Return>", attempt_renew)
        btn_frame = tk.Frame(dlg, bg="#1a1a2e"); btn_frame.pack(pady=12)
        tk.Button(btn_frame, text="Activate License", command=attempt_renew,
                  bg="#00d4ff", fg="#000", font=("Segoe UI", 12, "bold"),
                  bd=0, padx=22, pady=10, cursor="hand2").pack(side=tk.LEFT, padx=8)
        tk.Button(btn_frame, text="Close", command=dlg.destroy,
                  bg="#333355", fg="#fff", font=("Segoe UI", 11),
                  bd=0, padx=22, pady=10, cursor="hand2").pack(side=tk.LEFT, padx=8)


def _on_app_exit(root):
    """Hide all data files when the app closes."""
    try:
        for fname in os.listdir(_APP_HIDDEN_DIR):
            fpath = os.path.join(_APP_HIDDEN_DIR, fname)
            if os.path.isfile(fpath):
                _set_hidden(fpath)
        _set_hidden(_APP_HIDDEN_DIR)
    except Exception:
        pass
    root.destroy()

if __name__ == "__main__":
    show_splash()