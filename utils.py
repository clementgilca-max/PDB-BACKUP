import sys
import os
import json
import subprocess
import importlib
import time
import hashlib
import logging
from functools import wraps
from contextlib import contextmanager
from typing import Any, Dict, List, Tuple, Optional
from pathlib import Path
from tkinter import ttk

# Environnement Windows / COM (optionnel)
IS_WINDOWS = sys.platform.startswith('win')
win32_client = None
pythoncom = None
if IS_WINDOWS:
    try:
        import win32com.client as win32_client  # type: ignore
        import pythoncom as pythoncom  # type: ignore
    except Exception:
        win32_client = None
        pythoncom = None

LOGGER_NAME = "PDB_ANALYZER"

# Emplacements de config/log (dans le dossier de travail)
WORK_DIR = Path(os.getcwd())
SETTINGS_PATH = WORK_DIR / "pdb_settings.json"
LOG_FILE = WORK_DIR / "pdb_analyzer.log"

# Couleurs fibres (HEX sans #) et statut (HEX sans #)
FIBER_COLORS: Dict[int, str] = {
    1: "FF6464", 2: "6464FF", 3: "64FF46", 4: "FFFF64",
    5: "FF64FF", 6: "FFFFFF", 7: "FFC864", 8: "C8C8C8",
    9: "C89664", 10: "646464", 11: "64FFFF", 12: "FF96FF",
    13: "FF6464", 14: "6464FF", 15: "64FF46", 16: "FFFF64",
    17: "FF64FF", 18: "FFFFFF", 19: "FFC864", 20: "C8C8C8",
    21: "C89664", 22: "646464", 23: "64FFFF", 24: "FF96FF",
    25: "FF6464", 26: "6464FF", 27: "64FF46", 28: "FFFF64",
    29: "FF64FF", 30: "FFFFFF", 31: "FFC864", 32: "C8C8C8",
    33: "C89664", 34: "646464", 35: "64FFFF", 36: "FF96FF",
    37: "FF6464", 38: "6464FF", 39: "64FF46", 40: "FFFF64",
    41: "FF64FF", 42: "FFFFFF", 43: "FFC864", 44: "C8C8C8",
    45: "C89664", 46: "646464", 47: "64FFFF", 48: "FF96FF"
}
STATUS_COLORS: Dict[str, str] = {
    "STOCKEE": "ADD8E6",    # Bleu clair
    "EN PASSAGE": "90EE90", # Vert clair
    "EPISSUREE": "FFB6C1"   # Rose clair
}

DEFAULT_SETTINGS = {
    "last_dir": "",
    "history": []  # [{ "folder": "...", "date": "...", "files": N, "anomalies": M }]
}

def setup_logging(debug: bool = False) -> None:
    logger = logging.getLogger(LOGGER_NAME)
    logger.setLevel(logging.DEBUG if debug else logging.INFO)

    # Eviter doublons de handlers
    if logger.handlers:
        for h in list(logger.handlers):
            logger.removeHandler(h)

    # Console
    ch = logging.StreamHandler(stream=sys.stdout)
    ch.setLevel(logging.DEBUG if debug else logging.INFO)
    ch.setFormatter(logging.Formatter("%(message)s"))
    logger.addHandler(ch)

    # Fichier
    fh = logging.FileHandler(LOG_FILE, encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(name)s: %(message)s"))
    logger.addHandler(fh)

    logger.info(f"Logs -> {LOG_FILE}")

logger = logging.getLogger(LOGGER_NAME)

def check_and_install_dependencies() -> None:
    required = {
        'openpyxl': 'openpyxl',
        'pandas': 'pandas',
        'tksheet': 'tksheet',
    }
    optional = {}
    if IS_WINDOWS:
        optional['pywin32'] = 'win32com'
    optional['ttkthemes'] = 'ttkthemes'
    optional['reportlab'] = 'reportlab'
    optional['pyxlsb'] = 'pyxlsb'

    missing_required = [pkg for pkg, mod in required.items() if not importlib.util.find_spec(mod)]
    if missing_required:
        logger.info(f"Installation des paquets nécessaires: {', '.join(missing_required)} ...")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", *missing_required])
            logger.info("Installation des paquets nécessaires terminée.")
        except subprocess.CalledProcessError:
            sys.exit("Installation des dépendances nécessaires échouée. Arrêt du programme.")

    missing_optional = [pkg for pkg, mod in optional.items() if not importlib.util.find_spec(mod)]
    if missing_optional:
        logger.info(f"Paquets optionnels manquants: {', '.join(missing_optional)}. Tentative d'installation...")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", *missing_optional])
            logger.info("Installation des paquets optionnels terminée (si disponible).")
        except subprocess.CalledProcessError:
            logger.warning("Certains paquets optionnels n'ont pas pu être installés.")

class SettingsManager:
    def __init__(self, path: Path = SETTINGS_PATH):
        self.path = path
        self._data: Dict[str, Any] = self._load()

    def _load(self) -> Dict[str, Any]:
        if self.path.exists():
            try:
                return {**DEFAULT_SETTINGS, **json.loads(self.path.read_text(encoding="utf-8"))}
            except Exception as e:
                logger.warning(f"Settings corrompus, reset ({e})")
        return DEFAULT_SETTINGS.copy()

    def save(self) -> None:
        try:
            self.path.write_text(json.dumps(self._data, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception as e:
            logger.error(f"Erreur sauvegarde settings: {e}")

    @property
    def last_dir(self) -> str:
        return self._data.get("last_dir", "")

    @last_dir.setter
    def last_dir(self, v: str) -> None:
        self._data["last_dir"] = v
        self.save()

    def add_history(self, folder: str, files: int, anomalies: int, date: Optional[str] = None) -> None:
        from datetime import datetime
        entry = {
            "folder": folder,
            "date": date or datetime.now().strftime("%Y-%m-%d %H:%M"),
            "files": files,
            "anomalies": anomalies,
        }
        hist = self._data.get("history", [])
        hist.insert(0, entry)
        self._data["history"] = hist[:20]
        self.save()

# Utilitaires divers
def get_excel_column_name(n: int) -> str:
    name = ''
    while n >= 0:
        n, remainder = divmod(n, 26)
        name = chr(65 + remainder) + name
        n = n - 1
    return name

def trouver_valeur_adjacente(row, start_col_index: int) -> Tuple[Optional[str], int]:
    for i in range(start_col_index + 1, len(row)):
        valeur = row.iloc[i]
        if valeur is not None and str(valeur) != 'nan':
            return valeur, i
    return None, -1

def renommer_doublons_entree_sortie(colonnes: List[str]) -> List[str]:
    from collections import Counter
    counts = Counter(col for col in colonnes if col)
    doublons = {name for name, count in counts.items() if count > 1}
    new_columns, processed_counts = [], Counter()
    for col in colonnes:
        if col in doublons:
            processed_counts[col] += 1
            if processed_counts[col] == 1:
                new_columns.append(f"{col} Entrée")
            elif processed_counts[col] == 2:
                new_columns.append(f"{col} Sortie")
            else:
                new_columns.append(f"{col}_{processed_counts[col]}")
        else:
            new_columns.append(col)
    return new_columns

def generate_color_from_string(text: str) -> str:
    hash_object = hashlib.md5(text.encode())
    hex_color = hash_object.hexdigest()
    return hex_color[:6].upper()

# COM helpers
@contextmanager
def com_initialized():
    token = None
    if pythoncom is not None:
        try:
            pythoncom.CoInitialize()
            token = True
        except Exception:
            token = None
    try:
        yield
    finally:
        if pythoncom is not None and token:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

def retry(exceptions, tries=3, delay=0.4, backoff=1.8):
    def decorator(func):
        @wraps(func)
        def wrapper(*args, **kwargs):
            t = tries
            d = delay
            last = None
            while t > 0:
                try:
                    return func(*args, **kwargs)
                except exceptions as e:
                    last = e
                    time.sleep(d)
                    d *= backoff
                    t -= 1
            if last:
                raise last
        return wrapper
    return decorator

# UI helpers
def sort_treeview(tree: ttk.Treeview, col: str, reverse: bool = False) -> None:
    try:
        items = [(tree.set(k, col), k) for k in tree.get_children("")]
        def cast(x):
            try:
                return float(str(x).replace(",", "."))
            except Exception:
                return str(x).lower()
        items.sort(key=lambda t: cast(t[0]), reverse=reverse)
        for idx, (_, k) in enumerate(items):
            tree.move(k, "", idx)
        tree.heading(col, command=lambda: sort_treeview(tree, col, not reverse))
    except Exception as e:
        logging.getLogger(LOGGER_NAME).error(f"Tri '{col}' échoué: {e}")