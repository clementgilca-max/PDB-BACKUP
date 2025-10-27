from typing import Optional, Tuple
from pathlib import Path
import pandas as pd
import logging

logger = logging.getLogger("PDB_ANALYZER")

def _detect_engine(path: str) -> Tuple[Optional[str], dict]:
    p = Path(path)
    if p.suffix.lower() == ".xlsb":
        try:
            import pyxlsb  # noqa
            return "pyxlsb", {"dtype": str}
        except Exception:
            logger.warning("pyxlsb introuvable: lecture .xlsb via engine par défaut")
    return None, {"dtype": str}

def read_excel_headers(path: str) -> pd.Index:
    engine, opts = _detect_engine(path)
    return pd.read_excel(path, nrows=0, engine=engine, **opts).columns