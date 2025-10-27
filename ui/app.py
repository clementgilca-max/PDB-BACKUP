from typing import Optional
from tkinter import Tk
from utils import SettingsManager, check_and_install_dependencies

# Ré-export pour compatibilité éventuelle
from .core import ExcelAnalyzerApp  # noqa: F401

def run_app(settings: Optional[SettingsManager] = None):
    check_and_install_dependencies()
    try:
        from ttkthemes import ThemedTk  # type: ignore
        root = ThemedTk(theme="arc")
    except Exception:
        root = Tk()
    app = ExcelAnalyzerApp(root, settings or SettingsManager())
    root.mainloop()