"""
Package UI: expose run_app() pour lancer l'application.
"""

import tkinter as tk
from typing import Optional

# Importe la fenêtre principale
from .core import ExcelAnalyzerApp

# Charge les paramètres utilisateur
try:
    from utils import SettingsManager
except Exception:
    # Fallback minimal si SettingsManager n'est pas disponible
    class SettingsManager:  # type: ignore
        def __init__(self):
            self.last_dir = None
        def add_history(self, **kwargs):
            pass

def run_app(settings: Optional[SettingsManager] = None) -> None:
    """
    Point d'entrée de l'application UI.

    Paramètres:
    - settings (optionnel): instance de SettingsManager à réutiliser.
      Si None, une nouvelle instance est créée.

    Effet:
    - Crée la fenêtre Tk
    - Instancie ExcelAnalyzerApp avec les settings fournis
    - Lance la boucle principale Tkinter
    """
    root = tk.Tk()
    if settings is None:
        try:
            settings = SettingsManager()
        except Exception:
            settings = SettingsManager()  # fallback
    app = ExcelAnalyzerApp(root, settings)  # noqa: F841
    root.mainloop()

__all__ = ["run_app", "ExcelAnalyzerApp"]