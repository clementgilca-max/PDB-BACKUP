
import importlib.util
import subprocess
import sys
from tkinter import messagebox

def ensure_module(pip_name: str, module_name: str | None = None, prompt: bool = True) -> bool:
    """
    Vérifie si un module Python est disponible. Si absent, propose de l'installer via pip.
    - pip_name: nom du paquet pip (ex: 'networkx')
    - module_name: nom du module importable (ex: 'networkx'); défaut = pip_name
    - prompt: demande de confirmation via messagebox
    Retourne True si le module est disponible après vérification/installation, False sinon.
    """
    name = module_name or pip_name
    if importlib.util.find_spec(name) is not None:
        return True

    if prompt:
        ok = messagebox.askyesno(
            "Dépendance manquante",
            f"Le module '{pip_name}' est requis pour cette fonctionnalité.\n\nVoulez-vous l'installer maintenant ?"
        )
        if not ok:
            return False

    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", pip_name])
    except Exception as e:
        messagebox.showerror("Installation échouée", f"Impossible d'installer {pip_name}:\n{e}")
        return False

    # Re-vérifier après installation
    return importlib.util.find_spec(name) is not None