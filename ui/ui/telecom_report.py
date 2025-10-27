import sys
from tkinter import Toplevel, Frame, Label, Scrollbar, ttk, StringVar

class TelecomReportWindow:
    """
    Fenêtre simple pour afficher un 'rapport routes telecom'.
    Remplacez par votre UI complète si vous avez un design spécifique.
    """
    def __init__(self, root, results, title_suffix: str, folder_path: str):
        self.root = root
        self.results = results
        self.title_suffix = title_suffix
        self.folder_path = folder_path

        self.top = Toplevel(root)
        self.top.title(f"Rapport Routes Telecom - {title_suffix}")
        try:
            if sys.platform.startswith("win"):
                self.top.state("zoomed")
            else:
                self.top.attributes("-zoomed", True)
        except Exception:
            self.top.geometry("1100x700")
        self.top.minsize(900, 600)

        # Toolbar minimale
        tb = Frame(self.top)
        tb.pack(fill="x", padx=8, pady=6)
        Label(tb, text=f"Dossier: {folder_path}").pack(side="left")

        # Tableau
        frame = Frame(self.top)
        frame.pack(fill="both", expand=True, padx=10, pady=8)
        sy = Scrollbar(frame); sy.pack(side="right", fill="y")
        sx = Scrollbar(frame, orient="horizontal"); sx.pack(side="bottom", fill="x")

        # Normalisez 'results' en liste de dictionnaires si nécessaire
        rows = []
        if isinstance(results, dict):
            # dict -> lignes clé/valeur
            for k, v in results.items():
                rows.append({"Clé": str(k), "Valeur": str(v)})
            columns = ["Clé", "Valeur"]
        elif isinstance(results, (list, tuple)) and results and isinstance(results[0], dict):
            # liste de dicts
            # colonnes = union des clés
            cols_set = set()
            for r in results:
                cols_set.update(r.keys())
            columns = list(cols_set) or ["Info"]
            for r in results:
                rows.append({c: r.get(c, "") for c in columns})
        else:
            # liste brute ou autre -> affichage générique
            columns = ["Valeur"]
            for r in (results or []):
                rows.append({"Valeur": str(r)})

        tree = ttk.Treeview(frame, columns=columns, show="headings",
                            yscrollcommand=sy.set, xscrollcommand=sx.set)
        tree.pack(fill="both", expand=True)
        sy.config(command=tree.yview)
        sx.config(command=tree.xview)

        for c in columns:
            tree.heading(c, text=c)
            tree.column(c, width=220, anchor="w")
        for r in rows:
            tree.insert("", "end", values=[str(r.get(c, "")) for c in columns])