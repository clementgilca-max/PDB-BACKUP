import sys
from tkinter import Toplevel, Frame, Label, Scrollbar, ttk

def show_tubes_control_window(root, results, title_suffix: str, folder_path: str):
    """
    Fenêtre simple pour afficher les résultats du contrôle des tubes.
    Adaptez le rendu selon votre structure 'results'.
    """
    top = Toplevel(root)
    top.title(f"Contrôle des Tubes - {title_suffix}")
    try:
        if sys.platform.startswith("win"):
            top.state("zoomed")
        else:
            top.attributes("-zoomed", True)
    except Exception:
        top.geometry("1100x700")
    top.minsize(900, 600)

    tb = Frame(top); tb.pack(fill="x", padx=8, pady=6)
    Label(tb, text=f"Dossier: {folder_path}").pack(side="left")

    frame = Frame(top); frame.pack(fill="both", expand=True, padx=10, pady=8)
    sy = Scrollbar(frame); sy.pack(side="right", fill="y")
    sx = Scrollbar(frame, orient="horizontal"); sx.pack(side="bottom", fill="x")

    # Normalisation simple pour affichage
    columns = []
    rows = []
    if isinstance(results, dict):
        # Si results = {nom_fichier: [lignes dict], ...}
        # on affiche un tableau concaténé avec colonne 'Fichier'
        all_cols = set()
        flat_rows = []
        for fname, lst in results.items():
            if isinstance(lst, (list, tuple)):
                for item in lst:
                    if isinstance(item, dict):
                        all_cols.update(item.keys())
                        flat = dict(item)
                        flat["_Fichier"] = fname
                        flat_rows.append(flat)
                    else:
                        flat_rows.append({"_Fichier": fname, "Valeur": str(item)})
                        all_cols.update({"Valeur"})
            else:
                flat_rows.append({"_Fichier": fname, "Valeur": str(lst)})
                all_cols.update({"Valeur"})
        columns = ["_Fichier"] + [c for c in all_cols if c != "_Fichier"] or ["_Fichier", "Valeur"]
        rows = flat_rows
    elif isinstance(results, (list, tuple)) and results and isinstance(results[0], dict):
        # liste de dicts
        cols_set = set()
        for r in results:
            cols_set.update(r.keys())
        columns = list(cols_set) or ["Info"]
        rows = results
    else:
        # liste brute ou autre
        columns = ["Valeur"]
        rows = [{"Valeur": str(x)} for x in (results or [])]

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