import sys
import os
from tkinter import Toplevel, Frame, Scrollbar, ttk
from utils import sort_treeview

def show_tubes_control_window(root, results, title_suffix, folder_path):
    if not results:
        from tkinter import messagebox
        messagebox.showinfo("Information", "Aucune donnée à afficher pour le contrôle des tubes.")
        return
    top = Toplevel(root)
    top.title(f"Résultats du Contrôle des Tubes - {title_suffix}")
    try:
        if sys.platform.startswith('win'):
            top.state('zoomed')
        else:
            top.attributes('-zoomed', True)
    except Exception:
        sw, sh = top.winfo_screenwidth(), top.winfo_screenheight()
        top.geometry(f"{int(sw*0.9)}x{int(sh*0.85)}")
    top.minsize(1100, 650)

    frame = Frame(top)
    frame.pack(fill="both", expand=True, padx=10, pady=10)
    sy = Scrollbar(frame)
    sy.pack(side="right", fill="y")
    sx = Scrollbar(frame, orient="horizontal")
    sx.pack(side="bottom", fill="x")
    cols = ["Nom du Fichier", "Position", "Câble", "Capacité", "Fibre Max", "Contrôle Tubes"]
    tree = ttk.Treeview(frame, columns=cols, show="headings", yscrollcommand=sy.set, xscrollcommand=sx.set)
    tree.pack(fill="both", expand=True)
    for c in cols:
        tree.heading(c, text=c, command=lambda col=c: sort_treeview(tree, col, False))
        tree.column(c, anchor="w", width=180 if c in ("Nom du Fichier", "Contrôle Tubes") else 120)
    sy.config(command=tree.yview)
    sx.config(command=tree.xview)

    for r in results:
        display_row = [r[0].replace("BoiteDeProtection_", ""), r[1], r[2], r[3], r[4], r[5]]
        tree.insert("", "end", values=display_row)