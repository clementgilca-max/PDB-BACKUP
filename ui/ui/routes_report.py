import os
import sys
from typing import List, Sequence, Optional
from tkinter import Toplevel, Frame, Scrollbar, ttk, StringVar, Label, filedialog, messagebox
from utils import sort_treeview
from export_utils import export_rows_to_csv, export_rows_to_xlsx, export_rows_to_pdf, safe_export
from .routes_graph import RoutesGraphWindow  # IMPORTANT: import de la fenêtre graphique

class RoutesCompletesWindow:
    def __init__(self, root, df_routes, title_suffix: str, folder_path: str, df_combined=None):
        self.root = root
        self.folder_path = folder_path
        self.title_suffix = title_suffix
        self.df_combined = df_combined  # DataFrame combiné pour le graphe

        if "Info" in df_routes.columns and len(df_routes.columns) == 1:
            messagebox.showinfo("Routes Optiques", df_routes["Info"].iloc[0])
            return

        self.cols = df_routes.columns.tolist()
        self.rows = [list(r) for _, r in df_routes.iterrows()]
        self.filtered_rows = list(self.rows)

        self.top = Toplevel(root)
        self.top.title(f"Routes Optiques Complètes - {title_suffix}")
        try:
            if sys.platform.startswith('win'):
                self.top.state('zoomed')
            else:
                self.top.attributes('-zoomed', True)
        except Exception:
            sw, sh = self.top.winfo_screenwidth(), self.top.winfo_screenheight()
            self.top.geometry(f"{int(sw*0.9)}x{int(sh*0.85)}")
        self.top.minsize(1100, 650)

        # Toolbar
        tb = Frame(self.top)
        tb.pack(fill="x", padx=8, pady=6)

        ttk.Button(tb, text="Exporter CSV", command=self.on_export_csv).pack(side="left")
        ttk.Button(tb, text="Exporter Excel", command=self.on_export_xlsx).pack(side="left", padx=(6,0))
        ttk.Button(tb, text="Exporter PDF", command=self.on_export_pdf).pack(side="left", padx=(6,0))
        ttk.Button(tb, text="Ouvrir dossier", command=self.on_open_folder).pack(side="left", padx=(12,0))
        # BOUTON À AFFICHER
        ttk.Button(tb, text="Voir trajet (graphique)", command=self.on_show_graph).pack(side="left", padx=(12,0))

        Label(tb, text="Rechercher:").pack(side="left", padx=(16,4))
        self.var_search = StringVar()
        ent = ttk.Entry(tb, textvariable=self.var_search, width=32)
        ent.pack(side="left")
        self.var_search.trace_add("write", lambda *a: self.apply_filters())

        # Table
        frame = Frame(self.top)
        frame.pack(fill="both", expand=True, padx=10, pady=8)
        sy = Scrollbar(frame)
        sy.pack(side="right", fill="y")
        sx = Scrollbar(frame, orient="horizontal")
        sx.pack(side="bottom", fill="x")

        self.tree = ttk.Treeview(frame, columns=self.cols, show="headings", yscrollcommand=sy.set, xscrollcommand=sx.set)
        self.tree.pack(fill="both", expand=True)
        sy.config(command=self.tree.yview)
        sx.config(command=self.tree.xview)

        for c in self.cols:
            self.tree.heading(c, text=c, command=lambda col=c: sort_treeview(self.tree, col, False))
            self.tree.column(c, anchor="w", width=240 if c == "Route complète" else 160)

        self.tree.tag_configure("pair", background="#F9F9F9")
        self.tree.tag_configure("impair", background="#FFFFFF")

        sb = Frame(self.top)
        sb.pack(fill="x")
        self.status_var = StringVar(value="")
        Label(sb, textvariable=self.status_var, anchor="w").pack(fill="x", padx=8, pady=4)

        self.populate(self.filtered_rows)
        self.update_status_bar()
        ent.focus_set()

    def populate(self, rows: List[Sequence]):
        for it in self.tree.get_children(""):
            self.tree.delete(it)
        for i, r in enumerate(rows):
            tags = ("pair",) if i % 2 == 0 else ("impair",)
            self.tree.insert("", "end", values=r, tags=tags)

    def apply_filters(self):
        txt = self.var_search.get().strip().lower()
        if not txt:
            self.filtered_rows = list(self.rows)
        else:
            def match(row: Sequence) -> bool:
                return any(txt in str(cell).lower() for cell in row)
            self.filtered_rows = [row for row in self.rows if match(row)]
        self.populate(self.filtered_rows)
        self.update_status_bar()

    def update_status_bar(self):
        self.status_var.set(f"Lignes: {len(self.filtered_rows)}")

    def on_open_folder(self):
        folder = self.folder_path
        try:
            if os.name == "nt":
                os.startfile(folder)  # type: ignore
            elif os.name == "posix":
                os.system(f'xdg-open \"{folder}\"')
            else:
                messagebox.showinfo("Dossier", folder)
        except Exception:
            messagebox.showinfo("Dossier", folder)

    def on_export_csv(self):
        if not self.filtered_rows:
            return
        path = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")], title="Exporter CSV")
        if not path:
            return
        safe_export(export_rows_to_csv, self.filtered_rows, self.cols, path)

    def on_export_xlsx(self):
        if not self.filtered_rows:
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")], title="Exporter Excel")
        if not path:
            return
        safe_export(export_rows_to_xlsx, self.filtered_rows, self.cols, path)

    def on_export_pdf(self):
        if not self.filtered_rows:
            return
        path = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF", "*.pdf")], title="Exporter PDF")
        if not path:
            return
        safe_export(export_rows_to_pdf, self.filtered_rows, self.cols, path, title="Routes Optiques Complètes")

    def on_show_graph(self):
        # Ouvre la fenêtre graphique et préremplit Source/Cible à partir de la ligne sélectionnée
        try:
            import networkx  # noqa: F401
        except Exception:
            messagebox.showinfo("Routes Optiques (graphique)", "Le module 'networkx' est requis (pip install networkx).")
            return
        if self.df_combined is None or getattr(self.df_combined, "empty", True):
            messagebox.showinfo("Routes Optiques (graphique)", "Aucune donnée combinée disponible (lancez d'abord l'analyse).")
            return

        sel = self.tree.selection()
        item_id = sel[0] if sel else (self.tree.get_children("")[0] if self.tree.get_children("") else None)
        pre_src = pre_dst = None
        if item_id:
            values = self.tree.item(item_id, "values")
            if "Route complète" in self.cols:
                idx = self.cols.index("Route complète")
                route_str = str(values[idx])
                parts = [p.strip() for p in route_str.split(" - ") if p.strip()]
                if len(parts) >= 2:
                    pre_src, pre_dst = parts[0], parts[-1]

        RoutesGraphWindow(self.root, self.df_combined, self.title_suffix, pre_src=pre_src, pre_dst=pre_dst)