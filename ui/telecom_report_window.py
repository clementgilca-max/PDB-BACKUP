import sys
import os
from typing import List, Sequence
from tkinter import Toplevel, Frame, Label, Scrollbar, ttk, StringVar, filedialog, messagebox
from utils import sort_treeview

from export_utils import export_rows_to_csv, export_rows_to_xlsx, export_rows_to_pdf, safe_export

class TelecomReportWindow:
    def __init__(self, root, report_rows: List[Sequence], title_suffix: str, folder_path: str):
        self.root = root
        self.all_rows = report_rows
        self.filtered_rows = list(report_rows)
        self.folder_path = folder_path
        self.cols = ["Fichier", "Ligne", "Cassette", "Position (Col B)", "Statut SRO/TDI"]

        self.top = Toplevel(root)
        self.top.title(f"Rapport Complet Routes Telecom - {title_suffix}")
        try:
            if sys.platform.startswith('win'):
                self.top.state('zoomed')
            else:
                self.top.attributes('-zoomed', True)
        except Exception:
            sw, sh = self.top.winfo_screenwidth(), self.top.winfo_screenheight()
            self.top.geometry(f"{int(sw*0.9)}x{int(sh*0.85)}")
        self.top.minsize(1100, 650)

        # Thème clair
        style = ttk.Style(self.top)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("Treeview", font=("Segoe UI", 10))
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))

        # Toolbar
        tb = Frame(self.top)
        tb.pack(fill="x", padx=8, pady=6)

        ttk.Button(tb, text="Exporter CSV", command=self.on_export_csv).pack(side="left")
        ttk.Button(tb, text="Exporter Excel", command=self.on_export_xlsx).pack(side="left", padx=(6,0))
        ttk.Button(tb, text="Exporter PDF", command=self.on_export_pdf).pack(side="left", padx=(6,0))
        ttk.Button(tb, text="Ouvrir dossier", command=self.on_open_folder).pack(side="left", padx=(12,0))

        ttk.Label(tb, text="Rechercher:").pack(side="left", padx=(16,4))
        self.var_search = StringVar()
        ent = ttk.Entry(tb, textvariable=self.var_search, width=28)
        ent.pack(side="left")
        self.var_search.trace_add("write", lambda *a: self.apply_filters())

        ttk.Label(tb, text="Statut:").pack(side="left", padx=(16,4))
        self.var_status = StringVar(value="Tous")
        cb = ttk.Combobox(tb, textvariable=self.var_status, state="readonly", width=16, values=["Tous", "SRO", "TDI", "NON TROUVÉ"])
        cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", lambda e: self.apply_filters())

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
            self.tree.column(c, anchor="w", width=180 if c in ("Fichier", "Statut SRO/TDI") else 140)

        # Tags
        self.tree.tag_configure("pair", background="#F9F9F9")
        self.tree.tag_configure("impair", background="#FFFFFF")
        self.tree.tag_configure("sro", background="#C8E6C9")
        self.tree.tag_configure("tdi", background="#BBDEFB")
        self.tree.tag_configure("nontrouve", background="#FFCDD2")

        # Status bar
        sb = Frame(self.top)
        sb.pack(fill="x")
        self.status_var = StringVar(value="")
        ttk.Label(sb, textvariable=self.status_var, anchor="w").pack(fill="x", padx=8, pady=4)

        # Populate
        self.populate(self.filtered_rows)
        self.update_status_bar()

        # Focus search
        ent.focus_set()

    def populate(self, rows: List[Sequence]):
        for it in self.tree.get_children(""):
            self.tree.delete(it)
        for i, r in enumerate(rows):
            display_row = [
                str(r[0]).replace("BoiteDeProtection_", ""),
                r[2], r[3], r[4], r[5]
            ]
            tags = ["pair" if i % 2 == 0 else "impair"]
            statut = str(r[5]).upper()
            if "SRO" in statut:
                tags.append("sro")
            elif "TDI" in statut:
                tags.append("tdi")
            elif "NON TROUVÉ" in statut or "NON TROUVE" in statut:
                tags.append("nontrouve")
            self.tree.insert("", "end", values=display_row, tags=tuple(tags))

    def apply_filters(self):
        txt = self.var_search.get().strip().lower()
        stat = self.var_status.get()
        rows = []
        for r in self.all_rows:
            statut = str(r[5]).upper()
            if stat != "Tous":
                if stat == "NON TROUVÉ" and ("NON TROUVÉ" not in statut and "NON TROUVE" not in statut):
                    continue
                if stat in ("SRO", "TDI") and (stat not in statut):
                    continue
            if txt:
                if not any(txt in str(v).lower() for v in [r[0], r[2], r[3], r[4], r[5]]):
                    continue
            rows.append(r)
        self.filtered_rows = rows
        self.populate(rows)
        self.update_status_bar()

    def update_status_bar(self):
        sro = sum(1 for r in self.filtered_rows if "SRO" in str(r[5]).upper())
        tdi = sum(1 for r in self.filtered_rows if "TDI" in str(r[5]).upper())
        nt = sum(1 for r in self.filtered_rows if ("NON TROUVÉ" in str(r[5]).upper() or "NON TROUVE" in str(r[5]).upper()))
        self.status_var.set(f"Lignes: {len(self.filtered_rows)} | SRO: {sro} | TDI: {tdi} | NON TROUVÉ: {nt}")

    def on_open_folder(self):
        folder = self.folder_path
        try:
            if os.name == "nt":
                os.startfile(folder)  # type: ignore
            elif os.name == "posix":
                os.system(f'xdg-open "{folder}"')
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
        safe_export(export_rows_to_pdf, self.filtered_rows, self.cols, path, title="Rapport Routes Telecom")