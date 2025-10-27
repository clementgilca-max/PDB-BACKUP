import os
import sys
import threading
from typing import Dict, Optional
import pandas as pd
import openpyxl
import tkinter as tk
from tkinter import (
    Tk,
    filedialog,
    Frame,
    Label,
    ttk,
    Scrollbar,
    messagebox,
    font as tkFont,
    BooleanVar,
    StringVar,
)

from utils import (
    LOGGER_NAME,
    get_excel_column_name,
    trouver_valeur_adjacente,
    renommer_doublons_entree_sortie,
    generate_color_from_string,
    FIBER_COLORS,
    STATUS_COLORS,
    sort_treeview,
    SettingsManager,
)
from anomalies import check_anomalies
from fusion import fusionner_fichiers_rapide
from reports import rapport_routes_telecom, controle_tubes_from_files
from .telecom_report import TelecomReportWindow
from .tubes_report import show_tubes_control_window
from .widgets import freeze_sheet
from .routes_report import RoutesCompletesWindow
from routes import construire_routes_boites, build_graph_boites
from .graph_view import GraphBoitesWindow
from .graph_compare import GraphCompareWindow
from .routes_graph import RoutesGraphWindow  # Nouveau: routes avec flèches

try:
    from deps import ensure_module
except Exception:
    def ensure_module(pip_name: str, module_name: Optional[str] = None, prompt: bool = True) -> bool:
        import importlib.util
        name = module_name or pip_name
        return importlib.util.find_spec(name) is not None

try:
    from tksheet import Sheet
except Exception:
    Sheet = None


class ExcelAnalyzerApp:
    def __init__(self, root: Tk, settings: SettingsManager):
        self.settings = settings
        self.root = root
        self.root.title("Analyseur de Fichiers Excel v3.6")

        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass

        self.root.update_idletasks()
        try:
            if sys.platform.startswith("win"):
                self.root.state("zoomed")
            else:
                self.root.attributes("-zoomed", True)
        except Exception:
            self.root.geometry("1400x900")
        self.root.minsize(1200, 800)

        self.main_frame = Frame(self.root, padx=10, pady=10)
        self.main_frame.pack(fill="both", expand=True)

        # Toolbar
        control_frame = Frame(self.main_frame)
        control_frame.pack(fill="x", pady=5)
        ttk.Button(control_frame, text="1. Sélectionner un dossier et Lancer l'Analyse", command=self.start_analysis_process).pack(side="left", padx=10)
        ttk.Button(control_frame, text="Réparer fichiers (multi-méthodes)", command=self.start_repair_process).pack(side="left", padx=5)
        ttk.Button(control_frame, text="Appliquer Codes Couleurs", command=self.start_colorize_process).pack(side="left", padx=5)
        ttk.Button(control_frame, text="Fusion 'Liste des Cassettes'", command=lambda: self.start_fusion_process("Liste des Cassettes", "Fusion_Liste_des_Cassettes")).pack(side="left", padx=5)
        ttk.Button(control_frame, text="Fusion 'Liste des routes Telecom'", command=lambda: self.start_fusion_process("Liste des Routes Telecom", "Fusion_Liste_des_Routes_Telecom")).pack(side="left", padx=5)
        ttk.Button(control_frame, text="Contrôle des Tubes (fenêtre)", command=self.start_tubes_control_process).pack(side="left", padx=5)
        ttk.Button(control_frame, text="Rapport Routes Telecom (fenêtre)", command=self.start_telecom_report_process).pack(side="left", padx=5)
        ttk.Button(control_frame, text="Routes Optiques Complètes (table)", command=self.start_routes_completes_window).pack(side="left", padx=5)
        ttk.Button(control_frame, text="Carte des Boîtes (graphique)", command=self.start_graph_view_window).pack(side="left", padx=5)
        ttk.Button(control_frame, text="Comparer avec Excel (CODE/AMONT/AVAL)", command=self.start_graph_compare_window).pack(side="left", padx=5)
        ttk.Button(control_frame, text="Routes Optiques (graphique)", command=self.start_routes_graph_window).pack(side="left", padx=5)  # Nouveau bouton (flèches)

        # Synthèse
        synthese_frame = Frame(self.main_frame)
        synthese_frame.pack(fill="x", pady=5)
        Label(synthese_frame, text="Tableau de Synthèse", font=("Helvetica", 14, "bold")).pack(side="left")
        ttk.Button(synthese_frame, text="Exporter la synthèse", command=self.export_synthese).pack(side="right")
        self.tree_synthese = self.create_treeview(self.main_frame)

        # Détails
        details_frame = Frame(self.main_frame)
        details_frame.pack(fill="x", pady=10)
        Label(details_frame, text="Tableaux de Détails par Fichier", font=("Helvetica", 14, "bold")).pack(side="left")
        ttk.Button(details_frame, text="Exporter les détails", command=self.export_details).pack(side="right")

        combo_frame = Frame(self.main_frame)
        combo_frame.pack(fill="x", pady=5)
        Label(combo_frame, text="2. Choisir un fichier :").pack(side="left", padx=5)
        self.file_selector = ttk.Combobox(combo_frame, state="readonly", width=50)
        self.file_selector.pack(side="left")
        self.file_selector.bind("<<ComboboxSelected>>", self.display_details)

        self.show_anomalies_only = BooleanVar(value=False)
        ttk.Checkbutton(combo_frame, text="Afficher les anomalies", variable=self.show_anomalies_only, command=self.toggle_anomaly_filter).pack(side="left", padx=10)

        Label(combo_frame, text="Rechercher:").pack(side="left", padx=(12,4))
        self.var_sheet_search = StringVar()
        ent_search = ttk.Entry(combo_frame, textvariable=self.var_sheet_search, width=24)
        ent_search.pack(side="left")
        self.var_sheet_search.trace_add("write", lambda *a: self.highlight_sheet_search())

        ttk.Button(combo_frame, text="Ouvrir dossier", command=self.open_current_folder).pack(side="left", padx=8)

        self.sheet_details_frame = Frame(self.main_frame)
        self.sheet_details_frame.pack(fill="both", expand=True, pady=5)
        if Sheet is None:
            Label(self.sheet_details_frame, text="tksheet introuvable. Relancez après installation.").pack()
            self.sheet_details = None
        else:
            self.sheet_details = Sheet(self.sheet_details_frame)
            self.sheet_details.enable_bindings((
                "single_select", "row_select", "column_select", "drag_select",
                "column_width_resize", "row_height_resize", "arrowkeys",
                "right_click_popup_menu", "rc_select", "copy", "cut", "paste",
                "delete", "edit_cell", "undo", "redo",
            ))
            self.sheet_details.pack(fill="both", expand=True)
            freeze_sheet(self.sheet_details, rows=1, cols=1)

        self.details_data: Dict[str, Dict[str, pd.DataFrame]] = {}
        self.combined_df = pd.DataFrame()
        self.df_synthese = pd.DataFrame()
        self.current_df_to_export: Optional[pd.DataFrame] = None
        self.current_folder: Optional[str] = None

        # Barre de statut + progression (créées ici pour éviter tout AttributeError)
        try:
            self.status_frame = Frame(self.root)
            self.status_frame.pack(side="bottom", fill="x")
            self.status_label = ttk.Label(self.status_frame, text="Prêt", anchor="w")
            self.status_label.pack(side="left", fill="x", expand=True, padx=8, pady=4)
            self.progress_bar = ttk.Progressbar(self.status_frame, orient="horizontal", mode="determinate", maximum=100, value=0)
            self.progress_bar.pack(side="right", fill="x", padx=8, pady=4)
        except Exception:
            self.status_frame = None
            self.status_label = None
            self.progress_bar = None

        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

    def start_analysis_process(self):
        initial = self.settings.last_dir or os.getcwd()
        folder = filedialog.askdirectory(title="Sélectionnez le dossier contenant les fichiers Excel", initialdir=initial)
        if not folder:
            return
        self.current_folder = folder
        self.settings.last_dir = folder
        self.start_analysis_thread(folder)

    def start_analysis_thread(self, dossier_selectionne: str):
        self.set_status("Démarrage de l'analyse...")
        self.set_progress(0)
        threading.Thread(target=self._analysis_worker, args=(dossier_selectionne,), daemon=True).start()

    def _analysis_worker(self, dossier_selectionne: str):
        fichiers_a_traiter = [f for f in os.listdir(dossier_selectionne) if f.lower().endswith(".xlsx") and not f.startswith("~$")]
        total_files = len(fichiers_a_traiter)
        if total_files == 0:
            self.root.after(0, lambda: self.set_status("Aucun fichier .xlsx trouvé."))
            return

        donnees_extraites_synthese, details_data_temp, combined_df_temp = [], {}, pd.DataFrame()

        # Petit utilitaire local: chercher une colonne par sous-chaîne insensible à la casse
        def _find_col_like(cols, needle: str):
            nl = needle.lower()
            for c in cols:
                if nl in str(c).lower():
                    return c
            return None

        for i, nom_fichier in enumerate(fichiers_a_traiter):
            progress = ((i + 1) / total_files) * 100
            self.root.after(0, lambda p=progress, n=nom_fichier: (self.set_progress(p), self.set_status(f"Analyse de {n}...")))
            chemin_fichier = os.path.join(dossier_selectionne, nom_fichier)
            try:
                workbook = openpyxl.load_workbook(chemin_fichier, data_only=True)
                sheet_name = "Liste des cassettes" if "Liste des cassettes" in workbook.sheetnames else workbook.sheetnames[0]
                sheet = workbook[sheet_name]
                data = list(sheet.values)
                df = pd.DataFrame(data)

                # Synthèse rapide
                nombre_cassettes = sum(1 for _, row_data in df.iterrows() if str(row_data.iloc[0]).strip().startswith("CSE"))
                try:
                    nb_fibres_entree = pd.to_numeric(df.iloc[:, 5], errors="coerce").between(1, 144).sum()
                    nb_fibres_sortie = pd.to_numeric(df.iloc[:, 13], errors="coerce").between(1, 144).sum()
                except IndexError:
                    nb_fibres_entree, nb_fibres_sortie = 0, 0

                cables_uniques = set(val for _, r in df.iterrows() for val in r if isinstance(val, str) and val.strip().startswith("CDI"))
                point_technique, boite_protection, cellule_pt, cellule_bp = None, None, "Non trouvée", "Non trouvée"
                for index, row in df.iterrows():
                    for col_index, cell_value in enumerate(row):
                        if isinstance(cell_value, str):
                            text = cell_value.strip().lower()
                            if "point technique" in text:
                                v, idx = trouver_valeur_adjacente(df.iloc[index], col_index)
                                if v is not None:
                                    point_technique, cellule_pt = v, f"{get_excel_column_name(idx)}{index + 1}"
                            if "boite de protection" in text:
                                v, idx = trouver_valeur_adjacente(df.iloc[index], col_index)
                                if v is not None:
                                    boite_protection, cellule_bp = v, f"{get_excel_column_name(idx)}{index + 1}"
                donnees_extraites_synthese.append({
                    "Fichier": nom_fichier,
                    "Cassettes": nombre_cassettes,
                    "Câbles": len(cables_uniques),
                    "Fibres Entrée": nb_fibres_entree,
                    "Fibres Sortie": nb_fibres_sortie,
                    "PT": point_technique,
                    "Cellule PT": cellule_pt,
                    "BP": boite_protection,
                    "Cellule BP": cellule_bp,
                })

                # Détection d'en-têtes
                header_indices = df[df.iloc[:, 0].astype(str).str.strip() == "Position"].index.tolist()
                header_row_index = header_indices[0] if header_indices else -1
                if header_row_index != -1 and header_row_index > 0:
                    header_df = df.iloc[header_row_index - 1 : header_row_index + 1].copy().fillna("").astype(str)
                    for r in range(header_df.shape[0]):
                        last_val = ""
                        for c in range(header_df.shape[1]):
                            if header_df.iat[r, c].strip() != "":
                                last_val = header_df.iat[r, c]
                            else:
                                header_df.iat[r, c] = last_val
                    combined_header = [" ".join([header_df.iat[r, c] for r in range(header_df.shape[0])]).strip() or f"Colonne_{c+1}" for c in range(header_df.shape[1])]
                    unique_header = renommer_doublons_entree_sortie(combined_header)

                    df_details = df.iloc[header_row_index + 1 :].copy()
                    cassettes_col = []
                    last_cassette = ""
                    for excel_row_index in df_details.index:
                        val = str(df_details.loc[excel_row_index, 0]).strip()
                        if val.startswith("CSE"):
                            last_cassette = val
                        cassettes_col.append(last_cassette)

                    df_details.insert(0, "Cassettes", cassettes_col)
                    df_details = df_details.drop(columns=[0])
                    df_details.columns = ["Cassettes"] + unique_header[1:]
                    df_details.insert(0, "Nom du fichier", nom_fichier)

                    # Filtrage ROBUSTE: on supprime uniquement les lignes où Câble Entrée ET Câble Sortie sont toutes deux vides
                    cols = list(df_details.columns)
                    col_entree = (
                        _find_col_like(cols, "Câble Entrée") or _find_col_like(cols, "Cable Entrée")
                        or _find_col_like(cols, "Câble Entree") or _find_col_like(cols, "Cable Entree")
                    )
                    col_sortie = (
                        _find_col_like(cols, "Câble Sortie") or _find_col_like(cols, "Cable Sortie")
                    )
                    filtered_df = df_details.copy()
                    if col_entree or col_sortie:
                        if col_entree and col_sortie:
                            mask_both_empty = filtered_df[col_entree].isna() & filtered_df[col_sortie].isna()
                            filtered_df = filtered_df[~mask_both_empty]
                        else:
                            only_col = col_entree or col_sortie
                            filtered_df = filtered_df.dropna(subset=[only_col])
                    else:
                        # Dernier recours: toute colonne contenant 'câble' ou 'cable'
                        any_cable_col = next((c for c in cols if ("câble" in str(c).lower()) or ("cable" in str(c).lower())), None)
                        if any_cable_col:
                            filtered_df = filtered_df.dropna(subset=[any_cable_col])
                        # sinon on ne filtre pas

                    filtered_df = filtered_df.fillna("")
                    details_data_temp[nom_fichier] = {"df": filtered_df}
                    combined_df_temp = pd.concat([combined_df_temp, filtered_df], ignore_index=True)
                else:
                    details_data_temp[nom_fichier] = {"df": pd.DataFrame({"Info": ["En-tête 'Position' non trouvé."]})}
            except Exception as e:
                details_data_temp[nom_fichier] = {"df": pd.DataFrame({"Erreur": [f"Erreur d'analyse: {e}"]})}
            finally:
                try:
                    workbook.close()
                except Exception:
                    pass

        # Fallback: si combined_df_temp est vide mais qu'on a des DF de détails, on reconstruit en concaténant
        if combined_df_temp is None or combined_df_temp.empty:
            try:
                frames = [d["df"] for d in details_data_temp.values() if isinstance(d.get("df"), pd.DataFrame) and not d["df"].empty]
                if frames:
                    combined_df_temp = pd.concat(frames, ignore_index=True)
            except Exception:
                pass

        self.root.after(0, lambda s=donnees_extraites_synthese, d=details_data_temp, c=combined_df_temp, f=total_files: self._on_analysis_complete(s, d, c, dossier_selectionne, f))

    def _on_analysis_complete(self, synthese_results, details_results, combined_df, folder, files_count: int):
        self.set_status("Analyse terminée !")
        self.set_progress(100)
        self.df_synthese = pd.DataFrame(synthese_results)
        self.update_treeview(self.tree_synthese, self.df_synthese)
        self.details_data = details_results
        self.combined_df = combined_df

        try:
            anomalies_count = len(check_anomalies(self.combined_df))
        except Exception:
            anomalies_count = 0
        self.settings.add_history(folder=folder, files=files_count, anomalies=anomalies_count)

        file_options = ["Tous les fichiers"] + list(self.details_data.keys())
        self.file_selector["values"] = file_options
        if file_options:
            self.file_selector.current(0)
            self.display_details()

        messagebox.showinfo("Analyse Terminée", f"{len(synthese_results)} fichiers analysés.\nAnomalies détectées: {anomalies_count}")

    def start_repair_process(self):
        initial = self.settings.last_dir or os.getcwd()
        folder = filedialog.askdirectory(title="Sélectionnez un dossier à réparer", initialdir=initial)
        if not folder:
            return
        threading.Thread(target=self._repair_worker, args=(folder,), daemon=True).start()

    def _repair_worker(self, folder):
        files = [f for f in os.listdir(folder) if f.lower().endswith((".xls", ".xlsx")) and not f.startswith("~")]
        total = len(files)
        repaired = 0
        failed = 0
        ok = 0
        for i, name in enumerate(files):
            self.root.after(0, lambda p=((i + 1) / max(1, total)) * 100, n=name: (self.set_progress(p), self.set_status(f"Réparation: {n}")))
            path = os.path.join(folder, name)
            try:
                openpyxl.load_workbook(path).close()
                ok += 1
            except Exception:
                try:
                    from repair import repair_file_comprehensive
                    msg = repair_file_comprehensive(path)
                    if isinstance(msg, str) and msg.lower().startswith("succès"):
                        repaired += 1
                    else:
                        failed += 1
                except Exception:
                    failed += 1
        self.root.after(0, lambda: messagebox.showinfo("Réparation", f"OK: {ok}\nRéparés: {repaired}\nÉchecs: {failed}"))

    def start_colorize_process(self):
        initial = self.settings.last_dir or os.getcwd()
        folder = filedialog.askdirectory(title="Sélectionnez le dossier pour appliquer les codes couleurs", initialdir=initial)
        if not folder:
            return
        threading.Thread(target=self._colorize_worker, args=(folder,), daemon=True).start()

    def _colorize_worker(self, folder):
        from openpyxl.styles import PatternFill
        def appliquer_couleurs_fichier(filepath, colonnes_cibles):
            wb = openpyxl.load_workbook(filepath)
            for ws in wb.worksheets:
                for col_letter in colonnes_cibles:
                    try:
                        col_cells = list(ws[col_letter])
                    except Exception:
                        continue
                    for cell in col_cells:
                        val = cell.value
                        try:
                            iv = int(val)
                            if iv in FIBER_COLORS:
                                color = FIBER_COLORS[iv]
                                cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
                        except Exception:
                            pass
            wb.save(filepath)
            return True

        files = [f for f in os.listdir(folder) if f.lower().endswith(".xlsx") and not f.startswith("~")]
        total = len(files)
        done = 0
        for i, name in enumerate(files):
            self.root.after(0, lambda p=((i + 1) / max(1, total)) * 100, n=name: (self.set_progress(p), self.set_status(f"Colorisation: {n}")))
            path = os.path.join(folder, name)
            try:
                appliquer_couleurs_fichier(path, colonnes_cibles=["F", "G", "H", "I", "K", "L", "M", "N"])
                done += 1
            except Exception:
                pass
        self.root.after(0, lambda: messagebox.showinfo("Colorisation", f"Fichiers traités: {done}/{total}"))

    def start_fusion_process(self, sheet_name, output_base):
        initial = self.settings.last_dir or os.getcwd()
        folder = filedialog.askdirectory(title=f"Sélectionnez le dossier à fusionner ({sheet_name})", initialdir=initial)
        if not folder:
            return
        threading.Thread(target=self._fusion_worker, args=(folder, sheet_name, output_base), daemon=True).start()

    def _fusion_worker(self, folder, sheet_name, output_base):
        def status_cb(msg):
            self.root.after(0, lambda: self.set_status(msg))
        self.root.after(0, lambda: self.set_progress(0))
        fusionner_fichiers_rapide(folder, sheet_name, output_base, silent=False, status_cb=status_cb)
        self.root.after(0, lambda: (self.set_status("Fusion terminée."), self.set_progress(100)))

    def start_tubes_control_process(self):
        initial = self.settings.last_dir or os.getcwd()
        folder = filedialog.askdirectory(title="Sélectionnez le dossier pour le Contrôle des Tubes", initialdir=initial)
        if not folder:
            return
        threading.Thread(target=self._tubes_worker, args=(folder,), daemon=True).start()

    def _tubes_worker(self, folder):
        self.root.after(0, lambda: (self.set_progress(0), self.set_status("Contrôle des Tubes...")))
        results = controle_tubes_from_files(folder)
        self.root.after(0, lambda: (show_tubes_control_window(self.root, results, os.path.basename(folder), folder), self.set_status("Contrôle des Tubes terminé."), self.set_progress(100)))

    def start_telecom_report_process(self):
        initial = self.settings.last_dir or os.getcwd()
        folder = filedialog.askdirectory(title="Sélectionnez le dossier pour le Rapport Routes Telecom", initialdir=initial)
        if not folder:
            return
        threading.Thread(target=self._telecom_worker, args=(folder,), daemon=True).start()

    def _telecom_worker(self, folder):
        self.root.after(0, lambda: (self.set_progress(0), self.set_status("Rapport Telecom...")))
        results = rapport_routes_telecom(folder)
        self.root.after(0, lambda: (TelecomReportWindow(self.root, results, os.path.basename(folder), folder), self.set_status("Rapport Telecom terminé."), self.set_progress(100)))

    def _build_combined_from_details(self) -> pd.DataFrame:
        """
        Fallback: reconstruit un DataFrame combiné à partir des détails si self.combined_df est vide.
        """
        try:
            frames = [d["df"] for d in self.details_data.values() if isinstance(d.get("df"), pd.DataFrame) and not d["df"].empty]
            if frames:
                return pd.concat(frames, ignore_index=True)
        except Exception:
            pass
        return pd.DataFrame()

    def start_routes_completes_window(self):
        if not ensure_module("networkx", "networkx", prompt=True):
            messagebox.showinfo("Routes Optiques", "Le module 'networkx' est requis (pip install networkx).")
            return
        df_src = self.combined_df
        if df_src is None or df_src.empty:
            df_src = self._build_combined_from_details()
            if df_src is None or df_src.empty:
                messagebox.showinfo("Routes Optiques", "Aucune donnée disponible (lance d'abord l'analyse).")
                return
            # met à jour en mémoire pour les autres fenêtres
            self.combined_df = df_src

        try:
            df_routes = construire_routes_boites(df_src)
        except Exception as e:
            messagebox.showerror("Routes Optiques", f"Erreur lors de la construction des routes: {e}")
            return
        RoutesCompletesWindow(self.root, df_routes, os.path.basename(self.current_folder) if self.current_folder else "", self.current_folder or os.getcwd(), df_src)

    def start_graph_view_window(self):
        if not ensure_module("networkx", "networkx", prompt=True):
            messagebox.showinfo("Carte des Boîtes", "Le module 'networkx' est requis (pip install networkx).")
            return
        df_src = self.combined_df
        if df_src is None or df_src.empty:
            df_src = self._build_combined_from_details()
            if df_src is None or df_src.empty:
                messagebox.showinfo("Carte des Boîtes", "Aucune donnée disponible (lance d'abord l'analyse).")
                return
            self.combined_df = df_src
        GraphBoitesWindow(self.root, df_src, os.path.basename(self.current_folder) if self.current_folder else "")

    def start_graph_compare_window(self):
        if not ensure_module("networkx", "networkx", prompt=True):
            messagebox.showinfo("Comparer", "Le module 'networkx' est requis (pip install networkx).")
            return
        df_src = self.combined_df
        if df_src is None or df_src.empty:
            df_src = self._build_combined_from_details()
            if df_src is None or df_src.empty:
                messagebox.showinfo("Comparer", "Aucune donnée disponible (lance d'abord l'analyse).")
                return
            self.combined_df = df_src

        path = filedialog.askopenfilename(
            title="Sélectionner un Excel (CODE, AMONT, AVAL)",
            filetypes=[("Excel", "*.xlsx *.xls")]
        )
        if not path:
            return

        try:
            from routes import build_graph_from_excel
            G_data = build_graph_boites(df_src)
            G_excel = build_graph_from_excel(path, directed=False)
        except Exception as e:
            messagebox.showerror("Comparer", f"Erreur lors de la construction des graphes:\n{e}")
            return

        GraphCompareWindow(
            self.root,
            G_data,
            G_excel,
            os.path.basename(self.current_folder) if self.current_folder else ""
        )

    def start_routes_graph_window(self):
        if not ensure_module("networkx", "networkx", prompt=True):
            messagebox.showinfo("Routes Optiques (graphique)", "Le module 'networkx' est requis (pip install networkx).")
            return
        try:
            import matplotlib  # Vérification présence
            _ = matplotlib
        except Exception:
            messagebox.showinfo("Routes Optiques (graphique)", "Le module 'matplotlib' est requis (pip install matplotlib).")
            return
        df_src = self.combined_df
        if df_src is None or df_src.empty:
            df_src = self._build_combined_from_details()
            if df_src is None or df_src.empty:
                messagebox.showinfo("Routes Optiques (graphique)", "Aucune donnée disponible (lance d'abord l'analyse).")
                return
            self.combined_df = df_src
        RoutesGraphWindow(self.root, df_src, os.path.basename(self.current_folder) if self.current_folder else "")

    def on_closing(self):
        self.root.destroy()

    def set_status(self, text: str):
        """
        Mise à jour thread-safe de la barre de statut.
        Crée la barre si elle n'existe pas encore.
        """
        # Création paresseuse si nécessaire
        if not hasattr(self, "status_label") or self.status_label is None:
            try:
                self.status_frame = Frame(self.root)
                self.status_frame.pack(side="bottom", fill="x")
                self.status_label = ttk.Label(self.status_frame, text="", anchor="w")
                self.status_label.pack(side="left", fill="x", expand=True, padx=8, pady=4)
                if not hasattr(self, "progress_bar") or self.progress_bar is None:
                    self.progress_bar = ttk.Progressbar(self.status_frame, orient="horizontal", mode="determinate", maximum=100, value=0)
                    self.progress_bar.pack(side="right", fill="x", padx=8, pady=4)
            except Exception:
                print(f"[STATUS] {text}")
                return

        try:
            self.root.after(0, lambda: (self.status_label.config(text=text), self.status_label.update_idletasks()))
        except Exception:
            print(f"[STATUS] {text}")

    def set_progress(self, value: float):
        """
        Mise à jour thread-safe de la barre de progression.
        Crée la barre si elle n'existe pas encore.
        """
        if not hasattr(self, "progress_bar") or self.progress_bar is None:
            self.set_status("")
            if not hasattr(self, "progress_bar") or self.progress_bar is None:
                return
        try:
            v = max(0.0, min(100.0, float(value)))
        except Exception:
            v = 0.0
        try:
            self.root.after(0, lambda vv=v: (self.progress_bar.config(value=vv), self.progress_bar.update_idletasks()))
        except Exception:
            pass

    def create_treeview(self, parent):
        tree_frame = Frame(parent)
        tree_frame.pack(fill="x", expand=True, pady=5)
        sy = Scrollbar(tree_frame)
        sy.pack(side="right", fill="y")
        sx = Scrollbar(tree_frame, orient="horizontal")
        sx.pack(side="bottom", fill="x")
        tree = ttk.Treeview(tree_frame, yscrollcommand=sy.set, xscrollcommand=sx.set, show="headings")
        tree.pack(fill="x", expand=True)
        sy.config(command=tree.yview)
        sx.config(command=tree.xview)
        return tree

    def update_treeview(self, tree, df: pd.DataFrame):
        for i in tree.get_children():
            tree.delete(i)
        if df is None or df.empty:
            tree["columns"] = ["Info"]
            tree.heading("Info", text="Info")
            tree.insert("", "end", values=["Aucune donnée."])
            return
        tree["columns"] = list(df.columns)
        font = tkFont.nametofont("TkDefaultFont")
        for col in df.columns:
            tree.heading(col, text=col, command=lambda c=col: sort_treeview(tree, c, False))
            max_width = font.measure(col)
            for _, row in df.iterrows():
                cell_width = font.measure(str(row[col]))
                if cell_width > max_width:
                    max_width = cell_width
            tree.column(col, width=min(500, max_width + 25), anchor="w")
        for _, row in df.iterrows():
            tree.insert("", "end", values=[str(v) for v in row.values])

    def auto_resize_tksheet(self, sheet):
        if sheet is None:
            return
        font = tkFont.nametofont("TkDefaultFont")
        sheet_data = sheet.get_sheet_data()
        widths = []
        headers = sheet.headers()
        for col_index, col in enumerate(headers):
            max_width = font.measure(col)
            for row in sheet_data:
                cell_val = str(row[col_index]) if col_index < len(row) else ""
                w = font.measure(cell_val)
                if w > max_width:
                    max_width = w
            widths.append(min(500, max_width + 20))
        sheet.set_column_widths(widths)

    def update_tksheet(self, sheet, df: pd.DataFrame):
        if sheet is None:
            return
        if df is None or df.empty:
            sheet.set_sheet_data(data=[])
            sheet.headers(["Info"])
            sheet.set_sheet_data([["Aucune donnée."]])
            return

        anomalies_map = {idx: val for idx, val in check_anomalies(df).items() if val}

        if self.show_anomalies_only.get():
            anomalies_indices = list(anomalies_map.keys())
            if not anomalies_indices:
                sheet.set_sheet_data(data=[])
                sheet.headers(["Info"])
                sheet.set_sheet_data([["Aucune anomalie trouvée."]])
                return
            filtered_df = df.loc[anomalies_indices]
            self.current_df_to_export = filtered_df.copy()
        else:
            filtered_df = df.copy()
            self.current_df_to_export = df.copy()

        df_for_display = filtered_df.copy()
        if "excel_row_index" in df_for_display.columns:
            df_for_display = df_for_display.drop(columns=["excel_row_index"])

        if anomalies_map:
            anomalies_column_data = df_for_display.index.map(lambda idx: anomalies_map.get(idx, ""))
            df_for_display.insert(1, "Type d'anomalie", anomalies_column_data)

        sheet.headers(df_for_display.columns.tolist())
        sheet.set_sheet_data(df_for_display.values.tolist())

        cols_to_color_fiber = [i for i, name in enumerate(df_for_display.columns) if "Entrée" in name or "Sortie" in name]
        status_col_idx = next((i for i, col in enumerate(df_for_display.columns) if col.upper().strip() == "STATUT"), -1)
        anomalies_col_idx = df_for_display.columns.get_loc("Type d'anomalie") if "Type d'anomalie" in df_for_display.columns else -1

        if "Nom du fichier" in df_for_display.columns:
            file_colors = {fn: "#" + generate_color_from_string(fn) for fn in df_for_display["Nom du fichier"].unique()}
            file_col_idx = df_for_display.columns.get_loc("Nom du fichier")
        else:
            file_colors, file_col_idx = {}, -1

        for row_idx, row in df_for_display.iterrows():
            base_row = df_for_display.index.get_loc(row_idx)
            for col_idx in cols_to_color_fiber:
                value = row.iloc[col_idx]
                if value is not None:
                    try:
                        iv = int(value)
                        if iv in FIBER_COLORS:
                            sheet.highlight_cells(row=base_row, column=col_idx, bg="#" + FIBER_COLORS[iv], fg="black", redraw=False)
                    except Exception:
                        pass
            if status_col_idx != -1:
                if row_idx in anomalies_map:
                    sheet.highlight_cells(row=base_row, column=status_col_idx, bg="#FF0000", fg="white", redraw=False)
                    if anomalies_col_idx != -1:
                        sheet.highlight_cells(row=base_row, column=anomalies_col_idx, bg="#FF0000", fg="white", redraw=False)
                else:
                    status_value = str(row.iloc[status_col_idx]).upper().strip()
                    if status_value in STATUS_COLORS:
                        sheet.highlight_cells(row=base_row, column=status_col_idx, bg="#" + STATUS_COLORS[status_value], fg="black", redraw=False)
            if file_col_idx != -1:
                fn = row.iloc[file_col_idx]
                sheet.highlight_cells(row=base_row, column=file_col_idx, bg=file_colors.get(fn, "#FFFFFF"), redraw=False)

        sheet.redraw()
        self.auto_resize_tksheet(sheet)

    def highlight_sheet_search(self):
        if not self.sheet_details:
            return
        term = self.var_sheet_search.get().strip().lower()
        self.sheet_details.highlight_cells(remove="all")
        if not term:
            return
        headers = self.sheet_details.headers()
        data = self.sheet_details.get_sheet_data()
        for r, row in enumerate(data):
            for c, _ in enumerate(headers):
                val = ""
                try:
                    val = str(row[c])
                except Exception:
                    val = ""
                if term in val.lower():
                    self.sheet_details.highlight_cells(row=r, column=c, bg="#fff3bf", fg="black", redraw=False)
        self.sheet_details.redraw()

    def toggle_anomaly_filter(self):
        self.display_details()

    def display_details(self, event=None):
        selected_file = self.file_selector.get()
        if selected_file == "Tous les fichiers":
            self.update_tksheet(self.sheet_details, self.combined_df)
        elif selected_file in self.details_data:
            data = self.details_data[selected_file]
            self.update_tksheet(self.sheet_details, data["df"])
        try:
            anomalies_count = len(check_anomalies(self.combined_df))
        except Exception:
            anomalies_count = 0
        self.set_status(f"{len(self.details_data)} fichiers analysés, {anomalies_count} anomalies détectées")

    def open_current_folder(self):
        if not self.current_folder:
            return
        try:
            if os.name == "nt":
                os.startfile(self.current_folder)  # type: ignore
            elif os.name == "posix":
                os.system(f'xdg-open "{self.current_folder}"')
        except Exception:
            messagebox.showinfo("Dossier", self.current_folder)

    def export_synthese(self):
        if self.df_synthese is None or self.df_synthese.empty:
            messagebox.showwarning("Exportation impossible", "Le tableau de synthèse est vide.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Fichiers Excel", "*.xlsx")], title="Enregistrer la synthèse")
        if not path:
            return
        try:
            self.df_synthese.to_excel(path, index=False)
            messagebox.showinfo("Exportation terminée", f"La synthèse a été exportée avec succès dans:\n{path}")
        except Exception as e:
            messagebox.showerror("Erreur d'exportation", f"Erreur lors de l'exportation:\n{e}")

    def export_details(self):
        if self.current_df_to_export is None or self.current_df_to_export.empty:
            messagebox.showwarning("Exportation impossible", "Aucune donnée de détails à exporter.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Fichiers Excel", "*.xlsx")], title="Enregistrer les détails")
        if not path:
            return
        try:
            self.current_df_to_export.to_excel(path, index=False)
            messagebox.showinfo("Exportation terminée", f"Les détails ont été exportés dans:\n{path}")
        except Exception as e:
            messagebox.showerror("Erreur d'exportation", f"Une erreur est survenue:\n{e}")