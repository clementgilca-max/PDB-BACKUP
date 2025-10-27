import os
import pandas as pd
import openpyxl
import threading
from tkinter import Tk, filedialog, Frame, Button, Label, ttk, Scrollbar, messagebox, font as tkFont, BooleanVar
from collections import Counter
from tksheet import Sheet
from openpyxl.styles import PatternFill
import hashlib

# Dictionnaire de mappage Valeur -> Couleur (HEX) pour les fibres
FIBER_COLORS = {
    1: "FF6464", 2: "6464FF", 3: "64FF46", 4: "FFFF64",
    5: "FF64FF", 6: "FFFFFF", 7: "FFC864", 8: "C8C8C8",
    9: "C89664", 10: "646464", 11: "64FFFF", 12: "FF96FF",
    13: "FF6464", 14: "6464FF", 15: "64FF46", 16: "FFFF64",
    17: "FF64FF", 18: "FFFFFF", 19: "FFC864", 20: "C8C8C8",
    21: "C89664", 22: "646464", 23: "64FFFF", 24: "FF96FF",
    25: "FF6464", 26: "6464FF", 27: "64FF46", 28: "FFFF64",
    29: "FF64FF", 30: "FFFFFF", 31: "FFC864", 32: "C8C8C8",
    33: "C89664", 34: "646464", 35: "64FFFF", 36: "FF96FF",
    37: "FF6464", 38: "6464FF", 39: "64FF46", 40: "FFFF64",
    41: "FF64FF", 42: "FFFFFF", 43: "FFC864", 44: "C8C8C8",
    45: "C89664", 46: "646464", 47: "64FFFF", 48: "FF96FF"
}

# Dictionnaire de mappage Valeur -> Couleur (HEX) pour le statut
STATUS_COLORS = {
    "STOCKEE": "ADD8E6",    # Bleu clair
    "EN PASSAGE": "90EE90", # Vert clair
    "EPISSUREE": "FFB6C1"   # Rose clair
}

def export_details_with_colors(df, file_path):
    """
    Exporte un DataFrame dans un fichier Excel avec des couleurs de fond pour certaines cellules.
    Utilise openpyxl pour un contrôle précis du formatage.
    """
    try:
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "Détails"

        for col_idx, col_name in enumerate(df.columns):
            sheet.cell(row=1, column=col_idx + 1, value=col_name)

        cols_to_color_fiber = {col_name: col_idx for col_idx, col_name in enumerate(df.columns) if "Entrée" in col_name or "Sortie" in col_name}
        
        status_col_name = None
        for col in df.columns:
            if "STATUT" in str(col).upper():
                status_col_name = col
                break
        status_col_idx = df.columns.get_loc(status_col_name) if status_col_name else -1
        
        anomalies_data = check_anomalies(df)

        for row_idx, row_data in df.iterrows():
            for col_idx, value in enumerate(row_data):
                cell = sheet.cell(row=row_idx + 2, column=col_idx + 1, value=value)
                
                if df.columns[col_idx] in cols_to_color_fiber and pd.notna(value) and str(value).strip() != "":
                    try:
                        int_value = int(value)
                        if int_value in FIBER_COLORS:
                            cell.fill = PatternFill(start_color=FIBER_COLORS[int_value], end_color=FIBER_COLORS[int_value], fill_type="solid")
                    except (ValueError, TypeError):
                        pass

                if status_col_idx != -1 and col_idx == status_col_idx and pd.notna(value) and str(value).strip() != "":
                    status_value = str(value).upper().strip()
                    if row_idx in anomalies_data:
                        cell.fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
                    elif status_value in STATUS_COLORS:
                        cell.fill = PatternFill(start_color=STATUS_COLORS[status_value], end_color=STATUS_COLORS[status_value], fill_type="solid")

        workbook.save(file_path)
        messagebox.showinfo("Exportation terminée", f"Les données ont été exportées avec succès dans:\n{file_path}")

    except Exception as e:
        messagebox.showerror("Erreur d'exportation", f"Une erreur est survenue lors de l'exportation:\n{e}")

def check_anomalies(df):
    """
    Détecte les anomalies et retourne un dictionnaire {indice_ligne: type_anomalie}.
    """
    anomalies = {}
    
    try:
        cable_entree_col = next(col for col in df.columns if 'Câble Entrée' in str(col))
        cable_sortie_col = next(col for col in df.columns if 'Câble Sortie' in str(col))
        tube_entree_col = next(col for col in df.columns if 'Tube/Gaine Entrée' in str(col))
        tube_sortie_col = next(col for col in df.columns if 'Tube/Gaine Sortie' in str(col))
        capacite_entree_col = next(col for col in df.columns if 'Capacité Entrée' in str(col))
        capacite_sortie_col = next(col for col in df.columns if 'Capacité Sortie' in str(col))
        cassette_col = next(col for col in df.columns if 'Cassettes' in str(col))
        status_col = next(col for col in df.columns if 'STATUT' in str(col).upper())
        nom_fichier_col = next(col for col in df.columns if 'Nom du fichier' in str(col))
    except StopIteration:
        return anomalies

    df_grouped = df.groupby('Nom du fichier')
    for nom_fichier, df_file in df_grouped:
        
        # Anomalie 1: Câbles connectés mais statut 'STOCKEE'
        for idx, row in df_file.iterrows():
            val_cable_entree = row[cable_entree_col]
            val_cable_sortie = row[cable_sortie_col]
            status_val = str(row[status_col]).upper().strip()
            if pd.notna(val_cable_entree) and str(val_cable_entree).strip() != "" \
               and pd.notna(val_cable_sortie) and str(val_cable_sortie).strip() != "" \
               and status_val == "STOCKEE":
                anomalies[idx] = "Câbles non stockés"

        # Anomalie 2: Tube/Gaine identiques mais statut incorrect (uniquement si Cassettes = FOND DE BOITE)
        for idx, row in df_file.iterrows():
            val_cassette = str(row[cassette_col]).upper().strip()
            val_tube_entree = str(row[tube_entree_col]).strip() if pd.notna(row[tube_entree_col]) else ""
            val_tube_sortie = str(row[tube_sortie_col]).strip() if pd.notna(row[tube_sortie_col]) else ""
            status_val = str(row[status_col]).upper().strip()
            
            if val_cassette == "FOND DE BOITE" and val_tube_entree and val_tube_entree == val_tube_sortie and status_val != "EN PASSAGE":
                anomalies[idx] = "Tube/Gaine non en passage (Fond de boite)"

        # Anomalie 3: FOND DE BOITE et Capacité identique, mais statut incorrect
        fond_de_boite_lignes = df_file[df_file[cassette_col].str.upper().str.contains("FOND DE BOITE", na=False)]
        
        if not fond_de_boite_lignes.empty:
            capacite_sorties = df_file[pd.notna(df_file[capacite_sortie_col])][capacite_sortie_col].unique()
            for idx, row in fond_de_boite_lignes.iterrows():
                val_capacite_entree = str(row[capacite_entree_col]).strip() if pd.notna(row[capacite_entree_col]) else ""
                status_val = str(row[status_col]).upper().strip()
                if val_capacite_entree in capacite_sorties and status_val != "EN PASSAGE":
                    anomalies[idx] = "Capacité identique, statut incorrect"
            
        # Anomalie 4: Câble Entrée ne correspond pas au nom du fichier
        for idx, row in df_file.iterrows():
            val_cable_entree = row[cable_entree_col]
            if pd.notna(val_cable_entree) and str(val_cable_entree).strip() != "":
                cable_entree_id = str(val_cable_entree).replace("CDI-", "").strip()
                file_id = ""
                if nom_fichier.startswith("BoiteDeProtection_PEC-") and nom_fichier.endswith(".xlsx"):
                    file_id = nom_fichier.replace("BoiteDeProtection_PEC-", "").replace(".xlsx", "")

                if file_id != "" and cable_entree_id != file_id:
                    anomalies[idx] = f"Câble Entrée ({cable_entree_id}) non cohérent avec le fichier ({file_id})"
    
    return anomalies

def get_excel_column_name(n):
    """Convertit un index de colonne numérique en nom de colonne Excel."""
    name = ''
    while n >= 0:
        n, remainder = divmod(n, 26)
        name = chr(65 + remainder) + name
        n = n - 1
    return name

def trouver_valeur_adjacente(row, start_col_index):
    """Retourne la première valeur non vide à droite."""
    for i in range(start_col_index + 1, len(row)):
        valeur = row.iloc[i]
        if pd.notna(valeur):
            return valeur, i
    return None, -1

def renommer_doublons_entree_sortie(colonnes):
    """Renomme les doublons avec les suffixes "Entrée" et "Sortie"."""
    counts = Counter(col for col in colonnes if col)
    doublons = {name for name, count in counts.items() if count > 1}
    new_columns, processed_counts = [], Counter()
    for col in colonnes:
        if col in doublons:
            processed_counts[col] += 1
            if processed_counts[col] == 1: new_columns.append(f"{col} Entrée")
            elif processed_counts[col] == 2: new_columns.append(f"{col} Sortie")
            else: new_columns.append(f"{col}_{processed_counts[col]}")
        else:
            new_columns.append(col)
    return new_columns

def generate_color_from_string(text):
    hash_object = hashlib.md5(text.encode())
    hex_color = hash_object.hexdigest()
    return hex_color[:6].upper()

class ExcelAnalyzerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Analyseur de Fichiers Excel v2.5 (Stable)")
        self.root.geometry("1200x800")
        
        self.main_frame = Frame(self.root, padx=10, pady=10)
        self.main_frame.pack(fill="both", expand=True)
        
        control_frame = Frame(self.main_frame)
        control_frame.pack(fill="x", pady=5)
        self.btn_analyser = Button(control_frame, text="1. Sélectionner un dossier et Lancer l'Analyse", command=self.start_analysis_process)
        self.btn_analyser.pack(side="left", padx=10)
        
        self.status_label = Label(control_frame, text="Prêt.")
        self.status_label.pack(side="left", padx=10)
        self.progress_bar = ttk.Progressbar(control_frame, orient="horizontal", length=300, mode="determinate")
        self.progress_bar.pack(side="left", padx=10, fill="x", expand=True)
        
        synthese_frame = Frame(self.main_frame)
        synthese_frame.pack(fill="x", pady=5)
        Label(synthese_frame, text="Tableau de Synthèse", font=("Helvetica", 14, "bold")).pack(side="left")
        self.btn_exporter_synthese = Button(synthese_frame, text="Exporter la synthèse", command=self.export_synthese)
        self.btn_exporter_synthese.pack(side="right")
        self.btn_exporter_synthese.config(state="disabled")

        self.tree_synthese = self.create_treeview(self.main_frame)
        
        details_frame = Frame(self.main_frame)
        details_frame.pack(fill="x", pady=10)
        Label(details_frame, text="Tableaux de Détails par Fichier", font=("Helvetica", 14, "bold")).pack(side="left")
        self.btn_exporter_details = Button(details_frame, text="Exporter les détails", command=self.export_details)
        self.btn_exporter_details.pack(side="right")
        self.btn_exporter_details.config(state="disabled")

        combo_frame = Frame(self.main_frame)
        combo_frame.pack(fill="x", pady=5)
        Label(combo_frame, text="2. Choisir un fichier :").pack(side="left", padx=5)
        self.file_selector = ttk.Combobox(combo_frame, state="readonly", width=50)
        self.file_selector.pack(side="left")
        self.file_selector.bind("<<ComboboxSelected>>", self.display_details)

        self.show_anomalies_only = BooleanVar(value=False)
        self.btn_filter_anomalies = ttk.Checkbutton(
            combo_frame,
            text="Afficher les anomalies",
            variable=self.show_anomalies_only,
            command=self.toggle_anomaly_filter
        )
        self.btn_filter_anomalies.pack(side="left", padx=10)
        self.btn_filter_anomalies.config(state="disabled")
        
        self.sheet_details_frame = Frame(self.main_frame)
        self.sheet_details_frame.pack(fill="both", expand=True, pady=5)
        self.sheet_details = Sheet(self.sheet_details_frame)
        self.sheet_details.enable_bindings()
        self.sheet_details.pack(fill="both", expand=True)
        
        self.details_data = {}
        self.combined_df = pd.DataFrame()
        self.df_synthese = pd.DataFrame()
        self.current_df_to_export = None

        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

    def on_closing(self):
        """Fonction appelée lors de la fermeture de la fenêtre pour quitter proprement."""
        self.root.destroy()

    def create_treeview(self, parent):
        tree_frame = Frame(parent); tree_frame.pack(fill="x", expand=True, pady=5)
        tree_scroll_y = Scrollbar(tree_frame); tree_scroll_y.pack(side="right", fill="y")
        tree_scroll_x = Scrollbar(tree_frame, orient="horizontal"); tree_scroll_x.pack(side="bottom", fill="x")
        tree = ttk.Treeview(tree_frame, yscrollcommand=tree_scroll_y.set, xscrollcommand=tree_scroll_x.set, show="headings")
        tree.pack(fill="x", expand=True)
        tree_scroll_y.config(command=tree.yview); tree_scroll_x.config(command=tree.xview)
        return tree

    def update_treeview(self, tree, df):
        for i in tree.get_children(): tree.delete(i)
        if df is None or df.empty:
            tree["columns"] = ["Info"]; tree.heading("Info", text="Info"); tree.insert("", "end", values=["Aucune donnée."])
            return
        tree["columns"] = list(df.columns); font = tkFont.nametofont("TkDefaultFont")
        for col in df.columns:
            tree.heading(col, text=col)
            max_width = font.measure(col)
            for _, row in df.iterrows():
                cell_width = font.measure(str(row[col]))
                if cell_width > max_width: max_width = cell_width
            tree.column(col, width=max_width + 15, anchor="w")
        for _, row in df.iterrows(): tree.insert("", "end", values=[str(v) for v in row.values])

    def auto_resize_tksheet(self, sheet):
        """Ajuste automatiquement la largeur des colonnes de tksheet."""
        font = tkFont.nametofont("TkDefaultFont")
        sheet_data = sheet.get_sheet_data()
        widths = []
        for col_index, col in enumerate(sheet.headers()):
            max_width = font.measure(col)
            for row in sheet_data:
                cell_val = str(row[col_index]) if col_index < len(row) else ""
                w = font.measure(cell_val)
                if w > max_width:
                    max_width = w
            widths.append(max_width + 15)
        sheet.set_column_widths(widths)

    def update_tksheet(self, sheet, df):
        if df is None or df.empty:
            sheet.set_sheet_data(data=[])
            sheet.headers(["Info"])
            sheet.set_sheet_data([["Aucune donnée."]])
            self.btn_exporter_details.config(state="disabled")
            self.btn_filter_anomalies.config(state="disabled")
            return

        anomalies_map = {idx: val for idx, val in check_anomalies(df).items() if val}
        
        if self.show_anomalies_only.get():
            anomalies_indices = list(anomalies_map.keys())
            if not anomalies_indices:
                sheet.set_sheet_data(data=[])
                sheet.headers(["Info"])
                sheet.set_sheet_data([["Aucune anomalie trouvée."]])
                self.btn_exporter_details.config(state="disabled")
                return

            filtered_df = df.loc[anomalies_indices]
            self.current_df_to_export = filtered_df.copy()
        else:
            filtered_df = df.copy()
            self.current_df_to_export = df.copy()

        df_for_display = filtered_df.copy()
        if 'excel_row_index' in df_for_display.columns:
            df_for_display = df_for_display.drop(columns=['excel_row_index'])

        if anomalies_map:
            anomalies_column_data = df_for_display.index.map(lambda idx: anomalies_map.get(idx, ""))
            df_for_display.insert(1, 'Type d\'anomalie', anomalies_column_data)
        
        sheet.headers(df_for_display.columns.tolist())
        sheet.set_sheet_data(df_for_display.values.tolist())

        cols_to_color_fiber = [col_idx for col_idx, col_name in enumerate(df_for_display.columns) if "Entrée" in col_name or "Sortie" in col_name]
        
        status_col_idx = -1
        try:
            status_col_idx = [i for i, col in enumerate(df_for_display.columns) if col.upper().strip() == "STATUT"][0]
        except IndexError:
            pass
        
        anomalies_col_idx = -1
        if 'Type d\'anomalie' in df_for_display.columns:
            anomalies_col_idx = df_for_display.columns.get_loc('Type d\'anomalie')

        file_colors = {
            file_name: "#" + generate_color_from_string(file_name) 
            for file_name in df_for_display['Nom du fichier'].unique()
        }
        file_col_idx = df_for_display.columns.get_loc('Nom du fichier')

        for row_idx, row in df_for_display.iterrows():
            for col_idx in cols_to_color_fiber:
                value = row.iloc[col_idx]
                if pd.notna(value):
                    try:
                        int_value = int(value)
                        if int_value in FIBER_COLORS:
                            hex_color = "#" + FIBER_COLORS[int_value]
                            sheet.highlight_cells(row=df_for_display.index.get_loc(row_idx), column=col_idx, bg=hex_color, fg='black', redraw=False)
                    except (ValueError, TypeError):
                        continue

            if status_col_idx != -1:
                if row_idx in anomalies_map:
                    sheet.highlight_cells(row=df_for_display.index.get_loc(row_idx), column=status_col_idx, bg="#FF0000", fg='white', redraw=False)
                    if anomalies_col_idx != -1:
                        sheet.highlight_cells(row=df_for_display.index.get_loc(row_idx), column=anomalies_col_idx, bg="#FF0000", fg='white', redraw=False)
                else:
                    status_value = str(row.iloc[status_col_idx]).upper().strip()
                    if status_value in STATUS_COLORS:
                        hex_color = "#" + STATUS_COLORS[status_value]
                        sheet.highlight_cells(row=df_for_display.index.get_loc(row_idx), column=status_col_idx, bg=hex_color, fg='black', redraw=False)

            file_name = row.iloc[file_col_idx]
            hex_color = file_colors.get(file_name, "#FFFFFF")
            sheet.highlight_cells(row=df_for_display.index.get_loc(row_idx), column=file_col_idx, bg=hex_color, redraw=False)

        sheet.redraw()
        self.auto_resize_tksheet(sheet)
        self.btn_exporter_details.config(state="normal" if sheet.get_total_rows() > 0 else "disabled")
        
        if anomalies_map:
            self.btn_filter_anomalies.config(state="normal")
        else:
            self.btn_filter_anomalies.config(state="disabled")

    def toggle_anomaly_filter(self):
        self.display_details()
            
    def display_details(self, event=None):
        selected_file = self.file_selector.get()
        if selected_file == "Tous les fichiers":
            self.update_tksheet(self.sheet_details, self.combined_df)
        elif selected_file in self.details_data:
            data = self.details_data[selected_file]
            self.update_tksheet(self.sheet_details, data["df"])
        
    def export_synthese(self):
        """Fonction pour exporter le DataFrame de synthèse."""
        if self.df_synthese is None or self.df_synthese.empty:
            messagebox.showwarning("Exportation impossible", "Le tableau de synthèse est vide.")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Fichiers Excel", "*.xlsx")],
            title="Enregistrer la synthèse"
        )
        if not file_path:
            return

        try:
            self.df_synthese.to_excel(file_path, index=False)
            messagebox.showinfo("Exportation terminée", f"La synthèse a été exportée avec succès dans:\n{file_path}")
        except Exception as e:
            messagebox.showerror("Erreur d'exportation", f"Une erreur est survenue lors de l'exportation:\n{e}")

    def export_details(self):
        """Fonction pour exporter le DataFrame de détails actuellement affiché."""
        if self.current_df_to_export is None or self.current_df_to_export.empty:
            messagebox.showwarning("Exportation impossible", "Aucune donnée de détails à exporter.")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Fichiers Excel", "*.xlsx")],
            title="Enregistrer les détails"
        )
        if not file_path:
            return

        export_details_with_colors(self.current_df_to_export, file_path)


    def start_analysis_process(self):
        dossier_selectionne = filedialog.askdirectory(title="Sélectionnez le dossier contenant les fichiers Excel")
        if not dossier_selectionne: 
            return
        self.start_analysis_thread(dossier_selectionne)

    def start_analysis_thread(self, dossier_selectionne):
        self.btn_analyser.config(state="disabled")
        self.status_label.config(text="Démarrage de l'analyse...")
        self.progress_bar['value'] = 0
        threading.Thread(target=self._analysis_worker, args=(dossier_selectionne,), daemon=True).start()

    def _analysis_worker(self, dossier_selectionne):
        fichiers_a_traiter = [f for f in os.listdir(dossier_selectionne) if f.lower().endswith('.xlsx') and not f.startswith('~$')]
        total_files = len(fichiers_a_traiter)
        if total_files == 0:
            self.root.after(0, lambda: (self.status_label.config(text="Aucun fichier .xlsx trouvé."), self.btn_analyser.config(state="normal")))
            return
        
        donnees_extraites_synthese, details_data_temp, combined_df_temp = [], {}, pd.DataFrame()
        
        for i, nom_fichier in enumerate(fichiers_a_traiter):
            progress = ((i + 1) / total_files) * 100
            self.root.after(0, lambda p=progress, n=nom_fichier: self._update_progress(p, f"Analyse de {n}..."))
            
            chemin_fichier = os.path.join(dossier_selectionne, nom_fichier)
            try:
                workbook = openpyxl.load_workbook(chemin_fichier, data_only=True)
                sheet_name = "Liste des cassettes" if "Liste des cassettes" in workbook.sheetnames else workbook.sheetnames[0]
                sheet = workbook[sheet_name]
                data = list(sheet.values)
                df = pd.DataFrame(data)

                nombre_cassettes = 0
                for _, row_data in df.iterrows():
                    val = str(row_data.iloc[0]).strip()
                    if val.startswith("CSE"):
                        nombre_cassettes += 1
                
                try:
                    nb_fibres_entree = pd.to_numeric(df.iloc[:, 5], errors='coerce').between(1, 144).sum()
                    nb_fibres_sortie = pd.to_numeric(df.iloc[:, 13], errors='coerce').between(1, 144).sum()
                except IndexError:
                    nb_fibres_entree, nb_fibres_sortie = 0, 0
                
                cables_uniques = set(val for _, r in df.iterrows() for val in r if isinstance(val, str) and val.strip().startswith("CDI"))
                point_technique, boite_protection, cellule_pt, cellule_bp = None, None, "Non trouvée", "Non trouvée"
                for index, row in df.iterrows():
                    for col_index, cell_value in enumerate(row):
                        if isinstance(cell_value, str):
                            text = cell_value.strip().lower()
                            if "point technique" in text:
                                v, idx = trouver_valeur_adjacente(row, col_index)
                                if v is not None: point_technique, cellule_pt = v, f"{get_excel_column_name(idx)}{index + 1}"
                            if "boite de protection" in text:
                                v, idx = trouver_valeur_adjacente(row, col_index)
                                if v is not None: boite_protection, cellule_bp = v, f"{get_excel_column_name(idx)}{index + 1}"
                donnees_extraites_synthese.append({"Fichier": nom_fichier, "Cassettes": nombre_cassettes, "Câbles": len(cables_uniques), "Fibres Entrée": nb_fibres_entree, "Fibres Sortie": nb_fibres_sortie, "PT": point_technique, "Cellule PT": cellule_pt, "BP": boite_protection, "Cellule BP": cellule_bp})

                header_indices = df[df.iloc[:, 0].astype(str).str.strip() == "Position"].index.tolist()
                header_row_index = header_indices[0] if header_indices else -1
                
                if header_row_index != -1 and header_row_index > 0:
                    header_df = df.iloc[header_row_index-1:header_row_index+1].copy().fillna('').astype(str)
                    for r in range(header_df.shape[0]):
                        last_val = ''
                        for c in range(header_df.shape[1]):
                            if header_df.iat[r, c].strip() != '': last_val = header_df.iat[r, c]
                            else: header_df.iat[r, c] = last_val
                    combined_header = [' '.join([header_df.iat[r, c] for r in range(header_df.shape[0])]).strip() or f"Colonne_{c+1}" for c in range(header_df.shape[1])]
                    unique_header = renommer_doublons_entree_sortie(combined_header)
                    
                    df_details = df.iloc[header_row_index + 1:].copy()
                    
                    cassettes_col = []
                    last_cassette = ""
                    for excel_row_index in df_details.index:
                        val = str(df_details.loc[excel_row_index, 0]).strip()
                        if val.startswith("CSE"):
                            last_cassette = val
                        cassettes_col.append(last_cassette)

                    df_details.insert(0, 'Cassettes', cassettes_col)
                    df_details = df_details.drop(columns=[0])

                    df_details.columns = ['Cassettes'] + unique_header[1:]
                    
                    df_details.insert(0, 'Nom du fichier', nom_fichier)

                    cable_col = next((col for col in unique_header if 'Câble' in col), None)
                    if cable_col:
                        filtered_df = df_details.dropna(subset=[cable_col]).fillna('')
                        details_data_temp[nom_fichier] = {"df": filtered_df}
                        combined_df_temp = pd.concat([combined_df_temp, filtered_df], ignore_index=True)
                    else:
                        filtered_df = df_details.fillna('')
                        details_data_temp[nom_fichier] = {"df": filtered_df}
                        combined_df_temp = pd.concat([combined_df_temp, filtered_df], ignore_index=True)
                else:
                    details_data_temp[nom_fichier] = {"df": pd.DataFrame({'Info': [f"En-tête 'Position' non trouvé."]})}
            except Exception as e:
                details_data_temp[nom_fichier] = {"df": pd.DataFrame({'Erreur': [f"Erreur d'analyse: {e}"]})}
            finally:
                try: workbook.close()
                except Exception: pass
        
        self.root.after(0, lambda s=donnees_extraites_synthese, d=details_data_temp, c=combined_df_temp: self._on_analysis_complete(s, d, c))

    def _update_progress(self, value, text):
        self.progress_bar['value'] = value
        self.status_label.config(text=text)

    def _on_analysis_complete(self, synthese_results, details_results, combined_df):
        self.status_label.config(text="Analyse terminée !")
        self.progress_bar['value'] = 100
        self.df_synthese = pd.DataFrame(synthese_results)
        self.update_treeview(self.tree_synthese, self.df_synthese)
        self.details_data = details_results
        self.combined_df = combined_df
        
        file_options = ["Tous les fichiers"] + list(self.details_data.keys())
        self.file_selector['values'] = file_options
        if file_options:
            self.file_selector.current(0)
            self.display_details()
            
        self.btn_analyser.config(state="normal")
        self.btn_exporter_synthese.config(state="normal" if not self.df_synthese.empty else "disabled")
        
        anomalies_exist = any(check_anomalies(self.details_data[f]["df"]) for f in self.details_data)
        if not self.combined_df.empty:
            anomalies_exist = bool(check_anomalies(self.combined_df)) or anomalies_exist
            
        self.btn_filter_anomalies.config(state="normal" if anomalies_exist else "disabled")
        messagebox.showinfo("Analyse Terminée", f"{len(synthese_results)} fichiers ont été analysés avec succès.")

if __name__ == "__main__":
    try:
        from ttkthemes import ThemedTk
        root = ThemedTk(theme="arc")
    except ImportError:
        root = Tk()
    
    app = ExcelAnalyzerApp(root)
    root.mainloop()