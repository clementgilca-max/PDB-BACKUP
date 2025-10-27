import sys
import subprocess
import importlib
import os
import time
import copy
import json
import zipfile
import uuid
import hashlib
import shutil
import tempfile
import threading
import multiprocessing
import logging
from functools import wraps
from contextlib import contextmanager
from collections import Counter

# UI / Excel
import tkinter as tk
from tkinter import Tk, Toplevel, filedialog, Frame, Button, Label, ttk, Scrollbar, messagebox, font as tkFont, BooleanVar
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# Table
try:
    from tksheet import Sheet
except Exception:
    Sheet = None  # sera géré après installation

# Environnement Windows / COM (optionnel)
IS_WINDOWS = sys.platform.startswith('win')
win32_client = None
pythoncom = None
if IS_WINDOWS:
    try:
        import win32com.client as win32_client
        import pythoncom as pythoncom
    except Exception:
        win32_client = None
        pythoncom = None

# Journalisation
logger = logging.getLogger("PDB_ANALYZER")
logger.setLevel(logging.INFO)
_console = logging.StreamHandler(stream=sys.stdout)
_console.setFormatter(logging.Formatter("%(message)s"))
logger.addHandler(_console)

# Dépendances: install auto (openpyxl, pandas, tksheet requis; pywin32/ttkthemes optionnels)
def check_and_install_dependencies():
    required = {
        'openpyxl': 'openpyxl',
        'pandas': 'pandas',
        'tksheet': 'tksheet',
    }
    optional = {}
    if IS_WINDOWS:
        optional['pywin32'] = 'win32com'
    optional['ttkthemes'] = 'ttkthemes'

    missing_required = [pkg for pkg, mod in required.items() if not importlib.util.find_spec(mod)]
    if missing_required:
        logger.info(f"Installation des paquets nécessaires: {', '.join(missing_required)} ...")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", *missing_required])
            logger.info("Installation des paquets nécessaires terminée.")
        except subprocess.CalledProcessError:
            sys.exit("Installation des dépendances nécessaires échouée. Arrêt du programme.")

    missing_optional = [pkg for pkg, mod in optional.items() if not importlib.util.find_spec(mod)]
    if missing_optional:
        logger.info(f"Paquets optionnels manquants: {', '.join(missing_optional)}. Tentative d'installation...")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", *missing_optional])
            logger.info("Installation des paquets optionnels terminée (si disponible).")
        except subprocess.CalledProcessError:
            logger.warning("Certains paquets optionnels n'ont pas pu être installés. Les fonctions COM/Thèmes seront limitées.")

    # Recharger tksheet si installé à chaud
    global Sheet
    if Sheet is None:
        try:
            from tksheet import Sheet as _Sheet
            Sheet = _Sheet
        except Exception:
            pass

check_and_install_dependencies()

# Couleurs fibres (HEX sans #) et statut (HEX sans #)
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
STATUS_COLORS = {
    "STOCKEE": "ADD8E6",    # Bleu clair
    "EN PASSAGE": "90EE90", # Vert clair
    "EPISSUREE": "FFB6C1"   # Rose clair
}

# Utilitaires
def get_excel_column_name(n):
    name = ''
    while n >= 0:
        n, remainder = divmod(n, 26)
        name = chr(65 + remainder) + name
        n = n - 1
    return name

def trouver_valeur_adjacente(row, start_col_index):
    for i in range(start_col_index + 1, len(row)):
        valeur = row.iloc[i]
        if pd.notna(valeur):
            return valeur, i
    return None, -1

def renommer_doublons_entree_sortie(colonnes):
    counts = Counter(col for col in colonnes if col)
    doublons = {name for name, count in counts.items() if count > 1}
    new_columns, processed_counts = [], Counter()
    for col in colonnes:
        if col in doublons:
            processed_counts[col] += 1
            if processed_counts[col] == 1:
                new_columns.append(f"{col} Entrée")
            elif processed_counts[col] == 2:
                new_columns.append(f"{col} Sortie")
            else:
                new_columns.append(f"{col}_{processed_counts[col]}")
        else:
            new_columns.append(col)
    return new_columns

def generate_color_from_string(text):
    hash_object = hashlib.md5(text.encode())
    hex_color = hash_object.hexdigest()
    return hex_color[:6].upper()

# Export détaillé avec couleurs
def export_details_with_colors(df, file_path):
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
                            color = FIBER_COLORS[int_value]
                            cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
                    except (ValueError, TypeError):
                        pass

                if status_col_idx != -1 and col_idx == status_col_idx and pd.notna(value) and str(value).strip() != "":
                    status_value = str(value).upper().strip()
                    if row_idx in anomalies_data:
                        cell.fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
                    elif status_value in STATUS_COLORS:
                        color = STATUS_COLORS[status_value]
                        cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")

        workbook.save(file_path)
        messagebox.showinfo("Exportation terminée", f"Les données ont été exportées avec succès dans:\n{file_path}")

    except Exception as e:
        messagebox.showerror("Erreur d'exportation", f"Une erreur est survenue lors de l'exportation:\n{e}")

# Détection d’anomalies
def check_anomalies(df):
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
        # Anomalie 1
        for idx, row in df_file.iterrows():
            val_cable_entree = row[cable_entree_col]
            val_cable_sortie = row[cable_sortie_col]
            status_val = str(row[status_col]).upper().strip()
            if pd.notna(val_cable_entree) and str(val_cable_entree).strip() != "" \
               and pd.notna(val_cable_sortie) and str(val_cable_sortie).strip() != "" \
               and status_val == "STOCKEE":
                anomalies[idx] = "Câbles non stockés"

        # Anomalie 2
        for idx, row in df_file.iterrows():
            val_cassette = str(row[cassette_col]).upper().strip()
            val_tube_entree = str(row[tube_entree_col]).strip() if pd.notna(row[tube_entree_col]) else ""
            val_tube_sortie = str(row[tube_sortie_col]).strip() if pd.notna(row[tube_sortie_col]) else ""
            status_val = str(row[status_col]).upper().strip()
            if val_cassette == "FOND DE BOITE" and val_tube_entree and val_tube_entree == val_tube_sortie and status_val != "EN PASSAGE":
                anomalies[idx] = "Tube/Gaine non en passage (Fond de boite)"

        # Anomalie 3
        fond_de_boite_lignes = df_file[df_file[cassette_col].str.upper().str.contains("FOND DE BOITE", na=False)]
        if not fond_de_boite_lignes.empty:
            capacite_sorties = df_file[pd.notna(df_file[capacite_sortie_col])][capacite_sortie_col].unique()
            for idx, row in fond_de_boite_lignes.iterrows():
                val_capacite_entree = str(row[capacite_entree_col]).strip() if pd.notna(row[capacite_entree_col]) else ""
                status_val = str(row[status_col]).upper().strip()
                if val_capacite_entree in capacite_sorties and status_val != "EN PASSAGE":
                    anomalies[idx] = "Capacité identique, statut incorrect"

        # Anomalie 4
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

# Réparation avancée (COM + patch styles + Pandas)
XL_NORMAL = 0
XL_REPAIR = 1
XL_EXTRACT = 2

@contextmanager
def com_initialized():
    token = None
    if pythoncom is not None:
        try:
            pythoncom.CoInitialize()
            token = True
        except Exception:
            token = None
    try:
        yield
    finally:
        if pythoncom is not None and token:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

def retry(exceptions, tries=3, delay=0.4, backoff=1.8):
    def decorator(func):
        @wraps(func)
        def wrapper(*args, **kwargs):
            t = tries
            d = delay
            last = None
            while t > 0:
                try:
                    return func(*args, **kwargs)
                except exceptions as e:
                    last = e
                    time.sleep(d)
                    d *= backoff
                    t -= 1
            if last:
                raise last
        return wrapper
    return decorator

@retry((Exception,), tries=3, delay=0.4, backoff=1.8)
def _com_open(excel_app, path, CorruptLoad=XL_NORMAL, ReadOnly=False, UpdateLinks=False):
    return excel_app.Workbooks.Open(path, CorruptLoad=CorruptLoad, ReadOnly=ReadOnly, UpdateLinks=UpdateLinks)

def _copy_to_local_temp(src_path):
    base = os.path.basename(src_path)
    tmp_dir = os.path.join(tempfile.gettempdir(), "pdb_repair_" + uuid.uuid4().hex)
    os.makedirs(tmp_dir, exist_ok=True)
    local_path = os.path.join(tmp_dir, base)
    shutil.copy2(src_path, local_path)
    return tmp_dir, local_path

def _bring_back_and_cleanup(local_path, original_path, tmp_dir):
    tmp_out = original_path + ".repaired.tmp"
    shutil.copy2(local_path, tmp_out)
    shutil.move(tmp_out, original_path)
    try:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    except Exception:
        pass

def _replace_styles_with_minimal(xlsx_in, xlsx_out):
    minimal_styles = b'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font/></fonts>
  <fills count="1"><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf xfId="0"/></cellXfs>
</styleSheet>'''
    with zipfile.ZipFile(xlsx_in, 'r') as zin, zipfile.ZipFile(xlsx_out, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/styles.xml":
                zout.writestr(item, minimal_styles)
            else:
                zout.writestr(item, data)

def repair_with_pandas(filepath):
    backup_path = filepath + ".backup"
    try:
        shutil.copy2(filepath, backup_path)
        all_sheets = pd.read_excel(filepath, sheet_name=None, engine='openpyxl')
        with pd.ExcelWriter(filepath, engine='openpyxl', mode='w') as writer:
            for sheet_name, df in all_sheets.items():
                df.to_excel(writer, sheet_name=sheet_name, index=False)
        if os.path.exists(backup_path):
            os.remove(backup_path)
        return True, "Réparé avec pandas"
    except Exception as e:
        if os.path.exists(backup_path):
            try:
                shutil.copy2(backup_path, filepath)
                os.remove(backup_path)
            except Exception:
                pass
        return False, f"Échec pandas: {str(e)[:90]}"

def repair_and_process_with_excel(filepath):
    if not IS_WINDOWS or not win32_client:
        raise RuntimeError("Excel COM non disponible")

    with com_initialized():
        tmp_dir, local_path = _copy_to_local_temp(filepath)
        excel_app = None
        backup_path = local_path + ".backup"
        try:
            shutil.copy2(local_path, backup_path)
        except Exception:
            pass
        try:
            excel_app = win32_client.Dispatch("Excel.Application")
            excel_app.Visible = False
            excel_app.DisplayAlerts = False
            excel_app.AlertBeforeOverwriting = False

            try:
                wb = _com_open(excel_app, local_path, CorruptLoad=XL_REPAIR, ReadOnly=False, UpdateLinks=False)
                wb.Save()
                wb.Close()
            except Exception as save_error1:
                try:
                    wb = _com_open(excel_app, local_path, CorruptLoad=XL_EXTRACT, ReadOnly=True, UpdateLinks=False)
                    temp_extracted = local_path + ".extracted.xlsx"
                    wb.SaveAs(temp_extracted, FileFormat=51)
                    wb.Close()
                    shutil.move(temp_extracted, local_path)
                except Exception as save_error2:
                    if os.path.exists(backup_path):
                        try:
                            shutil.copy2(backup_path, local_path)
                        except Exception:
                            pass
                    raise Exception(f"Excel COM échec: Repair={str(save_error1)[:80]} | Extract={str(save_error2)[:80]}")

            # test lecture
            try:
                _ = openpyxl.load_workbook(local_path, data_only=True)
            except Exception:
                pass

            _bring_back_and_cleanup(local_path, filepath, tmp_dir)
            return f"Succès réparation Excel COM: {os.path.basename(filepath)}"
        finally:
            if excel_app:
                try:
                    excel_app.Quit()
                except Exception:
                    pass
            try:
                if os.path.exists(backup_path):
                    os.remove(backup_path)
            except Exception:
                pass

def repair_file_comprehensive(filepath):
    filename = os.path.basename(filepath)
    # 1) Excel COM
    if IS_WINDOWS and win32_client:
        try:
            return repair_and_process_with_excel(filepath)
        except Exception as e:
            excel_msg = str(e)[:160]
    else:
        excel_msg = "Excel COM non disponible"

    # 2) Patch styles.xml
    try:
        tmp_dir, local_path = _copy_to_local_temp(filepath)
        patched_path = os.path.join(tmp_dir, "patched.xlsx")
        _replace_styles_with_minimal(local_path, patched_path)

        # test lecture
        _ = openpyxl.load_workbook(patched_path, data_only=True)

        _bring_back_and_cleanup(patched_path, filepath, tmp_dir)
        return f"Succès patch styles.xml: {filename}"
    except Exception as e:
        patch_msg = str(e)[:160]

    # 3) Pandas
    ok, msg = repair_with_pandas(filepath)
    if ok:
        return f"Succès pandas: {filename}"
    else:
        pandas_msg = msg

    return f"ERREUR (réparation échouée) {filename}: Excel={excel_msg} | PatchStyles={patch_msg} | Pandas={pandas_msg}"

# Application codes couleurs (simple, sur des colonnes connues)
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

# Fusion rapide via Excel COM (silencieux si demandé)
def fusionner_fichiers_rapide(folder_path, sheet_name_to_find, output_filename_base, silent=False, status_cb=None):
    if not IS_WINDOWS or not win32_client:
        msg = "Fusion rapide indisponible: Excel COM manquant."
        if silent:
            logger.warning(msg)
        else:
            messagebox.showwarning("Fusion", msg)
        return

    with com_initialized():
        excel = None
        wb_dest = None
        temp_path = None
        try:
            excel = win32_client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.ScreenUpdating = False
            excel.DisplayAlerts = False
            wb_dest = excel.Workbooks.Add()

            output_path = os.path.join(folder_path, f"{output_filename_base}.xlsx")
            if os.path.exists(output_path):
                try:
                    os.remove(output_path)
                except PermissionError:
                    msg = f"Impossible d'écraser le fichier:\n{output_path}\nFermez-le puis réessayez."
                    if silent:
                        logger.error(msg)
                    else:
                        messagebox.showerror("Erreur", msg)
                    return

            ws_index = wb_dest.Sheets(1)
            ws_index.Name = "Index"
            ws_index.Cells.Clear()
            ws_index.Range("A1").Value = "Sommaire des feuilles"
            ws_index.Range("A1").Font.Bold = True
            ws_index.Range("A1").Font.Size = 14
            index_row = 2

            files = [f for f in os.listdir(folder_path) if f.lower().endswith(('.xls', '.xlsx')) and not f.startswith('~')]
            target_name_clean = sheet_name_to_find.strip().lower()
            feuilles_copiees = 0
            fichiers_ignores = 0

            for i, filename in enumerate(files):
                if status_cb:
                    status_cb(f"Fusion: {filename} ({i+1}/{len(files)})")
                filepath = os.path.abspath(os.path.join(folder_path, filename))
                try:
                    wb_source = _com_open(excel, filepath, ReadOnly=True, UpdateLinks=False)
                    ws_source = None
                    for sheet in wb_source.Sheets:
                        try:
                            if sheet.Name.strip().lower() == target_name_clean:
                                ws_source = sheet
                                break
                        except Exception:
                            continue

                    if ws_source:
                        feuilles_copiees += 1
                        nom_onglet = os.path.splitext(filename)[0].replace("BoiteDeProtection_", "")
                        ws_copied = wb_dest.Sheets.Add(After=wb_dest.Sheets(wb_dest.Sheets.Count))
                        try:
                            ws_copied.Name = nom_onglet[:31] if nom_onglet else f"Onglet_{feuilles_copiees}"
                        except Exception:
                            ws_copied.Name = f"Onglet_{feuilles_copiees}"

                        ws_source.UsedRange.Copy(ws_copied.Range("A1"))
                        ws_index.Hyperlinks.Add(Anchor=ws_index.Range(f"A{index_row}"), Address="", SubAddress=f"'{ws_copied.Name}'!A1", TextToDisplay=ws_copied.Name)
                        index_row += 1
                        ws_copied.Hyperlinks.Add(Anchor=ws_copied.Range("A1"), Address="", SubAddress="'Index'!A1", TextToDisplay="Retour à l'Index")
                    wb_source.Close(SaveChanges=False)
                except Exception:
                    fichiers_ignores += 1
                    continue

            if feuilles_copiees > 0:
                try:
                    ws_index.Move(Before=wb_dest.Sheets(1))
                except Exception:
                    pass
                nom_fichier_sortie = os.path.basename(output_path)
                temp_path = os.path.join(tempfile.gettempdir(), f"~temp_{nom_fichier_sortie}")
                try:
                    if os.path.exists(temp_path):
                        os.remove(temp_path)
                except Exception:
                    pass

                wb_dest.SaveAs(temp_path)
                wb_dest.Close(SaveChanges=False)
                excel.Quit()
                excel = None

                shutil.move(temp_path, output_path)
                msg = f"{feuilles_copiees} onglet(s) fusionnés. Fichier créé:\n{output_path}"
                if fichiers_ignores:
                    msg += f"\n{fichiers_ignores} fichier(s) ignoré(s)."
                if silent:
                    logger.info(msg)
                else:
                    messagebox.showinfo("Fusion", msg)
            else:
                warn = f"Aucun onglet '{sheet_name_to_find}' trouvé."
                if silent:
                    logger.warning(warn)
                else:
                    messagebox.showwarning("Fusion", warn)

        except Exception as e:
            err = f"Erreur fusion: {e}"
            if silent:
                logger.error(err)
            else:
                messagebox.showerror("Fusion", err)
        finally:
            if wb_dest:
                try:
                    wb_dest.Close(SaveChanges=False)
                except Exception:
                    pass
            if excel:
                try:
                    excel.Quit()
                except Exception:
                    pass
            if temp_path and os.path.exists(temp_path):
                try:
                    os.remove(temp_path)
                except Exception:
                    pass

# Rapport Routes Telecom (openpyxl) + affichage
def rapport_routes_telecom(folder_path):
    """
    Retourne des lignes sous la forme:
    [filename, sheet_name, row_num, cassette_value(A), position_value(B), sro_tdi_value]
    """
    results = []
    files = [os.path.join(folder_path, f) for f in os.listdir(folder_path)
             if f.lower().endswith(('.xls', '.xlsx')) and not f.startswith('~')]
    for fp in files:
        filename = os.path.basename(fp)
        try:
            wb = openpyxl.load_workbook(fp, data_only=True)
            sheet_name = None
            # choisir 'Liste des routes Telecom' si dispo, sinon ignorer
            for s in wb.sheetnames:
                if s.strip().lower() == "liste des routes telecom":
                    sheet_name = s
                    break
            if not sheet_name:
                continue
            ws = wb[sheet_name]
            # trouver ligne départ col B == "1"
            start_row = -1
            for row_idx, cell in enumerate(ws['B'][:1000], 1):
                if str(cell.value).strip() == "1":
                    start_row = row_idx
                    break
            if start_row == -1:
                results.append([filename, sheet_name, "N/A", "N/A", "N/A", "Ligne de départ (col B='1') non trouvée."])
                continue
            for row_num, row in enumerate(ws.iter_rows(min_row=start_row), start=start_row):
                if all(c.value is None for c in row):
                    continue
                cassette_value = ws.cell(row=row_num, column=1).value  # Col A
                position_value = ws.cell(row=row_num, column=2).value  # Col B
                sro_tdi_value = "NON TROUVÉ"
                for cell in row:
                    val = str(cell.value or "").strip().upper()
                    if val.startswith("SRO") or val.startswith("TDI"):
                        sro_tdi_value = cell.value
                        break
                results.append([filename, ws.title, row_num, cassette_value, position_value, sro_tdi_value])
        except Exception as e:
            results.append([filename, "Général", "N/A", "N/A", "N/A", f"Erreur: {e}"])
    return results

def show_telecom_report_window(root, report_rows, title_suffix, folder_path):
    if not report_rows:
        messagebox.showinfo("Information", "Aucune donnée 'Routes Telecom' trouvée.")
        return
    top = Toplevel(root)
    top.title(f"Rapport Complet Routes Telecom - {title_suffix}")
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

    # Style lisible
    style = ttk.Style(top)
    style.configure("Treeview", font=("Segoe UI", 10))
    style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))

    tree_scroll_y = Scrollbar(frame)
    tree_scroll_y.pack(side="right", fill="y")
    tree_scroll_x = Scrollbar(frame, orient="horizontal")
    tree_scroll_x.pack(side="bottom", fill="x")

    cols = ["Fichier", "Ligne", "Cassette", "Position (Col B)", "Statut SRO/TDI"]
    tree = ttk.Treeview(
        frame,
        columns=cols,
        show="headings",
        yscrollcommand=tree_scroll_y.set,
        xscrollcommand=tree_scroll_x.set
    )
    tree.pack(fill="both", expand=True)

    for c in cols:
        tree.heading(c, text=c)
        if c == "Fichier":
            tree.column(c, anchor="w", width=260)
        elif c == "Statut SRO/TDI":
            tree.column(c, anchor="w", width=240)
        else:
            tree.column(c, anchor="w", width=160)

    tree_scroll_y.config(command=tree.yview)
    tree_scroll_x.config(command=tree.xview)

    # Tags de style
    tree.tag_configure("pair", background="#F9F9F9")
    tree.tag_configure("impair", background="#FFFFFF")
    tree.tag_configure("sro", background="#C8E6C9")        # vert clair
    tree.tag_configure("tdi", background="#BBDEFB")        # bleu clair
    tree.tag_configure("nontrouve", background="#FFCDD2")  # rouge clair

    # Insertion avec zébrage et couleur selon statut
    for i, r in enumerate(report_rows):
        display_row = [
            r[0].replace("BoiteDeProtection_", ""),  # Fichier
            r[2],  # Ligne
            r[3],  # Cassette (A)
            r[4],  # Position (B)
            r[5],  # Statut
        ]
        tags = []
        tags.append("pair" if i % 2 == 0 else "impair")
        statut = str(r[5]).upper()
        if "SRO" in statut:
            tags.append("sro")
        elif "TDI" in statut:
            tags.append("tdi")
        elif "NON TROUVÉ" in statut or "NON TROUVE" in statut:
            tags.append("nontrouve")

        tree.insert("", "end", values=display_row, tags=tuple(tags))

# Contrôle des tubes (basé sur la sheet 'Liste des Cassettes'), via openpyxl
def controle_tubes_from_files(folder_path):
    results = []
    files = [os.path.join(folder_path, f) for f in os.listdir(folder_path)
             if f.lower().endswith(('.xls', '.xlsx')) and not f.startswith('~')]
    for fp in files:
        filename = os.path.basename(fp)
        try:
            wb = openpyxl.load_workbook(fp, data_only=True)
            sheet_name = None
            for s in wb.sheetnames:
                if s.strip().lower() == "liste des cassettes":
                    sheet_name = s
                    break
            if not sheet_name:
                continue
            ws = wb[sheet_name]
            # indices colonnes par défaut: C(cap), E(cable), F(tube), H(fibre)
            col_map = {'cap': 3, 'cable': 5, 'tube': 6, 'fibre': 8}
            dict_cables = {}
            # ignorer la première ligne (souvent entêtes), parcours brut
            for row in ws.iter_rows(min_row=2, values_only=True):
                cable = row[col_map['cable']-1] if len(row) >= col_map['cable'] else None
                if cable:
                    cable = str(cable).strip()
                    cap_val   = row[col_map['cap']-1] if len(row) >= col_map['cap'] else 0
                    fibre_val = row[col_map['fibre']-1] if len(row) >= col_map['fibre'] else 0
                    tube_val  = row[col_map['tube']-1] if len(row) >= col_map['tube'] else 0
                    try:
                        cap = int(float(cap_val or 0))
                        nb_fibre = int(float(fibre_val or 0))
                        nb_tube = int(float(tube_val or 0))
                    except Exception:
                        continue
                    if cap > 0 and nb_fibre > 0 and nb_tube > 0:
                        if cable not in dict_cables:
                            dict_cables[cable] = {"Capacite": cap, "FibreMax": 0, "Tubes": set()}
                        dict_cables[cable]["FibreMax"] = max(dict_cables[cable]["FibreMax"], nb_fibre)
                        dict_cables[cable]["Tubes"].add(nb_tube)
            for cable, data in dict_cables.items():
                cap, nb_fibre = data["Capacite"], data["FibreMax"]
                nb_tube_attendu = cap // nb_fibre if nb_fibre > 0 else 0
                tubes_manquants = [str(t) for t in range(1, nb_tube_attendu + 1) if t not in data["Tubes"]]
                controle = "OK" if not tubes_manquants else "Manque tube(s) " + ", ".join(tubes_manquants)
                results.append([filename, "Données", cable, cap, nb_fibre, controle])
        except Exception as e:
            results.append([filename, "Général", "N/A", "N/A", f"Erreur: {e}"])
    return results

def show_tubes_control_window(root, results, title_suffix, folder_path):
    if not results:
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
    tree_scroll_y = Scrollbar(frame)
    tree_scroll_y.pack(side="right", fill="y")
    tree_scroll_x = Scrollbar(frame, orient="horizontal")
    tree_scroll_x.pack(side="bottom", fill="x")
    cols = ["Nom du Fichier", "Position", "Câble", "Capacité", "Fibre Max", "Contrôle Tubes"]
    tree = ttk.Treeview(frame, columns=cols, show="headings", yscrollcommand=tree_scroll_y.set, xscrollcommand=tree_scroll_x.set)
    tree.pack(fill="both", expand=True)
    for c in cols:
        tree.heading(c, text=c)
        tree.column(c, anchor="w", width=180 if c in ("Nom du Fichier", "Contrôle Tubes") else 120)
    tree_scroll_y.config(command=tree.yview)
    tree_scroll_x.config(command=tree.xview)

    for r in results:
        display_row = [r[0].replace("BoiteDeProtection_", ""), r[1], r[2], r[3], r[4], r[5]]
        tree.insert("", "end", values=display_row)

# Application principale (votre app + intégration des outils)
class ExcelAnalyzerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Analyseur de Fichiers Excel v3.1 (Intégré)")
        # Plein écran ou grande taille
        self.root.update_idletasks()
        try:
            if sys.platform.startswith('win'):
                self.root.state('zoomed')
            else:
                self.root.attributes('-zoomed', True)
        except Exception:
            self.root.geometry("1400x900")
        self.root.minsize(1200, 800)

        self.main_frame = Frame(self.root, padx=10, pady=10)
        self.main_frame.pack(fill="both", expand=True)

        # Bandeau de contrôle
        control_frame = Frame(self.main_frame)
        control_frame.pack(fill="x", pady=5)
        self.btn_analyser = Button(control_frame, text="1. Sélectionner un dossier et Lancer l'Analyse", command=self.start_analysis_process)
        self.btn_analyser.pack(side="left", padx=10)

        # Outils Dossier intégrés
        self.btn_reparer = Button(control_frame, text="Réparer fichiers (multi-méthodes)", command=self.start_repair_process)
        self.btn_reparer.pack(side="left", padx=5)
        self.btn_couleurs = Button(control_frame, text="Appliquer Codes Couleurs", command=self.start_colorize_process)
        self.btn_couleurs.pack(side="left", padx=5)
        self.btn_fusion_cass = Button(control_frame, text="Fusion 'Liste des Cassettes'", command=lambda: self.start_fusion_process("Liste des Cassettes", "Fusion_Liste_des_Cassettes"))
        self.btn_fusion_cass.pack(side="left", padx=5)
        self.btn_fusion_tel = Button(control_frame, text="Fusion 'Liste des routes Telecom'", command=lambda: self.start_fusion_process("Liste des routes Telecom", "Fusion_Liste_des_Routes_Telecom"))
        self.btn_fusion_tel.pack(side="left", padx=5)

        self.btn_ctrl_tubes = Button(control_frame, text="Contrôle des Tubes (fenêtre)", command=self.start_tubes_control_process)
        self.btn_ctrl_tubes.pack(side="left", padx=5)
        self.btn_rapport_tel = Button(control_frame, text="Rapport Routes Telecom (fenêtre)", command=self.start_telecom_report_process)
        self.btn_rapport_tel.pack(side="left", padx=5)

        # Statut + Progress
        self.status_label = Label(control_frame, text="Prêt.")
        self.status_label.pack(side="left", padx=10)
        self.progress_bar = ttk.Progressbar(control_frame, orient="horizontal", length=300, mode="determinate")
        self.progress_bar.pack(side="left", padx=10, fill="x", expand=True)

        # Synthèse
        synthese_frame = Frame(self.main_frame)
        synthese_frame.pack(fill="x", pady=5)
        Label(synthese_frame, text="Tableau de Synthèse", font=("Helvetica", 14, "bold")).pack(side="left")
        self.btn_exporter_synthese = Button(synthese_frame, text="Exporter la synthèse", command=self.export_synthese)
        self.btn_exporter_synthese.pack(side="right")
        self.btn_exporter_synthese.config(state="disabled")
        self.tree_synthese = self.create_treeview(self.main_frame)

        # Détails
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
        if Sheet is None:
            Label(self.sheet_details_frame, text="tksheet introuvable. Relancez après installation.").pack()
            self.sheet_details = None
        else:
            self.sheet_details = Sheet(self.sheet_details_frame)
            self.sheet_details.enable_bindings()
            self.sheet_details.pack(fill="both", expand=True)

        # Données
        self.details_data = {}
        self.combined_df = pd.DataFrame()
        self.df_synthese = pd.DataFrame()
        self.current_df_to_export = None

        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

    # UI helpers
    def on_closing(self):
        self.root.destroy()

    def set_status(self, text):
        self.status_label.config(text=text)
        self.status_label.update_idletasks()

    def set_progress(self, value):
        self.progress_bar['value'] = value
        self.progress_bar.update_idletasks()

    def create_treeview(self, parent):
        tree_frame = Frame(parent)
        tree_frame.pack(fill="x", expand=True, pady=5)
        tree_scroll_y = Scrollbar(tree_frame)
        tree_scroll_y.pack(side="right", fill="y")
        tree_scroll_x = Scrollbar(tree_frame, orient="horizontal")
        tree_scroll_x.pack(side="bottom", fill="x")
        tree = ttk.Treeview(tree_frame, yscrollcommand=tree_scroll_y.set, xscrollcommand=tree_scroll_x.set, show="headings")
        tree.pack(fill="x", expand=True)
        tree_scroll_y.config(command=tree.yview)
        tree_scroll_x.config(command=tree.xview)
        return tree

    def update_treeview(self, tree, df):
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
            tree.heading(col, text=col)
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
        for col_index, col in enumerate(sheet.headers()):
            max_width = font.measure(col)
            for row in sheet_data:
                cell_val = str(row[col_index]) if col_index < len(row) else ""
                w = font.measure(cell_val)
                if w > max_width:
                    max_width = w
            widths.append(min(500, max_width + 20))
        sheet.set_column_widths(widths)

    def update_tksheet(self, sheet, df):
        if sheet is None:
            return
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
                # On laisse le bouton d'anomalies actif pour pouvoir décocher
                self.btn_filter_anomalies.config(state="normal")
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
        anomalies_col_idx = df_for_display.columns.get_loc('Type d\'anomalie') if 'Type d\'anomalie' in df_for_display.columns else -1

        if 'Nom du fichier' in df_for_display.columns:
            file_colors = {fn: "#" + generate_color_from_string(fn) for fn in df_for_display['Nom du fichier'].unique()}
            file_col_idx = df_for_display.columns.get_loc('Nom du fichier')
        else:
            file_colors, file_col_idx = {}, -1

        for row_idx, row in df_for_display.iterrows():
            base_row = df_for_display.index.get_loc(row_idx)
            for col_idx in cols_to_color_fiber:
                value = row.iloc[col_idx]
                if pd.notna(value):
                    try:
                        int_value = int(value)
                        if int_value in FIBER_COLORS:
                            hex_color = "#" + FIBER_COLORS[int_value]
                            sheet.highlight_cells(row=base_row, column=col_idx, bg=hex_color, fg='black', redraw=False)
                    except (ValueError, TypeError):
                        continue

            if status_col_idx != -1:
                if row_idx in anomalies_map:
                    sheet.highlight_cells(row=base_row, column=status_col_idx, bg="#FF0000", fg='white', redraw=False)
                    if anomalies_col_idx != -1:
                        sheet.highlight_cells(row=base_row, column=anomalies_col_idx, bg="#FF0000", fg='white', redraw=False)
                else:
                    status_value = str(row.iloc[status_col_idx]).upper().strip()
                    if status_value in STATUS_COLORS:
                        hex_color = "#" + STATUS_COLORS[status_value]
                        sheet.highlight_cells(row=base_row, column=status_col_idx, bg=hex_color, fg='black', redraw=False)

            if file_col_idx != -1:
                file_name = row.iloc[file_col_idx]
                hex_color = file_colors.get(file_name, "#FFFFFF")
                sheet.highlight_cells(row=base_row, column=file_col_idx, bg=hex_color, redraw=False)

        sheet.redraw()
        self.auto_resize_tksheet(sheet)
        self.btn_exporter_details.config(state="normal" if sheet.get_total_rows() > 0 else "disabled")
        # IMPORTANT: on laisse le bouton d'anomalies activé dès qu'il y a des données
        self.btn_filter_anomalies.config(state="normal")

    def toggle_anomaly_filter(self):
        self.display_details()

    def display_details(self, event=None):
        selected_file = self.file_selector.get()
        if selected_file == "Tous les fichiers":
            self.update_tksheet(self.sheet_details, self.combined_df)
        elif selected_file in self.details_data:
            data = self.details_data[selected_file]
            self.update_tksheet(self.sheet_details, data["df"])

    # Exports
    def export_synthese(self):
        if self.df_synthese is None or self.df_synthese.empty:
            messagebox.showwarning("Exportation impossible", "Le tableau de synthèse est vide.")
            return
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Fichiers Excel", "*.xlsx")], title="Enregistrer la synthèse")
        if not file_path:
            return
        try:
            self.df_synthese.to_excel(file_path, index=False)
            messagebox.showinfo("Exportation terminée", f"La synthèse a été exportée avec succès dans:\n{file_path}")
        except Exception as e:
            messagebox.showerror("Erreur d'exportation", f"Erreur lors de l'exportation:\n{e}")

    def export_details(self):
        if self.current_df_to_export is None or self.current_df_to_export.empty:
            messagebox.showwarning("Exportation impossible", "Aucune donnée de détails à exporter.")
            return
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Fichiers Excel", "*.xlsx")], title="Enregistrer les détails")
        if not file_path:
            return
        export_details_with_colors(self.current_df_to_export, file_path)

    # Analyse (votre pipeline)
    def start_analysis_process(self):
        dossier_selectionne = filedialog.askdirectory(title="Sélectionnez le dossier contenant les fichiers Excel")
        if not dossier_selectionne:
            return
        self.start_analysis_thread(dossier_selectionne)

    def start_analysis_thread(self, dossier_selectionne):
        self.btn_analyser.config(state="disabled")
        self.set_status("Démarrage de l'analyse...")
        self.set_progress(0)
        threading.Thread(target=self._analysis_worker, args=(dossier_selectionne,), daemon=True).start()

    def _analysis_worker(self, dossier_selectionne):
        fichiers_a_traiter = [f for f in os.listdir(dossier_selectionne) if f.lower().endswith('.xlsx') and not f.startswith('~$')]
        total_files = len(fichiers_a_traiter)
        if total_files == 0:
            self.root.after(0, lambda: (self.set_status("Aucun fichier .xlsx trouvé."), self.btn_analyser.config(state="normal")))
            return

        donnees_extraites_synthese, details_data_temp, combined_df_temp = [], {}, pd.DataFrame()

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
                                if v is not None:
                                    point_technique, cellule_pt = v, f"{get_excel_column_name(idx)}{index + 1}"
                            if "boite de protection" in text:
                                v, idx = trouver_valeur_adjacente(row, col_index)
                                if v is not None:
                                    boite_protection, cellule_bp = v, f"{get_excel_column_name(idx)}{index + 1}"
                donnees_extraites_synthese.append({
                    "Fichier": nom_fichier, "Cassettes": nombre_cassettes, "Câbles": len(cables_uniques),
                    "Fibres Entrée": nb_fibres_entree, "Fibres Sortie": nb_fibres_sortie,
                    "PT": point_technique, "Cellule PT": cellule_pt, "BP": boite_protection, "Cellule BP": cellule_bp
                })

                header_indices = df[df.iloc[:, 0].astype(str).str.strip() == "Position"].index.tolist()
                header_row_index = header_indices[0] if header_indices else -1

                if header_row_index != -1 and header_row_index > 0:
                    header_df = df.iloc[header_row_index-1:header_row_index+1].copy().fillna('').astype(str)
                    for r in range(header_df.shape[0]):
                        last_val = ''
                        for c in range(header_df.shape[1]):
                            if header_df.iat[r, c].strip() != '':
                                last_val = header_df.iat[r, c]
                            else:
                                header_df.iat[r, c] = last_val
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
                try:
                    workbook.close()
                except Exception:
                    pass

        self.root.after(0, lambda s=donnees_extraites_synthese, d=details_data_temp, c=combined_df_temp: self._on_analysis_complete(s, d, c))

    def _on_analysis_complete(self, synthese_results, details_results, combined_df):
        self.set_status("Analyse terminée !")
        self.set_progress(100)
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

        # Active le bouton anomalies si des données existent (même si aucune anomalie trouvée)
        has_any_details = False
        for fn, data in self.details_data.items():
            df = data.get("df")
            if df is not None and not df.empty:
                has_any_details = True
                break
        if not has_any_details and not self.combined_df.empty:
            has_any_details = True

        self.btn_filter_anomalies.config(state="normal" if has_any_details else "disabled")
        messagebox.showinfo("Analyse Terminée", f"{len(synthese_results)} fichiers ont été analysés avec succès.")

    # Outils dossier intégrés (réparer / coloriser / fusion / rapports)
    def start_repair_process(self):
        folder = filedialog.askdirectory(title="Sélectionnez un dossier à réparer")
        if not folder:
            return
        threading.Thread(target=self._repair_worker, args=(folder,), daemon=True).start()

    def _repair_worker(self, folder):
        files = [f for f in os.listdir(folder) if f.lower().endswith(('.xls', '.xlsx')) and not f.startswith('~')]
        total = len(files)
        repaired = 0
        failed = 0
        ok = 0
        for i, name in enumerate(files):
            self.root.after(0, lambda p=((i+1)/max(1, total))*100, n=name: (self.set_progress(p), self.set_status(f"Réparation: {n}")))
            path = os.path.join(folder, name)
            try:
                # test lecture
                openpyxl.load_workbook(path).close()
                ok += 1
            except Exception as e:
                if any(s in str(e).lower() for s in ["invalid xml", "stylesheet", "corrupt", "corrupted"]):
                    try:
                        msg = repair_file_comprehensive(path)
                        if msg.lower().startswith("succès"):
                            repaired += 1
                        else:
                            failed += 1
                    except Exception:
                        failed += 1
                else:
                    failed += 1
        self.root.after(0, lambda: messagebox.showinfo("Réparation", f"OK: {ok}\nRéparés: {repaired}\nÉchecs: {failed}"))

    def start_colorize_process(self):
        folder = filedialog.askdirectory(title="Sélectionnez le dossier pour appliquer les codes couleurs")
        if not folder:
            return
        threading.Thread(target=self._colorize_worker, args=(folder,), daemon=True).start()

    def _colorize_worker(self, folder):
        files = [f for f in os.listdir(folder) if f.lower().endswith('.xlsx') and not f.startswith('~')]
        total = len(files)
        done = 0
        for i, name in enumerate(files):
            self.root.after(0, lambda p=((i+1)/max(1, total))*100, n=name: (self.set_progress(p), self.set_status(f"Colorisation: {n}")))
            path = os.path.join(folder, name)
            try:
                appliquer_couleurs_fichier(path, colonnes_cibles=["F", "G", "H", "I", "K", "L", "M", "N"])
                done += 1
            except Exception:
                pass
        self.root.after(0, lambda: messagebox.showinfo("Colorisation", f"Fichiers traités: {done}/{total}"))

    def start_fusion_process(self, sheet_name, output_base):
        folder = filedialog.askdirectory(title=f"Sélectionnez le dossier à fusionner ({sheet_name})")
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
        folder = filedialog.askdirectory(title="Sélectionnez le dossier pour le Contrôle des Tubes")
        if not folder:
            return
        threading.Thread(target=self._tubes_worker, args=(folder,), daemon=True).start()

    def _tubes_worker(self, folder):
        self.root.after(0, lambda: (self.set_progress(0), self.set_status("Contrôle des Tubes...")))
        results = controle_tubes_from_files(folder)
        self.root.after(0, lambda: (show_tubes_control_window(self.root, results, os.path.basename(folder), folder),
                                    self.set_status("Contrôle des Tubes terminé."), self.set_progress(100)))

    def start_telecom_report_process(self):
        folder = filedialog.askdirectory(title="Sélectionnez le dossier pour le Rapport Routes Telecom")
        if not folder:
            return
        threading.Thread(target=self._telecom_worker, args=(folder,), daemon=True).start()

    def _telecom_worker(self, folder):
        self.root.after(0, lambda: (self.set_progress(0), self.set_status("Rapport Telecom...")))
        results = rapport_routes_telecom(folder)
        self.root.after(0, lambda: (show_telecom_report_window(self.root, results, os.path.basename(folder), folder),
                                    self.set_status("Rapport Telecom terminé."), self.set_progress(100)))

if __name__ == "__main__":
    try:
        from ttkthemes import ThemedTk
        root = ThemedTk(theme="arc")
    except Exception:
        root = Tk()
    app = ExcelAnalyzerApp(root)
    root.mainloop()