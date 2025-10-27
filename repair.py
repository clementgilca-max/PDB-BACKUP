import os
import shutil
import tempfile
import zipfile
import pandas as pd
import openpyxl
from utils import IS_WINDOWS, win32_client, com_initialized, retry, LOGGER_NAME
import logging

logger = logging.getLogger(LOGGER_NAME)

XL_NORMAL = 0
XL_REPAIR = 1
XL_EXTRACT = 2

@retry((Exception,), tries=3, delay=0.4, backoff=1.8)
def _com_open(excel_app, path, CorruptLoad=XL_NORMAL, ReadOnly=False, UpdateLinks=False):
    return excel_app.Workbooks.Open(path, CorruptLoad=CorruptLoad, ReadOnly=ReadOnly, UpdateLinks=UpdateLinks)

def _copy_to_local_temp(src_path):
    base = os.path.basename(src_path)
    tmp_dir = os.path.join(tempfile.gettempdir(), "pdb_repair_" + next(tempfile._get_candidate_names()))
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
    if win32_client:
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