import os
import shutil
import tempfile
import logging
from tkinter import messagebox
from utils import IS_WINDOWS, win32_client, com_initialized, retry, LOGGER_NAME

logger = logging.getLogger(LOGGER_NAME)

@retry((Exception,), tries=2, delay=0.2, backoff=1.5)
def _com_open(excel_app, path, **kwargs):
    return excel_app.Workbooks.Open(path, **kwargs)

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