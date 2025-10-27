import os
import openpyxl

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
            for s in wb.sheetnames:
                if s.strip().lower() == "liste des routes telecom":
                    sheet_name = s
                    break
            if not sheet_name:
                continue
            ws = wb[sheet_name]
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
            col_map = {'cap': 3, 'cable': 5, 'tube': 6, 'fibre': 8}
            dict_cables = {}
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