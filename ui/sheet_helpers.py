from typing import Optional
try:
    from tksheet import Sheet
except Exception:
    Sheet = None  # type: ignore

def create_sheet(parent) -> Optional["Sheet"]:
    if Sheet is None:
        return None
    s = Sheet(parent)
    s.enable_bindings((
        "single_select", "row_select", "column_select", "drag_select",
        "column_width_resize", "row_height_resize", "arrowkeys",
        "right_click_popup_menu", "rc_select", "copy", "cut", "paste",
        "delete", "edit_cell", "undo", "redo",
    ))
    return s

def freeze_sheet(sheet, rows=1, cols=1):
    # Compat pour différentes versions de tksheet
    for meth in ("frozen_rows", "freeze_rows", "set_frozen_rows"):
        if hasattr(sheet, meth):
            try:
                getattr(sheet, meth)(rows)
                break
            except Exception:
                pass
    for meth in ("frozen_columns", "freeze_columns", "set_frozen_columns"):
        if hasattr(sheet, meth):
            try:
                getattr(sheet, meth)(cols)
                break
            except Exception:
                pass

def highlight_search_in_sheet(sheet, term: str):
    sheet.highlight_cells(remove="all")
    if not term:
        sheet.redraw()
        return
    headers = sheet.headers()
    data = sheet.get_sheet_data()
    for r, row in enumerate(data):
        for c, _ in enumerate(headers):
            val = ""
            try:
                val = str(row[c])
            except Exception:
                val = ""
            if term in val.lower():
                sheet.highlight_cells(row=r, column=c, bg="#fff3bf", fg="black", redraw=False)
    sheet.redraw()