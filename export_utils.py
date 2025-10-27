from typing import List, Sequence
import pandas as pd
from tkinter import messagebox
import os

def export_rows_to_csv(rows: List[Sequence], columns: List[str], path: str) -> None:
    df = pd.DataFrame(rows, columns=columns)
    df.to_csv(path, index=False, encoding="utf-8-sig")

def export_rows_to_xlsx(rows: List[Sequence], columns: List[str], path: str) -> None:
    df = pd.DataFrame(rows, columns=columns)
    df.to_excel(path, index=False)

def export_rows_to_pdf(rows: List[Sequence], columns: List[str], path: str, title: str = "Rapport") -> None:
    try:
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
        from reportlab.lib.styles import getSampleStyleSheet
        from reportlab.lib import colors
        data = [columns] + [list(r) for r in rows]
        doc = SimpleDocTemplate(path, pagesize=landscape(A4), leftMargin=20, rightMargin=20, topMargin=24, bottomMargin=24)
        styles = getSampleStyleSheet()
        elems = [Paragraph(title, styles["Title"]), Spacer(1, 12)]
        max_rows = 40
        for i in range(0, len(data), max_rows):
            chunk = data[i:i+max_rows]
            t = Table(chunk, repeatRows=1)
            t.setStyle(TableStyle([
                ("BACKGROUND", (0,0), (-1,0), colors.lightgrey),
                ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
                ("FONTSIZE", (0,0), (-1,-1), 8),
                ("GRID", (0,0), (-1,-1), 0.25, colors.grey),
                ("ALIGN", (0,0), (-1,-1), "LEFT"),
            ]))
            elems.append(t)
            elems.append(Spacer(1, 8))
        doc.build(elems)
    except ImportError:
        raise RuntimeError("reportlab non installé (pip install reportlab)")

def safe_export(func, *args, **kwargs):
    try:
        func(*args, **kwargs)
        messagebox.showinfo("Export", f"Fichier exporté: {os.path.abspath(args[-1])}")
    except Exception as e:
        messagebox.showerror("Export", f"Echec export: {e}")