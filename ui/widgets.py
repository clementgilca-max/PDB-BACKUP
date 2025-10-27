from typing import Optional

def freeze_sheet(sheet: Optional[object], rows: int = 1, cols: int = 1) -> None:
    """
    No-op sûre si tksheet est absent. Si tksheet est disponible, vous pouvez
    implémenter ici le gel de lignes/colonnes selon vos besoins.
    Cette fonction est appelée depuis ui/core.py après la création du Sheet.
    """
    try:
        if sheet is None:
            return
        # Si vous utilisez tksheet et souhaitez réellement figer lignes/colonnes,
        # remplacez ce bloc par l'API tksheet appropriée.
        # Exemple possible selon versions (à adapter):
        # sheet.freeze(rows=rows, columns=cols)
        # Sinon, on ignore pour éviter toute erreur.
    except Exception:
        pass