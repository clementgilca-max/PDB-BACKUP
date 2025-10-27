"""
anomalies.py
Fonctions de détection d'anomalies sur le DataFrame 'détails'.
Retourne dict {index_ligne: "Anomalie A; Anomalie B"}.
"""
from typing import Dict, List, Optional
import logging
import pandas as pd

logger = logging.getLogger("PDB_ANALYZER")

def _find_column(df: pd.DataFrame, keywords: List[str]) -> Optional[str]:
    """Retourne le premier nom de colonne contenant une des keywords (insensible à la casse)."""
    cols = df.columns
    for k in keywords:
        kl = k.lower()
        for c in cols:
            try:
                if kl in str(c).lower():
                    return c
            except Exception:
                continue
    return None

def check_anomalies(df: pd.DataFrame) -> Dict[int, str]:
    """
    Detecte anomalies et retourne un dictionnaire {index_ligne: 'msg1; msg2'}.
    Robuste sur colonnes manquantes et agrége plusieurs anomalies par ligne.
    """
    anomalies: Dict[int, List[str]] = {}

    if df is None or df.empty:
        return {}

    # Détection colonnes (liste de mots-clés possibles)
    cable_entree_col = _find_column(df, ["Câble Entrée", "Cable Entree", "Câble Entree", "Cable_Entree"])
    cable_sortie_col = _find_column(df, ["Câble Sortie", "Cable Sortie", "Câble_Sortie"])
    tube_entree_col = _find_column(df, ["Tube/Gaine Entrée", "Tube Entree", "Tube/Gaine Entrée"])
    tube_sortie_col = _find_column(df, ["Tube/Gaine Sortie", "Tube Sortie"])
    capacite_entree_col = _find_column(df, ["Capacité Entrée", "Capacite Entree", "Capacité_Entrée"])
    capacite_sortie_col = _find_column(df, ["Capacité Sortie", "Capacite Sortie"])
    cassette_col = _find_column(df, ["Cassettes", "Cassette"])
    status_col = _find_column(df, ["STATUT", "Statut"])
    nom_fichier_col = _find_column(df, ["Nom du fichier", "Nom fichier", "Nom_du_fichier", "Nom"])

    # Si nom_fichier absent, on peut encore tenter d'analyser (nous utiliserons None)
    # Groupe par nom de fichier si présent, sinon on traite tout ensemble
    group_by_col = nom_fichier_col if nom_fichier_col in df.columns else None

    try:
        grouped = df.groupby(group_by_col) if group_by_col else [(None, df)]
    except Exception as e:
        logger.exception("Erreur groupby dans check_anomalies: %s", e)
        grouped = [(None, df)]

    for nom_fichier, df_file in grouped:
        # normaliser nom_fichier en str pour manipulations sûres
        nom_fichier_str = str(nom_fichier) if nom_fichier is not None else ""

        # Anomalie 1 : câbles renseignés mais statut 'STOCKEE'
        if cable_entree_col and cable_sortie_col and status_col:
            for idx, row in df_file.iterrows():
                try:
                    ve = row.get(cable_entree_col)
                    vs = row.get(cable_sortie_col)
                    st = str(row.get(status_col) or "").upper().strip()
                    if pd.notna(ve) and str(ve).strip() != "" and pd.notna(vs) and str(vs).strip() != "" and st == "STOCKEE":
                        anomalies.setdefault(idx, []).append("Câbles non stockés")
                except Exception:
                    logger.exception("Erreur vérif anomalie câbles idx=%s", idx)

        # Anomalie 2 : cassette = 'FOND DE BOITE' et tube entrée == tube sortie mais statut != EN PASSAGE
        if cassette_col and tube_entree_col and tube_sortie_col and status_col:
            for idx, row in df_file.iterrows():
                try:
                    val_cassette = str(row.get(cassette_col) or "").upper().strip()
                    ve = row.get(tube_entree_col)
                    vs = row.get(tube_sortie_col)
                    te = str(ve).strip() if pd.notna(ve) else ""
                    ts = str(vs).strip() if pd.notna(vs) else ""
                    st = str(row.get(status_col) or "").upper().strip()
                    if "FOND DE BOITE" in val_cassette and te and te == ts and st != "EN PASSAGE":
                        anomalies.setdefault(idx, []).append("Tube/Gaine non en passage (Fond de boite)")
                except Exception:
                    logger.exception("Erreur vérif anomalie tube idx=%s", idx)

        # Anomalie 3 : fond de boite et capacité entrée identique à une capacité sortie dans le même fichier, statut != EN PASSAGE
        if cassette_col and capacite_entree_col and capacite_sortie_col and status_col:
            try:
                fond_mask = df_file[cassette_col].astype(str).str.upper().str.contains("FOND DE BOITE", na=False)
            except Exception:
                fond_mask = pd.Series([False] * len(df_file), index=df_file.index)
            if fond_mask.any():
                capacite_sorties = set(df_file.loc[pd.notna(df_file[capacite_sortie_col]), capacite_sortie_col].astype(str).str.strip().tolist())
                for idx, row in df_file[fond_mask].iterrows():
                    try:
                        ce = str(row.get(capacite_entree_col) or "").strip()
                        st = str(row.get(status_col) or "").upper().strip()
                        if ce and ce in capacite_sorties and st != "EN PASSAGE":
                            anomalies.setdefault(idx, []).append("Capacité identique, statut incorrect")
                    except Exception:
                        logger.exception("Erreur vérif anomalie capacité idx=%s", idx)

        # Anomalie 4 : Câble Entrée ne correspond pas à l'id du fichier (BoiteDeProtection_PEC-<id>.xlsx)
        if cable_entree_col:
            for idx, row in df_file.iterrows():
                try:
                    ve = row.get(cable_entree_col)
                    if pd.notna(ve) and str(ve).strip() != "":
                        cable_entree_id = str(ve).replace("CDI-", "").strip()
                        file_id = ""
                        nf = nom_fichier_str
                        if nf.startswith("BoiteDeProtection_PEC-") and nf.endswith(".xlsx"):
                            file_id = nf.replace("BoiteDeProtection_PEC-", "").replace(".xlsx", "")
                        if file_id and cable_entree_id and cable_entree_id != file_id:
                            anomalies.setdefault(idx, []).append(f"Câble Entrée ({cable_entree_id}) non cohérent avec le fichier ({file_id})")
                except Exception:
                    logger.exception("Erreur vérif anomalie cable entrée idx=%s", idx)

    # joindre les anomalies multiples par '; '
    out: Dict[int, str] = {}
    for k, vs in anomalies.items():
        out[k] = "; ".join(vs)
    return out