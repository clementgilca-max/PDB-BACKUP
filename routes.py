from __future__ import annotations
from typing import Optional, Tuple, Iterable, Dict, Set, List
import os
import re
import pandas as pd

# ============================================================
# Helpers
# ============================================================

def _find_col(df: pd.DataFrame, needle: str) -> Optional[str]:
    needle_l = needle.lower()
    for c in df.columns:
        if needle_l in str(c).lower():
            return c
    return None

def _norm_str(x) -> str:
    if x is None:
        return ""
    s = str(x).strip()
    if s.upper() == "NAN":
        return ""
    return s

def _norm_node(val) -> Optional[str]:
    s = _norm_str(val)
    return s if s else None

def _norm_cable_key(val: str) -> str:
    """
    Normalise un nom de câble pour les clés de connexion:
    - majuscules
    - suppression espaces, tirets, underscores, slash
    Exemple: 'cdi- 123 a' -> 'CDI123A'
    """
    s = _norm_str(val).upper()
    if not s:
        return ""
    s = re.sub(r"[ \t\r\n\-_\/]+", "", s)
    return s

# ============================================================
# Graphe "câbles/cassettes" (backward-compat pour d’autres vues)
# ============================================================

def build_graph_boites(df: pd.DataFrame, directed: bool = False):
    """
    Construit un graphe (NetworkX) à partir du DataFrame 'détails' combiné.
    - Relie 'Câble Entrée' -> 'Câble Sortie' si les deux existent sur une ligne.
    - Sinon, relie 'Cassettes' -> 'Câble' quand un seul câble est présent.
    Attributs d’arête: cassette, statut, fichier.
    """
    try:
        import networkx as nx
    except ImportError:
        raise RuntimeError("Le module 'networkx' n'est pas installé. pip install networkx")

    G = nx.DiGraph() if directed else nx.Graph()

    col_c_entree = _find_col(df, "Câble Entrée") or _find_col(df, "Cable Entrée") or _find_col(df, "Câble Entree") or _find_col(df, "Cable Entree")
    col_c_sortie = _find_col(df, "Câble Sortie") or _find_col(df, "Cable Sortie")
    col_cassette = _find_col(df, "Cassettes")
    col_statut = _find_col(df, "STATUT")
    col_file = _find_col(df, "Nom du fichier")

    if col_c_entree is None and col_c_sortie is None and col_cassette is None:
        return G

    for _, row in df.iterrows():
        entree = _norm_node(row[col_c_entree]) if col_c_entree else None
        sortie = _norm_node(row[col_c_sortie]) if col_c_sortie else None
        cassette = _norm_node(row[col_cassette]) if col_cassette else None
        statut = _norm_str(row[col_statut]) if col_statut else ""
        fichier = _norm_str(row[col_file]) if col_file else ""

        if entree and sortie:
            G.add_node(entree)
            G.add_node(sortie)
            G.add_edge(entree, sortie, cassette=cassette or "", statut=statut, fichier=fichier)
        else:
            # Un seul câble: relier la cassette à ce câble si connu
            cable = entree or sortie
            if cable and cassette:
                G.add_node(cable)
                G.add_node(cassette)
                G.add_edge(cassette, cable, cassette=cassette or "", statut=statut, fichier=fichier)

    return G

# ============================================================
# Chargement Excel -> DataFrame détails (utilisé par build_graph_from_excel)
# ============================================================

def _load_excel_to_details_df(path: str) -> pd.DataFrame:
    """
    Lit un Excel et reconstruit le DataFrame 'détails' (colonnes enrichies) en détectant l’en-tête via la cellule 'Position'.
    """
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        sheet_name = "Liste des cassettes" if "Liste des cassettes" in wb.sheetnames else wb.sheetnames[0]
        ws = wb[sheet_name]
        data = list(ws.values)
        df = pd.DataFrame(data)

        header_indices = df[df.iloc[:, 0].astype(str).str.strip() == "Position"].index.tolist()
        header_row_index = header_indices[0] if header_indices else -1
        if header_row_index == -1 or header_row_index <= 0:
            return pd.DataFrame(columns=["Info"]).assign(Info=["En-tête 'Position' non trouvé."])

        # Fusion de 2 lignes d’en-tête
        header_df = df.iloc[header_row_index - 1 : header_row_index + 1].copy().fillna("").astype(str)
        for r in range(header_df.shape[0]):
            last_val = ""
            for c in range(header_df.shape[1]):
                if header_df.iat[r, c].strip() != "":
                    last_val = header_df.iat[r, c]
                else:
                    header_df.iat[r, c] = last_val
        combined_header = [" ".join([header_df.iat[r, c] for r in range(header_df.shape[0])]).strip() or f"Colonne_{c+1}" for c in range(header_df.shape[1])]

        # Renommer localement les doublons "Entrée/Sortie"
        from collections import Counter
        counts = Counter(c for c in combined_header if c)
        doublons = {name for name, cnt in counts.items() if cnt > 1}
        new_cols = []
        seen = Counter()
        for col in combined_header:
            if col in doublons:
                seen[col] += 1
                if seen[col] == 1:
                    new_cols.append(f"{col} Entrée")
                elif seen[col] == 2:
                    new_cols.append(f"{col} Sortie")
                else:
                    new_cols.append(f"{col}_{seen[col]}")
            else:
                new_cols.append(col)

        df_details = df.iloc[header_row_index + 1 :].copy()

        # Insérer la colonne 'Cassettes' (remplissage descendant basé sur "CSE...")
        cassettes_col = []
        last_cassette = ""
        for excel_row_index in df_details.index:
            val = _norm_str(df_details.loc[excel_row_index, 0])
            if val.startswith("CSE"):
                last_cassette = val
            cassettes_col.append(last_cassette)

        df_details.insert(0, "Cassettes", cassettes_col)
        df_details = df_details.drop(columns=[0])
        df_details.columns = ["Cassettes"] + new_cols[1:]
        # Ajouter le nom de fichier
        df_details.insert(0, "Nom du fichier", os.path.basename(path))
        return df_details.fillna("")
    finally:
        try:
            wb.close()
        except Exception:
            pass

def build_graph_from_excel(path: str, directed: bool = False):
    """
    Construit un graphe 'câbles/cassettes' depuis un fichier Excel via _load_excel_to_details_df.
    """
    df_details = _load_excel_to_details_df(path)
    if "Info" in df_details.columns and len(df_details.columns) == 1:
        raise RuntimeError(df_details["Info"].iloc[0])
    return build_graph_boites(df_details, directed=directed)

# ============================================================
# Graphe "boîtes" (nœuds = boîtes, arêtes si partage d’un même câble)
# ============================================================

def _box_display_from_filename(fn: str) -> str:
    """
    Transforme 'Nom du fichier' en libellé de boîte:
    - enlève l'extension
    - retire le préfixe 'BoiteDeProtection_' (et variantes Boîte/espaces/underscores/tirets) s'il est présent
    """
    base = os.path.basename(_norm_str(fn))
    if not base:
        return ""
    name, _ext = os.path.splitext(base)
    # Supprimer préfixes du type "BoiteDeProtection_", "Boîte de Protection-", etc. (insensible à la casse)
    name_stripped = re.sub(r'^(boite|boîte)[ _-]*de[ _-]*protection[ _-]*', '', name, flags=re.IGNORECASE)
    return name_stripped or name  # fallback

def build_box_graph_by_cables(df: pd.DataFrame):
    """
    Graphe des BOÎTES:
    - Nœuds = boîtes (d’après 'Nom du fichier')
    - Arêtes entre deux boîtes si elles partagent au moins un même câble (CDI…)
    - Attribut d’arête 'cables' = set des câbles (RAW) reliant les deux boîtes
    """
    try:
        import networkx as nx
    except ImportError:
        raise RuntimeError("Le module 'networkx' est requis (pip install networkx).")

    if df is None or df.empty:
        return nx.Graph()

    if "Nom du fichier" not in df.columns:
        return nx.Graph()

    # Colonnes susceptibles de contenir des câbles
    cable_cols = [c for c in df.columns if ("câble" in str(c).lower()) or ("cable" in str(c).lower())]

    # Indexation: cable_key_norm -> {boxes}, et conserver les RAW pour affichage
    cablekey_to_boxes: Dict[str, Set[str]] = {}
    cablekey_to_raws: Dict[str, Set[str]] = {}

    for _, row in df.iterrows():
        fn = _box_display_from_filename(row.get("Nom du fichier", ""))
        if not fn:
            continue
        for col in cable_cols:
            raw = _norm_str(row.get(col, ""))
            if not raw:
                continue
            key = _norm_cable_key(raw)
            if not key:
                continue
            cablekey_to_boxes.setdefault(key, set()).add(fn)
            cablekey_to_raws.setdefault(key, set()).add(raw)

    import networkx as nx
    G = nx.Graph()
    # Nœuds
    all_boxes = set()
    for boxes in cablekey_to_boxes.values():
        all_boxes.update(boxes)
    for b in all_boxes:
        G.add_node(b)

    # Arêtes avec attribut 'cables' (RAW)
    from itertools import combinations
    for key, boxes in cablekey_to_boxes.items():
        if len(boxes) < 2:
            continue
        raws = cablekey_to_raws.get(key, set())
        for a, b in combinations(sorted(boxes), 2):
            if G.has_edge(a, b):
                G[a][b].setdefault("cables", set()).update(raws)
            else:
                G.add_edge(a, b, cables=set(sorted(raws)))

    return G

# ============================================================
# Graphe HYBRIDE "boîtes + câbles" (amélioré pour le calcul de chemins)
# ============================================================

def build_hybrid_graph_box_cable(df: pd.DataFrame):
    """
    Construit un graphe biparti BOÎTES + CÂBLES robuste:
    - Nœuds type='box' pour chaque Nom du fichier (nettoyé).
    - Nœuds type='cable' pour chaque câble (clé normalisée), attr 'label' = un des RAW rencontrés.
    - Arêtes box<->cable pour chaque occurrence.
    - Arêtes cable<->cable pour chaque BOÎTE, en reliant:
        • tout Entrée avec tout Sortie, même si Entrée et Sortie sont sur des lignes différentes;
        • si aucune catégorisation détectée, tous les câbles vus dans la boîte entre eux (fallback).
    Permet de trouver un chemin entre boîtes même si les noms de câbles changent et/ou si les épissures sont saisies sur des lignes séparées.
    """
    try:
        import networkx as nx
    except ImportError:
        raise RuntimeError("Le module 'networkx' est requis (pip install networkx).")

    H = nx.Graph()
    if df is None or df.empty:
        return H

    if "Nom du fichier" not in df.columns:
        return H

    # Colonnes de câbles
    cable_cols = [c for c in df.columns if ("câble" in str(c).lower()) or ("cable" in str(c).lower())]

    # Détection entrée/sortie (tolérante)
    def is_entree(name: str) -> bool:
        s = name.lower()
        return ("entr" in s) or ("amont" in s) or ("in" in s)
    def is_sortie(name: str) -> bool:
        s = name.lower()
        return ("sort" in s) or ("aval" in s) or ("out" in s)

    entree_cols = [c for c in cable_cols if is_entree(str(c))]
    sortie_cols = [c for c in cable_cols if is_sortie(str(c))]

    # Accumulateurs par boîte
    box_ent_nodes: Dict[str, Set[str]] = {}
    box_sor_nodes: Dict[str, Set[str]] = {}
    box_all_nodes: Dict[str, Set[str]] = {}

    # Premier passage: créer nœuds et arêtes box<->cable, collecter Entrée/Sortie par boîte
    for _, row in df.iterrows():
        box = _box_display_from_filename(row.get("Nom du fichier", ""))
        if not box:
            continue
        if box not in H:
            H.add_node(box, type="box")

        for col in cable_cols:
            raw = _norm_str(row.get(col, ""))
            if not raw:
                continue
            key = _norm_cable_key(raw)
            if not key:
                continue
            cnode = f"C:{key}"
            if cnode not in H:
                H.add_node(cnode, type="cable", label=raw)
            # Lien box<->cable (présence de ce câble dans cette boîte)
            if not H.has_edge(box, cnode):
                H.add_edge(box, cnode)

            # Collecte pour épissures intra-boîte
            box_all_nodes.setdefault(box, set()).add(cnode)
            if col in entree_cols:
                box_ent_nodes.setdefault(box, set()).add(cnode)
            if col in sortie_cols:
                box_sor_nodes.setdefault(box, set()).add(cnode)

    # Deuxième passage: relier les câbles entre eux dans chaque boîte
    from itertools import product, combinations
    for box, all_nodes in box_all_nodes.items():
        ents = box_ent_nodes.get(box, set())
        sors = box_sor_nodes.get(box, set())
        if ents and sors:
            # Relier toutes les paires Entrée↔Sortie (même si sur des lignes différentes)
            for a, b in product(sorted(ents), sorted(sors)):
                if a != b and not H.has_edge(a, b):
                    H.add_edge(a, b, box=box)
        else:
            # Fallback: si pas de catégorisation fiable, relier tous les câbles vus dans la boîte
            nodes = sorted(all_nodes)
            for a, b in combinations(nodes, 2):
                if not H.has_edge(a, b):
                    H.add_edge(a, b, box=box)

    return H

# ============================================================
# Calcul des routes (à base de boîtes)
# ============================================================

def construire_routes_boites(df: pd.DataFrame) -> pd.DataFrame:
    """
    Calcule des routes entre boîtes:
    - Construit un graphe de boîtes via build_box_graph_by_cables
    - Pour chaque composant, détecte les extrémités (degré 1) et calcule
      un chemin (le plus court) pour chaque paire d’extrémités.
    - Si un composant n’a pas d’extrémité (cycle), on prend une route
      basée sur deux nœuds éloignés.
    Colonnes:
      - Composant, Source, Cible, Boîtes, Longueur, Route complète, Câbles
    """
    try:
        import networkx as nx
    except ImportError:
        return pd.DataFrame({"Info": ["Le module 'networkx' est requis (pip install networkx)."]})

    G = build_box_graph_by_cables(df)
    if G.number_of_nodes() == 0:
        return pd.DataFrame({"Info": ["Aucune boîte détectée (vérifiez 'Nom du fichier' et colonnes Câble)."]})

    rows: List[Dict[str, str]] = []
    comp_idx = 0

    def cables_for_path(path_nodes: List[str]) -> List[str]:
        cables: Set[str] = set()
        for i in range(len(path_nodes) - 1):
            u, v = path_nodes[i], path_nodes[i + 1]
            data = G.get_edge_data(u, v) or {}
            cs = data.get("cables", set())
            if isinstance(cs, set):
                cables |= cs
            elif isinstance(cs, (list, tuple)):
                cables |= set(cs)
            elif isinstance(cs, str):
                cables.add(cs)
        return sorted(cables)

    for component in nx.connected_components(G):
        comp_idx += 1
        sub = G.subgraph(component).copy()
        ends = [n for n in sub.nodes() if sub.degree(n) == 1]

        unique_paths: Set[Tuple[str, ...]] = set()

        if len(ends) >= 2:
            from itertools import combinations
            for a, b in combinations(sorted(ends), 2):
                try:
                    p = nx.shortest_path(sub, source=a, target=b)
                    unique_paths.add(tuple(p))
                except Exception:
                    continue
        else:
            try:
                start = next(iter(sub.nodes()))
                lengths = nx.single_source_shortest_path_length(sub, start)
                far1 = max(lengths, key=lengths.get)
                lengths2 = nx.single_source_shortest_path_length(sub, far1)
                far2 = max(lengths2, key=lengths2.get)
                p = nx.shortest_path(sub, source=far1, target=far2)
                unique_paths.add(tuple(p))
            except Exception:
                unique_paths.add(tuple(sorted(sub.nodes())))

        for path in sorted(unique_paths, key=len):
            src, dst = path[0], path[-1]
            cables = cables_for_path(list(path))
            rows.append({
                "Composant": comp_idx,
                "Source": src,
                "Cible": dst,
                "Boîtes": len(path),
                "Longueur": len(path) - 1,
                "Route complète": " - ".join(path),
                "Câbles": ", ".join(cables),
            })

    if not rows:
        return pd.DataFrame({"Info": ["Aucune route calculée."]})

    return pd.DataFrame(rows).reset_index(drop=True)