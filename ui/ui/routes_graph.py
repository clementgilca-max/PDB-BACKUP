import sys
import time
from tkinter import Toplevel, Frame, Label, ttk, StringVar, messagebox, filedialog, Scrollbar
from typing import Optional, List, Tuple, Dict, Set

from routes import build_box_graph_by_cables, build_hybrid_graph_box_cable

__ROUTES_GRAPH_MODE__ = "listing-seul-v1"

class RoutesGraphWindow:
    """
    Routes Optiques (graphique) - Mode 'Listing des routes disponibles'
    - Plus de Source/Cible: liste de trajets possibles à gauche.
    - Cliquer une route la trace à droite (graphe des boîtes en fond, trajet en bleu).
    - Recherche instantanée + tri des colonnes.
    - Calcul robuste via graphe HYBRIDE (boîtes + câbles) pour éviter 'aucun chemin trouvé'.
    - Pan/Zoom molette, export PNG/SVG.
    """

    def __init__(self, root, df_combined, title_suffix: str, pre_src: Optional[str] = None, pre_dst: Optional[str] = None):
        self.root = root
        self.df = df_combined

        self.top = Toplevel(root)
        self.top.title(f"Routes Optiques (listing des routes) - {title_suffix}")
        try:
            if sys.platform.startswith("win"):
                self.top.state("zoomed")
            else:
                self.top.attributes("-zoomed", True)
        except Exception:
            sw, sh = self.top.winfo_screenwidth(), self.top.winfo_screenheight()
            self.top.geometry(f"{int(sw*0.9)}x{int(sh*0.85)}")
        self.top.minsize(1200, 720)

        # Split principal: gauche (liste) / droite (graphique)
        main = Frame(self.top)
        main.pack(fill="both", expand=True)

        left = Frame(main, width=440)
        left.pack(side="left", fill="y")
        left.pack_propagate(False)

        right = Frame(main)
        right.pack(side="left", fill="both", expand=True)

        # Barre outils côté gauche
        tb_left = Frame(left)
        tb_left.pack(fill="x", padx=10, pady=(10, 6))

        Label(tb_left, text="Rechercher:").pack(side="left")
        self.var_search = StringVar()
        ent = ttk.Entry(tb_left, textvariable=self.var_search, width=28)
        ent.pack(side="left", padx=(6, 0))
        self.var_search.trace_add("write", lambda *a: self._apply_filter())

        ttk.Button(tb_left, text="Rafraîchir routes", command=self._recompute_routes).pack(side="right")

        # Tableau des routes
        cols = ["Composant", "Source", "Cible", "Boîtes", "Longueur"]
        table_frame = Frame(left)
        table_frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        sy = Scrollbar(table_frame)
        sy.pack(side="right", fill="y")
        sx = Scrollbar(table_frame, orient="horizontal")
        sx.pack(side="bottom", fill="x")

        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings",
                                 yscrollcommand=sy.set, xscrollcommand=sx.set)
        self.tree.pack(fill="both", expand=True)
        sy.config(command=self.tree.yview)
        sx.config(command=self.tree.xview)

        for c in cols:
            self.tree.heading(c, text=c, command=lambda cc=c: self._sort_tree(cc, False))
            self.tree.column(c, anchor="w", width=120 if c in ("Composant", "Boîtes", "Longueur") else 190)
        self.tree.bind("<<TreeviewSelect>>", self._on_route_selected)

        # Filtrage: données complètes vs filtrées
        self._routes_all: List[Dict] = []
        self._routes_filtered: List[Dict] = []

        # Barre d'outils côté droit
        tb_right = Frame(right)
        tb_right.pack(fill="x", padx=10, pady=(10, 6))

        self.var_show_all = StringVar(value="Oui")
        ttk.Checkbutton(tb_right, text="Afficher tout le graphe", variable=self.var_show_all,
                        onvalue="Oui", offvalue="Non", command=self._draw).pack(side="left")

        ttk.Button(tb_right, text="Exporter PNG", command=self._export_png).pack(side="right")
        ttk.Button(tb_right, text="Exporter SVG", command=self._export_svg).pack(side="right", padx=(0, 6))

        # Canvas Matplotlib
        try:
            import matplotlib
            matplotlib.use("TkAgg")
            from matplotlib.figure import Figure
            from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
            import networkx as nx  # noqa: F401
        except Exception:
            self.fig = None
            self.canvas = None
            messagebox.showinfo("Routes Optiques", "Matplotlib (et/ou networkx) n'est pas installé. pip install matplotlib networkx")
            return

        self.Figure = Figure
        self.FigureCanvasTkAgg = FigureCanvasTkAgg

        self.fig = self.Figure(figsize=(8, 6), dpi=110)
        self.ax = self.fig.add_subplot(111)
        self.canvas = self.FigureCanvasTkAgg(self.fig, master=right)
        self.canvas.get_tk_widget().pack(fill="both", expand=True)

        # Pan/Zoom
        self._current_view = {}
        self._is_panning = False
        self._pan_ax = None
        self._last_xy = None
        self._enable_pan_zoom(self.canvas, [self.ax])

        # Construire les graphes
        try:
            self.G_boxes = build_box_graph_by_cables(self.df)          # pour l’affichage
            self.H_hybrid = build_hybrid_graph_box_cable(self.df)      # pour calcul fiable des chemins
        except Exception as e:
            self.G_boxes = None
            self.H_hybrid = None
            messagebox.showerror("Routes Optiques", f"Erreur lors de la construction du graphe:\n{e}")
            return

        if (self.G_boxes is None or self.G_boxes.number_of_nodes() == 0) and (self.H_hybrid is None or self.H_hybrid.number_of_nodes() == 0):
            messagebox.showinfo("Routes Optiques", "Aucune boîte détectée.")
            return

        # Layout initial
        self.pos: Dict[str, Tuple[float, float]] = {}
        self._current_path_box_edges: List[Tuple[str, str]] = []

        # Calculer et afficher le listing des routes
        self._recompute_routes()
        ent.focus_set()

    # ---------- Calcul du listing des routes ----------
    def _recompute_routes(self):
        """
        Construit la liste des routes disponibles.
        - Endpoints = nœuds de degré 1 dans G_boxes (par composant)
        - Pour chaque paire d'endpoints, calcule le plus court chemin dans H_hybrid et le projette en boîtes
        - Si un composant n'a pas d'endpoints, prend une paire éloignée approchée
        - Dé-duplication par séquence de boîtes
        """
        import networkx as nx

        self._routes_all = []
        self._routes_filtered = []
        self._current_path_box_edges = []
        self._populate_routes_table([])

        if self.G_boxes is None or self.G_boxes.number_of_nodes() == 0 or self.H_hybrid is None:
            return

        comp_idx = 0
        seen_paths: Set[Tuple[str, ...]] = set()

        for component in nx.connected_components(self.G_boxes):
            comp_idx += 1
            sub = self.G_boxes.subgraph(component).copy()
            ends = [n for n in sub.nodes() if sub.degree(n) == 1]

            candidate_pairs: List[Tuple[str, str]] = []

            if len(ends) >= 2:
                from itertools import combinations
                candidate_pairs = list(combinations(sorted(ends), 2))
            else:
                # composant cyclique/dense: choisir 2 boîtes éloignées (approché)
                try:
                    start = next(iter(sub.nodes()))
                    lengths = nx.single_source_shortest_path_length(sub, start)
                    far1 = max(lengths, key=lengths.get)
                    lengths2 = nx.single_source_shortest_path_length(sub, far1)
                    far2 = max(lengths2, key=lengths2.get)
                    candidate_pairs = [(far1, far2)]
                except Exception:
                    candidate_pairs = []

            for a, b in candidate_pairs:
                try:
                    # Chemin fiable dans le graphe hybride
                    path = nx.shortest_path(self.H_hybrid, source=a, target=b)
                except Exception:
                    continue
                # Projeter sur les boîtes
                box_seq = [n for n in path if self.H_hybrid.nodes[n].get("type") == "box"]
                if len(box_seq) < 2:
                    continue
                key = tuple(box_seq)
                if key in seen_paths:
                    continue
                seen_paths.add(key)

                self._routes_all.append({
                    "Composant": comp_idx,
                    "Source": box_seq[0],
                    "Cible": box_seq[-1],
                    "Boîtes": len(box_seq),
                    "Longueur": len(box_seq) - 1,
                    "Path": box_seq,
                })

        # Tri par composant puis longueur
        self._routes_all.sort(key=lambda r: (r["Composant"], r["Longueur"], r["Source"], r["Cible"]))
        self._apply_filter()

        # Sélectionner la 1ère route pour affichage
        if self._routes_filtered:
            self.tree.selection_set(self.tree.get_children("")[0])
            self._on_route_selected()

    # ---------- Table: filtrage et tri ----------
    def _apply_filter(self):
        term = self.var_search.get().strip().lower()
        if not term:
            self._routes_filtered = list(self._routes_all)
        else:
            def ok(r):
                return (
                    term in str(r["Source"]).lower()
                    or term in str(r["Cible"]).lower()
                    or term in str(r["Composant"]).lower()
                    or term in str(r["Boîtes"]).lower()
                    or term in str(r["Longueur"]).lower()
                )
            self._routes_filtered = [r for r in self._routes_all if ok(r)]
        self._populate_routes_table(self._routes_filtered)

    def _populate_routes_table(self, rows: List[Dict]):
        for it in self.tree.get_children(""):
            self.tree.delete(it)
        for r in rows:
            self.tree.insert("", "end", values=[r["Composant"], r["Source"], r["Cible"], r["Boîtes"], r["Longueur"]])

    def _sort_tree(self, col: str, reverse: bool):
        if not self._routes_filtered:
            return
        self._routes_filtered.sort(
            key=lambda r: (r[col] if isinstance(r[col], (int, float)) else str(r[col]).lower()),
            reverse=reverse
        )
        self._populate_routes_table(self._routes_filtered)
        # Toggle pour prochain clic
        self.tree.heading(col, command=lambda c=col: self._sort_tree(c, not reverse))

    # ---------- Sélection d'une route ----------
    def _on_route_selected(self, event=None):
        sel = self.tree.selection()
        if not sel:
            self._current_path_box_edges = []
            self._draw()
            return
        values = self.tree.item(sel[0], "values")
        comp, src, dst = values[0], values[1], values[2]
        # Retrouver l'objet route
        route = next((r for r in self._routes_filtered if str(r["Composant"]) == str(comp) and r["Source"] == src and r["Cible"] == dst), None)
        if not route:
            self._current_path_box_edges = []
            self._draw()
            return
        box_seq = route["Path"]
        self._current_path_box_edges = [(box_seq[i], box_seq[i+1]) for i in range(len(box_seq) - 1)]
        self._draw()

    # ---------- Rendu ----------
    def _draw(self):
        if not self.fig or self.G_boxes is None or self.G_boxes.number_of_nodes() == 0:
            return
        import networkx as nx

        prev = self._current_view.get(self.ax, None)
        self.ax.clear()

        # Layout (garder le même tant que possible)
        if not self.pos:
            self.pos = nx.spring_layout(self.G_boxes, seed=42)

        # Fond
        if self.var_show_all.get() == "Oui":
            nx.draw_networkx_nodes(self.G_boxes, self.pos, ax=self.ax, node_color="#e6f3ff",
                                   node_size=360, edgecolors="#2c3e50", linewidths=0.6)
            nx.draw_networkx_edges(self.G_boxes, self.pos, ax=self.ax, edge_color="#9aa4ad", alpha=0.28, width=1.1)
            try:
                nx.draw_networkx_labels(self.G_boxes, self.pos, ax=self.ax, font_size=9,
                                        bbox=dict(facecolor="white", alpha=0.75, edgecolor="none", boxstyle="round,pad=0.2"))
            except Exception:
                pass

        # Trajet courant
        if self._current_path_box_edges:
            path_nodes = set([u for u, _ in self._current_path_box_edges] + [self._current_path_box_edges[-1][1]])
            nx.draw_networkx_nodes(self.G_boxes, self.pos, nodelist=list(path_nodes), ax=self.ax,
                                   node_color="#ffea8a", node_size=460, edgecolors="#aa8800", linewidths=1.2)
            nx.draw_networkx_labels(self.G_boxes, self.pos, labels={n: n for n in path_nodes}, ax=self.ax,
                                    font_size=10, font_weight="bold",
                                    bbox=dict(facecolor="white", alpha=0.9, edgecolor="#dddddd", boxstyle="round,pad=0.2"))
            nx.draw_networkx_edges(self.G_boxes, self.pos, edgelist=self._current_path_box_edges, ax=self.ax,
                                   edge_color="#007aff", width=2.8, arrows=True, arrowsize=14, arrowstyle="-|>")

        # Légende
        try:
            import matplotlib.patches as mpatches
            from matplotlib.lines import Line2D
            legend_items = [
                Line2D([0], [0], color="#9aa4ad", lw=2, alpha=0.35, label="Contexte (boîtes)"),
                Line2D([0], [0], color="#007aff", lw=3, label="Trajet"),
                mpatches.Patch(facecolor="#ffea8a", edgecolor="#aa8800", label="Boîte (trajet)"),
            ]
            self.ax.legend(handles=legend_items, loc="upper left", fontsize=9, frameon=True, framealpha=0.85)
        except Exception:
            pass

        self.ax.axis("off")
        self.fig.tight_layout()

        if prev:
            try:
                self.ax.set_xlim(prev[0])
                self.ax.set_ylim(prev[1])
            except Exception:
                pass

        self.canvas.draw_idle()

    # ---------- Export ----------
    def _export_png(self):
        if not self.fig:
            return
        path = filedialog.asksaveasfilename(defaultextension=".png", filetypes=[("PNG", "*.png")],
                                            title="Exporter l'image du graphe")
        if not path:
            return
        try:
            self.fig.savefig(path, dpi=170, facecolor="white")
            messagebox.showinfo("Export", f"Image exportée: {path}")
        except Exception as e:
            messagebox.showerror("Export", f"Échec: {e}")

    def _export_svg(self):
        if not self.fig:
            return
        path = filedialog.asksaveasfilename(defaultextension=".svg", filetypes=[("SVG", "*.svg")],
                                            title="Exporter en SVG (vectoriel)")
        if not path:
            return
        try:
            self.fig.savefig(path, format="svg", facecolor="white")
            messagebox.showinfo("Export", f"SVG exporté: {path}")
        except Exception as e:
            messagebox.showerror("Export", f"Échec: {e}")

    # ---------- Pan/Zoom ----------
    def _enable_pan_zoom(self, canvas, axes_list):
        self._pz_axes = list(axes_list)
        canvas.mpl_connect("scroll_event", self._on_scroll)
        canvas.mpl_connect("button_press_event", self._on_press)
        canvas.mpl_connect("button_release_event", self._on_release)
        canvas.mpl_connect("motion_notify_event", self._on_motion)

    def _on_scroll(self, event):
        ax = event.inaxes
        if ax is None:
            return
        try:
            base_scale = 1.2
            direction_in = False
            if hasattr(event, "step"):
                direction_in = event.step > 0
            else:
                direction_in = getattr(event, "button", None) == "up"
            scale = base_scale if direction_in else 1.0 / base_scale

            xdata, ydata = event.xdata, event.ydata
            if xdata is None or ydata is None:
                return

            cur_xlim = ax.get_xlim()
            cur_ylim = ax.get_ylim()

            new_width = (cur_xlim[1] - cur_xlim[0]) / scale
            new_height = (cur_ylim[1] - cur_ylim[0]) / scale

            relx = (xdata - cur_xlim[0]) / (cur_xlim[1] - cur_xlim[0])
            rely = (ydata - cur_ylim[0]) / (cur_ylim[1] - cur_ylim[0])

            x_left = xdata - new_width * relx
            x_right = xdata + new_width * (1 - relx)
            y_bottom = ydata - new_height * rely
            y_top = ydata + new_height * (1 - rely)

            ax.set_xlim([x_left, x_right])
            ax.set_ylim([y_bottom, y_top])

            self._current_view[ax] = (ax.get_xlim(), ax.get_ylim())
            self.canvas.draw_idle()
        except Exception:
            pass

    def _on_press(self, event):
        if event.inaxes is None:
            return
        if getattr(event, "button", None) in (2, 3):
            self._is_panning = True
            self._pan_ax = event.inaxes
            self._last_xy = (event.xdata, event.ydata)

    def _on_release(self, event):
        self._is_panning = False
        self._pan_ax = None
        self._last_xy = None

    def _on_motion(self, event):
        if not self._is_panning or self._pan_ax is None:
            return
        if event.inaxes != self._pan_ax:
            return
        if event.xdata is None or event.ydata is None or self._last_xy is None:
            return
        try:
            ax = self._pan_ax
            dx = event.xdata - self._last_xy[0]
            dy = event.ydata - self._last_xy[1]

            xlim = ax.get_xlim()
            ylim = ax.get_ylim()
            ax.set_xlim(xlim[0] - dx, xlim[1] - dx)
            ax.set_ylim(ylim[0] - dy, ylim[1] - dy)

            self._last_xy = (event.xdata, event.ydata)
            self._current_view[ax] = (ax.get_xlim(), ax.get_ylim())
            self.canvas.draw_idle()
        except Exception:
            pass