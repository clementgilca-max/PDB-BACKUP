import sys
from tkinter import Toplevel, Frame, Label, ttk, StringVar, messagebox
from typing import Tuple, Set

class GraphCompareWindow:
    """
    Compare deux graphes NetworkX (données vs Excel) et affiche:
    - Nœuds/arêtes communs et exclusifs.
    - Deux rendus graphiques colorés (si Matplotlib dispo).
    Pan/Zoom souris:
      - Molette = zoom centré
      - Clic milieu/droit + glisser = pan
    """
    def __init__(self, root, G_data, G_excel, title_suffix: str):
        self.root = root
        self.G_data = G_data
        self.G_excel = G_excel

        self.top = Toplevel(root)
        self.top.title(f"Comparer Graphes (Données vs Excel) - {title_suffix}")
        try:
            if sys.platform.startswith("win"):
                self.top.state("zoomed")
            else:
                self.top.attributes("-zoomed", True)
        except Exception:
            sw, sh = self.top.winfo_screenwidth(), self.top.winfo_screenheight()
            self.top.geometry(f"{int(sw*0.9)}x{int(sh*0.85)}")
        self.top.minsize(1100, 650)

        # Haut: résumé + filtres
        header = Frame(self.top)
        header.pack(fill="x", padx=10, pady=8)

        counts = self._compute_counts()
        Label(header, text=f"Données: {counts['n_data']} nœuds / {counts['e_data']} arêtes", font=("Segoe UI", 10, "bold")).pack(side="left", padx=(0, 16))
        Label(header, text=f"Excel: {counts['n_excel']} nœuds / {counts['e_excel']} arêtes", font=("Segoe UI", 10, "bold")).pack(side="left", padx=(0, 16))
        Label(header, text=f"Communs: {counts['n_common']} nœuds / {counts['e_common']} arêtes").pack(side="left")

        # Notebook avec 2 onglets: Différences (table) et Aperçu (graphique)
        nb = ttk.Notebook(self.top)
        nb.pack(fill="both", expand=True)

        self.frame_table = Frame(nb)
        self.frame_graph = Frame(nb)

        nb.add(self.frame_table, text="Différences (table)")
        nb.add(self.frame_graph, text="Aperçu (graphique)")

        self._build_tables(self.frame_table)
        self._build_graphs(self.frame_graph)

    def _edge_keyset(self, G) -> Set[Tuple[str, str]]:
        # Représente chaque arête par un couple trié (u,v) pour ignorer l’orientation si non dirigé.
        s = set()
        for u, v in G.edges():
            a, b = sorted((str(u), str(v)))
            s.add((a, b))
        return s

    def _compute_counts(self):
        n_data = len(self.G_data.nodes())
        e_data = len(self.G_data.edges())
        n_excel = len(self.G_excel.nodes())
        e_excel = len(self.G_excel.edges())

        nodes_data = {str(n) for n in self.G_data.nodes()}
        nodes_excel = {str(n) for n in self.G_excel.nodes()}
        nodes_common = nodes_data & nodes_excel

        edges_data = self._edge_keyset(self.G_data)
        edges_excel = self._edge_keyset(self.G_excel)
        edges_common = edges_data & edges_excel

        return {
            "n_data": n_data, "e_data": e_data,
            "n_excel": n_excel, "e_excel": e_excel,
            "n_common": len(nodes_common), "e_common": len(edges_common),
        }

    def _build_tables(self, parent: Frame):
        # Split horizontal: Nœuds à gauche, Arêtes à droite
        left = Frame(parent); left.pack(side="left", fill="both", expand=True, padx=(10,5), pady=10)
        right = Frame(parent); right.pack(side="left", fill="both", expand=True, padx=(5,10), pady=10)

        # Nœuds
        Label(left, text="Nœuds").pack(anchor="w")
        cols_n = ["Type", "Valeur"]
        tree_n = ttk.Treeview(left, columns=cols_n, show="headings")
        for c in cols_n:
            tree_n.heading(c, text=c)
            tree_n.column(c, anchor="w", width=180 if c == "Type" else 260)
        ysn = ttk.Scrollbar(left, orient="vertical", command=tree_n.yview)
        tree_n.configure(yscroll=ysn.set)
        tree_n.pack(side="left", fill="both", expand=True)
        ysn.pack(side="left", fill="y")

        nodes_data = {str(n) for n in self.G_data.nodes()}
        nodes_excel = {str(n) for n in self.G_excel.nodes()}
        for n in sorted(nodes_data - nodes_excel):
            tree_n.insert("", "end", values=["Uniquement Données", n])
        for n in sorted(nodes_excel - nodes_data):
            tree_n.insert("", "end", values=["Uniquement Excel", n])
        for n in sorted(nodes_data & nodes_excel):
            tree_n.insert("", "end", values=["Commun", n])

        # Arêtes
        Label(right, text="Arêtes").pack(anchor="w")
        cols_e = ["Type", "u", "v"]
        tree_e = ttk.Treeview(right, columns=cols_e, show="headings")
        for c in cols_e:
            tree_e.heading(c, text=c)
            tree_e.column(c, anchor="w", width=160)
        yse = ttk.Scrollbar(right, orient="vertical", command=tree_e.yview)
        tree_e.configure(yscroll=yse.set)
        tree_e.pack(side="left", fill="both", expand=True)
        yse.pack(side="left", fill="y")

        edges_data = self._edge_keyset(self.G_data)
        edges_excel = self._edge_keyset(self.G_excel)
        for (u, v) in sorted(edges_data - edges_excel):
            tree_e.insert("", "end", values=["Uniquement Données", u, v])
        for (u, v) in sorted(edges_excel - edges_data):
            tree_e.insert("", "end", values=["Uniquement Excel", u, v])
        for (u, v) in sorted(edges_data & edges_excel):
            tree_e.insert("", "end", values=["Commun", u, v])

    def _build_graphs(self, parent: Frame):
        # Essaie de rendre deux graphes côte-à-côte avec Matplotlib
        try:
            import matplotlib
            matplotlib.use("TkAgg")
            from matplotlib.figure import Figure
            from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
            import networkx as nx
        except Exception:
            Label(parent, text="Matplotlib non installé (pip install matplotlib). Affichage graphique indisponible.").pack(padx=10, pady=10, anchor="w")
            return

        container = Frame(parent)
        container.pack(fill="both", expand=True, padx=8, pady=8)

        # Figure à 1 ligne, 2 colonnes
        fig = Figure(figsize=(10, 5), dpi=100)
        ax1 = fig.add_subplot(121)
        ax2 = fig.add_subplot(122)

        # Dessin G_data
        pos1 = nx.spring_layout(self.G_data, seed=42)
        nodes_data = {str(n) for n in self.G_data.nodes()}
        nodes_excel = {str(n) for n in self.G_excel.nodes()}
        colors1 = ["#ffcc00" if str(n) not in nodes_excel else "#87CEEB" for n in self.G_data.nodes()]
        nx.draw_networkx(self.G_data, pos1, ax=ax1, node_color=colors1, node_size=350, font_size=7, edge_color="#888888")
        ax1.set_title("Données (jaune = absent dans Excel)")
        ax1.axis("off")

        # Dessin G_excel
        pos2 = nx.spring_layout(self.G_excel, seed=42)
        colors2 = ["#ff9999" if str(n) not in nodes_data else "#87CEEB" for n in self.G_excel.nodes()]
        nx.draw_networkx(self.G_excel, pos2, ax=ax2, node_color=colors2, node_size=350, font_size=7, edge_color="#888888")
        ax2.set_title("Excel (rouge = absent dans Données)")
        ax2.axis("off")

        fig.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=container)
        canvas.get_tk_widget().pack(fill="both", expand=True)
        canvas.draw_idle()

        # Pan/Zoom
        self._current_view = {}
        self._is_panning = False
        self._pan_ax = None
        self._last_xy = None

        self.fig = fig
        self.canvas = canvas
        self._enable_pan_zoom(canvas, [ax1, ax2])

    # ------- Pan/Zoom à la molette --------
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

            if not hasattr(self, "_current_view"):
                self._current_view = {}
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
        if not getattr(self, "_is_panning", False) or self._pan_ax is None:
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
            if not hasattr(self, "_current_view"):
                self._current_view = {}
            self._current_view[ax] = (ax.get_xlim(), ax.get_ylim())
            self.canvas.draw_idle()
        except Exception:
            pass