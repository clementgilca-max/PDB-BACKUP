import sys
from tkinter import Toplevel, Frame, Label, ttk, StringVar, messagebox
from typing import Optional

# On utilise maintenant la fonction qui construit un graphe de BOÎTES (nœuds = boîtes)
from routes import build_box_graph_by_cables

class GraphBoitesWindow:
    """
    Vue 'Carte des Boîtes (graphique)'.
    Améliorations de lisibilité:
    - Layout Graphviz (dot/sfdp) si dispo, sinon spring
    - Labels courts et optionnels
    - Taille des nœuds selon degré
    - Arêtes courbées translucides
    - Légende, export SVG
    - Pan/Zoom souris conservé
    """
    def __init__(self, root, df_combined, title_suffix: str):
        self.root = root
        self.df = df_combined
        self.top = Toplevel(root)
        self.top.title(f"Carte des Boîtes - {title_suffix}")
        try:
            if sys.platform.startswith("win"):
                self.top.state('zoomed')
            else:
                self.top.attributes('-zoomed', True)
        except Exception:
            sw, sh = self.top.winfo_screenwidth(), self.top.winfo_screenheight()
            self.top.geometry(f"{int(sw*0.9)}x{int(sh*0.85)}")
        self.top.minsize(1000, 650)

        # Barre d’outils
        tb = Frame(self.top)
        tb.pack(fill="x", padx=8, pady=6)

        Label(tb, text="Layout:").pack(side="left", padx=(0, 4))
        self.var_layout = StringVar(value="auto")
        self.cb_layout = ttk.Combobox(tb, textvariable=self.var_layout, state="readonly", width=16,
                                      values=["auto", "graphviz-dot", "graphviz-sfdp", "spring", "kamada_kawai", "circular", "shell"])
        self.cb_layout.pack(side="left")
        self.cb_layout.bind("<<ComboboxSelected>>", lambda e: self._draw())

        Label(tb, text="Rechercher nœud:").pack(side="left", padx=(12, 4))
        self.var_search = StringVar()
        ent = ttk.Entry(tb, textvariable=self.var_search, width=26)
        ent.pack(side="left")
        self.var_search.trace_add("write", lambda *a: self._draw())

        self.var_show_labels = StringVar(value="Oui")
        ttk.Checkbutton(tb, text="Afficher labels", variable=self.var_show_labels,
                        onvalue="Oui", offvalue="Non", command=self._draw).pack(side="left", padx=(12, 6))
        self.var_short_labels = StringVar(value="Oui")
        ttk.Checkbutton(tb, text="Labels courts", variable=self.var_short_labels,
                        onvalue="Oui", offvalue="Non", command=self._draw).pack(side="left")

        ttk.Button(tb, text="Exporter SVG", command=self._export_svg).pack(side="right", padx=(0, 6))
        ttk.Button(tb, text="Exporter PNG", command=self._export_png).pack(side="right")

        # Canvas Matplotlib si dispo
        try:
            import matplotlib
            matplotlib.use("TkAgg")
            from matplotlib.figure import Figure
            from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
        except Exception:
            self.fig = None
            self.canvas = None
            messagebox.showinfo("Carte des Boîtes", "Matplotlib n'est pas installé. pip install matplotlib")
            return

        self.Figure = Figure
        self.FigureCanvasTkAgg = FigureCanvasTkAgg

        self.fig = self.Figure(figsize=(8, 6), dpi=110)
        self.ax = self.fig.add_subplot(111)
        self.canvas = self.FigureCanvasTkAgg(self.fig, master=self.top)
        self.canvas.get_tk_widget().pack(fill="both", expand=True)

        # Etat pan/zoom
        self._current_view = {}  # map {ax: (xlim, ylim)}
        self._is_panning = False
        self._pan_ax = None
        self._last_xy = None
        self._enable_pan_zoom(self.canvas, [self.ax])

        self._draw()

    def _build_graph(self):
        try:
            # Utiliser le graphe centré sur les boîtes (nœuds = boîtes).
            G = build_box_graph_by_cables(self.df, )
            return G
        except Exception as e:
            messagebox.showerror("Carte des Boîtes", f"Erreur: {e}")
            return None

    def _layout_positions(self, G):
        import networkx as nx
        layout = self.var_layout.get()

        # Graphviz si dispo
        if layout in ("auto", "graphviz-dot", "graphviz-sfdp"):
            pos = None
            try:
                from networkx.drawing.nx_agraph import graphviz_layout  # pygraphviz
                prog = "dot" if layout != "graphviz-sfdp" else "sfdp"
                pos = graphviz_layout(G, prog=prog)
            except Exception:
                try:
                    from networkx.drawing.nx_pydot import graphviz_layout  # pydot
                    prog = "dot" if layout != "graphviz-sfdp" else "sfdp"
                    pos = graphviz_layout(G, prog=prog)
                except Exception:
                    pos = None
            if pos is not None or layout != "auto":
                return pos if pos is not None else nx.spring_layout(G, seed=42)

        if layout == "kamada_kawai":
            return nx.kamada_kawai_layout(G)
        elif layout == "circular":
            return nx.circular_layout(G)
        elif layout == "shell":
            return nx.shell_layout(G)
        else:
            return nx.spring_layout(G, seed=42)

    def _shorten_label(self, s: str) -> str:
        tokens = re_split_tokens(s)
        if len(tokens) >= 2:
            cand = f"{tokens[-2]} {tokens[-1]}"
            return cand if len(cand) <= 18 else tokens[-1]
        return tokens[-1] if tokens else s

    def _draw(self):
        if not self.fig:
            return
        import networkx as nx
        G = self._build_graph()
        if G is None or G.number_of_nodes() == 0:
            self.ax.clear()
            self.ax.text(0.5, 0.5, "Aucune donnée de graphe", ha="center", va="center")
            self.canvas.draw_idle()
            return

        prev = self._current_view.get(self.ax, None)
        self.ax.clear()

        search = self.var_search.get().strip().lower()
        pos = self._layout_positions(G)

        # Taille selon degré
        deg = dict(G.degree())
        node_sizes = [260 + 70 * min(deg.get(n, 0), 6) for n in G.nodes()]

        # Couleur avec mise en évidence de la recherche
        node_colors = []
        for n in G.nodes():
            if search and search in str(n).lower():
                node_colors.append("#ffcc00")
            else:
                node_colors.append("#87CEEB")

        # Nœuds
        nx.draw_networkx_nodes(G, pos, ax=self.ax, node_color=node_colors, node_size=node_sizes, edgecolors="#2c3e50", linewidths=0.8)

        # Labels optionnels
        if self.var_show_labels.get() == "Oui":
            labels_map = {n: (self._shorten_label(str(n)) if self.var_short_labels.get() == "Oui" else str(n)) for n in G.nodes()}
            nx.draw_networkx_labels(
                G, pos, ax=self.ax, labels=labels_map, font_size=9,
                bbox=dict(facecolor="white", alpha=0.7, edgecolor="none", boxstyle="round,pad=0.2")
            )

        # Arêtes translucides et légèrement courbées
        nx.draw_networkx_edges(G, pos, ax=self.ax, edge_color="#888888", alpha=0.32, width=1.3, connectionstyle="arc3,rad=0.10")

        # Légende simple
        try:
            import matplotlib.patches as mpatches
            patch_node = mpatches.Patch(facecolor="#87CEEB", edgecolor="#2c3e50", label="Boîte/Câble")
            self.ax.legend(handles=[patch_node], loc="upper left", fontsize=9, frameon=True, framealpha=0.85)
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

    def _export_png(self):
        if not self.fig:
            return
        from tkinter import filedialog
        path = filedialog.asksaveasfilename(defaultextension=".png", filetypes=[("PNG", "*.png")],
                                            title="Exporter l'image du graphe")
        if not path:
            return
        try:
            self.fig.savefig(path, dpi=160, facecolor="white")
            messagebox.showinfo("Export", f"Image exportée: {path}")
        except Exception as e:
            messagebox.showerror("Export", f"Échec: {e}")

    def _export_svg(self):
        if not self.fig:
            return
        from tkinter import filedialog
        path = filedialog.asksaveasfilename(defaultextension=".svg", filetypes=[("SVG", "*.svg")],
                                            title="Exporter en SVG (vectoriel)")
        if not path:
            return
        try:
            self.fig.savefig(path, format="svg", facecolor="white")
            messagebox.showinfo("Export", f"SVG exporté: {path}")
        except Exception as e:
            messagebox.showerror("Export", f"Échec: {e}")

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


# Utilitaires pour labels courts
import re
def re_split_tokens(s: str):
    return re.split(r"[_\-\s]+", str(s).strip())