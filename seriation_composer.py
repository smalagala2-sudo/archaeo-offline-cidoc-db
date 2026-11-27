"""
Seriation Composer — Correspondence-Analysis based artifact seriation tool.

Inspired by the classic "Blegen Seriation Composer" style tools used for
Troia-style pottery seriation (Excavation Unit x Pottery Shape matrices,
plotted with a rotatable coordinate system to reveal the "horseshoe"
Guttman effect that indicates chronological ordering).

This module is self-contained and dependency-injected so it can be
embedded into app.py's existing ttk.Notebook without needing to import
any app.py internals directly (avoids circular imports).

Usage from app.py:

    try:
        from seriation_composer import add_seriation_composer_tab
    except Exception:
        add_seriation_composer_tab = None
    ...
    if add_seriation_composer_tab is not None:
        add_seriation_composer_tab(notebook, get_connection, log_action, current_user)
"""

import math
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import numpy as np
import matplotlib
matplotlib.use("TkAgg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk


# ---- Field choices shown in the dropdowns -----------------------------
# (kept as plain column names from the `artifacts` table so this module
#  never needs to know about the rest of app.py's schema helpers)
UNIT_FIELDS = ["excavation_site", "layer", "project", "grid_square",
               "context", "site_code", "year"]
TYPE_FIELDS = ["coin_type", "material", "shape", "sub_type", "name_en",
               "condition"]
NUMERIC_FIELDS = ["length_x", "width_y", "height_z", "radius", "thickness",
                   "artifact_length", "artifact_width", "artifact_height",
                   "art_length", "art_width", "weight_g", "year"]
COLOR_BY_FIELDS = ["material", "coin_type", "layer", "excavation_site",
                    "condition", "shape"]

ROTATE_RANGES = [22.5, 45, 90, 360]

PALETTE = ["#1A5276", "#C0392B", "#1E8449", "#B7950B", "#6C3483",
           "#117864", "#A04000", "#5B2C6F", "#0E6655", "#943126",
           "#1F618D", "#7D6608"]


def _safe_float(v):
    if v is None:
        return None
    try:
        return float(str(v).strip())
    except (TypeError, ValueError):
        return None


def compute_correspondence_analysis(matrix):
    """Classic (symmetric) Correspondence Analysis via SVD of the
    chi-square standardized residuals matrix.

    matrix: 2D array-like of non-negative counts (rows=units, cols=types)
    Returns (row_coords[n,2], col_coords[m,2], explained_inertia[2])
    """
    M = np.array(matrix, dtype=float)
    total = M.sum()
    if total <= 0:
        raise ValueError("Empty contingency table — no data to analyze.")

    P = M / total
    row_mass = P.sum(axis=1)
    col_mass = P.sum(axis=0)
    row_mass_safe = np.where(row_mass == 0, 1e-12, row_mass)
    col_mass_safe = np.where(col_mass == 0, 1e-12, col_mass)

    expected = np.outer(row_mass, col_mass)
    S = (P - expected) / np.sqrt(np.outer(row_mass_safe, col_mass_safe))

    U, sigma, Vt = np.linalg.svd(S, full_matrices=False)
    k = min(2, len(sigma))

    dr_inv_sqrt = 1.0 / np.sqrt(row_mass_safe)
    dc_inv_sqrt = 1.0 / np.sqrt(col_mass_safe)

    row_coords = (dr_inv_sqrt[:, None] * U[:, :k]) * sigma[:k]
    col_coords = (dc_inv_sqrt[:, None] * Vt.T[:, :k]) * sigma[:k]

    if row_coords.shape[1] < 2:
        row_coords = np.hstack([row_coords, np.zeros((row_coords.shape[0], 1))])
        col_coords = np.hstack([col_coords, np.zeros((col_coords.shape[0], 1))])

    inertia = sigma ** 2
    total_inertia = inertia.sum()
    explained = (inertia[:2] / total_inertia) if total_inertia > 0 else np.zeros(2)
    if len(explained) < 2:
        explained = np.append(explained, 0.0)
    return row_coords, col_coords, explained


def _rotate(points, degrees):
    """Rotate an (n,2) array of points about the origin by `degrees`."""
    if points is None or len(points) == 0:
        return points
    theta = math.radians(degrees)
    c, s = math.cos(theta), math.sin(theta)
    rot = np.array([[c, -s], [s, c]])
    return points @ rot.T


# ------------------------------------------------------------ PCA -----
def compute_pca(X):
    """Standardized PCA via SVD. X: (n_samples, n_features).
    Returns (coords[n,2], explained_variance_ratio[2])."""
    X = np.array(X, dtype=float)
    mean = X.mean(axis=0)
    std = X.std(axis=0)
    std_safe = np.where(std == 0, 1.0, std)
    Xs = (X - mean) / std_safe

    U, sigma, Vt = np.linalg.svd(Xs, full_matrices=False)
    k = min(2, len(sigma))
    coords = U[:, :k] * sigma[:k]
    if coords.shape[1] < 2:
        coords = np.hstack([coords, np.zeros((coords.shape[0], 1))])

    var = sigma ** 2
    total_var = var.sum()
    explained = (var[:2] / total_var) if total_var > 0 else np.zeros(2)
    if len(explained) < 2:
        explained = np.append(explained, 0.0)
    return coords, explained


# ------------------------------------------------------ Cluster Analysis --
def _kmeans_plus_plus_init(X, k, rng):
    n = X.shape[0]
    centroids = [X[rng.integers(0, n)]]
    for _ in range(1, k):
        dist_sq = np.min([np.sum((X - c) ** 2, axis=1) for c in centroids], axis=0)
        probs = dist_sq / dist_sq.sum() if dist_sq.sum() > 0 else np.ones(n) / n
        idx = rng.choice(n, p=probs)
        centroids.append(X[idx])
    return np.array(centroids)


def kmeans_numpy(X, k, n_init=10, max_iter=200, seed=42):
    """Simple K-Means (no external dependency). Returns (labels[n], centroids[k,d])."""
    X = np.array(X, dtype=float)
    n = X.shape[0]
    if k < 1 or k > n:
        raise ValueError(f"K must be between 1 and {n} (number of units).")
    rng = np.random.default_rng(seed)

    best_labels, best_centroids, best_inertia = None, None, np.inf
    for _ in range(n_init):
        centroids = _kmeans_plus_plus_init(X, k, rng)
        labels = np.zeros(n, dtype=int)
        for _ in range(max_iter):
            dists = np.array([np.sum((X - c) ** 2, axis=1) for c in centroids])  # (k, n)
            new_labels = np.argmin(dists, axis=0)
            if np.array_equal(new_labels, labels) and _ > 0:
                labels = new_labels
                break
            labels = new_labels
            new_centroids = np.array([
                X[labels == j].mean(axis=0) if np.any(labels == j) else centroids[j]
                for j in range(k)
            ])
            centroids = new_centroids
        inertia = sum(np.sum((X[labels == j] - centroids[j]) ** 2) for j in range(k))
        if inertia < best_inertia:
            best_inertia, best_labels, best_centroids = inertia, labels.copy(), centroids.copy()
    return best_labels, best_centroids


def agglomerative_cluster(X, k, linkage="average"):
    """Simple agglomerative hierarchical clustering (Lance-Williams update).
    Returns (labels[n] for k clusters, merge_history) where merge_history is a
    list of (id_a, id_b, distance, size_new) in merge order, usable for a dendrogram."""
    X = np.array(X, dtype=float)
    n = X.shape[0]
    if k < 1 or k > n:
        raise ValueError(f"K must be between 1 and {n} (number of units).")

    # pairwise Euclidean distances
    diff = X[:, None, :] - X[None, :, :]
    D = np.sqrt(np.sum(diff ** 2, axis=2))
    np.fill_diagonal(D, np.inf)

    active = {i: [i] for i in range(n)}       # cluster_id -> member indices
    sizes = {i: 1 for i in range(n)}
    dist = {(i, j): D[i, j] for i in range(n) for j in range(i + 1, n)}
    next_id = n
    merge_history = []

    def d(a, b):
        return dist.get((a, b), dist.get((b, a), np.inf))

    while len(active) > k:
        best_pair, best_dist = None, np.inf
        keys = list(active.keys())
        for i in range(len(keys)):
            for j in range(i + 1, len(keys)):
                a, b = keys[i], keys[j]
                dd = d(a, b)
                if dd < best_dist:
                    best_dist, best_pair = dd, (a, b)
        a, b = best_pair
        na, nb = sizes[a], sizes[b]
        new_id = next_id
        next_id += 1
        merge_history.append((a, b, best_dist, na + nb))

        # Lance-Williams update for the new cluster's distance to every other cluster
        for c in list(active.keys()):
            if c in (a, b):
                continue
            dac, dbc = d(a, c), d(b, c)
            if linkage == "average":
                nd = (na * dac + nb * dbc) / (na + nb)
            elif linkage == "complete":
                nd = max(dac, dbc)
            else:  # "single"
                nd = min(dac, dbc)
            dist[(new_id, c)] = nd

        active[new_id] = active[a] + active[b]
        sizes[new_id] = na + nb
        del active[a], active[b]
        sizes.pop(a); sizes.pop(b)

    labels = np.zeros(n, dtype=int)
    for cluster_num, (cid, members) in enumerate(active.items()):
        for m in members:
            labels[m] = cluster_num
    return labels, merge_history


# --------------------------------------------------------------- MDS --
def brainerd_robinson_distance(M):
    """Classic archaeological Brainerd-Robinson dissimilarity between rows
    (excavation units / assemblages), based on their artifact-type percentage
    profiles. 0 = identical assemblage composition, 100 = completely different."""
    M = np.array(M, dtype=float)
    row_sums = M.sum(axis=1, keepdims=True)
    row_sums_safe = np.where(row_sums == 0, 1e-12, row_sums)
    pct = (M / row_sums_safe) * 100.0
    n = pct.shape[0]
    D = np.zeros((n, n))
    for i in range(n):
        for j in range(n):
            D[i, j] = np.sum(np.abs(pct[i] - pct[j])) / 2.0
    return D


def classical_mds(D, k=2):
    """Classical (Torgerson) metric MDS via double-centering + eigendecomposition."""
    D = np.array(D, dtype=float)
    n = D.shape[0]
    J = np.eye(n) - np.ones((n, n)) / n
    B = -0.5 * J @ (D ** 2) @ J
    eigvals, eigvecs = np.linalg.eigh(B)
    order = np.argsort(eigvals)[::-1]
    eigvals, eigvecs = eigvals[order], eigvecs[:, order]
    eigvals_clipped = np.clip(eigvals[:k], 0, None)
    coords = eigvecs[:, :k] * np.sqrt(eigvals_clipped)
    if coords.shape[1] < 2:
        coords = np.hstack([coords, np.zeros((coords.shape[0], 1))])
    total = np.clip(eigvals, 0, None).sum()
    explained = (eigvals_clipped / total) if total > 0 else np.zeros(k)
    if len(explained) < 2:
        explained = np.append(explained, 0.0)
    return coords, explained


# --------------------------------------- Matrix Seriation (Reciprocal Averaging) --
def reciprocal_averaging(M, n_iter=500, tol=1e-9):
    """Classic matrix-seriation algorithm: iteratively scores rows and columns
    from each other until the ordering that concentrates matrix mass along
    the diagonal converges. Returns (row_scores[n], col_scores[m])."""
    M = np.array(M, dtype=float)
    n, m = M.shape
    col_scores = np.linspace(0, 1, m)
    row_scores = np.linspace(0, 1, n)

    row_totals = M.sum(axis=1)
    col_totals = M.sum(axis=0)
    row_totals_safe = np.where(row_totals == 0, 1e-12, row_totals)
    col_totals_safe = np.where(col_totals == 0, 1e-12, col_totals)

    for _ in range(n_iter):
        new_row = (M @ col_scores) / row_totals_safe
        rmin, rmax = new_row.min(), new_row.max()
        new_row = (new_row - rmin) / (rmax - rmin) if rmax > rmin else new_row

        new_col = (M.T @ new_row) / col_totals_safe
        cmin, cmax = new_col.min(), new_col.max()
        new_col = (new_col - cmin) / (cmax - cmin) if cmax > cmin else new_col

        if np.max(np.abs(new_row - row_scores)) < tol and np.max(np.abs(new_col - col_scores)) < tol:
            row_scores, col_scores = new_row, new_col
            break
        row_scores, col_scores = new_row, new_col

    return row_scores, col_scores



class SeriationComposerFrame(tk.Frame):
    def __init__(self, master, get_connection, log_action, current_user, **kw):
        super().__init__(master, bg="#f0f0f0", **kw)
        self.get_connection = get_connection
        self.log_action = log_action
        self.current_user = current_user

        self.mode_var = tk.StringVar(value="ca")
        self._site_options = self._fetch_site_options(get_connection)
        self.site_filter_var = tk.StringVar(value="(All Sites)")
        self.unit_field_var = tk.StringVar(value=UNIT_FIELDS[0])
        self.type_field_var = tk.StringVar(value=TYPE_FIELDS[0])
        self.min_count_var = tk.IntVar(value=2)

        self.x_field_var = tk.StringVar(value=NUMERIC_FIELDS[0])
        self.y_field_var = tk.StringVar(value=NUMERIC_FIELDS[1])
        self.color_field_var = tk.StringVar(value=COLOR_BY_FIELDS[0])

        self.cluster_algo_var = tk.StringVar(value="kmeans")
        self.cluster_k_var = tk.IntVar(value=3)
        self.cluster_linkage_var = tk.StringVar(value="average")

        self.show_units_var = tk.BooleanVar(value=True)
        self.show_types_var = tk.BooleanVar(value=True)
        self.show_labels_var = tk.BooleanVar(value=False)
        self.connect_seq_var = tk.BooleanVar(value=True)
        self.show_grid_var = tk.BooleanVar(value=True)

        self.rotate_range_var = tk.DoubleVar(value=90)
        self.rotation_var = tk.DoubleVar(value=0)

        self._row_coords = None
        self._col_coords = None
        self._row_labels = []
        self._col_labels = []
        self._explained = (0.0, 0.0)
        self._manual_points = None
        self._manual_colors = None
        self._manual_labels = None
        self._cluster_labels = None
        self._pca_points = None
        self._pca_labels = None
        self._pca_colors = None
        self._mds_points = None
        self._ra_matrix = None
        self._ra_row_order = None
        self._ra_col_order = None
        self._merge_history = None

        self._build_ui()

    def _fetch_site_options(self, get_connection):
        try:
            conn = get_connection()
            cur = conn.cursor()
            cur.execute("""SELECT DISTINCT excavation_site FROM artifacts
                           WHERE excavation_site IS NOT NULL AND TRIM(excavation_site) != ''
                           ORDER BY excavation_site""")
            sites = [r[0] for r in cur.fetchall()]
            conn.close()
        except Exception:
            sites = []
        return ["(All Sites)"] + sites

    # ------------------------------------------------------------ UI --
    def _build_ui(self):
        tk.Label(self, text="Seriation Composer — CA / PCA / Cluster / MDS / Matrix Seriation / Manual",
                 font=("Arial", 12, "bold"), bg="#1A5276", fg="white").pack(fill="x", pady=0)
        tk.Label(self, text="Rotate the coordinate system to find the axis of chronological seriation "
                             "(the classic Blegen-style 'horseshoe' effect).",
                 font=("Arial", 8, "italic"), bg="#EBF5FB", fg="#1A5276").pack(fill="x")

        body = tk.Frame(self, bg="#f0f0f0")
        body.pack(fill="both", expand=True, padx=8, pady=6)

        # ---- left control column ----
        left = tk.Frame(body, bg="#f0f0f0", width=270)
        left.pack(side="left", fill="y")
        left.pack_propagate(False)

        mode_f = tk.LabelFrame(left, text="  Analysis Mode  ", bg="#f0f0f0",
                                font=("Arial", 9, "bold"), fg="#1A5276")
        mode_f.pack(fill="x", pady=(0, 6))
        modes = [
            ("ca", "Correspondence Analysis (auto seriation)"),
            ("pca", "PCA (multi-measurement)"),
            ("cluster", "Cluster Analysis (K-Means / Hierarchical)"),
            ("mds", "MDS (Brainerd-Robinson distance map)"),
            ("matrix", "Matrix Seriation (Reciprocal Averaging)"),
            ("manual", "Manual Scatter (pick fields)"),
        ]
        for val, txt in modes:
            tk.Radiobutton(mode_f, text=txt, variable=self.mode_var, value=val, bg="#f0f0f0",
                            command=self._on_mode_change, wraplength=230, justify="left").pack(anchor="w", padx=6, pady=1)

        self.ca_frame = tk.LabelFrame(left, text="  Unit × Type Fields  ", bg="#f0f0f0",
                                       font=("Arial", 9, "bold"), fg="#1A5276")
        self.ca_frame.pack(fill="x", pady=(0, 6))
        tk.Label(self.ca_frame, text="Site filter:", bg="#f0f0f0").grid(row=0, column=0, sticky="w", padx=4, pady=2)
        self.site_combo = ttk.Combobox(self.ca_frame, textvariable=self.site_filter_var,
                                        values=self._site_options, state="readonly", width=16)
        self.site_combo.grid(row=0, column=1, padx=4, pady=2)
        self.site_combo.bind("<<ComboboxSelected>>", self._on_site_filter_change)
        tk.Label(self.ca_frame, text="Unit field (rows):", bg="#f0f0f0").grid(row=1, column=0, sticky="w", padx=4, pady=2)
        ttk.Combobox(self.ca_frame, textvariable=self.unit_field_var, values=UNIT_FIELDS,
                     state="readonly", width=16).grid(row=1, column=1, padx=4, pady=2)
        tk.Label(self.ca_frame, text="Type field (cols):", bg="#f0f0f0").grid(row=2, column=0, sticky="w", padx=4, pady=2)
        ttk.Combobox(self.ca_frame, textvariable=self.type_field_var, values=TYPE_FIELDS,
                     state="readonly", width=16).grid(row=2, column=1, padx=4, pady=2)
        tk.Label(self.ca_frame, text="Min count / cell:", bg="#f0f0f0").grid(row=3, column=0, sticky="w", padx=4, pady=2)
        tk.Spinbox(self.ca_frame, from_=1, to=50, textvariable=self.min_count_var, width=6).grid(row=3, column=1, sticky="w", padx=4, pady=2)
        tk.Label(self.ca_frame, text="(Pick one Site to seriate its\nlayers/contexts by themselves)",
                 bg="#f0f0f0", font=("Arial", 7, "italic"), fg="#5F6A6A", justify="left").grid(
                     row=4, column=0, columnspan=2, sticky="w", padx=4)
        tk.Button(self.ca_frame, text="▶ Compute", bg="#1A5276", fg="white",
                  font=("Arial", 9, "bold"), command=self.compute_and_draw).grid(row=5, column=0, columnspan=2, pady=6, padx=4, sticky="we")

        self.cluster_frame = tk.LabelFrame(left, text="  Cluster Options  ", bg="#f0f0f0",
                                            font=("Arial", 9, "bold"), fg="#1A5276")
        tk.Label(self.cluster_frame, text="Algorithm:", bg="#f0f0f0").grid(row=0, column=0, sticky="w", padx=4, pady=2)
        algo_box = ttk.Combobox(self.cluster_frame, textvariable=self.cluster_algo_var,
                                 values=["kmeans", "hierarchical"], state="readonly", width=13)
        algo_box.grid(row=0, column=1, padx=4, pady=2)
        algo_box.bind("<<ComboboxSelected>>", lambda e: self._on_cluster_algo_change())
        tk.Label(self.cluster_frame, text="Clusters (K):", bg="#f0f0f0").grid(row=1, column=0, sticky="w", padx=4, pady=2)
        tk.Spinbox(self.cluster_frame, from_=2, to=12, textvariable=self.cluster_k_var, width=6).grid(row=1, column=1, sticky="w", padx=4, pady=2)
        self.linkage_label = tk.Label(self.cluster_frame, text="Linkage:", bg="#f0f0f0")
        self.linkage_label.grid(row=2, column=0, sticky="w", padx=4, pady=2)
        self.linkage_box = ttk.Combobox(self.cluster_frame, textvariable=self.cluster_linkage_var,
                                         values=["average", "complete", "single"], state="readonly", width=13)
        self.linkage_box.grid(row=2, column=1, padx=4, pady=2)
        self._on_cluster_algo_change()

        self.pca_frame = tk.LabelFrame(left, text="  PCA Fields  ", bg="#f0f0f0",
                                        font=("Arial", 9, "bold"), fg="#1A5276")
        tk.Label(self.pca_frame, text="Measurements (ctrl/shift-click\nto pick 2 or more):",
                 bg="#f0f0f0", justify="left").pack(anchor="w", padx=4, pady=(2, 0))
        self.pca_listbox = tk.Listbox(self.pca_frame, selectmode="extended", height=6, exportselection=False)
        for f in NUMERIC_FIELDS:
            self.pca_listbox.insert("end", f)
        for i in range(min(4, len(NUMERIC_FIELDS))):
            self.pca_listbox.selection_set(i)
        self.pca_listbox.pack(fill="x", padx=4, pady=2)
        tk.Label(self.pca_frame, text="Color by:", bg="#f0f0f0").pack(anchor="w", padx=4)
        ttk.Combobox(self.pca_frame, textvariable=self.color_field_var, values=COLOR_BY_FIELDS,
                     state="readonly", width=16).pack(anchor="w", padx=4, pady=2)
        tk.Button(self.pca_frame, text="▶ Compute PCA", bg="#1A5276", fg="white",
                  font=("Arial", 9, "bold"), command=self.compute_and_draw).pack(fill="x", padx=4, pady=6)

        self.manual_frame = tk.LabelFrame(left, text="  Manual Fields  ", bg="#f0f0f0",
                                           font=("Arial", 9, "bold"), fg="#1A5276")
        tk.Label(self.manual_frame, text="X field:", bg="#f0f0f0").grid(row=0, column=0, sticky="w", padx=4, pady=2)
        ttk.Combobox(self.manual_frame, textvariable=self.x_field_var, values=NUMERIC_FIELDS,
                     state="readonly", width=16).grid(row=0, column=1, padx=4, pady=2)
        tk.Label(self.manual_frame, text="Y field:", bg="#f0f0f0").grid(row=1, column=0, sticky="w", padx=4, pady=2)
        ttk.Combobox(self.manual_frame, textvariable=self.y_field_var, values=NUMERIC_FIELDS,
                     state="readonly", width=16).grid(row=1, column=1, padx=4, pady=2)
        tk.Label(self.manual_frame, text="Color by:", bg="#f0f0f0").grid(row=2, column=0, sticky="w", padx=4, pady=2)
        ttk.Combobox(self.manual_frame, textvariable=self.color_field_var, values=COLOR_BY_FIELDS,
                     state="readonly", width=16).grid(row=2, column=1, padx=4, pady=2)
        tk.Button(self.manual_frame, text="▶ Draw Scatter", bg="#1A5276", fg="white",
                  font=("Arial", 9, "bold"), command=self.compute_and_draw).grid(row=3, column=0, columnspan=2, pady=6, padx=4, sticky="we")

        disp_f = tk.LabelFrame(left, text="  Display  ", bg="#f0f0f0",
                                font=("Arial", 9, "bold"), fg="#1A5276")
        disp_f.pack(fill="x", pady=(0, 6))
        tk.Checkbutton(disp_f, text="Show Units / Points", variable=self.show_units_var,
                        bg="#f0f0f0", command=self._redraw).pack(anchor="w", padx=6)
        tk.Checkbutton(disp_f, text="Show Types", variable=self.show_types_var,
                        bg="#f0f0f0", command=self._redraw).pack(anchor="w", padx=6)
        tk.Checkbutton(disp_f, text="Show Labels", variable=self.show_labels_var,
                        bg="#f0f0f0", command=self._redraw).pack(anchor="w", padx=6)
        tk.Checkbutton(disp_f, text="Connect Seriation Sequence", variable=self.connect_seq_var,
                        bg="#f0f0f0", command=self._redraw).pack(anchor="w", padx=6)
        tk.Checkbutton(disp_f, text="Show Grid", variable=self.show_grid_var,
                        bg="#f0f0f0", command=self._redraw).pack(anchor="w", padx=6)

        self.rot_f = tk.LabelFrame(left, text="  Rotate Coordinate System  ", bg="#f0f0f0",
                               font=("Arial", 9, "bold"), fg="#1A5276")
        self.rot_f.pack(fill="x", pady=(0, 6))
        self.rot_scale = tk.Scale(self.rot_f, from_=0, to=self.rotate_range_var.get(),
                                   orient="horizontal", variable=self.rotation_var,
                                   bg="#f0f0f0", showvalue=False, command=lambda e: self._on_rotate())
        self.rot_scale.pack(fill="x", padx=6, pady=(4, 0))
        tk.Button(self.rot_f, text="RESET", bg="#5F5E5A", fg="white",
                  command=self._reset_rotation).pack(pady=4)
        range_f = tk.Frame(self.rot_f, bg="#f0f0f0")
        range_f.pack(fill="x", padx=6, pady=(0, 4))
        for rng in ROTATE_RANGES:
            tk.Radiobutton(range_f, text=f"0–{rng}", variable=self.rotate_range_var, value=rng,
                            bg="#f0f0f0", command=self._on_range_change).pack(side="left", padx=2)
        self.rotation_label = tk.Label(self.rot_f, text="Rotation: 0°", bg="#f0f0f0")
        self.rotation_label.pack(pady=(0, 4))

        self.export_btn = tk.Button(left, text="💾  Export Image", bg="#27AE60", fg="white",
                  font=("Arial", 9, "bold"), command=self._export_image)
        self.export_btn.pack(fill="x", pady=(4, 0))

        # ---- center: plot canvas ----
        center = tk.Frame(body, bg="white")
        center.pack(side="left", fill="both", expand=True, padx=(8, 8))
        self.fig, self.ax = plt.subplots(figsize=(6.5, 6))
        self.canvas = FigureCanvasTkAgg(self.fig, master=center)
        self.canvas.get_tk_widget().pack(fill="both", expand=True)
        toolbar_frame = tk.Frame(center, bg="white")
        toolbar_frame.pack(fill="x")
        NavigationToolbar2Tk(self.canvas, toolbar_frame)
        self._draw_placeholder()

        # ---- right: seriation order list ----
        right = tk.LabelFrame(body, text="  📋 Results  ", bg="#f0f0f0",
                               font=("Arial", 9, "bold"), fg="#1A5276", width=230)
        right.pack(side="left", fill="y")
        right.pack_propagate(False)
        self.order_list = tk.Listbox(right, font=("Consolas", 9))
        self.order_list.pack(fill="both", expand=True, padx=4, pady=4)
        self.inertia_label = tk.Label(right, text="", bg="#f0f0f0", font=("Arial", 8), justify="left", wraplength=210)
        self.inertia_label.pack(fill="x", padx=4, pady=(0, 4))

        self._on_mode_change()

    def _on_mode_change(self):
        mode = self.mode_var.get()
        for w in (self.ca_frame, self.cluster_frame, self.pca_frame, self.manual_frame):
            w.pack_forget()
        if mode in ("ca", "cluster", "mds", "matrix"):
            self.ca_frame.pack(fill="x", pady=(0, 6))
            if mode == "cluster":
                self.cluster_frame.pack(fill="x", pady=(0, 6))
        elif mode == "pca":
            self.pca_frame.pack(fill="x", pady=(0, 6))
        else:  # manual
            self.manual_frame.pack(fill="x", pady=(0, 6))

        # rotation doesn't apply to the Matrix Seriation heatmap view
        if mode == "matrix":
            self.rot_f.pack_forget()
        else:
            self.rot_f.pack(fill="x", pady=(0, 6), before=self.export_btn)

    def _on_cluster_algo_change(self):
        if self.cluster_algo_var.get() == "hierarchical":
            self.linkage_label.grid()
            self.linkage_box.grid()
        else:
            self.linkage_label.grid_remove()
            self.linkage_box.grid_remove()

    def _on_site_filter_change(self, event=None):
        # A single site has only one excavation_site value, so seriating
        # "by site" no longer makes sense once a site is picked — switch
        # the Unit field to something that varies *within* that site.
        if self.site_filter_var.get() != "(All Sites)" and self.unit_field_var.get() == "excavation_site":
            self.unit_field_var.set("layer")

    def _on_range_change(self):
        self.rot_scale.config(to=self.rotate_range_var.get())
        if self.rotation_var.get() > self.rotate_range_var.get():
            self.rotation_var.set(0)
        self._on_rotate()

    def _reset_rotation(self):
        self.rotation_var.set(0)
        self._on_rotate()

    def _on_rotate(self):
        self.rotation_label.config(text=f"Rotation: {self.rotation_var.get():.1f}°")
        self._redraw()

    def _draw_placeholder(self):
        self.ax.clear()
        self.ax.text(0.5, 0.5, "Choose fields on the left and click\n"
                                "'Compute Seriation' / 'Draw Scatter'",
                     ha="center", va="center", fontsize=11, color="#5F5E5A",
                     transform=self.ax.transAxes)
        self.ax.set_xticks([]); self.ax.set_yticks([])
        self.canvas.draw()

    # -------------------------------------------------------- data --
    def _fetch_ca_matrix(self):
        unit_field = self.unit_field_var.get()
        type_field = self.type_field_var.get()
        site = self.site_filter_var.get()

        if site != "(All Sites)" and unit_field == "excavation_site":
            raise ValueError("A single site has only one 'excavation_site' value, so it can't be "
                              "used as the seriation Unit while a Site filter is active. Pick "
                              "'layer' (or another field that varies within the site) instead.")

        where = f"{unit_field} IS NOT NULL AND TRIM({unit_field}) != '' " \
                f"AND {type_field} IS NOT NULL AND TRIM({type_field}) != ''"
        params = []
        if site != "(All Sites)":
            where += " AND excavation_site = ?"
            params.append(site)

        conn = self.get_connection()
        cur = conn.cursor()
        cur.execute(f"""SELECT {unit_field}, {type_field}, COUNT(*) FROM artifacts
                        WHERE {where}
                        GROUP BY {unit_field}, {type_field}""", params)
        rows = cur.fetchall()
        conn.close()
        if not rows:
            raise ValueError("No data found for the selected Site / Unit / Type combination.")

        units = sorted({r[0] for r in rows})
        types = sorted({r[1] for r in rows})
        u_idx = {u: i for i, u in enumerate(units)}
        t_idx = {t: i for i, t in enumerate(types)}
        M = np.zeros((len(units), len(types)))
        for u, t, cnt in rows:
            M[u_idx[u], t_idx[t]] = cnt

        min_count = self.min_count_var.get()
        # drop sparse rows/cols below the minimum total count
        keep_rows = M.sum(axis=1) >= min_count
        keep_cols = M.sum(axis=0) >= min_count
        if keep_rows.sum() < 2 or keep_cols.sum() < 2:
            raise ValueError("Not enough data after applying the minimum-count filter — "
                              "lower the 'Min count / cell' value.")
        M = M[keep_rows][:, keep_cols]
        units = [u for u, k in zip(units, keep_rows) if k]
        types = [t for t, k in zip(types, keep_cols) if k]
        return M, units, types

    def _fetch_manual_points(self):
        x_field = self.x_field_var.get()
        y_field = self.y_field_var.get()
        color_field = self.color_field_var.get()
        conn = self.get_connection()
        cur = conn.cursor()
        cur.execute(f"""SELECT reg_number, {x_field}, {y_field}, {color_field}
                        FROM artifacts
                        WHERE {x_field} IS NOT NULL AND TRIM(CAST({x_field} AS TEXT)) != ''
                          AND {y_field} IS NOT NULL AND TRIM(CAST({y_field} AS TEXT)) != ''""")
        rows = cur.fetchall()
        conn.close()

        pts, labels, cats = [], [], []
        for reg, xv, yv, cat in rows:
            xf, yf = _safe_float(xv), _safe_float(yv)
            if xf is None or yf is None:
                continue
            pts.append((xf, yf))
            labels.append(reg or "")
            cats.append(cat or "Unknown")
        if len(pts) < 2:
            raise ValueError("Not enough numeric data for the selected X/Y fields.")
        return np.array(pts), labels, cats

    def _fetch_pca_data(self):
        selected_idx = self.pca_listbox.curselection()
        if len(selected_idx) < 2:
            raise ValueError("Pick at least 2 measurement fields for PCA (ctrl/shift-click in the list).")
        fields = [self.pca_listbox.get(i) for i in selected_idx]
        color_field = self.color_field_var.get()
        site = self.site_filter_var.get()

        cols = ", ".join(fields)
        where = "1=1"
        params = []
        if site != "(All Sites)":
            where += " AND excavation_site = ?"
            params.append(site)

        conn = self.get_connection()
        cur = conn.cursor()
        cur.execute(f"SELECT reg_number, {cols}, {color_field} FROM artifacts WHERE {where}", params)
        rows = cur.fetchall()
        conn.close()

        X, labels, cats = [], [], []
        for row in rows:
            reg = row[0]
            vals = [_safe_float(v) for v in row[1:1 + len(fields)]]
            cat = row[-1]
            if any(v is None for v in vals):
                continue
            X.append(vals)
            labels.append(reg or "")
            cats.append(cat or "Unknown")
        if len(X) < 3:
            raise ValueError("Not enough complete records for the selected measurement fields.")
        return np.array(X), labels, cats, fields

    # -------------------------------------------------------- draw --
    def compute_and_draw(self):
        mode = self.mode_var.get()
        try:
            if mode == "ca":
                M, units, types = self._fetch_ca_matrix()
                row_coords, col_coords, explained = compute_correspondence_analysis(M)
                self._row_coords, self._col_coords = row_coords, col_coords
                self._row_labels, self._col_labels = units, types
                self._explained = explained
                self.log_action("SERIATION_ANALYSIS",
                                 f"CA: site={self.site_filter_var.get()}, unit={self.unit_field_var.get()}, "
                                 f"type={self.type_field_var.get()}, units={len(units)}, types={len(types)}")

            elif mode == "pca":
                X, labels, cats, fields = self._fetch_pca_data()
                coords, explained = compute_pca(X)
                self._pca_points, self._pca_labels, self._pca_colors = coords, labels, cats
                self._explained = explained
                self.log_action("SERIATION_ANALYSIS",
                                 f"PCA: fields={fields}, color={self.color_field_var.get()}, n={len(labels)}")

            elif mode == "cluster":
                M, units, types = self._fetch_ca_matrix()
                row_coords, col_coords, explained = compute_correspondence_analysis(M)
                row_sums = M.sum(axis=1, keepdims=True)
                profiles = M / np.where(row_sums == 0, 1e-12, row_sums)
                k = self.cluster_k_var.get()
                if self.cluster_algo_var.get() == "hierarchical":
                    labels_arr, merge_hist = agglomerative_cluster(profiles, k, self.cluster_linkage_var.get())
                    self._merge_history = merge_hist
                else:
                    labels_arr, _ = kmeans_numpy(profiles, k)
                    self._merge_history = None
                self._row_coords, self._col_coords = row_coords, col_coords
                self._row_labels, self._col_labels = units, types
                self._explained = explained
                self._cluster_labels = labels_arr
                self.log_action("SERIATION_ANALYSIS",
                                 f"Cluster ({self.cluster_algo_var.get()}, k={k}): site={self.site_filter_var.get()}, "
                                 f"unit={self.unit_field_var.get()}, type={self.type_field_var.get()}, units={len(units)}")

            elif mode == "mds":
                M, units, types = self._fetch_ca_matrix()
                D = brainerd_robinson_distance(M)
                coords, explained = classical_mds(D, k=2)
                self._mds_points = coords
                self._row_labels = units
                self._explained = explained
                self.log_action("SERIATION_ANALYSIS",
                                 f"MDS: site={self.site_filter_var.get()}, unit={self.unit_field_var.get()}, "
                                 f"type={self.type_field_var.get()}, units={len(units)}")

            elif mode == "matrix":
                M, units, types = self._fetch_ca_matrix()
                row_scores, col_scores = reciprocal_averaging(M)
                row_order = np.argsort(row_scores)
                col_order = np.argsort(col_scores)
                self._ra_matrix = M[row_order][:, col_order]
                self._ra_row_order = [units[i] for i in row_order]
                self._ra_col_order = [types[i] for i in col_order]
                self.log_action("SERIATION_ANALYSIS",
                                 f"Matrix Seriation (Reciprocal Averaging): site={self.site_filter_var.get()}, "
                                 f"unit={self.unit_field_var.get()}, type={self.type_field_var.get()}, units={len(units)}")

            else:  # manual
                pts, labels, cats = self._fetch_manual_points()
                self._manual_points, self._manual_labels, self._manual_colors = pts, labels, cats
                self.log_action("SERIATION_ANALYSIS",
                                 f"Manual scatter: x={self.x_field_var.get()}, y={self.y_field_var.get()}, "
                                 f"color={self.color_field_var.get()}, n={len(pts)}")
        except Exception as e:
            messagebox.showerror("Seriation Composer", str(e))
            return
        self._redraw()

    def _redraw(self):
        self.ax.clear()
        degrees = self.rotation_var.get()

        if self.mode_var.get() == "ca" and self._row_coords is not None:
            rc = _rotate(self._row_coords, degrees)
            cc = _rotate(self._col_coords, degrees)

            if self.show_units_var.get():
                self.ax.scatter(rc[:, 0], rc[:, 1], c="#1A5276", marker="o", s=45,
                                 label="Excavation Units", zorder=3)
                if self.show_labels_var.get():
                    for (x, y), name in zip(rc, self._row_labels):
                        self.ax.annotate(str(name)[:14], (x, y), fontsize=7, color="#1A5276",
                                          xytext=(3, 3), textcoords="offset points")

            if self.show_types_var.get():
                self.ax.scatter(cc[:, 0], cc[:, 1], c="#C0392B", marker="^", s=45,
                                 label="Pottery / Artifact Types", zorder=3)
                if self.show_labels_var.get():
                    for (x, y), name in zip(cc, self._col_labels):
                        self.ax.annotate(str(name)[:14], (x, y), fontsize=7, color="#C0392B",
                                          xytext=(3, 3), textcoords="offset points")

            if self.connect_seq_var.get() and self.show_units_var.get():
                order = np.argsort(rc[:, 0])
                self.ax.plot(rc[order, 0], rc[order, 1], color="#1A5276", alpha=0.4,
                             linewidth=1.2, zorder=2)

            self.ax.axhline(0, color="#AEB6BF", linewidth=0.8)
            self.ax.axvline(0, color="#AEB6BF", linewidth=0.8)
            self.ax.set_xlabel(f"Axis 1 ({self._explained[0]*100:.1f}% inertia)")
            self.ax.set_ylabel(f"Axis 2 ({self._explained[1]*100:.1f}% inertia)")
            site_note = "" if self.site_filter_var.get() == "(All Sites)" else f" — {self.site_filter_var.get()}"
            self.ax.set_title(f"Correspondence Analysis Seriation{site_note}")
            if self.show_units_var.get() or self.show_types_var.get():
                self.ax.legend(loc="best", fontsize=8)

            # update order list
            self.order_list.delete(0, "end")
            order = np.argsort(rc[:, 0])
            for rank, idx in enumerate(order, start=1):
                self.order_list.insert("end", f"{rank:>3}. {self._row_labels[idx]}")
            self.inertia_label.config(
                text=f"Axis 1 explains {self._explained[0]*100:.1f}% and Axis 2 "
                     f"{self._explained[1]*100:.1f}% of total inertia.\n"
                     f"Rotate the axes above until Axis 1 best matches the expected "
                     f"chronological order, then read the sequence here.")

        elif self.mode_var.get() == "pca" and self._pca_points is not None:
            pts = _rotate(self._pca_points, degrees)
            cats = self._pca_colors
            uniq_cats = sorted(set(cats))
            color_map = {c: PALETTE[i % len(PALETTE)] for i, c in enumerate(uniq_cats)}
            colors_arr = [color_map[c] for c in cats]

            self.ax.scatter(pts[:, 0], pts[:, 1], c=colors_arr, s=22, alpha=0.85, zorder=3)
            handles = [plt.Line2D([0], [0], marker="o", color="w", markerfacecolor=color_map[c],
                                   markersize=7, label=str(c)[:18]) for c in uniq_cats[:12]]
            if handles:
                self.ax.legend(handles=handles, loc="best", fontsize=7, title=self.color_field_var.get())

            self.ax.set_xlabel(f"PC1 ({self._explained[0]*100:.1f}% variance)")
            self.ax.set_ylabel(f"PC2 ({self._explained[1]*100:.1f}% variance)")
            self.ax.set_title("PCA — Artifact Measurements")

            self.order_list.delete(0, "end")
            order = np.argsort(pts[:, 0])
            for rank, idx in enumerate(order[:500], start=1):
                self.order_list.insert("end", f"{rank:>3}. {self._pca_labels[idx]}")
            self.inertia_label.config(
                text=f"PC1 explains {self._explained[0]*100:.1f}% and PC2 {self._explained[1]*100:.1f}% "
                     f"of the variance across the chosen measurements. Points that cluster together "
                     f"share a similar size/shape profile.")

        elif self.mode_var.get() == "cluster" and self._row_coords is not None and self._cluster_labels is not None:
            rc = _rotate(self._row_coords, degrees)
            cc = _rotate(self._col_coords, degrees)
            labels_arr = self._cluster_labels
            k = int(labels_arr.max()) + 1

            if self.show_types_var.get():
                self.ax.scatter(cc[:, 0], cc[:, 1], c="#B0B0B0", marker="^", s=25, alpha=0.5,
                                 label="Pottery / Artifact Types", zorder=2)

            for cl in range(k):
                mask = labels_arr == cl
                self.ax.scatter(rc[mask, 0], rc[mask, 1], c=PALETTE[cl % len(PALETTE)], marker="o",
                                 s=55, label=f"Cluster {cl + 1}", zorder=3)
                if self.show_labels_var.get():
                    for (x, y), name in zip(rc[mask], np.array(self._row_labels)[mask]):
                        self.ax.annotate(str(name)[:14], (x, y), fontsize=7,
                                          color=PALETTE[cl % len(PALETTE)],
                                          xytext=(3, 3), textcoords="offset points")

            self.ax.axhline(0, color="#AEB6BF", linewidth=0.8)
            self.ax.axvline(0, color="#AEB6BF", linewidth=0.8)
            self.ax.set_xlabel(f"Axis 1 ({self._explained[0]*100:.1f}% inertia)")
            self.ax.set_ylabel(f"Axis 2 ({self._explained[1]*100:.1f}% inertia)")
            algo_name = "K-Means" if self.cluster_algo_var.get() == "kmeans" else "Hierarchical"
            self.ax.set_title(f"Cluster Analysis ({algo_name}, k={k})")
            self.ax.legend(loc="best", fontsize=7)

            self.order_list.delete(0, "end")
            for cl in range(k):
                self.order_list.insert("end", f"— Cluster {cl + 1} —")
                for name in np.array(self._row_labels)[labels_arr == cl]:
                    self.order_list.insert("end", f"    {name}")
            self.inertia_label.config(
                text=f"{algo_name} grouped the units into {k} clusters based on their artifact-type "
                     f"profiles (not just position on this 2D plot — clustering used the full profile "
                     f"data, this chart just visualizes the result).")

        elif self.mode_var.get() == "mds" and self._mds_points is not None:
            pts = _rotate(self._mds_points, degrees)
            self.ax.scatter(pts[:, 0], pts[:, 1], c="#1A5276", marker="o", s=55, zorder=3)
            if self.show_labels_var.get():
                for (x, y), name in zip(pts, self._row_labels):
                    self.ax.annotate(str(name)[:14], (x, y), fontsize=7, color="#1A5276",
                                      xytext=(3, 3), textcoords="offset points")
            if self.connect_seq_var.get():
                order = np.argsort(pts[:, 0])
                self.ax.plot(pts[order, 0], pts[order, 1], color="#1A5276", alpha=0.4,
                             linewidth=1.2, zorder=2)
            self.ax.axhline(0, color="#AEB6BF", linewidth=0.8)
            self.ax.axvline(0, color="#AEB6BF", linewidth=0.8)
            self.ax.set_xlabel(f"MDS Dim 1 ({self._explained[0]*100:.1f}%)")
            self.ax.set_ylabel(f"MDS Dim 2 ({self._explained[1]*100:.1f}%)")
            self.ax.set_title("MDS — Brainerd-Robinson Distance Map")

            self.order_list.delete(0, "end")
            order = np.argsort(pts[:, 0])
            for rank, idx in enumerate(order, start=1):
                self.order_list.insert("end", f"{rank:>3}. {self._row_labels[idx]}")
            self.inertia_label.config(
                text="Units placed by how similar their artifact-type percentages are "
                     "(Brainerd-Robinson distance) — closer points = more similar assemblages.")

        elif self.mode_var.get() == "matrix" and self._ra_matrix is not None:
            im = self.ax.imshow(self._ra_matrix, cmap="YlOrRd", aspect="auto")
            self.ax.set_yticks(range(len(self._ra_row_order)))
            self.ax.set_yticklabels([str(u)[:22] for u in self._ra_row_order], fontsize=7)
            self.ax.set_xticks(range(len(self._ra_col_order)))
            self.ax.set_xticklabels([str(t)[:12] for t in self._ra_col_order], rotation=80, fontsize=6, ha="right")
            self.ax.set_title("Matrix Seriation (Reciprocal Averaging) — reordered for diagonal concentration")
            try:
                self.fig.colorbar(im, ax=self.ax, fraction=0.03, pad=0.02, label="Count")
            except Exception:
                pass

            self.order_list.delete(0, "end")
            for rank, name in enumerate(self._ra_row_order, start=1):
                self.order_list.insert("end", f"{rank:>3}. {name}")
            self.inertia_label.config(
                text="Rows and columns re-sorted so high counts concentrate near a diagonal band — "
                     "this row order is the seriation sequence. Rotation doesn't apply to this "
                     "heatmap view.")

        elif self.mode_var.get() == "manual" and self._manual_points is not None:
            pts = _rotate(self._manual_points, degrees)
            cats = self._manual_colors
            uniq_cats = sorted(set(cats))
            color_map = {c: PALETTE[i % len(PALETTE)] for i, c in enumerate(uniq_cats)}
            colors_arr = [color_map[c] for c in cats]

            self.ax.scatter(pts[:, 0], pts[:, 1], c=colors_arr, s=25, alpha=0.85, zorder=3)
            if self.show_labels_var.get():
                for (x, y), name in list(zip(pts, self._manual_labels))[:200]:
                    self.ax.annotate(str(name)[:10], (x, y), fontsize=6,
                                      xytext=(2, 2), textcoords="offset points")
            handles = [plt.Line2D([0], [0], marker="o", color="w", markerfacecolor=color_map[c],
                                   markersize=7, label=str(c)[:18]) for c in uniq_cats[:12]]
            if handles:
                self.ax.legend(handles=handles, loc="best", fontsize=7, title=self.color_field_var.get())

            self.ax.set_xlabel(self.x_field_var.get())
            self.ax.set_ylabel(self.y_field_var.get())
            self.ax.set_title("Manual Scatter Plot")

            self.order_list.delete(0, "end")
            order = np.argsort(pts[:, 0])
            for rank, idx in enumerate(order[:500], start=1):
                self.order_list.insert("end", f"{rank:>3}. {self._manual_labels[idx]}")
            self.inertia_label.config(text="Manual mode: points ordered left→right by the "
                                            "rotated X value (not a statistical seriation).")
        else:
            self._draw_placeholder()
            return

        if self.mode_var.get() != "matrix":
            self.ax.grid(self.show_grid_var.get(), linestyle=":", alpha=0.5)
        self.fig.tight_layout()
        self.canvas.draw()

    def _export_image(self):
        path = filedialog.asksaveasfilename(defaultextension=".png",
                                             filetypes=[("PNG Image", "*.png"), ("PDF", "*.pdf")],
                                             title="Export Seriation Plot")
        if not path:
            return
        try:
            self.fig.savefig(path, dpi=200, bbox_inches="tight")
            self.log_action("SERIATION_EXPORT", path)
            messagebox.showinfo("Export", f"Saved to:\n{path}")
        except Exception as e:
            messagebox.showerror("Export", str(e))


def add_seriation_composer_tab(notebook, get_connection, log_action, current_user):
    """Build the Seriation Composer frame and attach it as a notebook tab."""
    frame = SeriationComposerFrame(notebook, get_connection, log_action, current_user)
    notebook.add(frame, text=" 🧬 Seriation Composer ")
    return frame
