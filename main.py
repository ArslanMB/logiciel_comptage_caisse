import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
import pandas as pd
from datetime import datetime
import os
from PIL import Image, ImageTk  # pip install pillow
import openpyxl
import functools

# ================== Réglages ==================
CAT_ORDER = ["Boisson", "Nourriture", "Consigne", "Z-ADR"]
CSV_FILE   = "articles_adr.csv"
SAVE_DIR   = "ventes"
COLUMNS    = 3
TOP_LIMIT  = 12
RESET_PWD  = os.environ.get("ADR_RESET_PASSWORD", "adr2025")
LOGO_PATH  = "adr.png"      # ton logo
LOGO_ALPHA = 0.40      # opacité du logo
os.makedirs(SAVE_DIR, exist_ok=True)
ZADR_PASSWORD = os.environ.get("ADR_ZADR_PASSWORD", "adr2025")

# ================== Données ==================
df = pd.read_csv(CSV_FILE)
df["alcoolisee"] = df["alcoolisee"].astype(bool)

ARTICLES = {
    r.article: {
        "prix": float(r.prix_eur),
        "categorie": r.categorie,
        "sous_categorie": r.sous_categorie,
        "alcoolisee": bool(r.alcoolisee),
    }
    for _, r in df.iterrows()
}

compteurs = {name: 0 for name in ARTICLES}
historique_clicks = []  # pile des actions

# ====== Reprise des données du jour si fichier Excel existe ======
today_file = os.path.join(SAVE_DIR, f"ventes_{datetime.now().date()}.xlsx")
if os.path.exists(today_file):
    try:
        prev = pd.read_excel(today_file, sheet_name="Détail")
        for _, row in prev.iterrows():
            art = row["article"]
            qte = int(row["qte"])
            if art in compteurs:
                compteurs[art] += qte
        print(f"[INFO] Données reprises depuis {today_file}")
    except Exception as e:
        print(f"[WARN] Impossible de charger {today_file}: {e}")

# ================== UI ==================
root = tk.Tk()
root.title("Logiciel Caisse ADR CentraleSupélec")

# Palette
BG        = "#0B1020"
SURFACE   = "#11172A"
CARD_BG   = "#161E33"
BORDER    = "#23314E"
ACCENT    = "#5B8CFF"
TEXT      = "#E5E7EB"
TEXT_MUT  = "#9AA4B2"
BADGE_BG  = "#10B981"
DANGER    = "#EF4444"

root.configure(bg=BG)

style = ttk.Style()
try:
    style.theme_use("clam")
except:
    pass

style.configure("TNotebook", background=BG, borderwidth=0)
style.configure("TNotebook.Tab", padding=(14, 10), background=SURFACE, foreground=TEXT_MUT)
style.map("TNotebook.Tab",
          background=[("selected", CARD_BG)],
          foreground=[("selected", TEXT)])

style.configure("Primary.TButton", background=ACCENT, foreground="white", padding=10, borderwidth=0)
style.configure("Danger.TButton", background=DANGER, foreground="white", padding=10, borderwidth=0)
style.configure("Ghost.TButton", background=SURFACE, foreground=TEXT, padding=8, borderwidth=0)

style.configure("Toolbar.TFrame", background=BG)
style.configure("Panel.TFrame", background=SURFACE)
style.configure("Card.TFrame", background=CARD_BG)
style.configure("Muted.TLabel", background=CARD_BG, foreground=TEXT_MUT)
style.configure("Title.TLabel", background=CARD_BG, foreground=TEXT, font=("SF Pro Text", 12, "bold"))
style.configure("Body.TLabel", background=CARD_BG, foreground=TEXT)

# ---- Logo en watermark ----
logo_img = None
def load_logo(target_w, target_h):
    global logo_img
    if not os.path.exists(LOGO_PATH):
        logo_img = None
        return
    base = Image.open(LOGO_PATH).convert("RGBA")
    size = int(min(target_w, target_h) * 0.5)
    if size <= 0:
        logo_img = None
        return
    base = base.resize((size, size), Image.LANCZOS)
    r, g, b, a = base.split()
    a = a.point(lambda px: int(px * LOGO_ALPHA))
    base.putalpha(a)
    logo_img = ImageTk.PhotoImage(base)

# ================== Fonctions ==================
def add_one(name):
    compteurs[name] += 1
    historique_clicks.append(("+", name))
    refresh_row(name)
    rebuild_top_tab_fast()

def sub_one(name):
    if compteurs[name] <= 0:
        return
    if not messagebox.askyesno("Confirmer", f"Retirer 1 de « {name} » ?"):
        return
    compteurs[name] -= 1
    historique_clicks.append(("-", name))
    refresh_row(name)
    rebuild_top_tab_fast()

def undo_last():
    if not historique_clicks:
        return
    op, name = historique_clicks.pop()
    if op == "+" and compteurs[name] > 0:
        compteurs[name] -= 1
    elif op == "-":
        compteurs[name] += 1
    refresh_row(name)
    rebuild_top_tab_fast()

def clear_all_secure():
    pwd = simpledialog.askstring("Sécurité", "Mot de passe (remise à zéro) :", show="•")
    if pwd is None:
        return
    if pwd != RESET_PWD:
        messagebox.showerror("Accès refusé", "Mot de passe incorrect.")
        return
    if not messagebox.askyesno("Confirmer", "Remettre tous les compteurs à zéro ?"):
        return
    for k in compteurs:
        compteurs[k] = 0
        refresh_row(k)
    historique_clicks.clear()
    rebuild_top_tab_fast(force_rebuild=True)

def save_to_excel():
    """Exporte toutes les ventes dans un fichier Excel (ventes_YYYY-MM-DD.xlsx)."""
    rows = []
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    for name, qty in compteurs.items():
        if qty <= 0:
            continue
        info = ARTICLES[name]
        rows.append({
            "timestamp": ts,
            "article": name,
            "categorie": info["categorie"],
            "sous_categorie": info["sous_categorie"],
            "alcoolisee": info["alcoolisee"],
            "qte": qty,
            "prix_unitaire": info["prix"],
            "total": qty * info["prix"],
        })

    if not rows:
        messagebox.showinfo("Export", "Aucune vente à enregistrer pour l’instant.")
        return

    df_detail = pd.DataFrame(rows)

    # récap par article
    recap = (df_detail.groupby(["article","categorie","sous_categorie","alcoolisee"], as_index=False)
             .agg(qte=("qte","sum"),
                  prix_unitaire=("prix_unitaire","first"),
                  total=("total","sum")))

    # récap par catégorie
    recap_cat = (df_detail.groupby(["categorie"], as_index=False)
                 .agg(qte=("qte","sum"),
                      total=("total","sum")))

    # fichier de sortie
    fname = os.path.join(SAVE_DIR, f"ventes_{datetime.now().date()}.xlsx")
    with pd.ExcelWriter(fname, engine="openpyxl") as w:
        df_detail.to_excel(w, index=False, sheet_name="Détail")
        recap.to_excel(w, index=False, sheet_name="Par article")
        recap_cat.to_excel(w, index=False, sheet_name="Par catégorie")

    messagebox.showinfo("Export", f"Fichier sauvegardé :\n{fname}")

def add_search_bar(parent, items, frame_inner):
    """
    Ajoute une barre de recherche en haut d'un onglet.
    - parent : le frame de l'onglet
    - items : liste [(name, info)] complète (avant filtrage)
    - frame_inner : le frame qui contient la grille
    """
    bar = ttk.Frame(parent, style="Panel.TFrame")
    bar.pack(fill="x", padx=10, pady=(8, 4))

    ttk.Label(bar, text="🔎 Rechercher :", style="Body.TLabel").pack(side="left", padx=(0,8))

    var = tk.StringVar()
    entry = ttk.Entry(bar, textvariable=var)
    entry.pack(side="left", fill="x", expand=True)

    def apply_filter(*_):
        q = var.get().strip().lower()
        if not q:
            filtered = items
        else:
            filtered = [
                (n, info) for n, info in items
                if q in n.lower() or q in info["sous_categorie"].lower()
            ]
        build_grid(frame_inner, filtered)

    var.trace_add("write", apply_filter)

    # petit bonus : Esc vide la recherche
    entry.bind("<Escape>", lambda e: (var.set(""), "break"))

    # première construction
    build_grid(frame_inner, items)

    return entry

_zadr_tab = {"tab": None}

def open_zadr_popup():
    """Ouvre les articles Z-ADR dans une petite fenêtre modale centrée."""
    pwd = simpledialog.askstring("Accès Z-ADR", "Mot de passe :", show="•")
    if not pwd:
        return
    if pwd != ZADR_PASSWORD:
        messagebox.showerror("Accès refusé", "Mot de passe incorrect.")
        return

    # Prépare les items Z-ADR
    items = [(n, ARTICLES[n]) for n in ARTICLES
             if str(ARTICLES[n]["categorie"]).strip().upper() == "Z-ADR"]
    if not items:
        messagebox.showwarning("Z-ADR", "Aucun article Z-ADR dans la base actuelle.")
        return
    items.sort(key=lambda x: x[0].lower())

    # --- Fenêtre modale ---
    win = tk.Toplevel(root)
    win.title("Z-ADR")
    win.configure(bg=SURFACE)
    win.transient(root)
    win.grab_set()  # modal
    win.resizable(True, True)

    # Taille par défaut (petit pop-up)
    w, h = 720, 520
    win.geometry(f"{w}x{h}+0+0")

    # Centrage après mesure
    win.update_idletasks()
    rx = root.winfo_rootx()
    ry = root.winfo_rooty()
    rw = root.winfo_width()
    rh = root.winfo_height()
    x = rx + (rw - w) // 2 if rw > 0 else root.winfo_screenwidth()//2 - w//2
    y = ry + (rh - h) // 2 if rh > 0 else root.winfo_screenheight()//2 - h//2
    win.geometry(f"+{x}+{y}")

    # Fermer avec Échap
    win.bind("<Escape>", lambda e: win.destroy())

    # --- Contenu scrollable ---
    # Conteneur haut (header + close)
    header = ttk.Frame(win, style="Panel.TFrame")
    header.pack(fill="x", padx=12, pady=(12, 8))
    ttk.Label(header, text="Espace membres Z-ADR", style="Title.TLabel").pack(side="left")
    ttk.Button(header, text="Fermer", style="Ghost.TButton", command=win.destroy).pack(side="right")

    # Canvas + scrollbar
    canvas = tk.Canvas(win, bg=SURFACE, highlightthickness=0, bd=0)
    canvas.pack(fill="both", expand=True, padx=10, pady=(0,10))

    inner = ttk.Frame(canvas, style="Panel.TFrame")
    win._inner_window = canvas.create_window((0, 0), window=inner, anchor="nw")

    vbar = ttk.Scrollbar(win, orient="vertical", command=canvas.yview)
    vbar.place(relx=1.0, rely=0.15, relheight=0.80, anchor="ne")
    canvas.configure(yscrollcommand=vbar.set)

    def on_configure_inner(event):
        canvas.itemconfigure(win._inner_window, width=canvas.winfo_width())
        canvas.configure(scrollregion=canvas.bbox("all"))

    def on_resize_canvas(event):
        canvas.configure(scrollregion=canvas.bbox("all"))

    inner.bind("<Configure>", on_configure_inner)
    canvas.bind("<Configure>", on_resize_canvas)

    # Construire la grille avec tes cartes existantes
    build_grid(inner, items)


# Ajoute ce callback après la création du notebook :
def on_tab_changed(event):
    # Si on quitte l'onglet Z-ADR, on le ferme
    if _zadr_tab["tab"] is not None:
        current = notebook.select()
        if current != str(_zadr_tab["tab"]):
            try:
                notebook.forget(_zadr_tab["tab"])
            except Exception:
                pass
            _zadr_tab["tab"] = None

    notebook.bind("<<NotebookTabChanged>>", on_tab_changed)


def load_from_excel_file():
    """Charge un fichier Excel et (au choix) remplace ou additionne les compteurs."""
    path = filedialog.askopenfilename(
        title="Choisir un fichier Excel",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    if not path:
        return

    # Déterminer le moteur selon l’extension
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xlsx":
        engine = "openpyxl"
    elif ext == ".xls":
        engine = "xlrd"  # pip install xlrd
    else:
        messagebox.showerror("Erreur", "Format non supporté (utilise .xlsx ou .xls).")
        return

    # Essayer de lire l’onglet "Détail", sinon 1er onglet
    try:
        df_in = pd.read_excel(path, sheet_name="Détail", engine=engine)
    except Exception:
        try:
            df_in = pd.read_excel(path, engine=engine)  # premier onglet
        except Exception as e:
            messagebox.showerror("Erreur", f"Impossible de lire le fichier:\n{e}")
            return

    # Normaliser les noms de colonnes
    df_in.columns = [str(c).strip().lower() for c in df_in.columns]
    # On attend au minimum "article" et "qte"
    col_article = "article"
    col_qte = "qte"
    if col_article not in df_in.columns or col_qte not in df_in.columns:
        messagebox.showerror(
            "Colonnes manquantes",
            "Le fichier doit contenir les colonnes 'article' et 'qte' (onglet 'Détail')."
        )
        return

    # Préparer les nouvelles valeurs
    loaded = {}
    inconnus = []
    for _, row in df_in.iterrows():
        art = str(row[col_article]).strip()
        try:
            qte = int(row[col_qte])
        except Exception:
            continue
        if art in ARTICLES:
            loaded[art] = loaded.get(art, 0) + max(0, qte)
        else:
            inconnus.append(art)

    if not loaded:
        messagebox.showinfo("Chargement", "Aucune ligne valable à importer.")
        return

    # Choix : remplacer ou additionner
    replace = messagebox.askyesno(
        "Importer les ventes",
        "Remplacer les compteurs actuels par ceux du fichier ?\n"
        "(Non = additionner)"
    )

    if replace:
        for k in compteurs:
            compteurs[k] = 0

    # Appliquer les valeurs
    for art, q in loaded.items():
        compteurs[art] = compteurs.get(art, 0) + q

    # Mettre à jour l’UI (badges + Top)
    for art in compteurs:
        if art in qty_vars:
            qty_vars[art].set(str(compteurs[art]))
    rebuild_top_tab_fast(force_rebuild=True)

    # Alerte sur les articles inconnus (présents dans le fichier mais pas dans ta base)
    if inconnus:
        uniques = sorted(set(inconnus))
        apercu = "\n".join(uniques[:10])
        more = "" if len(uniques) <= 10 else f"\n(+{len(uniques)-10} autres...)"
        messagebox.showwarning(
            "Articles non reconnus",
            "Ces articles n'existent pas dans ta base actuelle et ont été ignorés :\n"
            f"{apercu}{more}"
        )

    messagebox.showinfo("Chargement", f"Import terminé depuis:\n{path}")


qty_vars = {}
def refresh_row(name):
    qty_vars[name].set(str(compteurs[name]))



# ================== Barre d’outils ==================
toolbar = ttk.Frame(root, style="Toolbar.TFrame")
toolbar.pack(fill="x", padx=16, pady=14)


# --- Logo branding fixe ---
if os.path.exists(LOGO_PATH):
    try:
        logo_brand = Image.open(LOGO_PATH)
        logo_brand = logo_brand.resize((60, 60), Image.LANCZOS)
        logo_brand_img = ImageTk.PhotoImage(logo_brand)
        logo_label = tk.Label(toolbar, image=logo_brand_img, bg=BG)
        logo_label.pack(side="left", padx=(0, 20))
    except Exception as e:
        print("Erreur chargement logo branding:", e)

# --- Boutons outils ---
ttk.Button(toolbar, text="📂 Charger Excel", style="Ghost.TButton",
           command=load_from_excel_file).pack(side="left", padx=12)
ttk.Button(toolbar, text="↶ Annuler dernier", style="Ghost.TButton",
           command=undo_last).pack(side="left", padx=12)
ttk.Button(toolbar, text="Remise à zéro", style="Danger.TButton",
           command=clear_all_secure).pack(side="left", padx=12)
ttk.Button(toolbar, text="💾 Sauver Excel", style="Primary.TButton",
           command=save_to_excel).pack(side="left", padx=12)
ttk.Button(toolbar, text="🔑 Accès ADR", style="Ghost.TButton",
           command=open_zadr_popup).pack(side="left", padx=12)
# ================== Notebook ==================
notebook = ttk.Notebook(root)
notebook.pack(fill="both", expand=True, padx=14, pady=(0,14))

# ====== Carte produit (avec prix affiché) ======
def make_card(parent, name, info):
    wrapper = ttk.Frame(parent, style="Card.TFrame")
    outer = tk.Frame(wrapper, bg=CARD_BG, highlightthickness=1, highlightbackground=BORDER, bd=0)
    outer.pack(fill="both", expand=True)

    header = ttk.Frame(outer, style="Card.TFrame")
    header.pack(fill="x", padx=12, pady=(12, 4))
    ttk.Label(header, text=name, style="Title.TLabel").pack(anchor="w")
    sub = f"{info['sous_categorie']} • {'Alc.' if info['alcoolisee'] else 'Sans alc.'}"
    ttk.Label(header, text=sub, style="Muted.TLabel").pack(anchor="w")
    # 👉 Prix affiché
    ttk.Label(header, text=f"{info['prix']:.2f} €".replace(".", ","), style="Body.TLabel").pack(anchor="w")

    body = ttk.Frame(outer, style="Card.TFrame")
    body.pack(fill="x", padx=12, pady=(6, 12))

    btns = ttk.Frame(body, style="Card.TFrame")
    btns.pack(side="left")
    ttk.Button(btns, text="+1", style="Primary.TButton", width=6,
               command=lambda n=name: add_one(n)).pack(side="left")
    ttk.Button(btns, text="-1", style="Ghost.TButton", width=6,
               command=lambda n=name: sub_one(n)).pack(side="left", padx=8)

    qty_vars.setdefault(name, tk.StringVar(value="0"))
    badge = tk.Label(body, textvariable=qty_vars[name],
                     bg=BADGE_BG, fg="white",
                     font=("SF Pro Text", 11, "bold"),
                     padx=12, pady=4)
    badge.pack(side="right")
    return wrapper

def build_grid(frame, items):
    """
    Construit/rafraîchit la grille à partir de `items` (liste [(name, info)]).
    Compatible avec un filtrage par recherche : il suffit d'appeler build_grid(frame, items_filtres).
    """
    # 1) Nettoyage complet du contenu
    for child in frame.winfo_children():
        child.destroy()

    # 2) Si aucun résultat après filtrage -> message
    if not items:
        try:
            # si tu utilises un style "Muted.TLabel" déjà défini
            ttk.Label(frame, text="Aucun résultat pour cette recherche.", style="Muted.TLabel")\
               .grid(row=0, column=0, padx=10, pady=14, sticky="w")
        except Exception:
            # fallback sans style
            ttk.Label(frame, text="Aucun résultat pour cette recherche.")\
               .grid(row=0, column=0, padx=10, pady=14, sticky="w")

        # remettre des poids de colonnes corrects
        for c in range(COLUMNS):
            frame.grid_columnconfigure(c, weight=1)
        return

    # 3) Recréer la grille avec les items (filtrés ou non)
    for idx, (name, info) in enumerate(items):
        cell = make_card(frame, name, info)
        r, c = divmod(idx, COLUMNS)
        cell.grid(row=r, column=c, padx=10, pady=10, sticky="nsew")

    # 4) Colonnes expansibles
    for c in range(COLUMNS):
        frame.grid_columnconfigure(c, weight=1)

# ===== Canvas avec logo =====
def make_tab_with_logo(title):
    tab = ttk.Frame(notebook, style="Panel.TFrame")
    notebook.add(tab, text=title)

    canvas = tk.Canvas(tab, bg=SURFACE, highlightthickness=0, bd=0)
    canvas.pack(fill="both", expand=True)
    inner = ttk.Frame(canvas, style="Panel.TFrame")
    inner_window = canvas.create_window((0, 0), window=inner, anchor="nw")

    canvas.logo_id = None
    canvas.logo_ref = None
    def on_resize(event):
        load_logo(event.width, event.height)
        if canvas.logo_id is not None:
            canvas.delete(canvas.logo_id)
            canvas.logo_id = None
        if logo_img:
            canvas.logo_ref = logo_img
            canvas.logo_id = canvas.create_image(event.width//2, event.height//2, image=logo_img)
        canvas.lower(canvas.logo_id)  # logo en arrière-plan
        canvas.configure(scrollregion=canvas.bbox("all"))

    def on_configure_inner(event):
        canvas.itemconfigure(inner_window, width=canvas.winfo_width())
        canvas.configure(scrollregion=canvas.bbox("all"))

    canvas.bind("<Configure>", on_resize)
    inner.bind("<Configure>", on_configure_inner)

    scrollbar = ttk.Scrollbar(tab, orient="vertical", command=canvas.yview)
    scrollbar.place(relx=1.0, rely=0, relheight=1.0, anchor="ne")
    canvas.configure(yscrollcommand=scrollbar.set)

    return tab, canvas, inner

# ===== Onglet Top =====
tab_top, canvas_top, top_container = make_tab_with_logo("⭐ Top")
_prev_top_names = []
def current_top_names():
    ranked = sorted(
        [
            n for n in ARTICLES
            if compteurs[n] > 0 and str(ARTICLES[n]["categorie"]).strip().upper() != "Z-ADR"
        ],
        key=lambda n: (-compteurs[n], n.lower())
    )[:TOP_LIMIT]
    return ranked

def rebuild_top_tab_fast(force_rebuild=False):
    global _prev_top_names
    names = current_top_names()
    if not names:
        for ch in top_container.winfo_children():
            ch.destroy()
        tk.Label(top_container, text="Aucun article encore vendu.",
                 bg=SURFACE, fg=TEXT_MUT).pack(pady=24)
        _prev_top_names = []
        return
    if (not force_rebuild) and (names == _prev_top_names):
        return
    items = [(n, ARTICLES[n]) for n in names]
    build_grid(top_container, items)
    _prev_top_names = names

# ===== Onglets Catégories =====
for cat in CAT_ORDER:
    if cat == "Z-ADR":
        continue
    items = [(n, ARTICLES[n]) for n in ARTICLES if ARTICLES[n]["categorie"] == cat]
    if not items:
        continue
    tab, canvas_cat, inner = make_tab_with_logo(cat)
    items.sort(key=lambda x: x[0].lower())
    build_grid(inner, items)



for art in compteurs:
    if art in qty_vars:
        qty_vars[art].set(str(compteurs[art]))
rebuild_top_tab_fast(force_rebuild=True)

# Lance
notebook.select(tab_top)
rebuild_top_tab_fast(force_rebuild=True)
root.mainloop()
