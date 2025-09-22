import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
import pandas as pd
from datetime import datetime
import os
from PIL import Image, ImageTk  # pip install pillow

# ================== Réglages ==================
CAT_ORDER  = ["Boisson", "Nourriture", "Consigne"]
CSV_FILE   = "articles_adr.csv"
SAVE_DIR   = "ventes"
COLUMNS    = 3
TOP_LIMIT  = 12
RESET_PWD  = os.environ.get("ADR_RESET_PASSWORD", "adr2025")
LOGO_PATH  = "adr.png"      # mets ton logo ici
LOGO_ALPHA = 0.10                 # opacité (0..1), 0.10 = 10% (discret)
os.makedirs(SAVE_DIR, exist_ok=True)

# ================== Données ==================
df = pd.read_csv(CSV_FILE)
df["alcoolisee"] = df["alcoolisee"].astype(bool)

ARTICLES = {
    r.article: {
        "prix": float(r.prix_eur),               # utilisé pour l'export uniquement
        "categorie": r.categorie,
        "sous_categorie": r.sous_categorie,
        "alcoolisee": bool(r.alcoolisee),
    }
    for _, r in df.iterrows()
}

compteurs = {name: 0 for name in ARTICLES}
historique_clicks = []  # pile (("+", name) / ("-", name))

# ================== UI (look moderne) ==================
root = tk.Tk()
root.title("Compteur ADR CentraleSupélec")

# Palette sombre moderne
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
style.map("Primary.TButton", background=[("active", "#3D6BE6"), ("pressed", "#355ED0")])
style.configure("Danger.TButton", background=DANGER, foreground="white", padding=10, borderwidth=0)
style.map("Danger.TButton", background=[("active", "#DC2626"), ("pressed", "#B91C1C")])
style.configure("Ghost.TButton", background=SURFACE, foreground=TEXT, padding=8, borderwidth=0)
style.map("Ghost.TButton", background=[("active", "#1A233B")])

style.configure("Toolbar.TFrame", background=BG)
style.configure("Panel.TFrame", background=SURFACE)
style.configure("Card.TFrame", background=CARD_BG)
style.configure("Muted.TLabel", background=CARD_BG, foreground=TEXT_MUT)
style.configure("Title.TLabel", background=CARD_BG, foreground=TEXT, font=("SF Pro Text", 12, "bold"))
style.configure("Body.TLabel", background=CARD_BG, foreground=TEXT)

# ---- Chargement / préparation du logo (opacité réduite) ----
logo_img = None
def load_logo(target_w, target_h):
    """Charge et redimensionne le logo avec alpha faible pour servir de watermark."""
    global logo_img
    if not os.path.exists(LOGO_PATH):
        logo_img = None
        return
    base = Image.open(LOGO_PATH).convert("RGBA")
    # on garde le ratio, dimension ≈ 50% de la plus petite dimension de l'onglet
    size = int(min(target_w, target_h) * 0.5)
    if size <= 0:
        logo_img = None
        return
    base = base.resize((size, size), Image.LANCZOS)
    # appliquer une opacité
    r, g, b, a = base.split()
    a = a.point(lambda px: int(px * LOGO_ALPHA))
    base.putalpha(a)
    logo_img = ImageTk.PhotoImage(base)

# ================== Fonctions métier ==================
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
    clear_all()

def clear_all():
    for k in compteurs:
        compteurs[k] = 0
        refresh_row(k)
    historique_clicks.clear()
    rebuild_top_tab_fast(force_rebuild=True)

qty_vars = {}
def refresh_row(name):
    qty_vars[name].set(str(compteurs[name]))

def save_to_excel():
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
    recap = (df_detail.groupby(["article","categorie","sous_categorie","alcoolisee"], as_index=False)
                     .agg(qte=("qte","sum"),
                          prix_unitaire=("prix_unitaire","first"),
                          total=("total","sum")))
    recap_cat = (df_detail.groupby(["categorie"], as_index=False)
                         .agg(qte=("qte","sum"),
                              total=("total","sum")))

    fname = os.path.join(SAVE_DIR, f"ventes_{datetime.now().date()}.xlsx")
    with pd.ExcelWriter(fname, engine="openpyxl") as w:
        df_detail.to_excel(w, index=False, sheet_name="Detail")
        recap.to_excel(w, index=False, sheet_name="Par article")
        recap_cat.to_excel(w, index=False, sheet_name="Par catégorie")
    messagebox.showinfo("Export", f"Fichier sauvegardé :\n{fname}")

# ================== Barre d’outils ==================
toolbar = ttk.Frame(root, style="Toolbar.TFrame")
toolbar.pack(fill="x", padx=16, pady=14)
ttk.Button(toolbar, text="↶ Annuler dernier", style="Ghost.TButton", command=undo_last).pack(side="left")
ttk.Button(toolbar, text="Remise à zéro", style="Danger.TButton", command=clear_all_secure).pack(side="left", padx=8)
ttk.Button(toolbar, text="💾 Sauver Excel", style="Primary.TButton", command=save_to_excel).pack(side="left", padx=8)

# ================== Notebook ==================
notebook = ttk.Notebook(root)
notebook.pack(fill="both", expand=True, padx=14, pady=(0,14))

# ====== Fabrique carte produit (sans €) ======
def make_card(parent, name, info):
    wrapper = ttk.Frame(parent, style="Card.TFrame")
    outer = tk.Frame(wrapper, bg=CARD_BG, highlightthickness=1, highlightbackground=BORDER, bd=0)
    outer.pack(fill="both", expand=True)

    header = ttk.Frame(outer, style="Card.TFrame")
    header.pack(fill="x", padx=12, pady=(12, 4))
    ttk.Label(header, text=name, style="Title.TLabel").pack(anchor="w")
    sub = f"{info['sous_categorie']} • {'Alc.' if info['alcoolisee'] else 'Sans alc.'}"
    ttk.Label(header, text=sub, style="Muted.TLabel").pack(anchor="w")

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
    for ch in frame.winfo_children():
        ch.destroy()
    for idx, (name, info) in enumerate(items):
        cell = make_card(frame, name, info)
        r, c = divmod(idx, COLUMNS)
        cell.grid(row=r, column=c, padx=10, pady=10, sticky="nsew")
        frame.grid_columnconfigure(c, weight=1)

# ===== Outils: Canvas avec logo de fond =====
def make_tab_with_logo(title):
    """Crée un onglet avec canvas de fond (logo) + frame contenu."""
    tab = ttk.Frame(notebook, style="Panel.TFrame")
    notebook.add(tab, text=title)

    canvas = tk.Canvas(tab, bg=SURFACE, highlightthickness=0, bd=0)
    canvas.pack(fill="both", expand=True)
    # conteneur scrollable au-dessus du logo
    inner = ttk.Frame(canvas, style="Panel.TFrame")
    inner_window = canvas.create_window((0, 0), window=inner, anchor="nw")

    # image id sur le canvas
    canvas.logo_id = None
    canvas.logo_ref = None

    def on_resize(event):
        # redessine le logo centré, redimensionné
        load_logo(event.width, event.height)
        # clear ancien logo
        if canvas.logo_id is not None:
            canvas.delete(canvas.logo_id)
            canvas.logo_id = None
        if logo_img:
            canvas.logo_ref = logo_img  # garder une ref
            canvas.logo_id = canvas.create_image(event.width//2, event.height//2, image=logo_img)

        # mettre à jour la zone scroll
        canvas.configure(scrollregion=canvas.bbox("all"))

    def on_configure_inner(event):
        # ajuste la taille de la fenêtre interne
        canvas.itemconfigure(inner_window, width=canvas.winfo_width())
        canvas.configure(scrollregion=canvas.bbox("all"))

    canvas.bind("<Configure>", on_resize)
    inner.bind("<Configure>", on_configure_inner)

    # scrollbar
    scrollbar = ttk.Scrollbar(tab, orient="vertical", command=canvas.yview)
    scrollbar.place(relx=1.0, rely=0, relheight=1.0, anchor="ne")
    canvas.configure(yscrollcommand=scrollbar.set)

    return tab, canvas, inner

# ===== Onglet Top (avec logo) =====
tab_top, canvas_top, top_container = make_tab_with_logo("⭐ Top")

# ===== Top rapide : ne reconstruit que si l’ordre change =====
_prev_top_names = []
def current_top_names():
    ranked = sorted(
        [n for n in ARTICLES if compteurs[n] > 0],
        key=lambda n: (-compteurs[n], n.lower())
    )[:TOP_LIMIT]
    return ranked

def rebuild_top_tab_fast(force_rebuild=False):
    global _prev_top_names
    names = current_top_names()

    if not names:
        for ch in top_container.winfo_children():
            ch.destroy()
        lbl = tk.Label(top_container, text="Aucun article encore vendu.", bg=SURFACE,
                       fg=TEXT_MUT, font=("SF Pro Text", 12))
        lbl.pack(pady=24)
        _prev_top_names = []
        return

    # si même ordre qu'avant et pas de rebuild forcé -> rien à faire
    if (not force_rebuild) and (names == _prev_top_names):
        # badges déjà mis à jour via qty_vars ; juste scrollregion
        canvas_top.configure(scrollregion=canvas_top.bbox("all"))
        return

    # sinon on reconstruit (changement du top)
    items = [(n, ARTICLES[n]) for n in names]
    build_grid(top_container, items)
    _prev_top_names = names
    canvas_top.configure(scrollregion=canvas_top.bbox("all"))

# ===== Onglets par catégories (avec logo de fond) =====
for cat in CAT_ORDER:
    items = [(n, ARTICLES[n]) for n in ARTICLES if ARTICLES[n]["categorie"] == cat]
    if not items:
        continue
    tab, canvas_cat, inner = make_tab_with_logo(cat)
    items.sort(key=lambda x: x[0].lower())
    build_grid(inner, items)
    # rien à reconstruire à chaque clic : les badges se mettent à jour tout seuls

# Sélection par défaut : Top
notebook.select(tab_top)
rebuild_top_tab_fast(force_rebuild=True)

root.mainloop()
