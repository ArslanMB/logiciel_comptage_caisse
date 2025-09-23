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
RESET_PWD  = os.environ.get("ADR_RESET_PASSWORD", "logs2025")
LOGO_PATH  = "adr.png"      # ton logo
LOGO_ALPHA = 0.40      # opacité du logo
os.makedirs(SAVE_DIR, exist_ok=True)
ZADR_PASSWORD = os.environ.get("ADR_ZADR_PASSWORD", "adrcss")
FRAMES_BY_CAT = {}
ADMIN_PWD = os.environ.get("ADR_ADMIN_PWD", "logs2025")
CARD_REFRESHERS = []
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

qty_vars = {}  # doit exister avant add_to_ticket / open_admin / etc.

def refresh_row(name):
    # ne fait rien si on n'a pas de badge/var lié à cet article
    if name in qty_vars:
        qty_vars[name].set(str(compteurs.get(name, 0)))

def force_refresh_cards():
    for f in CARD_REFRESHERS:
        try: f()
        except: pass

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
if os.path.exists(LOGO_PATH):
    try:
        root.iconphoto(False, tk.PhotoImage(file=LOGO_PATH))
    except Exception as e:
        print("Erreur chargement icône :", e)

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

# ================== Ticket courant ==================
current_order = {} 
ticket_history = [] # {article: qty}
def open_tictactoe():
    """Mini-jeu Tic-Tac-Toe dans une fenêtre modale (fiable au clic)."""
    # Popup "à propos"
    try:
        from tkinter import messagebox as _mb
        _mb.showinfo("À propos", " Logiciel fait par le BAAAAAAAAR")
    except Exception:
        pass


def submit_order():
    if not current_order:
        return

    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    rows = []
    for art, qty in current_order.items():
        info = ARTICLES[art]
        rows.append({
            "timestamp": ts,
            "article": art,
            "categorie": info["categorie"],
            "sous_categorie": info["sous_categorie"],
            "alcoolisee": info["alcoolisee"],
            "qte": qty,
            "prix_unitaire": info["prix"],
            "total": qty * info["prix"],
        })

    df_detail = pd.DataFrame(rows)

    # Fichier de sortie du jour
    fname = os.path.join(SAVE_DIR, f"ventes_{datetime.now().date()}.xlsx")

    # Si fichier existe déjà → append
    if os.path.exists(fname):
        with pd.ExcelWriter(fname, mode="a", engine="openpyxl", if_sheet_exists="overlay") as w:
            df_detail.to_excel(w, index=False, sheet_name="Détail", header=False, startrow=w.sheets["Détail"].max_row)
    else:
        with pd.ExcelWriter(fname, engine="openpyxl") as w:
            df_detail.to_excel(w, index=False, sheet_name="Détail")

    clear_order()  # reset le ticket

def clear_order():
    current_order.clear()
    refresh_ticket()

def add_to_ticket(name, qty=1):
    if name not in ARTICLES:
        return
    current_order[name] = current_order.get(name, 0) + qty
    ticket_history.append(("ticket", name, qty))   # <— log
    refresh_ticket()

def ticket_inc_selected():
    sel = ticket_listbox.curselection()
    if not sel: return
    art = ticket_listbox.get(sel[0]).split(" x", 1)[0]
    add_to_ticket(art, 1)  # add_to_ticket loggue déjà

def ticket_dec_selected():
    sel = ticket_listbox.curselection()
    if not sel: return
    art = ticket_listbox.get(sel[0]).split(" x", 1)[0]
    if art in current_order:
        current_order[art] -= 1
        if current_order[art] <= 0:
            del current_order[art]
        else:
            ticket_history.append(("ticket", art, -1))  # <— log retrait d’1
        refresh_ticket()

def ticket_remove_selected():
    sel = ticket_listbox.curselection()
    if not sel: return
    art = ticket_listbox.get(sel[0]).split(" x", 1)[0]
    prev = current_order.get(art, 0)
    if prev > 0:
        ticket_history.append(("ticket_remove_line", art, prev))  # <— log suppression ligne
    current_order.pop(art, None)
    refresh_ticket()

# Frame latéral (ticket)
ticket_frame = ttk.Frame(root, style="Panel.TFrame")
ticket_frame.pack(side="right", fill="y", padx=(0, 14), pady=14)
ticket_frame.pack_propagate(False)
ticket_frame.config(width=460)  # un peu plus large

ttk.Label(ticket_frame, text="🧾 Ticket en cours", style="Title.TLabel")\
    .pack(anchor="w", padx=10, pady=(6, 12))

# --- ÉLÉMENTS FIXÉS EN BAS (packés en premier pour qu'ils restent visibles) ---

# 1) Total (tout en bas)
ticket_total_var = tk.StringVar(value="Total : 0,00 €")
ttk.Label(ticket_frame, textvariable=ticket_total_var, style="Body.TLabel")\
    .pack(side="bottom", anchor="e", padx=10, pady=(6, 8))

# 2) Boutons d'action (au-dessus du total)
ticket_actions = ttk.Frame(ticket_frame, style="Panel.TFrame")
ticket_actions.pack(side="bottom", fill="x", padx=10, pady=(6, 6))
ttk.Button(ticket_actions, text="✅ Valider commande", style="Primary.TButton",
           command=submit_order).pack(fill="x")
ttk.Button(ticket_actions, text="🗑️ Vider ticket", style="Danger.TButton",
           command=clear_order).pack(fill="x", pady=(6, 0))

# 3) Contrôles quantité (au-dessus des actions)
controls = ttk.Frame(ticket_frame, style="Panel.TFrame")
controls.pack(side="bottom", fill="x", padx=10, pady=(6, 10))
ttk.Button(controls, text="＋", style="Ghost.TButton",
           command=ticket_inc_selected).pack(side="left", expand=True, fill="x", padx=(0,6))
ttk.Button(controls, text="－", style="Ghost.TButton",
           command=ticket_dec_selected).pack(side="left", expand=True, fill="x", padx=6)
ttk.Button(controls, text="Retirer ligne", style="Danger.TButton",
           command=ticket_remove_selected).pack(side="left", expand=True, fill="x", padx=(6,0))

# --- LISTE (packée en dernier pour occuper tout l'espace restant) ---
ticket_listbox = tk.Listbox(
    ticket_frame,
    height=18,
    bg=CARD_BG,
    fg=TEXT,
    selectbackground=ACCENT,
    font=("SF Pro Text", 25, "bold"),
    highlightthickness=0,
    bd=0
)
ticket_listbox.pack(fill="both", expand=True, padx=10, pady=12)

actions = ttk.Frame(ticket_frame, style="Panel.TFrame")
actions.pack(side="bottom", fill="x", padx=10, pady=(0, 10))


# ---- Logo en watermark ----

logo_img = None
def ask_password(prompt="Mot de passe :", title="Accès protégé"):
    """Petit popup sombre, centré. Retourne le mot de passe (str) ou None si annulé."""
    win = tk.Toplevel(root)
    win.title(title)
    win.transient(root)
    win.grab_set()
    win.resizable(False, False)
    win.configure(bg=SURFACE)

    # taille + centrage
    W, H = 340, 150
    win.update_idletasks()
    rx, ry = root.winfo_rootx(), root.winfo_rooty()
    rw, rh = root.winfo_width(), root.winfo_height()
    x = rx + (rw - W)//2 if rw > 0 else root.winfo_screenwidth()//2 - W//2
    y = ry + (rh - H)//2 if rh > 0 else root.winfo_screenheight()//2 - H//2
    win.geometry(f"{W}x{H}+{x}+{y}")

    wrap = ttk.Frame(win, style="Panel.TFrame")
    wrap.pack(fill="both", expand=True, padx=16, pady=16)

    ttk.Label(wrap, text=title, style="Title.TLabel").pack(anchor="w")
    ttk.Label(wrap, text=prompt, style="Body.TLabel").pack(anchor="w", pady=(6, 8))

    var = tk.StringVar()
    entry = ttk.Entry(wrap, textvariable=var, show="•", width=26)
    entry.pack(fill="x")
    entry.focus_set()

    btns = ttk.Frame(wrap, style="Panel.TFrame")
    btns.pack(fill="x", pady=(12, 0))

    cancelled = {"v": True}
    def ok(): cancelled.update(v=False); win.destroy()
    def cancel(): cancelled.update(v=True); win.destroy()

    ttk.Button(btns, text="Annuler", style="Ghost.TButton", command=cancel).pack(side="left")
    ttk.Button(btns, text="Continuer", style="Primary.TButton", command=ok).pack(side="right")

    win.bind("<Return>", lambda e: ok())
    win.bind("<Escape>", lambda e: cancel())

    win.wait_window()
    return None if cancelled["v"] else var.get().strip()

def refresh_ticket():
    ticket_listbox.delete(0, tk.END)
    total = 0.0
    for art, qty in current_order.items():
        prix = ARTICLES[art]["prix"]
        total += prix * qty
        ticket_listbox.insert(tk.END, f"{art} x{qty}  —  {prix*qty:.2f} €")
    ticket_total_var.set(f"Total : {total:.2f} €")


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

def undo_last():
    # 1) Annule d'abord la dernière action du ticket (nouveau flux)
    if ticket_history:
        action = ticket_history.pop()
        kind, name, *rest = action
        if kind == "ticket":
            delta = rest[0]
            # On inverse l'action: si +1 on retire 1; si -1 on rajoute 1
            if delta > 0:
                if name in current_order:
                    current_order[name] -= delta
                    if current_order[name] <= 0:
                        current_order.pop(name, None)
            else:  # delta négatif => on rétablit
                current_order[name] = current_order.get(name, 0) + (-delta)
            refresh_ticket()
            return
        elif kind == "ticket_remove_line":
            prev_qty = rest[0]
            if prev_qty > 0:
                current_order[name] = prev_qty
            refresh_ticket()
            return

    # 2) Fallback: ancien système (si jamais tu utilises encore historique_clicks)
    if historique_clicks:
        op, name = historique_clicks.pop()
        if op == "+" and compteurs.get(name, 0) > 0:
            compteurs[name] -= 1
        elif op == "-":
            compteurs[name] = compteurs.get(name, 0) + 1
        if name in qty_vars:
            qty_vars[name].set(str(compteurs[name]))
        rebuild_top_tab_fast()

def clear_all_secure():
    # Popup DA sombre
    pwd = ask_password("Mot de passe (remise à zéro) :", "Sécurité")
    if pwd is None:
        return
    if pwd != RESET_PWD:
        messagebox.showerror("Accès refusé", "Mot de passe incorrect.")
        return

    if not messagebox.askyesno(
        "Confirmer",
        "Remettre tous les compteurs à zéro ET effacer l’Excel du jour ?"
    ):
        return

    # 1) Compteurs + historique
    for k in compteurs:
        compteurs[k] = 0
    historique_clicks.clear()

    # 2) Badges existants
    for k, var in qty_vars.items():
        var.set("0")

    # 3) Ticket (si utilisé)
    try:
        current_order.clear()
        refresh_ticket()
    except Exception:
        pass

    # 4) Supprimer l’Excel du jour
    try:
        today_file = os.path.join(SAVE_DIR, f"ventes_{datetime.now().date()}.xlsx")
        if os.path.exists(today_file):
            os.remove(today_file)  # efface le fichier
            # print(f"[INFO] Fichier supprimé : {today_file}")
    except Exception as e:
        messagebox.showwarning("Excel non effacé",
                               f"Impossible d'effacer le fichier du jour :\n{e}")

    # 5) UI
    try:
        rebuild_all_categories()
    except Exception:
        for cat in FRAMES_BY_CAT.keys():
            rebuild_category(cat)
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
    pwd = ask_password("Mot de passe :", "Accès ADR")
    if pwd is None:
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
    items = [(n, ARTICLES[n]) for n in ARTICLES
         if str(ARTICLES[n]["categorie"]).strip().upper() == "Z-ADR"]
    items.sort(key=lambda x: x[0].lower())

# Barre de recherche sous le header
    add_search_bar(win, items, inner)
    # Construire la grille avec tes cartes existantes
    build_grid(inner, items)

def rebuild_category(cat):
    """Reconstruit l'onglet d'une catégorie spécifique."""
    inner = FRAMES_BY_CAT.get(cat)
    if not inner:
        return
    items = [(n, ARTICLES[n]) for n in ARTICLES if ARTICLES[n]["categorie"] == cat]
    items.sort(key=lambda x: x[0].lower())
    build_grid(inner, items)

def add_article_popup():
    popup = tk.Toplevel(root)
    popup.title("Ajouter un article")
    popup.transient(root)
    popup.grab_set()
    popup.configure(bg=SURFACE)
    popup.resizable(False, False)

    fields = [
        ("Nom", "article"),
        ("Prix (€)", "prix_eur"),
        ("Catégorie", "categorie"),
        ("Sous-catégorie", "sous_categorie"),
        ("Alcoolisée (oui/non)", "alcoolisee"),
    ]
    entries = {}
    for i, (label, key) in enumerate(fields):
        ttk.Label(popup, text=label, style="Body.TLabel").grid(row=i, column=0, sticky="e", padx=8, pady=6)
        entry = ttk.Entry(popup)
        entry.grid(row=i, column=1, padx=8, pady=6)
        entries[key] = entry

    def on_submit():
        data = {k: e.get().strip() for k, e in entries.items()}
        if not data["article"] or not data["prix_eur"] or not data["categorie"]:
            messagebox.showerror("Erreur", "Nom, prix et catégorie sont obligatoires.", parent=popup)
            return
        try:
            prix = float(data["prix_eur"].replace(",", "."))
        except Exception:
            messagebox.showerror("Erreur", "Prix invalide.", parent=popup)
            return
        alcool = data["alcoolisee"].lower() in ("oui", "true", "1", "o", "y", "yes")

        # Ajoute à la DataFrame et sauvegarde
        new_row = {
            "article": data["article"],
            "prix_eur": prix,
            "categorie": data["categorie"],
            "sous_categorie": data["sous_categorie"],
            "alcoolisee": alcool,
        }
        global df, ARTICLES, compteurs
        df.loc[len(df)] = new_row
        df.to_csv(CSV_FILE, index=False)
        ARTICLES[data["article"]] = {
            "prix": prix,
            "categorie": data["categorie"],
            "sous_categorie": data["sous_categorie"],
            "alcoolisee": alcool,
        }
        compteurs[data["article"]] = 0
        qty_vars[data["article"]] = tk.StringVar(value="0")
        popup.destroy()
        messagebox.showinfo("Ajouté", f"Article « {data['article']} » ajouté.")
        rebuild_top_tab_fast(force_rebuild=True)
        rebuild_category(data["categorie"])

    # === Boutons d’action ===
    btn_frame = ttk.Frame(popup, style="Panel.TFrame")
    btn_frame.grid(row=len(fields), column=0, columnspan=2, pady=(12, 8))

    ttk.Button(btn_frame, text="Annuler", style="Ghost.TButton",
               command=popup.destroy).pack(side="left", padx=6)
    ttk.Button(btn_frame, text="Ajouter", style="Primary.TButton",
               command=on_submit).pack(side="right", padx=6)




 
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

def rebuild_all_categories():
    """Reconstruit tous les onglets catégories visibles."""
    for cat in FRAMES_BY_CAT.keys():
        rebuild_category(cat)
    rebuild_top_tab_fast(force_rebuild=True)

def ask_admin_password(prompt="Mot de passe administrateur :", title="Accès Loôgh"):
    """Petit popup stylé qui renvoie le mot de passe saisi (str) ou None si annulé."""
    win = tk.Toplevel(root)
    win.title(title)
    win.transient(root)
    win.grab_set()
    win.resizable(False, False)
    win.configure(bg=SURFACE)

    # Dimensions compactes
    W, H = 360, 160
    win.update_idletasks()
    # centrage
    rx, ry = root.winfo_rootx(), root.winfo_rooty()
    rw, rh = root.winfo_width(), root.winfo_height()
    x = rx + (rw - W)//2 if rw > 0 else root.winfo_screenwidth()//2 - W//2
    y = ry + (rh - H)//2 if rh > 0 else root.winfo_screenheight()//2 - H//2
    win.geometry(f"{W}x{H}+{x}+{y}")

    # Contenu
    wrap = ttk.Frame(win, style="Panel.TFrame")
    wrap.pack(fill="both", expand=True, padx=16, pady=16)

    ttk.Label(wrap, text=title, style="Title.TLabel").pack(anchor="w")
    ttk.Label(wrap, text=prompt, style="Body.TLabel").pack(anchor="w", pady=(6, 8))

    pwd_var = tk.StringVar()
    entry = ttk.Entry(wrap, textvariable=pwd_var, show="•", width=28)
    entry.pack(fill="x")
    entry.focus_set()

    # Boutons
    btns = ttk.Frame(wrap, style="Panel.TFrame")
    btns.pack(fill="x", pady=(12,0))
    cancelled = {"val": True}

    def do_ok():
        cancelled["val"] = False
        win.destroy()
    def do_cancel():
        cancelled["val"] = True
        win.destroy()

    ttk.Button(btns, text="Annuler", style="Ghost.TButton", command=do_cancel).pack(side="left")
    ttk.Button(btns, text="Continuer", style="Primary.TButton", command=do_ok).pack(side="right")

    # Raccourcis
    win.bind("<Return>", lambda e: do_ok())
    win.bind("<Escape>", lambda e: do_cancel())

    win.wait_window()  # modal

    return None if cancelled["val"] else pwd_var.get().strip()


def open_admin():
    """Interface Loôgh : créer, supprimer, modifier prix, remise à zéro (protégé)."""
    pwd = ask_admin_password("Mot de passe administrateur :", "Accès Loôgh")
    if pwd is None:
        return
    if pwd != ADMIN_PWD:
        messagebox.showerror("Accès refusé", "Mot de passe incorrect.")
        return  


    admin = tk.Toplevel(root)
    admin.title("Interface Loôgh — Administration")
    admin.configure(bg=SURFACE)
    admin.transient(root)
    admin.grab_set()
    admin.geometry("900x560")

    # ---------- Header ----------
    header = ttk.Frame(admin, style="Panel.TFrame")
    header.pack(fill="x", padx=12, pady=(12,8))
    ttk.Label(header, text="Interface Loôgh — Gestion des articles", style="Title.TLabel").pack(side="left")

    # Recherche
    search_var = tk.StringVar()
    search_box = ttk.Entry(header, textvariable=search_var, width=32)
    search_box.pack(side="right")
    ttk.Label(header, text="Rechercher :", style="Body.TLabel").pack(side="right", padx=(0,8))

    # ---------- Tableau ----------
    columns = ("article","prix","categorie","sous_categorie","alcoolisee")
    tree = ttk.Treeview(admin, columns=columns, show="headings", height=18)
    for col, lab in zip(columns, ["Article","Prix (€)","Catégorie","Sous-catégorie","Alcoolisée"]):
        tree.heading(col, text=lab)
        tree.column(col, width=160 if col!="article" else 240, anchor="w")
    tree.pack(fill="both", expand=True, padx=12, pady=(0,8))

    # Scrollbar verticale
    vsb = ttk.Scrollbar(tree, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)
    vsb.pack(side="right", fill="y")

    def rows_from_df(dff):
        for _, r in dff.iterrows():
            yield (r["article"], f"{float(r['prix_eur']):.2f}", r["categorie"], r["sous_categorie"], "Oui" if bool(r["alcoolisee"]) else "Non")

    def refresh_tree():
        tree.delete(*tree.get_children())
        q = search_var.get().strip().lower()
        if not q:
            dff = df
        else:
            dff = df[df.apply(lambda r:
                              q in str(r["article"]).lower()
                              or q in str(r["categorie"]).lower()
                              or q in str(r["sous_categorie"]).lower(), axis=1)]
        for row in rows_from_df(dff):
            tree.insert("", "end", values=row)

    search_var.trace_add("write", lambda *_: refresh_tree())

    # ---------- Actions ----------
    actions = ttk.Frame(admin, style="Panel.TFrame")
    actions.pack(fill="x", padx=12, pady=(0,12))

    def add_new():
        # petit popup d’ajout (reprise de ta logique)
        pop = tk.Toplevel(admin)
        pop.title("Ajouter un article")
        pop.transient(admin); pop.grab_set()
        pop.configure(bg=SURFACE); pop.resizable(False, False)

        fields = [
            ("Nom", "article"),
            ("Prix (€)", "prix_eur"),
            ("Catégorie", "categorie"),
            ("Sous-catégorie", "sous_categorie"),
            ("Alcoolisée (oui/non)", "alcoolisee"),
        ]
        entries = {}
        for i, (label, key) in enumerate(fields):
            ttk.Label(pop, text=label, style="Body.TLabel").grid(row=i, column=0, sticky="e", padx=8, pady=6)
            e = ttk.Entry(pop); e.grid(row=i, column=1, padx=8, pady=6)
            entries[key] = e
        entries["alcoolisee"].insert(0, "non")

        def submit_add():
            data = {k: e.get().strip() for k, e in entries.items()}
            if not data["article"] or not data["prix_eur"] or not data["categorie"]:
                messagebox.showerror("Erreur", "Nom, prix et catégorie sont obligatoires.", parent=pop); return
            try:
                prix = float(data["prix_eur"].replace(",", "."))
            except Exception:
                messagebox.showerror("Erreur", "Prix invalide.", parent=pop); return
            alcool = data["alcoolisee"].lower() in ("oui","true","1","o","y","yes")

            global df, ARTICLES, compteurs, qty_vars
            # éviter doublon exact
            if data["article"] in ARTICLES:
                messagebox.showerror("Doublon", "Un article avec ce nom existe déjà.", parent=pop); return

            new_row = {
                "article": data["article"],
                "prix_eur": prix,
                "categorie": data["categorie"],
                "sous_categorie": data["sous_categorie"],
                "alcoolisee": alcool,
            }
            df.loc[len(df)] = new_row
            df.to_csv(CSV_FILE, index=False)

            ARTICLES[data["article"]] = {
                "prix": prix,
                "categorie": data["categorie"],
                "sous_categorie": data["sous_categorie"],
                "alcoolisee": alcool,
            }
            compteurs[data["article"]] = 0
            qty_vars[data["article"]] = tk.StringVar(value="0")

            pop.destroy()
            refresh_tree()
            # refresh live des onglets
            rebuild_category(data["categorie"])
            rebuild_top_tab_fast(force_rebuild=True)

        btns = ttk.Frame(pop, style="Panel.TFrame")
        btns.grid(row=len(fields), column=0, columnspan=2, pady=(12,8))
        ttk.Button(btns, text="Annuler", style="Ghost.TButton",
                   command=pop.destroy).pack(side="left", padx=6)
        ttk.Button(btns, text="Ajouter", style="Primary.TButton",
                   command=submit_add).pack(side="right", padx=6)

        # Entrée pour valider
        pop.bind("<Return>", lambda e: submit_add())

    def edit_price():
        sel = tree.selection()
        if not sel:
            messagebox.showinfo("Modifier prix", "Sélectionne un article dans la liste."); return
        art = tree.item(sel[0])["values"][0]  # article
        old = ARTICLES[art]["prix"]
        s = simpledialog.askstring("Modifier prix", f"Nouveau prix pour « {art} » (actuel {old:.2f} €) :", parent=admin)
        if s is None:
            return
        try:
            new_price = float(str(s).replace(",", "."))
        except Exception:
            messagebox.showerror("Erreur", "Prix invalide."); return

        # met à jour mémoire + df + csv
        ARTICLES[art]["prix"] = new_price
        df.loc[df["article"] == art, "prix_eur"] = new_price
        df.to_csv(CSV_FILE, index=False)

        refresh_tree()
        rebuild_all_categories()

    def delete_selected():
        sel = tree.selection()
        if not sel:
            messagebox.showinfo("Supprimer", "Sélectionne au moins un article."); return
        names = [tree.item(s)["values"][0] for s in sel]
        if not messagebox.askyesno("Confirmer", f"Supprimer {len(names)} article(s) ?"):
            return

        global df, ARTICLES, compteurs, qty_vars
        # mémorise catégories impactées
        impacted = set()
        for name in names:
            if name in ARTICLES:
                impacted.add(ARTICLES[name]["categorie"])
            # drop dans df
            df = df[df["article"] != name]
            # purge dictionnaires
            ARTICLES.pop(name, None)
            compteurs.pop(name, None)
            qty_vars.pop(name, None)

        df.to_csv(CSV_FILE, index=False)

        refresh_tree()
        # refresh catégories impactées
        for cat in impacted:
            rebuild_category(cat)
        rebuild_top_tab_fast(force_rebuild=True)

    def save_csv():
        # ré-écrit proprement le CSV courant
        df.to_csv(CSV_FILE, index=False)
        messagebox.showinfo("Sauvegarde", f"Base mise à jour.\nFichier : {CSV_FILE}")

    # Boutons d'action
    ttk.Button(actions, text="➕ Ajouter", style="Primary.TButton",
               command=add_new).pack(side="left", padx=6)
    ttk.Button(actions, text="✎ Modifier prix", style="Ghost.TButton",
               command=edit_price).pack(side="left", padx=6)
    ttk.Button(actions, text="🗑️ Supprimer", style="Danger.TButton",
               command=delete_selected).pack(side="left", padx=6)
    ttk.Button(actions, text="🧹 Remise à zéro", style="Danger.TButton",
               command=clear_all_secure).pack(side="left", padx=6)
    ttk.Button(actions, text="💾 Enregistrer CSV", style="Ghost.TButton",
               command=save_csv).pack(side="left", padx=6)
    ttk.Button(actions, text="Fermer", style="Ghost.TButton",
               command=admin.destroy).pack(side="right", padx=6)
    ttk.Button(actions, text="📂 Charger Excel", style="Ghost.TButton",
                command=load_from_excel_file).pack(side="left", padx=6)

    # Double-clic pour modifier le prix
    tree.bind("<Double-1>", lambda e: edit_price())
    # Entrée dans la barre de recherche
    search_box.bind("<Escape>", lambda e: (search_var.set(""), "break"))

    refresh_tree()


qty_vars = {}
def refresh_row(name):
    """Met à jour le badge si présent, sinon ne fait rien."""
    var = qty_vars.get(name)
    if var is not None:
        var.set(str(compteurs.get(name, 0)))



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

        # >>> Easter egg: 8 clics ouvrent un Tic-Tac-Toe
        _logo_clicks = {"n": 0}
        def on_logo_click(_evt=None):
            _logo_clicks["n"] += 1
            if _logo_clicks["n"] >= 8:
                _logo_clicks["n"] = 0
                open_tictactoe()
        logo_label.bind("<Button-1>", on_logo_click)

    except Exception as e:
        print("Erreur chargement logo branding:", e)
# --- Boutons outils ---
ttk.Button(toolbar, text="↶ Annuler dernier", style="Ghost.TButton",
           command=undo_last).pack(side="left", padx=12)
ttk.Button(toolbar, text="🔑 Accès ADR", style="Ghost.TButton",
           command=open_zadr_popup).pack(side="left", padx=12)
ttk.Button(toolbar, text="🛠️ Interface Loôgh", style="Ghost.TButton",
           command=lambda: open_admin()).pack(side="left", padx=12)
# ================== Notebook ==================
notebook = ttk.Notebook(root)
notebook.bind("<<NotebookTabChanged>>", lambda e: rebuild_visible_tab())
notebook.pack(fill="both", expand=True, padx=14, pady=(0,14))

# ====== Carte produit (avec prix affiché) ======
def make_card(parent, name, info):
    # Couleurs états (pas de hover en tactile)
    bg_normal   = CARD_BG
    bg_pressed  = "#1B2540"
    border_norm = BORDER
    border_act  = ACCENT

    wrapper = ttk.Frame(parent, style="Card.TFrame")
    outer = tk.Frame(
        wrapper,
        bg=bg_normal,
        highlightthickness=1,
        highlightbackground=border_norm,
        bd=0,
        cursor="hand2",
    )
    outer.pack(fill="both", expand=True, padx=2, pady=2)

    # Header
    header = tk.Frame(outer, bg=bg_normal)
    header.pack(fill="x", padx=14, pady=(14, 8))

    title = tk.Label(header, text=name, bg=bg_normal, fg=TEXT,
                     font=("SF Pro Text", 12, "bold"))
    title.pack(anchor="w")

    sub = tk.Label(header, text=f"{info['sous_categorie']}",
                   bg=bg_normal, fg=TEXT_MUT, font=("SF Pro Text", 10))
    sub.pack(anchor="w", pady=(2, 0))

    # Chips (Alcool / Prix)
    chips = tk.Frame(outer, bg=bg_normal)
    chips.pack(fill="x", padx=14)

    def make_chip(text, bg="#334155", fg="white"):
        chip = tk.Label(chips, text=text, bg=bg, fg=fg,
                        padx=10, pady=3, font=("SF Pro Text", 10, "bold"))
        chip.pack(side="left", padx=(0, 8), pady=(0, 8))
        return chip

    # “Alc.” chip + prix chip
    make_chip("Alc." if info["alcoolisee"] else "Sans alc.", bg="#334155", fg="white")
    price_chip = make_chip(f"{info['prix']:.2f} €".replace(".", ","), bg=ACCENT)

    # Hint (optionnel)
    hint = tk.Label(outer, text="", bg=bg_normal, fg=TEXT_MUT, font=("SF Pro Text", 9))
    hint.pack(fill="x", padx=14, pady=(2, 12))

    # ---------- États visuels ----------
    all_bg = (outer, header, chips, title, sub, hint)

    def set_normal():
        for w in all_bg: w.configure(bg=bg_normal)
        outer.configure(highlightbackground=border_norm)

    def set_pressed():
        for w in all_bg: w.configure(bg=bg_pressed)
        outer.configure(highlightbackground=border_act)

    # ---------- Drag scroll + tap-to-add ----------
    # On retrouve le canvas parent pour pouvoir scroller
    def _find_canvas(w):
        while w is not None:
            if isinstance(w, tk.Canvas):
                return w
            w = w.master
        return None

    gesture = {
        "canvas": _find_canvas(parent),  # parent est le frame "inner" dans le Canvas
        "start_root_x": 0,
        "start_root_y": 0,
        "did_drag": False,
        "drag_threshold": 6,  # px
    }

    def on_press(e=None):
        set_pressed()
        gesture["did_drag"] = False
        gesture["start_root_x"] = outer.winfo_pointerx()
        gesture["start_root_y"] = outer.winfo_pointery()

        cv = gesture["canvas"]
        if cv is not None:
            # coordonnées de la souris converties dans le repère du canvas
            cx = outer.winfo_pointerx() - cv.winfo_rootx()
            cy = outer.winfo_pointery() - cv.winfo_rooty()
            cv.scan_mark(int(cx), int(cy))

    def on_drag(e=None):
        cv = gesture["canvas"]
        if cv is None:
            return
        # distance parcourue pour savoir si c’est un drag
        dx = abs(outer.winfo_pointerx() - gesture["start_root_x"])
        dy = abs(outer.winfo_pointery() - gesture["start_root_y"])
        if dx > gesture["drag_threshold"] or dy > gesture["drag_threshold"]:
            gesture["did_drag"] = True

        # faire défiler le canvas en suivant le doigt
        cx = outer.winfo_pointerx() - cv.winfo_rootx()
        cy = outer.winfo_pointery() - cv.winfo_rooty()
        cv.scan_dragto(int(cx), int(cy), gain=1)

    def on_release(e=None):
        # Si c’était un tap (pas un drag) -> ajouter au ticket
        if not gesture["did_drag"]:
            try:
                add_to_ticket(name)
            except Exception:
                # au cas où la fonction n’existe pas encore au moment du bind
                pass
        set_normal()

    # Toute la carte réagit : press / drag / release
    react_widgets = (outer, header, title, sub, chips, price_chip, hint)
    for w in react_widgets:
        w.bind("<ButtonPress-1>", on_press)
        w.bind("<B1-Motion>", on_drag)
        w.bind("<ButtonRelease-1>", on_release)

    # État initial & préchargé (utile quand l’onglet apparaît sans souris)
    set_normal()
    outer.bind("<Map>", lambda e: set_normal())
    outer.bind("<Visibility>", lambda e: set_normal())
    outer.after(0, set_normal)

    # Si tu utilises un mécanisme global de refresh à l’arrivée sur un onglet
    try:
        CARD_REFRESHERS.append(set_normal)
    except NameError:
        # si la liste n’existe pas, on l’ignore (ou crée-la une fois : CARD_REFRESHERS = [])
        pass

    return wrapper

def rebuild_visible_tab():
    """Reconstruit l’onglet actuellement sélectionné, sans dépendre du hover."""
    try:
        title = notebook.tab(notebook.select(), 'text')
    except Exception:
        return
    if title == "⭐ Top":
        rebuild_top_tab_fast(force_rebuild=True)
    elif title in FRAMES_BY_CAT:
        rebuild_category(title)
    # forcer un rendu immédiat (tactile → pas de survol)
    root.update_idletasks()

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
    
    frame.update_idletasks()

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
    FRAMES_BY_CAT[cat] = inner
    items.sort(key=lambda x: x[0].lower())

    # ⬇️  Ajoute la barre de recherche pour cet onglet
    add_search_bar(tab, items, inner)





for art in compteurs:
    if art in qty_vars:
        qty_vars[art].set(str(compteurs[art]))
rebuild_top_tab_fast(force_rebuild=True)

# Lance
notebook.select(tab_top)
rebuild_top_tab_fast(force_rebuild=True)
root.mainloop()
