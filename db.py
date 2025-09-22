import pandas as pd

items = [
    # -------- First image --------
    ("pinte cidre", 3.50, "Boisson", "Cidre (Pinte)", True),
    ("Pinte éléphant", 4.00, "Boisson", "Bière (Pinte)", True),
    ("Pinte grim blonde", 4.00, "Boisson", "Bière (Pinte)", True),
    ("pinte tuborg", 3.50, "Boisson", "Bière (Pinte)", True),
    ("Potatoes", 1.50, "Nourriture", "Snack chaud", False),
    ("Quiche", 3.50, "Nourriture", "Snack/Plat", False),
    ("Saucisson Justin Bridou", 3.50, "Nourriture", "Snack froid", False),
    ("soft", 1.20, "Boisson", "Soft", False),
    ("Tenders", 4.50, "Nourriture", "Snack chaud", False),
    # -------- Second image --------
    ("Ecocup", 1.00, "Consigne", "Consigne gobelet", False),
    ("Elephant pinte", 4.00, "Boisson", "Bière (Pinte)", True),
    ("Espresso", 1.00, "Boisson", "Café", False),
    ("Frites", 1.50, "Nourriture", "Snack chaud", False),
    ("Kinder Bueno", 1.50, "Nourriture", "Confiserie", False),
    ("M", 5.00, "Nourriture", "Menu burger", False),
    ("Mozza sticks", 4.00, "Nourriture", "Snack chaud", False),
    ("Muffin", 2.00, "Nourriture", "Pâtisserie", False),
    ("M Végé", 5.00, "Nourriture", "Menu burger (végétarien)", False),
    ("Pain au chocolat", 0.80, "Nourriture", "Viennoiserie", False),
    ("Pinte 1664 blanche", 4.00, "Boisson", "Bière (Pinte)", True),
    ("Pinte bête rouge", 4.00, "Boisson", "Bière (Pinte)", True),
    # -------- Third image --------
    ("Cheese", 2.00, "Nourriture", "Burger", False),
    ("Chicken", 4.00, "Nourriture", "Burger", False),
    ("Chips bouton d’or", 2.50, "Nourriture", "Snack sec", False),
    ("Cookie", 2.00, "Nourriture", "Pâtisserie", False),
    ("Croissant", 0.80, "Nourriture", "Viennoiserie", False),
    ("Demi 1664 blanche", 2.50, "Boisson", "Bière (Demi)", True),
    ("Demi bête rouge", 2.50, "Boisson", "Bière (Demi)", True),
    ("Demi cidre", 2.00, "Boisson", "Cidre (Demi)", True),
    ("Demi éléphant", 2.50, "Boisson", "Bière (Demi)", True),
    ("Demi grim blonde", 2.50, "Boisson", "Bière (Demi)", True),
    ("Demi tuborg", 2.00, "Boisson", "Bière (Demi)", True),
    ("Éclair", 2.00, "Nourriture", "Pâtisserie", False),
    # -------- Fourth image --------
    ("Barre lion", 1.00, "Nourriture", "Confiserie", False),
    ("Beignet", 2.00, "Nourriture", "Pâtisserie", False),
    ("BM", 4.00, "Nourriture", "Burger/Menu", False),
    ("Bouteille cidre 33cL", 3.00, "Boisson", "Cidre (Bouteille)", True),
    ("Brookie", 2.00, "Nourriture", "Pâtisserie", False),
    ("Café", 0.50, "Boisson", "Café", False),
    ("Cappuccino", 0.80, "Boisson", "Café", False),
    ("Carrot cake", 2.00, "Nourriture", "Pâtisserie", False),
    ("Z-ADR Potatoes", 1.50, "Z-ADR", "Snack chaud", False),
    ("Z-ADR Quiche", 2.50, "Z-ADR", "Snack/Plat", False),
    ("Z-ADR Soda", 1.10, "Z-ADR", "Soft", False),
    ("Z-ADR tenders", 3.50, "Z-ADR", "Snack chaud", False),
    ("Z-ADR Wraps", 2.50, "Z-ADR", "Snack chaud", False),
    ("Z-ADR M", 4.00, "Z-ADR", "Menu burger", False),
    ("Z-ADR maxi beignet", 1.80, "Z-ADR", "Pâtisserie", False),
    ("Z-ADR Mozza sticks", 3.00, "Z-ADR", "Snack chaud", False),
    ("Z-ADR Muffin", 1.80, "Z-ADR", "Pâtisserie", False),
    ("Z-ADR M Végé", 4.00, "Z-ADR", "Menu burger (végétarien)", False),
    ("Z-ADR Otcho", 2.80, "Z-ADR", "Burger", False),
    ("Z-ADR pinte 1664 blanche", 3.50, "Z-ADR", "Bière (Pinte)", True),
    ("Z-ADR Pinte bête rouge", 3.50, "Z-ADR", "Bière (Pinte)", True),
    ("Z-ADR pinte cidre", 2.80, "Z-ADR", "Cidre (Pinte)", True),
    ("Z-ADR Pinte Elephant", 3.50, "Z-ADR", "Bière (Pinte)", True),
    ("Z-ADR pinte grim Blonde", 3.50, "Z-ADR", "Bière (Pinte)", True),
    ("Z-ADR pinte Tuborg", 3.00, "Z-ADR", "Bière (Pinte)", True),
    ("Z-ADR Wrap", 2.50, "Z-ADR", "Snack chaud", False),
    ("Z-ADR BM", 3.00, "Z-ADR", "Burger/Menu", False),
    ("Z-ADR Carrot Cake", 1.80, "Z-ADR", "Pâtisserie", False),
    ("Z-ADR Cheese", 1.50, "Z-ADR", "Burger", False),
    ("Z-ADR Chicken", 3.00, "Z-ADR", "Burger", False),
    ("Z-ADR Chips", 2.50, "Z-ADR", "Snack sec", False),
    ("Z-ADR Cookies", 1.80, "Z-ADR", "Pâtisserie", False),
    ("Z-ADR Éclair", 1.80, "Z-ADR", "Pâtisserie", False),
    ("Z-ADR Frites", 1.50, "Z-ADR", "Snack chaud", False),
    ("Z-ADR Justin Bridou", 3.50, "Z-ADR", "Snack froid", False),
    ("Z-ADR kinder Bueno", 1.40, "Z-ADR", "Confiserie", False),
    ("Z-ADR Lion", 1.00, "Z-ADR", "Confiserie", False),
    # Duplicates already covered: Cheese, Chicken, Chips bouton d’or
]

zadr_items = []

# Deduplicate by name (keep first occurrence)
seen = set()
cleaned = []
for name, price, cat, subtype, alcohol in items:
    if name.lower() in seen:
        continue
    seen.add(name.lower())
    cleaned.append((name, price, cat, subtype, alcohol))

all_items = cleaned + zadr_items
df = pd.DataFrame(all_items, columns=["article","prix_eur","categorie","sous_categorie","alcoolisee"])
df = df.sort_values(["categorie","article"]).reset_index(drop=True)

df.to_csv("articles_adr.csv", index=False)
df.to_excel("articles_adr.xlsx", index=False)

# Save CSV and Excel
csv_path = "articles_adr.csv"
xlsx_path = "articles_adr.xlsx"
df.to_csv(csv_path, index=False)
df.to_excel(xlsx_path, index=False)

csv_path, xlsx_path
