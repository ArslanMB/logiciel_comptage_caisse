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
    # Duplicates already covered: Cheese, Chicken, Chips bouton d’or
]

# Deduplicate by name (keep first occurrence)
seen = set()
cleaned = []
for name, price, cat, subtype, alcohol in items:
    if name.lower() in seen:
        continue
    seen.add(name.lower())
    cleaned.append((name, price, cat, subtype, alcohol))

df = pd.DataFrame(cleaned, columns=["article", "prix_eur", "categorie", "sous_categorie", "alcoolisee"])

# Sort by category then article
df = df.sort_values(["categorie", "article"]).reset_index(drop=True)

# Save CSV and Excel
csv_path = "articles_adr.csv"
xlsx_path = "articles_adr.xlsx"
df.to_csv(csv_path, index=False)
df.to_excel(xlsx_path, index=False)

csv_path, xlsx_path
