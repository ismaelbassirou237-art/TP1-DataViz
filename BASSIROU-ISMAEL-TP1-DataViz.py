import tkinter as tk
from tkinter import ttk
from collections import defaultdict, Counter

# ========== 1. LIRE LE FICHIER EXCEL .xlsx ==========
# Ton fichier s'appelle bien data_dashboard_large.xlsx
from openpyxl import load_workbook

FICHIER = "data_dashboard_large.xlsx"
wb = load_workbook(FICHIER, read_only=True, data_only=True)
ws = wb.active

ventes = []
# On saute la 1ere ligne (les titres)
for i, ligne in enumerate(ws.iter_rows(values_only=True)):
    if i == 0:
        continue
    try:
        # ligne = ID, Date, Montant, Magasin, Categorie, Quantite, Paiement, Satisfaction
        date_txt = str(ligne[1])[:10]  # on garde que YYYY-MM-DD
        ventes.append({
            "Date": date_txt,
            "Montant": float(ligne[2]),
            "Magasin": str(ligne[3]),
            "Categorie": str(ligne[4]),
            "Quantite": int(float(ligne[5])),
            "Paiement": str(ligne[6]),
            "Satisfaction": int(float(ligne[7])),
        })
    except:
        pass
print(f"Chargé : {len(ventes)} lignes")

# ========== 2. FENETRE ==========
fenetre = tk.Tk()
fenetre.title("Dashboard Interactif - Ventes")
fenetre.geometry("950x900")

canvas = tk.Canvas(fenetre)
scroll = tk.Scrollbar(fenetre, orient="vertical", command=canvas.yview)
frame = tk.Frame(canvas)
frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
canvas.create_window((0,0), window=frame, anchor="nw")
canvas.configure(yscrollcommand=scroll.set)
canvas.pack(side="left", fill="both", expand=True)
scroll.pack(side="right", fill="y")

tk.Label(frame, text="📊 DASHBOARD INTERACTIF - VENTES", font=("Arial", 18, "bold")).pack(pady=10)
tk.Label(frame, text="Analyste de données - Chaîne de magasins (Paris, Lyon, Marseille, Bordeaux, Lille)", font=("Arial", 10)).pack()

# ========== 3. FILTRES DYNAMIQUES ==========
filtre_frame = tk.LabelFrame(frame, text=" FILTRES DYNAMIQUES ", font=("Arial", 11, "bold"), padx=10, pady=10)
filtre_frame.pack(pady=10, fill="x", padx=10)

def liste(col):
    return ["Tous"] + sorted(list(set(v[col] for v in ventes)))

tk.Label(filtre_frame, text="Magasin :").grid(row=0, column=0, padx=5)
choix_mag = ttk.Combobox(filtre_frame, values=liste("Magasin"), state="readonly", width=13)
choix_mag.set("Tous"); choix_mag.grid(row=0, column=1, padx=5)

tk.Label(filtre_frame, text="Catégorie :").grid(row=0, column=2, padx=5)
choix_cat = ttk.Combobox(filtre_frame, values=liste("Categorie"), state="readonly", width=13)
choix_cat.set("Tous"); choix_cat.grid(row=0, column=3, padx=5)

tk.Label(filtre_frame, text="Paiement :").grid(row=0, column=4, padx=5)
choix_paie = ttk.Combobox(filtre_frame, values=liste("Paiement"), state="readonly", width=14)
choix_paie.set("Tous"); choix_paie.grid(row=0, column=5, padx=5)

tk.Label(filtre_frame, text="Période :").grid(row=1, column=0, padx=5, pady=8)
dates_triees = sorted(list(set(v["Date"] for v in ventes)))
choix_debut = ttk.Combobox(filtre_frame, values=["Début"] + dates_triees, state="readonly", width=13)
choix_debut.set("Début"); choix_debut.grid(row=1, column=1, padx=5, pady=8)
choix_fin = ttk.Combobox(filtre_frame, values=["Fin"] + dates_triees, state="readonly", width=13)
choix_fin.set("Fin"); choix_fin.grid(row=1, column=3, padx=5, pady=8)

# ========== FONCTIONS GRAPHIQUES ==========
def dessiner_barres(parent, titre, donnees, couleur="#4CAF50"):
    tk.Label(parent, text=titre, font=("Arial", 11, "bold")).pack(pady=(10,2))
    c = tk.Canvas(parent, width=750, height=180, bg="white")
    c.pack()
    if not donnees: return
    maxi = max(donnees.values())
    x = 20
    largeur = 700 / len(donnees)
    for nom, val in donnees.items():
        h = (val / maxi * 130) if maxi else 0
        c.create_rectangle(x, 150-h, x+largeur-10, 150, fill=couleur)
        c.create_text(x+largeur/2-5, 160, text=str(nom)[:8], font=("Arial", 8))
        c.create_text(x+largeur/2-5, 145-h, text=f"{val:,.0f}", font=("Arial", 8, "bold"))
        x += largeur

def dessiner_camembert(parent, titre, donnees):
    tk.Label(parent, text=titre, font=("Arial", 11, "bold")).pack(pady=(10,2))
    c = tk.Canvas(parent, width=750, height=200, bg="white")
    c.pack()
    total = sum(donnees.values())
    if total == 0: return
    couleurs = ["#FF6B6B","#4ECDC4","#45B7D1","#FFA07A","#98D8C8","#F7DC6F"]
    debut = 0
    x_legende = 400
    for i, (nom, val) in enumerate(donnees.items()):
        angle = val/total*360
        c.create_arc(50, 10, 250, 190, start=debut, extent=angle, fill=couleurs[i % len(couleurs)], outline="white")
        c.create_rectangle(x_legende, 20+i*25, x_legende+15, 35+i*25, fill=couleurs[i % len(couleurs)])
        c.create_text(x_legende+20, 27+i*25, text=f"{nom} : {val:,.0f} ({val/total*100:.1f}%)", anchor="w", font=("Arial", 10))
        debut += angle

def dessiner_courbe(parent, titre, donnees_triees):
    tk.Label(parent, text=titre, font=("Arial", 11, "bold")).pack(pady=(10,2))
    c = tk.Canvas(parent, width=750, height=180, bg="white")
    c.pack()
    if len(donnees_triees) < 2: return
    maxi = max(v for _, v in donnees_triees)
    n = len(donnees_triees)
    points = []
    for i, (date, val) in enumerate(donnees_triees):
        x = 20 + i * (700 / (n-1))
        y = 150 - (val / maxi * 130 if maxi else 0)
        points.append((x, y))
    for i in range(len(points)-1):
        c.create_line(points[i], points[i+1], fill="#2196F3", width=2)
    c.create_text(380, 165, text=f"Du {donnees_triees[0][0]} au {donnees_triees[-1][0]} - {n} jours", font=("Arial", 9))

def afficher_tableau(parent, titre, lignes, entetes):
    tk.Label(parent, text=titre, font=("Arial", 11, "bold")).pack(pady=(10,2))
    tree = ttk.Treeview(parent, columns=entetes, show="headings", height=len(lignes))
    for e in entetes:
        tree.heading(e, text=e)
        tree.column(e, width=150, anchor="center")
    for l in lignes:
        tree.insert("", "end", values=l)
    tree.pack(padx=10, pady=5)

zone_resultat = tk.Frame(frame)
zone_resultat.pack(fill="x", padx=10)

# ========== 4. CALCUL + AFFICHAGE ==========
def calculer():
    for w in zone_resultat.winfo_children():
        w.destroy()

    mag, cat, paie = choix_mag.get(), choix_cat.get(), choix_paie.get()
    deb, fin = choix_debut.get(), choix_fin.get()

    filtre = ventes
    if mag != "Tous": filtre = [v for v in filtre if v["Magasin"] == mag]
    if cat != "Tous": filtre = [v for v in filtre if v["Categorie"] == cat]
    if paie != "Tous": filtre = [v for v in filtre if v["Paiement"] == paie]
    if deb != "Début": filtre = [v for v in filtre if v["Date"] >= deb]
    if fin != "Fin": filtre = [v for v in filtre if v["Date"] <= fin]

    total = sum(v["Montant"] for v in filtre)
    nb = len(filtre)
    moyen = total / nb if nb else 0
    satisf = sum(v["Satisfaction"] for v in filtre) / nb if nb else 0

    # 1. VUE D'ENSEMBLE
    tk.Label(zone_resultat, text="1. VUE D'ENSEMBLE (RÉSUMÉ)", font=("Arial", 13, "bold"), bg="#E3F2FD").pack(fill="x", pady=10)
    tk.Label(zone_resultat, text=f"Total des ventes : {total:,.0f} €  |  Nombre de transactions : {nb}  |  Montant moyen : {moyen:,.0f} €  |  Satisfaction moyenne : {satisf:.2f} / 5", font=("Arial", 11, "bold"), wraplength=850, justify="left").pack(pady=5)
    par_jour = defaultdict(float)
    for v in filtre: par_jour[v["Date"]] += v["Montant"]
    dessiner_courbe(zone_resultat, "Graphique : Ventes quotidiennes (courbe)", sorted(par_jour.items()))

    # 2. PAR MAGASIN
    tk.Label(zone_resultat, text="2. ANALYSE PAR MAGASIN", font=("Arial", 13, "bold"), bg="#E3F2FD").pack(fill="x", pady=10)
    par_mag = defaultdict(float); nb_mag = Counter(); somme_mag = defaultdict(float)
    for v in filtre:
        par_mag[v["Magasin"]] += v["Montant"]; nb_mag[v["Magasin"]] += 1; somme_mag[v["Magasin"]] += v["Montant"]
    dessiner_camembert(zone_resultat, "Répartition des ventes par magasin (secteurs)", dict(par_mag))
    moyen_mag = {m: somme_mag[m]/nb_mag[m] for m in par_mag}
    dessiner_barres(zone_resultat, "Montant moyen par transaction pour chaque magasin (barres)", moyen_mag, "#FF9800")
    lignes_mag = [(m, f"{par_mag[m]:,.0f} €", nb_mag[m], f"{moyen_mag[m]:,.0f} €") for m in sorted(par_mag)]
    afficher_tableau(zone_resultat, "Tableau : Ventes totales et nombre de transactions par magasin", lignes_mag, ["Magasin","Ventes totales","Nb Transactions","Montant moyen"])

    # 3. CATEGORIES
    tk.Label(zone_resultat, text="3. ANALYSE DES CATÉGORIES DE PRODUITS", font=("Arial", 13, "bold"), bg="#E3F2FD").pack(fill="x", pady=10)
    par_cat_qte = defaultdict(int); par_cat_montant = defaultdict(float)
    for v in filtre:
        par_cat_qte[v["Categorie"]] += v["Quantite"]; par_cat_montant[v["Categorie"]] += v["Montant"]
    dessiner_barres(zone_resultat, "Histogramme : Quantités vendues par catégorie", dict(par_cat_qte), "#9C27B0")
    tk.Label(zone_resultat, text="Graphique empilé : Montants des ventes par catégorie et magasin", font=("Arial", 11, "bold")).pack(pady=(10,2))
    txt = tk.Text(zone_resultat, height=8, width=95, font=("Courier", 10))
    txt.pack()
    for cat_nom in sorted(par_cat_montant):
        txt.insert(tk.END, f"\n{cat_nom} : {par_cat_montant[cat_nom]:,.0f} €\n")
        for mag_nom in sorted(set(v['Magasin'] for v in filtre)):
            s = sum(v["Montant"] for v in filtre if v["Categorie"]==cat_nom and v["Magasin"]==mag_nom)
            if s: txt.insert(tk.END, f"   - {mag_nom} : {s:,.0f} €\n")
    top5 = sorted(par_cat_montant.items(), key=lambda x: x[1], reverse=True)[:5]
    afficher_tableau(zone_resultat, "Tableau : Top 5 des catégories les plus vendues", [(i+1, c, f"{m:,.0f} €") for i,(c,m) in enumerate(top5)], ["Rang","Catégorie","Montant"])

    # 4. PAIEMENT
    tk.Label(zone_resultat, text="4. ANALYSE DES MODES DE PAIEMENT", font=("Arial", 13, "bold"), bg="#E3F2FD").pack(fill="x", pady=10)
    par_paie = Counter(v["Paiement"] for v in filtre)
    dessiner_camembert(zone_resultat, "Répartition des transactions par mode de paiement (secteurs)", dict(par_paie))
    plus_utilise = par_paie.most_common(1)[0][0] if par_paie else "-"
    tk.Label(zone_resultat, text=f"KPI : Mode de paiement le plus utilisé = {plus_utilise} ({par_paie[plus_utilise]} transactions)", font=("Arial", 11, "bold")).pack(pady=5)

    # 5. SATISFACTION
    tk.Label(zone_resultat, text="5. ANALYSE DE LA SATISFACTION CLIENT", font=("Arial", 13, "bold"), bg="#E3F2FD").pack(fill="x", pady=10)
    sat_mag = defaultdict(list); sat_cat = defaultdict(list)
    for v in filtre:
        sat_mag[v["Magasin"]].append(v["Satisfaction"]); sat_cat[v["Categorie"]].append(v["Satisfaction"])
    dessiner_barres(zone_resultat, "Moyenne de satisfaction par magasin (barres)", {k: sum(v)/len(v) for k,v in sat_mag.items()}, "#00BCD4")
    dessiner_barres(zone_resultat, "Moyenne de satisfaction par catégorie (barres)", {k: sum(v)/len(v) for k,v in sat_cat.items()}, "#8BC34A")
    dist = Counter(v["Satisfaction"] for v in filtre)
    lignes_dist = [(f"Score {s}", dist.get(s,0), f"{dist.get(s,0)/nb*100:.1f} %" if nb else "0%") for s in range(1,6)]
    afficher_tableau(zone_resultat, "Tableau : Distribution des scores de satisfaction (1 à 5)", lignes_dist, ["Score","Nombre","Pourcentage"])

tk.Button(filtre_frame, text="APPLIQUER LES FILTRES", command=calculer, bg="#4CAF50", fg="white", font=("Arial", 11, "bold")).grid(row=1, column=5, padx=10, pady=8)

calculer()
fenetre.mainloop()