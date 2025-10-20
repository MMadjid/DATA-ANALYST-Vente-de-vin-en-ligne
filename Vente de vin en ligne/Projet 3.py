import pandas as pd
import numpy as np
import matplotlib
matplotlib.use("Agg")   # backend sans interface graphique
import matplotlib.pyplot as plt
import seaborn as sns

file_path1 = 'datasets/erp.xlsx'
file_path2 = 'datasets/liaison.xlsx'
file_path3 = 'datasets/web.xlsx'
data1 = pd.read_excel(file_path1)
data2 = pd.read_excel(file_path2)
data3 = pd.read_excel(file_path3)

print(data1.head(25))
print(data1.info())
print(data1.isnull().sum())

print(data2.head(25))
print(data2.info())
print(data2.isnull().sum())

print(data3.head(25))
print(data3.info())
print(data3.isnull().sum())

data4=pd.merge(data1, data2, on="product_id", how="left")
print(data4.head(25))

data3=data3.dropna(subset="sku")
print(data3.head(25))

data4=pd.merge(data4, data3, left_on="id_web", right_on="sku" , how="left")
print(data4.head(25))

#data4.to_excel("nettoyage.xlsx", index=False) ---) créer le fichier excel nettoyé

file_path5 = 'nettoyage.xlsx'
data5 = pd.read_excel(file_path5)

#data5 = data5.drop(columns=["col1", "col2"]) (pour supprimer des colonnes)

# --- Vérification et suppression des doublons ---

print("Doublons product_id (avant nettoyage) :", data5["product_id"].duplicated().sum())
print("Doublons sku (avant nettoyage) :", data5["sku"].duplicated().sum())

data5["_is_taxable_priority"] = (data5["tax_status"].astype(str).str.lower() == "taxable").astype(int)

data5 = data5.sort_values(by=["product_id", "_is_taxable_priority"], ascending=[True, False])

data5 = data5.drop_duplicates(subset=["product_id"], keep="first")

data5 = data5.sort_values(by=["sku", "_is_taxable_priority"], ascending=[True, False])
data5 = data5.drop_duplicates(subset=["sku"], keep="first")


data5.drop(columns=["_is_taxable_priority"], inplace=True, errors="ignore")

print("Doublons product_id (après nettoyage) :", data5["product_id"].duplicated().sum())
print("Doublons sku (après nettoyage) :", data5["sku"].duplicated().sum())
print("✅ Doublons supprimés (en gardant les lignes taxables en priorité).")


# --- Calcul du chiffre d'affaires ---
data5["CA"] = data5["price"] * data5["total_sales"]
ca_total = data5["CA"].sum()
print("Chiffre d'affaires total :", ca_total)

# --- Analyse des prix ---
print(data5["price"].describe())

# Détection de prix suspects
prix_incoh = data5[(data5["price"] <= 0) |
                   (data5["price"] > data5["price"].mean() + 3*data5["price"].std())]
print("Produits avec prix incohérents :\n", prix_incoh)

# --- Analyse descriptive ventes & CA ---
print(data5[["total_sales", "CA"]].describe())

top_ventes = data5.nlargest(10, "total_sales")[["post_title", "total_sales"]]
top_ca = data5.nlargest(10, "CA")[["post_title", "CA"]]

print("Top 10 ventes :\n", top_ventes)
print("Top 10 CA :\n", top_ca)

# --- Visualisations ---
import seaborn as sns

# Histogramme des ventes
plt.figure(figsize=(8,5))
sns.histplot(data5["total_sales"], bins=30, kde=True)
plt.title("Répartition des ventes")
plt.savefig("histogramme.png", dpi=150, bbox_inches="tight")
plt.close()

# graphique boxplot pour les prix
plt.figure(figsize=(8,5))
sns.boxplot(x=data5["price"])
plt.title("Distribution des prix")
plt.savefig("mon_graphique_boxplot.png", dpi=150, bbox_inches="tight")
plt.close()

# Top 10 CA barplot
plt.figure(figsize=(10,6))
sns.barplot(x="CA", y="post_title", data=top_ca)
plt.title("Top 10 CA par produit")
plt.savefig("top10.png", dpi=150, bbox_inches="tight")
plt.close()



# --- Synthèse rapide ---
print("✅ Synthèse du projet :")
print(f"- Chiffre d'affaires total : {ca_total}")
print(f"- Nombre de doublons product_id : {data5['product_id'].duplicated().sum()}")
print(f"- Nombre de prix incohérents détectés : {len(prix_incoh)}")
print("- Top produits CA et ventes listés ci-dessus")


data5.to_excel("data_powerbi.xlsx", index=False)

# fichier excel des prix incohérent pour Power BI

# anomalies
mu = data5["price"].mean()
sigma = data5["price"].std(ddof=0)
seuil_haut = mu + 3*sigma

prix_incoh = data5.loc[
    (data5["price"] <= 0) | (data5["price"] > seuil_haut)
].copy()

# Type d'anomalie
prix_incoh["anomaly_type"] = np.where(
    prix_incoh["price"] <= 0, "price <= 0", "price > mean + 3*std"
)

# Colonnes utiles
cols_pref = ["product_id", "post_title", "price", "total_sales", "CA"]
cols = [c for c in cols_pref if c in prix_incoh.columns] + ["anomaly_type"]
export_df = prix_incoh[cols].sort_values(["anomaly_type","price"], ascending=[True, True])

# KPI de synthèse
kpi = pd.DataFrame({
    "KPI": ["CA_total", "nb_produits", "nb_prix_incoherents", "prix_moyen", "ecart_type", "seuil_haut"],
    "valeur": [data5["CA"].sum(), data5["product_id"].nunique(), len(prix_incoh), mu, sigma, seuil_haut]
})

#Fichier Power BI
with pd.ExcelWriter("prix_incoherents_powerbi.xlsx", engine="xlsxwriter") as writer:
    export_df.to_excel(writer, sheet_name="prix_incoherents", index=False)
    kpi.to_excel(writer, sheet_name="kpi", index=False)

print("✅ 'prix_incoherents_powerbi.xlsx' créé (onglets: prix_incoherents, kpi).")
output_path = "nettoyage.xlsx"
data5.to_excel(output_path, index=False)
print(f"✅ Fichier Excel mis à jour enregistré sous : {output_path}")