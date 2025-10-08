# # --- Étape 1 : DIAGNOSTIC DES DONNÉES (structure seulement) ---
# # Usage :
# # 1) Place ce script dans le même environnement que tes CSV
# # 2) Modifie la variable BASE si besoin
# # 3) Exécute : un fichier "rapport_profiling.xlsx" sera créé

# import os
# from pathlib import Path
# import pandas as pd
# import numpy as np

# BASE = "."  # <- mets ici le dossier des CSV si besoin (ex: "/mnt/data")

# FILES = [
#     "Pharma_Ventes_Hourly.csv",
#     "Pharma_Ventes_Daily.csv",
#     "Pharma_Ventes_Weekly.csv",
#     "Pharma_Ventes_Monthly.csv",
# ]

# def read_any(csv_path):
#     """Lecture robuste (détection auto du séparateur)."""
#     try:
#         return pd.read_csv(csv_path, sep=None, engine="python", low_memory=False)
#     except Exception:
#         return pd.read_csv(csv_path, sep=",", low_memory=False)

# def coerce_datetimes(df):
#     """Convertit en datetime les colonnes dont le nom évoque une date/heure."""
#     dt_candidates = [c for c in df.columns if any(k in c.lower() for k in
#                       ["date", "time", "heure", "timestamp", "datetime", "jour", "semaine", "mois", "annee", "année"])]
#     parsed = []
#     for c in dt_candidates:
#         try:
#             tmp = pd.to_datetime(df[c], errors="coerce", infer_datetime_format=True)
#             if tmp.notna().mean() >= 0.7:
#                 df[c] = tmp
#                 parsed.append(c)
#         except Exception:
#             pass
#     return parsed

# def profile_file(path_str):
#     path = Path(path_str)
#     df = read_any(path)
#     head5 = df.head(5).copy()

#     # cast datetime columns when possible
#     parsed_dt = coerce_datetimes(df)

#     # basic column summary
#     colsum = pd.DataFrame({
#         "column": df.columns,
#         "dtype_inferred": [str(df[c].dtype) for c in df.columns],
#         "non_null": [int(df[c].notna().sum()) for c in df.columns],
#         "nulls": [int(df[c].isna().sum()) for c in df.columns],
#     })
#     colsum["null_%"] = (colsum["nulls"] / len(df) * 100).round(2)

#     # date ranges
#     ranges = []
#     for c in df.columns:
#         if np.issubdtype(df[c].dtype, np.datetime64):
#             if df[c].notna().any():
#                 ranges.append({
#                     "date_column": c,
#                     "min_date": df[c].min(),
#                     "max_date": df[c].max(),
#                 })
#     drange = pd.DataFrame(ranges) if ranges else pd.DataFrame(columns=["date_column","min_date","max_date"])

#     # quick checks: negative quantities, weird categories
#     # heuristiques : colonnes candidates
#     qty_cols = [c for c in df.columns if any(k in c.lower() for k in ["qty", "quant", "volume", "units", "nb"])]
#     cat_cols = [c for c in df.columns if any(k in c.lower() for k in ["cat", "classe", "code", "atc"])]
#     neg_counts = {}
#     for c in qty_cols:
#         try:
#             vals = pd.to_numeric(df[c], errors="coerce")
#             neg_counts[c] = int((vals < 0).sum())
#         except Exception:
#             neg_counts[c] = None
#     neg_tbl = pd.DataFrame([
#         {"quantity_column": k, "negatives": v} for k, v in neg_counts.items()
#     ]) if qty_cols else pd.DataFrame(columns=["quantity_column","negatives"])

#     meta = pd.DataFrame([{
#         "filename": path.name,
#         "rows": len(df),
#         "columns": df.shape[1],
#         "detected_datetime_cols": ", ".join(parsed_dt) if parsed_dt else "(none)"
#     }])

#     return {
#         "df": df, "head5": head5, "colsum": colsum, "drange": drange, "neg_tbl": neg_tbl, "meta": meta
#     }

# all_reports = {}
# meta_all = []
# for f in FILES:
#     p = Path(BASE) / f
#     if not p.exists():
#         print(f"[WARN] Introuvable: {p}")
#         continue
#     rep = profile_file(p)
#     all_reports[f] = rep
#     meta_all.append(rep["meta"])

# # --- Impression console courte ---
# if meta_all:
#     meta_all_df = pd.concat(meta_all, ignore_index=True)
#     print("\n=== APERÇU FICHIERS ===")
#     print(meta_all_df.to_string(index=False))

#     # Exemple : montrer 3 premières lignes des plages de dates
#     for fname, rep in all_reports.items():
#         if not rep["drange"].empty:
#             print(f"\n--- Plages temporelles détectées — {fname} ---")
#             print(rep["drange"].to_string(index=False))

# # --- Export Excel récap ---
# out_xlsx = "rapport_profiling.xlsx"
# with pd.ExcelWriter(out_xlsx, engine="xlsxwriter") as xw:
#     meta_all_df.to_excel(xw, sheet_name="00_META", index=False)
#     for fname, rep in all_reports.items():
#         base = Path(fname).stem[:28]
#         rep["head5"].to_excel(xw, sheet_name=f"{base}_HEAD", index=False)
#         rep["colsum"].to_excel(xw, sheet_name=f"{base}_COLS", index=False)
#         rep["drange"].to_excel(xw, sheet_name=f"{base}_DATES", index=False)
#         rep["neg_tbl"].to_excel(xw, sheet_name=f"{base}_CHECKS", index=False)

# print(f"\n Rapport créé : {out_xlsx}\n"
#       "Onglets : 00_META (taille & colonnes date) + *_HEAD + *_COLS + *_DATES + *_CHECKS")


# --- Étape 2 : ANALYSE DESCRIPTIVE - HOURLY ---
import pandas as pd
import matplotlib.pyplot as plt

# === 1. Charger le fichier ===
df = pd.read_csv("Pharma_Ventes_Hourly.csv")

# === 2. Conversion de la colonne temporelle ===
df["datum"] = pd.to_datetime(df["datum"], errors="coerce", infer_datetime_format=True)
print("Période couverte :", df["datum"].min(), "→", df["datum"].max())
print("Nombre total d’enregistrements :", len(df))

# === 3. Vérification rapide des valeurs manquantes ===
print("\nValeurs manquantes par colonne :")
print(df.isna().sum())

# === 4. Statistiques descriptives globales (par catégorie de médicament) ===
cat_cols = ["M01AB", "M01AE", "N02BA", "N02BE", "N05B", "N05C", "R03", "R06"]
stats = df[cat_cols].describe().T
print("\n Statistiques descriptives (quantités vendues) :")
print(stats[["mean", "50%", "std", "min", "max"]])

# === 5. Visualisation : Ventes moyennes par heure ===
hourly_means = df.groupby("Hour")[cat_cols].mean()

plt.figure(figsize=(10,6))
for c in cat_cols:
    plt.plot(hourly_means.index, hourly_means[c], marker="o", label=c)
plt.title("Ventes moyennes par heure (par catégorie)")
plt.xlabel("Heure de la journée")
plt.ylabel("Quantité moyenne vendue")
plt.legend()
plt.grid(True)
plt.tight_layout()
plt.show()
