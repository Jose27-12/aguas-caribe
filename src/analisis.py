"""Genera las figuras y las cifras del articulo (reproducible).
Salida: articulo/figuras/*.png y articulo/resultados.json"""
import json, sys
from pathlib import Path
import numpy as np, pandas as pd, matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt, seaborn as sns
from scipy import stats
from sklearn.cluster import KMeans
from sklearn.preprocessing import StandardScaler
from sklearn.metrics import silhouette_score
sys.path.insert(0, str(Path(__file__).parent))
from limpieza import cargar_original, limpiar, reporte_calidad, BASE

FIG = BASE / "articulo" / "figuras"; FIG.mkdir(parents=True, exist_ok=True)
sns.set_theme(style="whitegrid", palette="viridis")
o = cargar_original(); d = limpiar(o)
R = {"n": len(d)}


def guardar(nombre):
    plt.tight_layout(); plt.savefig(FIG / nombre, dpi=150); plt.close()


# Calidad
q = reporte_calidad(o, d); q.to_csv(BASE / "articulo" / "calidad_columnas.csv", index=False)
R["pct_sin_ciiu"] = round(100 * d.descripcionciuu_nula.mean(), 1)
R["pct_sin_desc"] = round(100 * d.descripcion_nula.mean(), 1)
R["flags"] = {k: int(v) for k, v in d.filter(like="flag_").sum().items()}
R["pct_asignado_cero"] = round(100 * d.flag_asignado_cero.mean(), 1)
R["pct_ceros"] = {c: round(100 * (d[c] == 0).mean(), 1) for c in
                  ["caudaldiseno", "cantidad_personas_permanentes", "cantidad_animales", "areauso", "eficiencia", "produccion"]}

# Fig faltantes
fig, ax = plt.subplots(figsize=(8, 5))
z = pd.Series({**{c + " (sin info)": 100 * d[c + "_nula"].mean() for c in ["codigociuu", "descripcionciuu", "descripcion"]},
               **{c + " (ceros)": 100 * (d[c] == 0).mean() for c in
                  ["produccion", "eficiencia", "aprovechamiento", "cantidad_personas_transitorias",
                   "cantidad_personas_permanentes", "cantidad_animales", "areauso", "caudal_asignado", "caudaldiseno"]}}).sort_values()
z.plot.barh(ax=ax, color=sns.color_palette("viridis", 1)[0]); ax.set_xlabel("% de registros")
ax.set_title("Valores faltantes y ceros por variable")
guardar("fig_faltantes.png")

# Descriptivas
cols = ["caudaldiseno", "caudal_concesionado", "caudal_asignado", "areauso", "cantidad_animales", "cantidad_personas_permanentes"]
desc = d[cols].describe(percentiles=[.25, .5, .75]).T
desc["asimetria"] = d[cols].skew(); desc["curtosis"] = d[cols].kurt()
desc.round(3).to_csv(BASE / "articulo" / "descriptivas.csv")
R["desc"] = desc.round(3).to_dict("index")

# Histogramas log
fig, ax = plt.subplots(1, 3, figsize=(12, 3.8))
for a, c in zip(ax, ["caudal_concesionado", "caudal_asignado", "caudaldiseno_corr"]):
    sns.histplot(d.loc[d[c] > 0, "log_" + c], bins=40, ax=a, kde=True); a.set_xlabel(f"log(1+{c}) [L/s]")
guardar("fig_histogramas.png")
R["skew_raw"] = float(d.caudal_asignado.skew()); R["skew_log"] = float(d.loc[d.caudal_asignado > 0, "log_caudal_asignado"].skew())

# Boxplots
fig, ax = plt.subplots(figsize=(8, 4.5))
sns.boxplot(data=d[d.caudal_asignado > 0], x="tipouso", y="log_caudal_asignado", ax=ax, hue="tipouso", legend=False)
ax.set_ylabel("log(1+caudal asignado) [L/s]"); ax.set_xlabel("Tipo de uso")
guardar("fig_boxplot_uso.png")
fig, ax = plt.subplots(figsize=(9, 4.5))
ordn = d.groupby("departamento").caudal_asignado.median().sort_values(ascending=False).index
sns.boxplot(data=d[d.caudal_asignado > 0], x="departamento", y="log_caudal_asignado", order=ordn, ax=ax, hue="departamento", legend=False)
ax.set_ylabel("log(1+caudal asignado) [L/s]"); plt.xticks(rotation=30)
guardar("fig_boxplot_dpto.png")

# Correlacion Spearman
num = ["caudaldiseno_corr", "caudal_concesionado", "caudal_asignado", "areauso", "cantidad_animales",
       "cantidad_personas_permanentes", "cantidad_personas_transitorias", "aprovechamiento", "eficiencia", "produccion"]
cor = d[num].corr(method="spearman")
fig, ax = plt.subplots(figsize=(8, 6.5))
sns.heatmap(cor, annot=True, fmt=".2f", cmap="coolwarm", center=0, ax=ax, annot_kws={"size": 7})
ax.set_title("Correlacion de Spearman"); guardar("fig_correlacion.png")
R["cor_conc_asig"] = round(cor.loc["caudal_concesionado", "caudal_asignado"], 3)
R["cor_area_asig"] = round(cor.loc["areauso", "caudal_asignado"], 3)
R["cor_diseno_asig"] = round(cor.loc["caudaldiseno_corr", "caudal_asignado"], 3)

# Dispersion
fig, ax = plt.subplots(figsize=(7, 5.5))
s = d[(d.caudal_concesionado > 0) & (d.caudal_asignado > 0)]
sns.scatterplot(data=s, x="log_caudal_concesionado", y="log_caudal_asignado", hue="tipouso", s=14, alpha=.6, ax=ax)
mx = max(s.log_caudal_concesionado.max(), s.log_caudal_asignado.max()); ax.plot([0, mx], [0, mx], "k--", lw=1)
guardar("fig_dispersion.png")

# Agregados
tot = d.caudal_asignado.sum(); R["total_asignado"] = round(tot, 1)
dep = d.groupby("departamento").agg(n=("iduso", "count"), asignado=("caudal_asignado", "sum"),
                                    concesionado=("caudal_concesionado", "sum"),
                                    mediana=("caudal_asignado", "median")).sort_values("asignado", ascending=False)
dep["pct_asig"] = (100 * dep.asignado / tot).round(1); R["dep"] = dep.round(2).to_dict("index")
uso = d.groupby("tipouso").agg(n=("iduso", "count"), asignado=("caudal_asignado", "sum"),
                               mediana=("caudal_asignado", "median")).sort_values("asignado", ascending=False)
uso["pct_asig"] = (100 * uso.asignado / tot).round(1); uso["pct_n"] = (100 * uso.n / len(d)).round(1)
R["uso"] = uso.round(3).to_dict("index")
aut = d.groupby("autoridad").agg(n=("iduso", "count"), asignado=("caudal_asignado", "sum")).sort_values("asignado", ascending=False)
aut["pct_asig"] = (100 * aut.asignado / tot).round(1); R["aut"] = aut.round(2).head(8).to_dict("index")
fu = d.groupby("tipofuente").agg(n=("iduso", "count"), asignado=("caudal_asignado", "sum")).sort_values("asignado", ascending=False)
fu["pct_asig"] = (100 * fu.asignado / tot).round(1); R["fuente"] = fu.round(2).head(6).to_dict("index")
top = d.groupby("nombrefuente").caudal_asignado.sum().sort_values(ascending=False).head(10)
R["top_fuentes"] = top.round(1).to_dict(); R["top10_pct"] = round(100 * top.sum() / tot, 1)
R["zona"] = d.groupby("zona").caudal_asignado.sum().sort_values(ascending=False).round(1).head(6).to_dict()
cross = d.pivot_table(index="departamento", columns="tipouso", values="caudal_asignado", aggfunc="sum", fill_value=0)

fig, ax = plt.subplots(figsize=(9, 4.8)); (cross.loc[dep.index] / 1000).plot.bar(stacked=True, ax=ax, colormap="viridis")
ax.set_ylabel("Caudal asignado (m3/s)"); ax.set_xlabel(""); plt.xticks(rotation=30); guardar("fig_dpto_uso.png")
fig, ax = plt.subplots(figsize=(6.5, 4)); uso.asignado.plot.bar(ax=ax, color=sns.color_palette("viridis", 5))
ax.set_ylabel("Caudal asignado (L/s)"); plt.xticks(rotation=0); guardar("fig_uso.png")
fig, ax = plt.subplots(figsize=(7, 4)); top.iloc[::-1].plot.barh(ax=ax); ax.set_xlabel("Caudal asignado (L/s)"); ax.set_ylabel("")
guardar("fig_top_fuentes.png")

# Pruebas
g = [x.log_caudal_asignado.values for _, x in d[d.caudal_asignado > 0].groupby("tipouso")]
R["kruskal_uso"] = [float(v) for v in stats.kruskal(*g)]
g = [x.log_caudal_asignado.values for _, x in d[d.caudal_asignado > 0].groupby("departamento") if len(x) > 20]
R["kruskal_dpto"] = [float(v) for v in stats.kruskal(*g)]
sp = stats.spearmanr(s.caudal_concesionado, s.caudal_asignado); R["spearman_conc_asig"] = [float(sp.statistic), float(sp.pvalue)]
R["asig_mayor_conc_pct"] = round(100 * d.flag_asignado_mayor_concesionado.mean(), 2)
R["ratio_mediana"] = float(d.ratio_asignado_concesionado.median())

# K-Means
feat = ["log_caudal_concesionado", "log_caudal_asignado", "log_caudaldiseno_corr"]
X = StandardScaler().fit_transform(d[feat]); sil = {}
for k in range(2, 8):
    sil[k] = silhouette_score(X, KMeans(k, n_init=10, random_state=42).fit_predict(X), sample_size=4000, random_state=42)
R["silhouette"] = {k: round(v, 3) for k, v in sil.items()}
k = max(sil, key=sil.get); R["k"] = int(k)
d["cluster"] = KMeans(k, n_init=10, random_state=42).fit_predict(X)
cl = d.groupby("cluster").agg(n=("iduso", "count"), asignado_med=("caudal_asignado", "median"),
                              conc_med=("caudal_concesionado", "median"), asignado_sum=("caudal_asignado", "sum"),
                              uso_mayor=("tipouso", lambda x: x.mode()[0]), dpto_mayor=("departamento", lambda x: x.mode()[0]))
R["clusters"] = cl.round(3).to_dict("index")
fig, ax = plt.subplots(figsize=(7, 5))
sns.scatterplot(data=d, x="log_caudal_concesionado", y="log_caudal_asignado", hue="cluster", palette="viridis", s=12, ax=ax)
guardar("fig_clusters.png")
fig, ax = plt.subplots(figsize=(6, 3.5)); pd.Series(sil).plot(marker="o", ax=ax); ax.set_xlabel("k"); ax.set_ylabel("Silueta")
guardar("fig_silueta.png")

d.to_csv(BASE / "datos" / "uso_aguas_superficiales_caribe_limpio.csv", index=False, encoding="utf-8-sig")
json.dump(R, open(BASE / "articulo" / "resultados.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=float)
print("OK", len(d))
