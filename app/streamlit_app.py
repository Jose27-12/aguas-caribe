"""EDA interactivo - Uso de Aguas Superficiales, región Caribe.
Ejecutar:  streamlit run app/streamlit_app.py
Lee de PostgreSQL Neon si existe DATABASE_URL (.env); si no, usa el CSV local."""
import os, sys
from pathlib import Path
import numpy as np, pandas as pd, plotly.express as px, streamlit as st
from sklearn.cluster import KMeans
from sklearn.preprocessing import StandardScaler
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from limpieza import cargar_original, limpiar, reporte_calidad, BASE
from dotenv import load_dotenv

load_dotenv(BASE / ".env")
st.set_page_config(page_title="Aguas superficiales - Caribe", page_icon=":material/water_drop:", layout="wide")

# Estilo uniforme para todas las gráficas
px.defaults.template = "plotly_white"
px.defaults.color_discrete_sequence = ["#0b6e99", "#e07a1f", "#2a9d8f", "#8e5ea2", "#c0392b", "#6c8ea4", "#b8a000", "#3d5a80"]
ETQ = {
    "caudal_asignado": "Caudal asignado (L/s)", "caudal_concesionado": "Caudal concesionado (L/s)",
    "caudaldiseno_corr": "Caudal de diseño (L/s)", "areauso": "Área de uso",
    "log_caudal_asignado": "log(1 + caudal asignado)", "log_caudal_concesionado": "log(1 + caudal concesionado)",
    "tipouso": "Tipo de uso", "departamento": "Departamento", "nombrefuente": "Fuente",
    "cluster": "Grupo", "value": "Valor",
}


@st.cache_data(show_spinner="Cargando datos...", ttl=3600)
def cargar():
    url = os.environ.get("DATABASE_URL")
    if url:
        try:
            from sqlalchemy import create_engine
            eng = create_engine(url.replace("postgresql://", "postgresql+psycopg2://"))
            o = pd.read_sql("SELECT * FROM aguas.uso_agua_original", eng)
            for c in ["divipoladpto", "divipolamun", "divipoladpto_cap", "divipolamun_cap"]:
                o[c] = o[c].astype(str)
            return o, limpiar(o), "PostgreSQL Neon"
        except Exception as e:
            st.warning(f"No se pudo conectar a Neon ({type(e).__name__}); se usa el CSV local.")
    o = cargar_original()
    return o, limpiar(o), "CSV local"


def grafico(fig, alto=420):
    fig.update_layout(height=alto, margin=dict(l=10, r=10, t=50, b=10), legend_title_text="")
    st.plotly_chart(fig, width="stretch")


orig, d, fuente = cargar()

# ---------- Encabezado ----------
st.title("Uso de aguas superficiales en la región Caribe", icon=":material/water_drop:")
st.caption("Análisis exploratorio de datos · Minería de Datos · Fuente: datos.gov.co (dq2g-rw28)")
with st.container(horizontal=True):
    st.badge(f"Base de datos: {fuente}", icon=":material/database:", color="green" if fuente.startswith("Post") else "orange")
    st.badge(f"{len(d):,} registros (ninguno eliminado)", icon=":material/table_rows:", color="blue")
    st.badge("Caudales en L/s", icon=":material/water:", color="gray")

# ---------- Filtros ----------
with st.sidebar:
    st.header("Filtros", icon=":material/filter_alt:")
    st.caption("Los filtros afectan todas las pestañas.")
    deps = st.multiselect("Departamento (captación)", sorted(d.departamento.unique()), default=sorted(d.departamento.unique()))
    usos = st.multiselect("Tipo de uso", sorted(d.tipouso.unique()), default=sorted(d.tipouso.unique()))
f = d[d.departamento.isin(deps) & d.tipouso.isin(usos)]
if f.empty:
    st.warning("No hay registros con los filtros elegidos. Amplíe la selección en la barra lateral.", icon=":material/warning:")
    st.stop()
with st.sidebar:
    st.metric("Registros seleccionados", f"{len(f):,}", f"{100 * len(f) / len(d):.0f} % del total", border=True)

t1, t2, t3, t4, t5, t6, t7 = st.tabs([
    ":material/dashboard: Resumen", ":material/fact_check: Calidad de datos", ":material/bar_chart: Distribuciones",
    ":material/troubleshoot: Atípicos", ":material/hub: Correlaciones", ":material/map: Uso y territorio",
    ":material/scatter_plot: Agrupamiento"])

# ---------- 1. Resumen ----------
with t1:
    st.caption("Vista general de los registros seleccionados.")
    c = st.columns(4)
    c[0].metric("Registros", f"{len(f):,}", border=True)
    c[1].metric("Caudal asignado total (L/s)", f"{f.caudal_asignado.sum():,.0f}", border=True)
    c[2].metric("Mediana asignada (L/s)", f"{f.caudal_asignado.median():.3f}", border=True)
    c[3].metric("Fuentes distintas", f"{f.idfuente.nunique():,}", border=True)
    with st.container(border=True):
        st.subheader("Estadísticas descriptivas")
        st.caption("Resumen numérico de las variables principales (incluye asimetría y curtosis).")
        cols = ["caudaldiseno", "caudal_concesionado", "caudal_asignado", "areauso", "cantidad_animales", "cantidad_personas_permanentes"]
        ds = f[cols].describe().T
        ds["asimetría"] = f[cols].skew()
        ds["curtosis"] = f[cols].kurt()
        st.dataframe(ds.round(3), width="stretch")
    with st.expander("Ver los primeros 200 registros", icon=":material/table:"):
        st.dataframe(f.head(200), width="stretch", height=350)

# ---------- 2. Calidad ----------
with t2:
    st.caption("Revisión de valores faltantes, marcadores «Sin información» y ceros, sin eliminar registros.")
    with st.container(border=True):
        st.subheader("Reporte de calidad por columna")
        st.dataframe(reporte_calidad(orig, d), width="stretch", height=380)
    a, b = st.columns(2)
    with a.container(border=True, height="stretch"):
        st.subheader("Decisiones de limpieza")
        st.markdown("""
- `Sin codigo` / `Sin descripcion` pasan a nulo real (se conserva la bandera `_nula`).
- Los ceros en animales, personas, área y producción son **ceros estructurales**: no se imputan.
- `caudaldiseno` negativo (error de captura) se imputa con la mediana de su tipo de uso y se marca con bandera.
- Se crean banderas de inconsistencia (asignado > concesionado, asignado = 0).""")
    with b.container(border=True, height="stretch"):
        st.subheader("Banderas de inconsistencia")
        fl = f.filter(like="flag_").sum().rename("registros").to_frame()
        fl["%"] = (100 * fl.registros / len(f)).round(2)
        st.dataframe(fl, width="stretch")

# ---------- 3. Distribuciones ----------
with t3:
    st.caption("Los caudales son muy asimétricos; la escala logarítmica permite ver su forma real.")
    with st.container(horizontal=True):
        v = st.selectbox("Variable", ["caudal_asignado", "caudal_concesionado", "caudaldiseno_corr", "areauso"],
                         format_func=lambda k: ETQ[k])
        esc = st.segmented_control("Escala", ["Logarítmica", "Original"], default="Logarítmica")
    x = f[f[v] > 0]
    if x.empty:
        st.info("No hay valores mayores que cero para esta variable con los filtros actuales.")
    else:
        log = esc != "Original"
        col = np.log1p(x[v]) if log else x[v]
        with st.container(border=True):
            fig = px.histogram(col, nbins=50, marginal="box", labels=ETQ, title=f"Distribución de {ETQ[v]}" + (" (escala log)" if log else ""))
            fig.update_layout(showlegend=False)
            grafico(fig)
            st.caption(f"Asimetría original: {f[v].skew():.2f} · tras log(1+x): {np.log1p(x[v]).skew():.2f}")
    with st.container(border=True):
        g = f[f.caudal_asignado > 0]
        if not g.empty:
            fig = px.box(g, x="tipouso", y="log_caudal_asignado", color="tipouso", labels=ETQ,
                         title="Caudal asignado por tipo de uso")
            fig.update_layout(showlegend=False)
            grafico(fig, 450)

# ---------- 4. Atípicos ----------
with t4:
    st.caption("Criterio: rango intercuartílico (1,5) sobre log(1+caudal), solo valores mayores que cero.")
    a, b = st.columns(2)
    a.metric("Atípicos en caudal asignado", int(f.flag_atipico_caudal_asignado.sum()), border=True)
    b.metric("Atípicos en caudal concesionado", int(f.flag_atipico_caudal_concesionado.sum()), border=True)
    with st.container(border=True):
        g = f[f.caudal_asignado > 0].assign(atipico=lambda t: np.where(t.flag_atipico_caudal_asignado, "Atípico", "Normal"))
        if not g.empty:
            grafico(px.strip(g, x="departamento", y="log_caudal_asignado", color="atipico", labels=ETQ,
                             color_discrete_map={"Normal": "#6c8ea4", "Atípico": "#c0392b"},
                             title="Caudal asignado por departamento (atípicos en rojo)"), 450)
    with st.container(border=True):
        st.subheader("15 mayores caudales concesionados")
        st.dataframe(f.nlargest(15, "caudal_concesionado")[["autoridad", "departamento", "municipio", "nombrefuente", "tipouso",
                                                             "caudal_concesionado", "caudal_asignado"]], width="stretch")

# ---------- 5. Correlaciones ----------
with t5:
    st.caption("Correlación de Spearman: mide si dos variables crecen juntas (1), en sentido opuesto (-1) o no se relacionan (0).")
    num = ["caudaldiseno_corr", "caudal_concesionado", "caudal_asignado", "areauso", "cantidad_animales",
           "cantidad_personas_permanentes", "cantidad_personas_transitorias", "aprovechamiento"]
    with st.container(border=True):
        grafico(px.imshow(f[num].corr(method="spearman"), text_auto=".2f", color_continuous_scale="RdBu_r",
                          zmin=-1, zmax=1, title="Matriz de correlación de Spearman"), 520)
    s = f[(f.caudal_concesionado > 0) & (f.caudal_asignado > 0)]
    with st.container(border=True):
        if not s.empty:
            grafico(px.scatter(s, x="log_caudal_concesionado", y="log_caudal_asignado", color="tipouso", labels=ETQ,
                               hover_data=["departamento", "nombrefuente"], opacity=.6,
                               title="Caudal concesionado vs. asignado"), 450)

# ---------- 6. Uso y territorio ----------
with t6:
    st.caption("¿Dónde y para qué se usa el agua? Caudal asignado en L/s.")
    a, b = st.columns(2)
    with a.container(border=True):
        g = f.groupby("departamento").caudal_asignado.sum().reset_index()
        grafico(px.bar(g.sort_values("caudal_asignado"), x="caudal_asignado", y="departamento", orientation="h", labels=ETQ,
                       title="Por departamento"), 420)
    with b.container(border=True):
        g = f.groupby("tipouso").caudal_asignado.sum().reset_index()
        grafico(px.pie(g, names="tipouso", values="caudal_asignado", labels=ETQ, title="Participación por tipo de uso"), 420)
    with st.container(border=True):
        g = f[f.caudal_asignado > 0]
        if not g.empty:
            grafico(px.treemap(g, path=["departamento", "tipouso", "tipofuente"], values="caudal_asignado",
                               title="Departamento → uso → tipo de fuente"), 500)
    with st.container(border=True):
        top = f.groupby("nombrefuente").caudal_asignado.sum().nlargest(15).reset_index()
        grafico(px.bar(top.sort_values("caudal_asignado"), x="caudal_asignado", y="nombrefuente", orientation="h", labels=ETQ,
                       title="15 fuentes con mayor caudal asignado"), 520)

# ---------- 7. Agrupamiento ----------
with t7:
    st.caption("K-means sobre los tres caudales (en escala log y estandarizados) para encontrar grupos de comportamiento similar.")
    k = st.slider("Número de grupos (k)", 2, 7, 2)
    feat = ["log_caudal_concesionado", "log_caudal_asignado", "log_caudaldiseno_corr"]
    X = StandardScaler().fit_transform(f[feat])
    cl = f.assign(cluster="Grupo " + (KMeans(k, n_init=10, random_state=42).fit_predict(X) + 1).astype(str))
    cl = cl.sort_values("cluster")
    with st.container(border=True):
        grafico(px.scatter(cl, x="log_caudal_concesionado", y="log_caudal_asignado", color="cluster", labels=ETQ, opacity=.6,
                           title=f"Grupos encontrados (k = {k})"), 450)
    with st.container(border=True):
        st.subheader("Resumen por grupo")
        res = cl.groupby("cluster").agg(registros=("iduso", "count"), asignado_mediana=("caudal_asignado", "median"),
                                        asignado_total=("caudal_asignado", "sum"))
        st.dataframe(res.round(2), width="stretch")
