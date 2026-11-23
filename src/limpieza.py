"""Limpieza y transformacion. NO elimina ningun registro: solo agrega columnas
derivadas y banderas (flags) para que cada decision quede documentada."""
from pathlib import Path
import numpy as np
import pandas as pd

BASE = Path(__file__).resolve().parents[1]
CSV_ORIGINAL = BASE / "datos" / "uso_aguas_superficiales_caribe_original.csv"
CSV_LIMPIO = BASE / "datos" / "uso_aguas_superficiales_caribe_limpio.csv"

SIN_INFO = {"sin codigo", "sin descripcion", "sin descripción", ""}
NUM_COLS = ["caudaldiseno", "caudal_concesionado", "caudal_asignado",
            "cantidad_personas_permanentes", "cantidad_personas_transitorias",
            "aprovechamiento", "cantidad_animales", "produccion", "eficiencia", "areauso"]


def cargar_original(path=CSV_ORIGINAL) -> pd.DataFrame:
    return pd.read_csv(path, dtype={"divipoladpto": str, "divipolamun": str,
                                    "divipoladpto_cap": str, "divipolamun_cap": str})


def iqr_limites(s: pd.Series, k=1.5):
    q1, q3 = s.quantile([.25, .75])
    return q1 - k * (q3 - q1), q3 + k * (q3 - q1)


def limpiar(df: pd.DataFrame) -> pd.DataFrame:
    d = df.copy()
    n0 = len(d)
    # 1. Texto: espacios/saltos de linea y marcadores "Sin ..." -> nulo real (se conserva la fila)
    for c in d.select_dtypes("object").columns:
        d[c] = d[c].astype("string").str.replace(r"\s+", " ", regex=True).str.strip()
    for c in ["codigociuu", "descripcionciuu", "descripcion"]:
        d[c + "_nula"] = d[c].str.lower().isin(SIN_INFO)
        d.loc[d[c + "_nula"], c] = pd.NA
    # 2. Departamento de la captacion como eje geografico (donde se extrae el agua)
    d["departamento"] = d["nomdepartamento_cap"].str.title()
    d["municipio"] = d["nommunicipio_cap"].str.title()
    d["tipofuente"] = d["tipofuente"].str.title()
    d["predio_distinto_captacion"] = d["divipoladpto"] != d["divipoladpto_cap"]
    # 3. Banderas de calidad (sin borrar)
    d["flag_caudaldiseno_negativo"] = d["caudaldiseno"] < 0
    d["flag_asignado_cero"] = d["caudal_asignado"] == 0
    d["flag_asignado_mayor_concesionado"] = d["caudal_asignado"] > d["caudal_concesionado"]
    d["flag_eficiencia_fuera_rango"] = ~d["eficiencia"].between(0, 100)
    # 4. Atipicos por IQR sobre escala log1p (distribuciones muy asimetricas)
    for c in ["caudal_concesionado", "caudal_asignado"]:
        lo, hi = iqr_limites(np.log1p(d.loc[d[c] > 0, c]))
        l = np.log1p(d[c])
        d[f"flag_atipico_{c}"] = (d[c] > 0) & ((l < lo) | (l > hi))
    # 5. Imputacion: caudaldiseno negativo (error de captura) -> mediana de su tipo de uso; se marca
    med = d.loc[d["caudaldiseno"] >= 0].groupby("tipouso")["caudaldiseno"].median()
    d["caudaldiseno_corr"] = d["caudaldiseno"]
    m = d["flag_caudaldiseno_negativo"]
    d.loc[m, "caudaldiseno_corr"] = d.loc[m, "tipouso"].map(med)
    # 6. Transformaciones
    for c in ["caudal_concesionado", "caudal_asignado", "caudaldiseno_corr"]:
        d["log_" + c] = np.log1p(d[c])
    d["ratio_asignado_concesionado"] = np.where(d["caudal_concesionado"] > 0,
                                                d["caudal_asignado"] / d["caudal_concesionado"], np.nan)
    d["fechaproceso"] = pd.to_datetime(d["fechaproceso"])
    assert len(d) == n0, "La limpieza no debe eliminar registros"
    return d


def reporte_calidad(df_original: pd.DataFrame, df_limpio: pd.DataFrame) -> pd.DataFrame:
    filas = []
    for c in df_original.columns:
        s = df_original[c]
        marcador = s.astype(str).str.strip().str.lower().isin(SIN_INFO).sum() if s.dtype == object else 0
        ceros = int((s == 0).sum()) if pd.api.types.is_numeric_dtype(s) else 0
        filas.append({"columna": c, "tipo": str(s.dtype), "nulos": int(s.isna().sum()),
                      "marcador_sin_info": int(marcador), "ceros": ceros,
                      "pct_ceros": round(100 * ceros / len(s), 1), "unicos": int(s.nunique())})
    return pd.DataFrame(filas)


if __name__ == "__main__":
    o = cargar_original()
    l = limpiar(o)
    l.to_csv(CSV_LIMPIO, index=False, encoding="utf-8-sig")
    print(len(o), "->", len(l), "registros (ninguno eliminado)")
    print(l.filter(like="flag_").sum())
