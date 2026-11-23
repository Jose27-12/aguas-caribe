"""Carga el CSV original y el limpio a PostgreSQL (Neon).
Uso:  python src/cargar_neon.py     (requiere DATABASE_URL en .env o variable de entorno)"""
import os, sys
from pathlib import Path
import pandas as pd
from dotenv import load_dotenv
from sqlalchemy import create_engine, text
sys.path.insert(0, str(Path(__file__).parent))
from limpieza import cargar_original, limpiar, BASE

load_dotenv(BASE / ".env")
url = os.environ.get("DATABASE_URL")
if not url:
    sys.exit("Falta DATABASE_URL (copie .env.example a .env)")
engine = create_engine(url.replace("postgresql://", "postgresql+psycopg2://"))

def ejecutar_sql(ruta):
    with engine.begin() as cx:
        cx.exec_driver_sql((BASE / "sql" / ruta).read_text(encoding="utf-8"))

with engine.begin() as cx:
    cx.execute(text("DROP TABLE IF EXISTS aguas.uso_agua_original CASCADE"))
ejecutar_sql("01_esquema_neon.sql")
orig = cargar_original()
orig["fechaproceso"] = pd.to_datetime(orig["fechaproceso"])
with engine.begin() as cx:
    cx.execute(text("TRUNCATE aguas.uso_agua_original"))
orig.to_sql("uso_agua_original", engine, schema="aguas", if_exists="append",
            index=False, chunksize=1000, method="multi")

limpio = limpiar(cargar_original())
with engine.begin() as cx:
    cx.execute(text("DROP VIEW IF EXISTS aguas.v_resumen_dpto_uso, aguas.v_calidad"))
limpio.to_sql("uso_agua_limpio", engine, schema="aguas", if_exists="replace",
              index=False, chunksize=1000, method="multi")
ejecutar_sql("02_indices_y_vistas.sql")

with engine.connect() as cx:
    for t in ("uso_agua_original", "uso_agua_limpio"):
        print(t, cx.execute(text(f"SELECT COUNT(*) FROM aguas.{t}")).scalar())
