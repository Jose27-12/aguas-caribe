"""Verifica la carga en Neon (conteos, totales, tablas, indices y vistas)."""
import os
from pathlib import Path
from dotenv import load_dotenv
from sqlalchemy import create_engine, text

load_dotenv(Path(__file__).resolve().parents[1] / ".env")
e = create_engine(os.environ["DATABASE_URL"].replace("postgresql://", "postgresql+psycopg2://"))
with e.connect() as c:
    print(c.execute(text("select count(*), round(sum(caudal_asignado)::numeric,1) from aguas.uso_agua_original")).one())
    for r in c.execute(text("select nomdepartamento_cap, count(*), round(sum(caudal_asignado)::numeric,1) "
                            "from aguas.uso_agua_original group by 1 order by 3 desc")):
        print(tuple(r))
    print(c.execute(text("select * from aguas.v_calidad")).one())
    print(c.execute(text("select table_name, table_type from information_schema.tables where table_schema='aguas'")).all())
    print([r[0] for r in c.execute(text("select indexname from pg_indexes where schemaname='aguas'"))])
