# Uso de aguas superficiales – Región Caribe colombiana

Análisis exploratorio de datos (EDA) del conjunto **«Uso de Aguas Superficiales»** de datos.gov.co, filtrado a la región Caribe (7.747 registros, 38 columnas), con una aplicación interactiva en **Streamlit** y almacenamiento en **PostgreSQL (Neon)**.

- Fuente de datos: <https://www.datos.gov.co/Ambiente-y-Desarrollo-Sostenible/Uso-de-Aguas-Superficiales/dq2g-rw28>
- Filtro aplicado: departamento del predio **o** de la captación en {08 Atlántico, 13 Bolívar, 20 Cesar, 23 Córdoba, 44 La Guajira, 47 Magdalena, 70 Sucre, 88 San Andrés}.
- La limpieza **no elimina ningún registro**: solo agrega columnas derivadas y banderas de calidad.

## Contenido del repositorio

```
app/streamlit_app.py          Aplicación de Streamlit (EDA interactivo)
src/limpieza.py               Limpieza y transformación (usada por la app y los scripts)
src/cargar_neon.py            Carga los datos original y limpio a PostgreSQL Neon
src/verificar_neon.py         Verifica conteos, tablas, índices y vistas en Neon
src/analisis.py               Genera figuras y estadísticas del análisis
src/construir_articulo*.py    Generan el artículo en Word a partir de los resultados
.streamlit/config.toml        Tema visual de la aplicación
.env.example                  Plantilla de la cadena de conexión a Neon
requirements.txt              Dependencias de Python
```

## Requisitos

- **Python 3.10 o superior** (probado con 3.10.11).
- Conexión a internet para instalar dependencias y, si se usa, para conectarse a Neon.

### Dependencias (`requirements.txt`)

| Paquete | Uso |
|---|---|
| `streamlit` | Aplicación web interactiva |
| `pandas`, `numpy` | Manejo y transformación de datos |
| `plotly` | Gráficas interactivas de la app |
| `scikit-learn` | Agrupamiento K-Means y escalado |
| `scipy` | Pruebas estadísticas |
| `matplotlib`, `seaborn` | Figuras estáticas del análisis |
| `sqlalchemy`, `psycopg2-binary` | Conexión a PostgreSQL (Neon) |
| `python-dotenv` | Lectura de la cadena de conexión desde `.env` |
| `python-docx` | Generación del artículo en Word |

## Pasos para ejecutar la aplicación de Streamlit

### 1. Clonar el repositorio

```bash
git clone https://github.com/Jose27-12/aguas-caribe.git
cd aguas-caribe
```

### 2. Crear un entorno virtual e instalar dependencias

Windows (PowerShell):

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

Linux / macOS:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

### 3. Configurar la fuente de datos

La aplicación puede leer los datos de dos formas:

**Opción A – PostgreSQL Neon (recomendada)**

1. Copiar `.env.example` como `.env`.
2. Pegar en `DATABASE_URL` la cadena de conexión del proyecto de Neon:
   ```
   DATABASE_URL=postgresql://USUARIO:CLAVE@HOST/neondb?sslmode=require
   ```
3. El archivo `.env` contiene credenciales: **no se sube al repositorio** (está en `.gitignore`).

La app lee la tabla `aguas.uso_agua_original` y aplica la limpieza de `src/limpieza.py` en memoria.

**Opción B – Archivo CSV local**

Si no existe `DATABASE_URL` o la conexión falla, la app usa el CSV local. Descargue el conjunto desde datos.gov.co, aplique el filtro de departamentos indicado arriba y guárdelo como:

```
datos/uso_aguas_superficiales_caribe_original.csv
```

### 4. Ejecutar la aplicación

Desde la carpeta raíz del proyecto:

```bash
streamlit run app/streamlit_app.py
```

Se abre automáticamente en el navegador en <http://localhost:8501>. En la parte superior se indica si los datos vienen de **PostgreSQL Neon** o del **CSV local**.

### Secciones de la aplicación

En la barra lateral hay **filtros** que afectan todas las pestañas:

1. **Resumen** – indicadores clave y distribución del caudal.
2. **Calidad de datos** – faltantes, ceros, inconsistencias y banderas.
3. **Distribuciones** – histogramas y diagramas de caja (escala logarítmica).
4. **Atípicos** – detección por rango intercuartílico (IQR).
5. **Correlaciones** – matriz de correlación de Spearman.
6. **Uso y territorio** – caudal por departamento, tipo de uso y fuente.
7. **Agrupamiento** – segmentación K-Means de los usos.

## Otros scripts (opcionales)

Requieren el `.env` configurado (pasos 1 a 3):

```bash
python src/cargar_neon.py     # crea el esquema "aguas" en Neon y carga las tablas original y limpia
python src/verificar_neon.py  # comprueba la carga (7.747 registros en cada tabla)
python src/analisis.py        # regenera figuras y estadísticas del análisis
```

`cargar_neon.py` necesita el CSV original (opción B) y los scripts SQL del esquema en la carpeta `sql/`, que se entregan aparte como anexo del proyecto.

## Solución de problemas

- **`ModuleNotFoundError`**: active el entorno virtual y repita `pip install -r requirements.txt`.
- **`FileNotFoundError` del CSV**: configure Neon (opción A) o coloque el CSV en `datos/` (opción B).
- **«No se pudo conectar a Neon»**: revise la cadena de `DATABASE_URL` y que termine en `?sslmode=require`.
- **PowerShell no permite activar el entorno**: ejecute `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned`.
