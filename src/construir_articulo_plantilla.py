"""Construye el articulo final sobre la PLANTILLA institucional (PLANTILLA.docx) con citas IEEE.

Uso:  python src/construir_articulo_plantilla.py <ruta_plantilla.docx> <salida.docx>
Las figuras 7-16 salen de articulo/figuras/; las capturas, de evidencias/.
Las citas se escriben como [@clave] y se numeran por orden de aparicion (IEEE).
"""
import copy, re, sys
from pathlib import Path
import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.shared import Cm, Pt, RGBColor

BASE = Path(__file__).resolve().parents[1]
FIG, EV = BASE / "articulo" / "figuras", BASE / "evidencias"
PLANTILLA = Path(sys.argv[1]) if len(sys.argv) > 1 else Path.home() / "Downloads" / "PLANTILLA.docx"
SALIDA = Path(sys.argv[2]) if len(sys.argv) > 2 else BASE / "articulo" / "Articulo_Cientifico_final.docx"

# ------------------------------------------------------------------ referencias IEEE
REFS = {
 "bieber": 'C. Bieber, “Analysis of water use in British Columbia,” Water Science Series WSS2024-03, Province of British Columbia, Victoria, BC, Canadá, 2024. [En línea]. Disponible: https://a100.gov.bc.ca/pub/acat/documents/r63085/WSS2024-03_Analysis_of_Water_Use_38050-30-2022-2_1722964882403_E1F61E9E13.pdf',
 "botero": 'V. Botero-Blandón, Y. Santa-Cardona y K. Sierra-Galvis, “El Cerrejón, cuatro décadas de extractivismo y subdesarrollo para la Guajira,” Pluriverso, vol. 17, no. 17, pp. 65–91, oct. 2024, doi: 10.24142/pluriverso.n17a4.',
 "fao": 'Food and Agriculture Organization of the United Nations, “ScaleWat: Scaling up capacities for responsible governance of water tenure – Colombia,” FAO, 2024. [En línea]. Disponible: https://www.fao.org/in-action/scalewat/country-activities/colombia/3/en',
 "hanley": 'J. Hanley y M. Konar, “Irrigation water withdrawals for fruits, vegetables, and tree nuts in the continental United States from 2008 to 2020,” Water Resour. Res., vol. 62, no. 11, e2025WR041962, nov. 2026, doi: 10.1029/2025WR041962.',
 "ideam": 'Instituto de Hidrología, Meteorología y Estudios Ambientales (IDEAM), “Estudio Nacional del Agua 2022: Resumen ejecutivo,” IDEAM, Bogotá, Colombia, 2023. [En línea]. Disponible: https://ideam.gov.co/sites/default/files/prensa/publicaciones/resumen_ejecutivo_estudio_nacional_del_agua_2022.pdf',
 "mehallel": 'A. Mehallel y V. Feliu-Batlle, “Reducing the impacts of withdrawals on the water distribution in main irrigation canals based on a modified Smith predictor control scheme,” Water, vol. 17, no. 3, p. 373, ene. 2025, doi: 10.3390/w17030373.',
 "ms": 'Microsoft, “Power BI documentation,” Microsoft Learn, 2025. Accedido: 20 de nov. de 2026. [En línea]. Disponible: https://learn.microsoft.com/power-bi/',
 "datos": 'Ministerio de Ambiente y Desarrollo Sostenible, “Uso de aguas superficiales,” conjunto de datos dq2g-rw28, Datos Abiertos Colombia, 2026. Accedido: 20 de nov. de 2026. [En línea]. Disponible: https://www.datos.gov.co/Ambiente-y-Desarrollo-Sostenible/Uso-de-Aguas-Superficiales/dq2g-rw28',
 "neon": 'Neon, “Neon documentation: Serverless Postgres,” 2025. Accedido: 20 de nov. de 2026. [En línea]. Disponible: https://neon.com/docs',
 "nc": 'North Carolina Department of Agriculture and Consumer Services, “2024 water use survey report,” Raleigh, NC, EE. UU., 2024. [En línea]. Disponible: https://www.ncagr.gov/divisions/agricultural-statistics/2024-water-use-survey-report/open',
 "qian": 'X. Qian, H. Qi, S. Shang, H. Wan y R. Wang, “Estimating distributed autumn irrigation water use in a large irrigation district by combining machine learning with water balance models,” Comput. Electron. Agric., vol. 224, p. 109110, sep. 2024, doi: 10.1016/j.compag.2024.109110.',
 "short": 'J. Shortridge, “Prediction of multi-sectoral longitudinal water withdrawals using hierarchical machine learning models,” J. Hydroinformatics, vol. 25, no. 6, pp. 2389–2405, nov. 2023, doi: 10.2166/hydro.2023.110.',
 "statcan": 'Statistics Canada, “Agricultural water survey, 2024,” The Daily, 3 de oct. de 2025. [En línea]. Disponible: https://www150.statcan.gc.ca/daily-quotidien/251003/dq251003b-eng.htm',
 "streamlit": 'Streamlit, “Streamlit documentation,” 2025. Accedido: 20 de nov. de 2026. [En línea]. Disponible: https://docs.streamlit.io',
 "usgs": 'U.S. Geological Survey, “Total applied surface water and groundwater irrigation data for four areas to support analysis,” conjunto de datos, 2025. [En línea]. Disponible: https://www.usgs.gov/data/total-applied-surface-water-and-groundwater-irrigation-data-four-areas-support-analysis',
 "vargas": 'I. Vargas-Chaves, “Reconceptualizing water governance through traditional knowledge: Insights from Wayuu cosmovision in La Guajira, Colombia,” Front. Water, vol. 7, art. 1634360, oct. 2025, doi: 10.3389/frwa.2025.1634360.',
}

# ------------------------------------------------------------------ especificacion del documento
# ("h", titulo) ("sh", subtitulo) ("p", texto) ("li", texto) ("fig", clave, [imagenes], ancho_cm, titulo)
# ("pend", clave, descripcion, titulo)  ("tbl", clave, titulo, encabezados, filas, anchos_cm, fuente)
S = []
add = S.append

add(("h", "INTRODUCCIÓN"))
add(("p", "La gestión del agua superficial es uno de los desafíos centrales de la planeación territorial en Colombia. Aunque el país suele describirse como rico en recursos hídricos, la disponibilidad y la demanda no coinciden en el espacio ni en el tiempo. El Estudio Nacional del Agua 2022 estimó, para el año base 2020, una demanda hídrica nacional de 32.331,9 millones de metros cúbicos, de los cuales 13.984,1 millones correspondieron al sector agrícola, e identificó 207 municipios con susceptibilidad al desabastecimiento en temporada seca y 835 en temporada de lluvias [@ideam]. La presión sobre el recurso es, por tanto, una condición estructural y no solo coyuntural."))
add(("p", "El Estado colombiano publica, a través del portal de datos abiertos, el conjunto «Uso de Aguas Superficiales», que consolida las concesiones y usos reportados por las autoridades ambientales [@datos]. Esta información administrativa es valiosa, pero su explotación analítica enfrenta obstáculos conocidos: distribuciones con colas muy pesadas, abundancia de ceros estructurales, campos descriptivos vacíos y posibles errores de captura. El presente artículo aborda esos retos sobre los registros de la región Caribe mediante un ciclo completo de análisis de datos."))
add(("p", "El lector encontrará, en primer lugar, el planteamiento del problema, los objetivos, la justificación, los antecedentes y el marco teórico. A continuación se describe la metodología, que sigue el flujo real del proyecto: descarga del archivo CSV, análisis exploratorio completo con Python y Streamlit, almacenamiento en PostgreSQL (Neon) de los datos originales y de los datos con la limpieza ejecutada, y construcción de un tablero en Power BI conectado directamente a la base de datos. Después se presenta el análisis de resultados, con las evidencias gráficas de cada herramienta, y se cierra con las conclusiones, las recomendaciones y las contribuciones del trabajo."))

add(("h", "PLANTEAMIENTO DEL PROBLEMA"))
add(("p", "A escala internacional, los registros administrativos de licencias y extracciones de agua se han convertido en un insumo para la planeación del recurso. En Columbia Británica, el análisis de las licencias de agua concluyó que la mayoría de las licencias agrícolas son pequeñas, pero las mayores, destinadas a riego, manejan volúmenes que superan en órdenes de magnitud a las restantes [@bieber]. Para Estados Unidos se han estimado las extracciones de agua para riego de frutas, hortalizas y frutos secos entre 2008 y 2020 [@hanley], y las entidades estadísticas y geológicas mantienen encuestas y conjuntos de datos sobre riego y extracciones [@nc], [@statcan], [@usgs]. Todos estos esfuerzos dependen de la calidad y la homogeneidad del registro de origen."))
add(("p", "En Colombia, el Estudio Nacional del Agua señala que la demanda se concentra en zonas con menor disponibilidad relativa y que el sector agrícola es el mayor usuario del recurso [@ideam]. Según la FAO, cerca de 12 millones de personas, el 25 % de la población, carecen de acceso adecuado a agua potable [@fao]. En ese escenario, conocer quién usa el agua, para qué y en qué cantidad es una necesidad de política pública, y los registros de concesiones son la fuente primaria para responder esa pregunta."))
add(("p", "En el ámbito local, la región Caribe reúne territorios con ecosistemas muy contrastantes: el semidesierto de La Guajira, las llanuras aluviales del Bajo Magdalena, el valle del Cesar y la cuenca del Sinú. La literatura reciente sostiene que la escasez en La Guajira no obedece únicamente a la aridez del clima, sino también a decisiones institucionales y al modelo extractivo que condiciona el acceso al agua [@vargas], [@botero]. A ello se suma que la gestión está repartida entre varias corporaciones autónomas regionales, con prácticas de registro heterogéneas. En consecuencia, surge la siguiente pregunta de investigación: ¿cómo se distribuye y se concentra el caudal autorizado de aguas superficiales en la región Caribe colombiana por territorio, uso, autoridad y fuente, y qué calidad tienen los registros que permiten conocerlo?"))

add(("h", "OBJETIVOS"))
add(("p", "Objetivo general. Identificar patrones, tendencias y hallazgos relevantes sobre el uso de aguas superficiales en la región Caribe colombiana mediante técnicas de almacenamiento, exploración, análisis y visualización de datos, con el fin de aportar evidencia a la toma de decisiones."))
add(("p", "Objetivos específicos:"))
for t in ["Realizar el análisis exploratorio completo del conjunto de datos con Python y Streamlit, caracterizando su calidad y documentando cada decisión de limpieza sin eliminar registros.",
          "Describir las distribuciones, los valores atípicos y las correlaciones de las variables de caudal.",
          "Almacenar en una base de datos PostgreSQL en Neon los datos originales y los datos con la limpieza ejecutada, con un esquema documentado.",
          "Determinar la concentración del caudal por territorio, tipo de uso, autoridad ambiental y fuente hídrica, y segmentar los usos mediante agrupamiento no supervisado.",
          "Construir un tablero interactivo en Power BI conectado directamente a la base de datos y formular recomendaciones basadas en los resultados."]:
    add(("li", t))

add(("h", "JUSTIFICACIÓN"))
add(("p", "Enfoque social e institucional. Las autoridades ambientales cuentan con recursos limitados de seguimiento y control frente a miles de usuarios. Dado que la demanda de agua se concentra en determinados sectores y territorios [@ideam] y que una parte importante de la población carece de acceso adecuado al recurso [@fao], identificar dónde se concentra el volumen autorizado permite priorizar visitas, mediciones y revisiones de concesiones con evidencia, y no con intuiciones."))
add(("p", "Enfoque técnico y de calidad del dato. Los datos abiertos solo son útiles si se conoce su calidad. Cuantificar los valores faltantes, los marcadores de «sin información», los ceros estructurales y las inconsistencias lógicas convierte la calidad del registro en un indicador de gestión por derecho propio y orienta mejoras en la captura de información. Los antecedentes sobre modelos de extracción de agua muestran, además, que la calidad del registro condiciona la capacidad de los algoritmos para generalizar [@short], [@qian]."))
add(("p", "Enfoque metodológico y académico. El trabajo demuestra un flujo completo y reproducible, desde el archivo CSV hasta el tablero, con herramientas de uso extendido: PostgreSQL en la plataforma Neon [@neon], Streamlit [@streamlit] y Power BI [@ms]. La conservación de una copia íntegra del archivo original, la no eliminación de registros y el uso de banderas en lugar de borrados garantizan la trazabilidad de cada resultado."))
add(("p", "Enfoque territorial. El contraste entre territorios con muchísimos usos de pequeña escala, como La Guajira, y territorios donde pocos usuarios determinan el volumen, como el Magdalena, exige lecturas diferenciadas que respeten el contexto social del acceso al agua [@vargas]. Un análisis cuantitativo por territorio es el punto de partida para esas lecturas."))

add(("h", "ANTECEDENTES"))
add(("p", "Antecedente internacional. Shortridge empleó modelos jerárquicos de aprendizaje automático para predecir extracciones de agua multisectoriales a lo largo del tiempo [@short]; Qian et al. combinaron aprendizaje automático con modelos de balance hídrico para estimar el uso de agua de riego distribuido en un gran distrito [@qian]; y Bieber analizó los registros de licencias de agua de Columbia Británica, encontrando una fuerte concentración del volumen en pocas licencias de riego [@bieber]. Estos trabajos aportan al presente proyecto la justificación de aplicar técnicas de minería de datos a registros de uso del agua y el patrón de concentración que se contrasta con la región Caribe."))
add(("p", "Antecedente nacional. El Estudio Nacional del Agua 2022 del IDEAM cuantifica la demanda hídrica del país, la ubica por sector y por subzona hidrográfica y señala los municipios susceptibles al desabastecimiento [@ideam]. Por su parte, la FAO documenta, en el marco del proyecto ScaleWat, la situación del acceso al agua y la gobernanza de la tenencia del recurso en Colombia [@fao]. Estos documentos aportan las cifras de referencia nacionales con las que se compara la estructura de uso encontrada y el marco institucional en que se inscriben los registros analizados."))
add(("p", "Antecedente local. Vargas-Chaves analiza la gobernanza del agua en La Guajira desde la cosmovisión wayuu [@vargas], y Botero-Blandón et al. examinan cuatro décadas de extractivismo y sus efectos en el departamento [@botero]. Ambos trabajos sustentan que el acceso al agua en el Caribe seco es un asunto institucional y social, y no solo climático, y aportan el marco interpretativo para leer los resultados de La Guajira sin reducirlos a cifras de caudal."))

add(("h", "MARCO TEÓRICO"))
add(("sh", "Concesiones y caudales en la gestión del agua"))
add(("p", "Una concesión de aguas es el acto administrativo mediante el cual una autoridad ambiental autoriza a una persona o entidad el aprovechamiento de una fuente hídrica bajo condiciones específicas, entre ellas el caudal máximo y la finalidad del uso. En el conjunto de datos conviven tres medidas de caudal. El caudal de diseño corresponde a la capacidad prevista de la infraestructura de captación; el caudal concesionado es el volumen autorizado por el acto administrativo; y el caudal asignado es el volumen asignado a cada uso individual dentro de una captación que puede atender varios usos. Por esta razón, el caudal asignado es la variable más adecuada para comparar usos entre sí y para agregar resultados por territorio, mientras que el concesionado describe la autorización global de la que forma parte el uso. Los caudales se interpretan en litros por segundo (L/s). Este apartado sustenta el objetivo específico 4."))
add(("sh", "Análisis exploratorio y minería de datos"))
add(("p", "El análisis exploratorio de datos (EDA) comprende técnicas descriptivas y gráficas orientadas a comprender la estructura de un conjunto de datos antes de modelarlo: revisión de valores faltantes, estudio de distribuciones, detección de valores atípicos y exploración de relaciones entre variables. Cuando las variables son estrictamente positivas y presentan una cola derecha pesada, como los caudales, la transformación logarítmica es una práctica habitual para estabilizar la varianza. Ante distribuciones asimétricas se prefieren medidas robustas, como la mediana y el coeficiente de correlación por rangos de Spearman, y pruebas no paramétricas, como la de Kruskal-Wallis, que no suponen normalidad. Este apartado sustenta los objetivos específicos 1 y 2."))
add(("p", "La minería de datos incorpora además técnicas de aprendizaje no supervisado. El algoritmo K-Means particiona las observaciones en k grupos minimizando la varianza intragrupo, y el coeficiente de silueta permite evaluar la cohesión y la separación de los grupos para escoger k. En este trabajo se aplica sobre variables transformadas logarítmicamente y estandarizadas, para que ninguna magnitud domine la distancia. Este apartado sustenta el objetivo específico 4."))
add(("sh", "Pila tecnológica: PostgreSQL, Streamlit y Power BI"))
add(("p", "PostgreSQL es un sistema de gestión de bases de datos relacional que ofrece integridad mediante claves primarias, restricciones de dominio e índices; la plataforma Neon lo provee como servicio con arquitectura sin servidor [@neon]. Streamlit es un marco de código abierto para construir aplicaciones de datos en Python con filtros y gráficos interactivos [@streamlit]. Power BI es la herramienta de inteligencia de negocios utilizada para modelar los datos, definir medidas en el lenguaje DAX y publicar informes interactivos [@ms]. Este apartado sustenta los objetivos específicos 1, 3 y 5."))
add(("sh", "Contexto hídrico de la región Caribe"))
add(("p", "En el conjunto de datos, las subzonas hidrográficas del Caribe se agrupan en las áreas del Magdalena-Cauca y del Caribe. La primera incluye el Bajo Magdalena, el Cesar y el Sinú; la segunda, las cuencas que drenan directamente al mar, entre ellas las de La Guajira. La gobernanza del agua involucra a corporaciones autónomas regionales con jurisdicciones distintas, lo que implica prácticas de registro y niveles de detalle heterogéneos. Comprender cómo se distribuye el uso autorizado es, por tanto, un insumo para la planeación y para la gestión del riesgo de desabastecimiento descrito a escala nacional [@ideam]."))

add(("h", "METODOLOGÍA"))
add(("sh", "Enfoque, finalidad, alcance y diseño"))
add(("p", "El estudio adopta un enfoque cuantitativo, de finalidad aplicada y alcance descriptivo-exploratorio, con un diseño transversal: se analiza un único corte del registro administrativo. El proceso metodológico sigue el ciclo completo de un proyecto de minería de datos: carga del archivo CSV, análisis exploratorio con Python, almacenamiento de los datos con la limpieza ejecutada en una base de datos relacional y construcción de un tablero conectado directamente a esa base. El principio rector es que ningún registro del conjunto original se elimina."))
add(("p", "La gestión realizada en el proyecto se resume en la {T:flujo}, que relaciona cada etapa con la herramienta utilizada y con la evidencia gráfica que la respalda."))
add(("tbl", "flujo", "Gestión del proyecto: etapas, herramientas y evidencias",
     ["Etapa", "Actividad realizada", "Herramienta", "Producto y evidencia"],
     [["1. Carga de la fuente", "Descarga del conjunto desde datos.gov.co, selección de la región Caribe y copia íntegra del CSV original", "Portal de datos abiertos; Python", "CSV original (7.747 registros, 38 columnas)"],
      ["2. EDA completo", "Perfilado de calidad, limpieza con banderas, transformaciones logarítmicas, atípicos, correlaciones y K-Means", "Python (pandas, SciPy, scikit-learn) y Streamlit", "src/limpieza.py, src/analisis.py, app/streamlit_app.py; {F:codigo} y {F:streamlit}"],
      ["3. Almacenamiento", "Creación del esquema, tablas original y limpia, índices y vistas; carga y verificación de 7.747 registros", "PostgreSQL en Neon; SQLAlchemy", "Scripts SQL; {F:neon1} y {F:neon2}"],
      ["4. Visualización", "Conexión directa a Neon, modelo, medidas DAX y tres páginas del informe", "Power BI Desktop", "Archivo .pbix; {F:pbi_modelo}, {F:pbi_p1}, {F:pbi_p2} y {F:pbi_p3}"],
      ["5. Análisis y redacción", "Interpretación de hallazgos y formulación de recomendaciones", "—", "Este artículo"]],
     [3.3, 5.0, 3.4, 4.1], "Elaboración propia."))

add(("sh", "Herramientas e instrumentos"))
add(("p", "Se utilizó el conjunto de datos «Uso de Aguas Superficiales» del portal de datos abiertos del Estado colombiano [@datos], descargado el 20 de noviembre de 2026. Cada fila representa un uso asociado a una concesión y a una captación, y el conjunto completo contiene 148.763 registros y 38 variables. Para delimitar la región Caribe se seleccionaron los registros cuyo departamento de predio o de captación corresponde a Atlántico, Bolívar, Cesar, Córdoba, La Guajira, Magdalena, Sucre o San Andrés y Providencia (códigos DIVIPOLA 08, 13, 20, 23, 44, 47, 70 y 88). Se empleó el criterio disyuntivo para no perder registros con predio y captación en departamentos distintos. El resultado fueron 7.747 registros sin duplicados en el identificador de uso (iduso): 7.746 con captación en siete departamentos de la región y un registro con captación en Bogotá D.C. y predio en el Atlántico. San Andrés y Providencia no registró usos. Se conservó una copia íntegra del archivo original en formato CSV, dado que el conjunto se actualiza con el tiempo."))
add(("p", "El equipo de trabajo fue un computador con Windows 11 y Python 3.10, con las bibliotecas pandas, NumPy, SciPy, scikit-learn, seaborn, Plotly y SQLAlchemy. La base de datos se alojó en Neon, la exploración interactiva se desarrolló en Streamlit y el tablero en Power BI Desktop. Las dependencias y los pasos de ejecución se documentan en el archivo README del proyecto."))

add(("sh", "Actividad 1. Análisis exploratorio y limpieza con Python y Streamlit"))
add(("p", "La limpieza se orientó por el principio de no eliminar información. En primer lugar, se normalizaron los espacios y saltos de línea de los campos de texto. En segundo lugar, los marcadores «Sin codigo» y «Sin descripcion», utilizados por las autoridades para indicar ausencia de información, se convirtieron en valores nulos reales en los campos de código CIIU, descripción CIIU y descripción del uso, conservando una bandera booleana que indica el origen. En tercer lugar, se adoptó el departamento de captación como eje geográfico, pues representa el lugar donde se extrae el recurso."))
add(("p", "Los ceros de las variables de actividad (cantidad de animales, personas, área de uso, producción, eficiencia y aprovechamiento) se interpretaron como ceros estructurales, es decir, valores que no aplican al tipo de uso y no como datos faltantes; por consiguiente, no se imputaron. Esta decisión evita introducir información artificial: un uso agrícola no tiene animales y un uso pecuario no tiene área de cultivo. Los caudales de diseño negativos, que son errores de captura evidentes, se corrigieron en una columna nueva mediante la mediana del caudal de diseño de su tipo de uso y se marcaron con una bandera, de modo que el valor original permanece disponible."))
add(("p", "Para tratar la fuerte asimetría se calcularon transformaciones logarítmicas log(1+x) de los tres caudales. Los valores atípicos se identificaron con el criterio del rango intercuartílico (1,5 veces el IQR) aplicado sobre la escala logarítmica y únicamente a los valores positivos, y se registraron como banderas sin excluirse. Se construyó, además, la razón entre caudal asignado y concesionado como indicador de aprovechamiento de la autorización. La no eliminación de registros se verificó mediante una aserción en el código."))
add(("p", "La exploración se encapsuló en una aplicación de Streamlit con siete pestañas: resumen, calidad de datos, distribuciones, atípicos, correlaciones, uso y territorio, y agrupamiento, con filtros por departamento y tipo de uso. Se calcularon estadísticas descriptivas, coeficientes de asimetría y curtosis, correlaciones de Spearman, pruebas de Kruskal-Wallis entre tipos de uso y entre departamentos, y un agrupamiento K-Means sobre las tres variables de caudal transformadas y estandarizadas; el número de grupos se eligió con el coeficiente de silueta entre k = 2 y k = 7, con semilla fija para garantizar reproducibilidad. El análisis inicial se ejecutó sobre el CSV y, una vez cargada la base, la aplicación consulta directamente las tablas de Neon."))
add(("fig", "codigo", ["vscode_1_codigo.png"], 13.5, "Fragmento del código de limpieza (src/limpieza.py) en el editor de código."))
add(("fig", "streamlit", ["streamlit_1_resumen.png", "streamlit_2_territorio.png"], 13.0, "Aplicación de Streamlit en ejecución: pestañas Resumen (arriba) y Uso y territorio (abajo)."))
add(("p", "La {F:codigo} muestra el código que implementa la limpieza: la carga del CSV, la conversión de los marcadores «Sin ...» en nulos y la creación de columnas derivadas y banderas. La {F:streamlit} evidencia la aplicación en ejecución; en la parte superior se indica que la fuente de datos es PostgreSQL Neon y que se trabaja con los 7.747 registros, y las tarjetas de la pestaña Resumen presentan los indicadores principales, mientras que la pestaña Uso y territorio permite explorar el caudal por departamento y tipo de uso."))

add(("sh", "Actividad 2. Almacenamiento en PostgreSQL (Neon)"))
add(("p", "Los datos se almacenaron en una base PostgreSQL alojada en Neon [@neon]. Se creó el esquema «aguas» y dos tablas: «uso_agua_original», que replica fielmente las 38 columnas del archivo fuente, y «uso_agua_limpio», que contiene los mismos registros con las columnas derivadas y las banderas de calidad resultantes de la limpieza. Adicionalmente se crearon dos vistas: un resumen por departamento y uso, destinado al tablero, y un indicador de calidad. Las decisiones de diseño se resumen en la {T:esquema}. La carga se automatizó con un script de Python que utiliza SQLAlchemy, y la cadena de conexión se mantuvo en una variable de entorno para no exponer credenciales."))
add(("tbl", "esquema", "Decisiones de diseño del esquema «aguas» en PostgreSQL",
     ["Elemento", "Definición"],
     [["Clave primaria", "iduso (BIGINT) en uso_agua_original y en uso_agua_limpio"],
      ["Tipos de datos", "NUMERIC con precisión decimal para caudales y áreas; VARCHAR acotado para departamentos, municipios y autoridades; TEXT para descripciones; TIMESTAMP para la fecha de proceso"],
      ["Restricciones", "NOT NULL en idconcesion e idcaptacion; CHECK que impide caudales concesionado y asignado negativos"],
      ["Índices", "Departamento de captación, tipo de uso, autoridad e identificador de concesión (tabla original); departamento y tipo de uso (tabla limpia)"],
      ["Vistas", "v_resumen_dpto_uso (resumen por departamento y uso, para el tablero) y v_calidad (indicadores de calidad)"]],
     [3.6, 12.2], "Elaboración propia a partir de sql/01_esquema_neon.sql y sql/02_indices_y_vistas.sql."))
add(("fig", "neon1", ["neon_1_panel.png", "neon_2_tablas.png"], 13.0, "Proyecto ParcialFinal en Neon (arriba) y esquema aguas con sus tablas y vistas (abajo)."))
add(("fig", "neon2", ["neon_3_datos_recorte.png", "neon_4_conteo_recorte.png"], 13.0, "Datos de la tabla uso_agua_original (arriba) y verificación de 7.747 registros cargados (abajo)."))
add(("p", "La {F:neon1} documenta el proyecto en Neon y la creación del esquema, con las tablas «uso_agua_limpio» y «uso_agua_original» y las vistas «v_calidad» y «v_resumen_dpto_uso». La {F:neon2} muestra los datos cargados en la tabla original, con los tipos de dato de cada columna, y la consulta de conteo que devuelve 7.747, cifra que coincide con la del archivo fuente. Estas evidencias permiten comprobar la trazabilidad entre el archivo de origen y la base de datos."))

add(("sh", "Actividad 3. Visualización en Power BI"))
add(("p", "El tablero se construyó en Power BI Desktop [@ms] conectado directamente al servidor de Neon mediante el conector de PostgreSQL, sobre la tabla limpia y las vistas del esquema «aguas»; de este modo, el tablero se alimenta de los datos con la limpieza ya ejecutada y no de archivos intermedios. Se definieron medidas DAX para el caudal asignado, la participación porcentual, la concentración de las diez principales fuentes, el porcentaje de registros sin clasificación económica y el porcentaje de inconsistencias. El informe se organizó en tres páginas: panorama general, territorio y fuentes, y calidad y brechas, con segmentadores sincronizados por departamento, tipo de uso, autoridad y tipo de fuente. Se aplicaron criterios de jerarquía visual, una paleta cromática coherente con el tema hídrico y gráficos elegidos según la naturaleza de la pregunta analítica."))
add(("fig", "pbi_modelo", ["pbi_modelo.png"], 14.0, "Vista de modelo en Power BI: tabla limpia y vistas del esquema aguas conectadas a Neon, y tabla _Medidas con las medidas DAX."))
add(("fig", "pbi_p1", ["pbi_p1.png"], 14.0, "Página Panorama del tablero en Power BI: indicadores clave, caudal por departamento y por tipo de uso, y segmentadores."))
add(("p", "La {F:pbi_modelo} muestra la conexión a la base de datos de Neon, el modelo y las medidas DAX que alimentan los indicadores, y la {F:pbi_p1} presenta la página principal del tablero con los indicadores clave y los segmentadores, que permiten filtrar simultáneamente todos los elementos del informe."))

add(("h", "ANÁLISIS DE RESULTADOS"))
add(("sh", "Calidad de los datos"))
add(("p", "El conjunto no contiene valores nulos explícitos; sin embargo, la ausencia de información se codifica de dos maneras. La primera son los marcadores de texto: el 88,6 % de los registros carece de descripción CIIU y el 96,5 % no incluye descripción del uso, lo que limita severamente la clasificación económica de los usuarios. La segunda son los ceros: 99,4 % de los registros presenta producción igual a cero, 98,2 % eficiencia igual a cero, 85,3 % población permanente igual a cero, 75,8 % cantidad de animales igual a cero y 56,0 % área de uso igual a cero. Como se expuso, la mayoría corresponde a variables que no aplican a todos los tipos de uso. Resulta más preocupante que el 17,0 % de los registros (1.317) tenga un caudal asignado de cero, lo que impide cuantificar su demanda real."))
add(("fig", "faltantes", ["fig_faltantes.png"], 13.0, "Porcentaje de valores faltantes y ceros por variable."))
add(("p", "La {F:faltantes} resume esta situación. Se identificaron, además, 191 registros con caudal de diseño negativo y 114 registros (1,5 %) en los que el caudal asignado supera al concesionado, inconsistencia lógica porque el uso individual no debería exceder la autorización global. Ninguna eficiencia quedó fuera del rango de 0 a 100. Estas anomalías son típicas de los registros administrativos de usuarios del agua y justifican el uso de banderas en lugar de la eliminación."))
add(("sh", "Estadísticas descriptivas y distribuciones"))
add(("tbl", "descr", "Estadísticas descriptivas de las variables numéricas principales (L/s, animales, personas, ha)",
     ["Variable", "Media", "Mediana", "Máximo", "Asimetría"],
     [["caudaldiseno", "25,3", "0,6", "8.667,7", "25,8"], ["caudal_concesionado", "562,2", "2,5", "4.000.000,0", "88,0"],
      ["caudal_asignado", "17,1", "0,1", "5.781,0", "22,5"], ["areauso", "18,3", "0,0", "4.614,6", "23,0"],
      ["cantidad_animales", "760,4", "0,0", "2.192.400,0", "59,1"], ["cantidad_personas_permanentes", "533,5", "0,0", "565.031,0", "35,5"]],
     [5.6, 2.4, 2.4, 3.0, 2.4], "Elaboración propia a partir de datos.gov.co [@datos]."))
add(("p", "La {T:descr} muestra el rasgo dominante del conjunto: las medias superan ampliamente a las medianas. El caudal asignado tiene una media de 17,1 L/s frente a una mediana de 0,1 L/s y un máximo de 5.781,0 L/s. El caudal concesionado alcanza un máximo de 4.000.000 L/s, valor correspondiente a un único registro que, por su magnitud, es compatible con un error de unidades; por eso se conservó, pero se marcó como atípico. Las asimetrías superan 22 en todos los caudales, lo que indica colas derechas extremas: los usos de gran escala son pocos, pero determinan los totales."))
add(("fig", "hist", ["fig_histogramas.png"], 14.0, "Distribución de los caudales en escala logarítmica."))
add(("p", "La transformación logarítmica reduce la asimetría del caudal asignado de 22,5 a 2,3 ({F:hist}), lo que la hace adecuada para comparaciones y para el agrupamiento. La distribución resultante conserva cierta asimetría y presenta rasgos multimodales, coherentes con la coexistencia de usos domésticos y pecuarios de muy bajo caudal con usos agrícolas y acuícolas de gran escala."))
add(("fig", "box_uso", ["fig_boxplot_uso.png"], 12.5, "Diagrama de cajas del caudal asignado (log) por tipo de uso."))
add(("fig", "box_dpto", ["fig_boxplot_dpto.png"], 12.5, "Diagrama de cajas del caudal asignado (log) por departamento."))
add(("p", "Los diagramas de cajas ({F:box_uso} y {F:box_dpto}) revelan diferencias sistemáticas. Entre tipos de uso, el agrícola y la categoría «Otro» presentan medianas de 0,3 y 0,4 L/s, mientras que el doméstico, el acuícola y el pecuario se ubican en torno a 0,01-0,02 L/s. Entre departamentos, Córdoba presenta la mediana más alta (10,0 L/s), seguida del Magdalena (3,7 L/s), mientras que La Guajira tiene una mediana de apenas 0,1 L/s pese a concentrar la mayor cantidad de registros. La prueba de Kruskal-Wallis confirma que las diferencias son estadísticamente significativas tanto entre tipos de uso (H = 1.936,9; p < 0,001) como entre departamentos (H = 1.783,1; p < 0,001)."))
add(("sh", "Valores atípicos"))
add(("p", "Con el criterio del IQR sobre la escala logarítmica se marcaron 796 registros atípicos en el caudal asignado (10,3 %) y 261 en el caudal concesionado (3,4 %). Dado que estos valores corresponden en su mayoría a usuarios reales de gran escala (distritos de riego, empresas agroindustriales y acueductos), su eliminación habría suprimido justamente la información más relevante para la gestión. Por ello se mantuvieron en el análisis y se identificaron mediante banderas, de modo que cada usuario del tablero pueda incluirlos o excluirlos. Esta decisión es coherente con la recomendación metodológica de que los atípicos deben inspeccionarse y justificarse, y no descartarse automáticamente."))
add(("sh", "Correlaciones"))
add(("fig", "corr", ["fig_correlacion.png"], 12.5, "Mapa de calor de correlaciones de Spearman."))
add(("p", "El mapa de calor de la {F:corr} evidencia correlaciones moderadas y dispersas. El caudal asignado se asocia con el área de uso (ρ = 0,4) y, de forma más débil, con el caudal concesionado (ρ = 0,2) y el de diseño (ρ = 0,2). Estos valores están atenuados por la gran proporción de ceros. Al considerar únicamente los registros con caudales positivos, la correlación entre concesionado y asignado asciende a ρ = 0,5 (p < 0,001). Las variables de actividad (animales, personas, producción) se correlacionan poco entre sí porque describen tipos de uso mutuamente excluyentes, no porque carezcan de relación con el caudal."))
add(("fig", "disp", ["fig_dispersion.png"], 12.0, "Relación entre caudal concesionado y asignado (escala logarítmica, línea de igualdad punteada)."))
add(("p", "En la {F:disp} la línea punteada representa la igualdad entre ambos caudales. La mayor parte de los puntos queda por debajo, es decir, el caudal asignado a un uso es inferior al autorizado a la concesión, lo cual es esperable cuando una captación atiende varios usos. La razón mediana entre asignado y concesionado es de 8,5 %, y los puntos por encima de la línea corresponden a las 114 inconsistencias ya señaladas."))
add(("sh", "Distribución por territorio, uso, autoridad y fuente"))
add(("tbl", "dpto", "Registros y caudal asignado por departamento de captación",
     ["Departamento", "Registros", "% registros", "Caudal asignado (L/s)", "% del caudal"],
     [["Magdalena", "608", "7,8", "56.447", "42,7"], ["Cesar", "1.093", "14,1", "18.662", "14,1"], ["Bolívar", "220", "2,8", "17.528", "13,3"],
      ["Córdoba", "198", "2,6", "13.253", "10,0"], ["La Guajira", "5.414", "69,9", "13.200", "10,0"], ["Atlántico", "153", "2,0", "12.471", "9,4"],
      ["Sucre", "60", "0,8", "693", "0,5"], ["Bogotá D.C.", "1", "<0,1", "0", "0,0"]],
     [4.0, 2.6, 2.8, 3.6, 2.8], "Elaboración propia a partir de datos.gov.co [@datos]."))
add(("p", "La {T:dpto} muestra un contraste notable entre número de usos y volumen. La Guajira reúne 5.414 registros (69,9 % del total), pero solo el 10,0 % del caudal asignado. En contraste, el Magdalena, con 608 registros (7,8 %), concentra el 42,7 % del caudal, es decir, 56,4 m³/s. El Cesar (14,1 %), Bolívar (13,3 %), Córdoba (10,0 %) y el Atlántico (9,4 %) completan la mayor parte del total, y Sucre apenas aporta el 0,5 %. Este patrón sugiere que en La Guajira predominan numerosos usos de pequeña escala, probablemente domésticos y pecuarios, mientras que en el Magdalena unos pocos usuarios de gran escala, vinculados al riego del banano y la palma, determinan el volumen. La relevancia de pocas autorizaciones de gran tamaño coincide con lo documentado en otros contextos [@bieber]."))
add(("fig", "dpto_uso", ["fig_dpto_uso.png"], 13.0, "Caudal asignado por departamento y tipo de uso (m³/s)."))
add(("tbl", "uso", "Participación por tipo de uso",
     ["Tipo de uso", "Registros", "% registros", "% del caudal", "Mediana (L/s)"],
     [["Agrícola", "3.902", "50,4", "69,0", "0,3"], ["Doméstico", "1.326", "17,1", "13,9", "0,0"], ["Otro", "397", "5,1", "7,6", "0,4"],
      ["Acuícola", "566", "7,3", "4,9", "0,0"], ["Pecuario", "1.556", "20,1", "4,6", "0,0"]],
     [4.0, 2.6, 2.8, 3.0, 3.4], "Elaboración propia a partir de datos.gov.co [@datos]."))
add(("p", "Por tipo de uso ({T:uso}), el agrícola representa el 50,4 % de los registros y el 69,0 % del caudal asignado, resultado coherente con el liderazgo del sector agrícola en la demanda nacional [@ideam]. El uso doméstico aporta el 13,9 % del caudal con el 17,1 % de los registros. El pecuario, en cambio, constituye el 20,1 % de los usos pero únicamente el 4,6 % del caudal, lo que confirma que se trata de numerosos usuarios con demandas muy pequeñas. La {F:dpto_uso} muestra que la composición por uso varía entre departamentos y que el uso agrícola predomina en el Magdalena, el Cesar, Bolívar y Córdoba."))
add(("p", "Por autoridad ambiental, CORPAMAG concentra el 42,6 % del caudal asignado, seguida de CORPOCESAR (14,1 %), CARDIQUE (12,2 %), CVS (10,0 %), CORPOGUAJIRA (10,0 %) y la CRA (9,4 %). CORPOGUAJIRA gestiona 5.414 registros, cifra que supera con creces a la de cualquier otra entidad. En términos de fuente, los ríos aportan el 77,3 % del caudal, seguidos por las quebradas (6,4 %), los canales (5,5 %) y los embalses (4,6 %). A escala de subzona hidrográfica, el Bajo Magdalena acumula 73.520 L/s, equivalentes al 55,6 % del total regional."))
add(("fig", "top", ["fig_top_fuentes.png"], 13.0, "Diez fuentes hídricas con mayor caudal asignado (L/s)."))
add(("p", "La {F:top} evidencia una alta concentración: las diez primeras fuentes explican el 55,5 % del caudal asignado regional. Encabezan la lista el río Fundación (12.453 L/s), el Sinú (9.941 L/s) y el río Aracataca (9.321 L/s), todos ligados a zonas de agricultura intensiva. Esta concentración implica que la presión sobre un número reducido de cuerpos de agua es elevada y que su monitoreo debería priorizarse. La presencia de una fuente denominada «MIGRACION» en el décimo lugar sugiere, además, problemas de normalización de los nombres de fuente, aspecto que debería depurarse en el origen."))
add(("sh", "Segmentación mediante K-Means"))
add(("fig", "silueta", ["fig_silueta.png"], 10.5, "Coeficiente de silueta según el número de grupos."))
add(("p", "El coeficiente de silueta alcanzó su máximo en k = 2 (0,6), seguido de k = 3 (0,6), y descendió para valores mayores ({F:silueta}), por lo que se adoptó una partición en dos grupos. La alta silueta indica una separación clara entre ambos grupos, coherente con la estructura de cola pesada observada en las distribuciones."))
add(("fig", "clusters", ["fig_clusters.png"], 12.0, "Segmentación K-Means de los usos según caudal concesionado y asignado (log)."))
add(("p", "La {F:clusters} muestra la separación de los grupos en el plano de caudal concesionado y asignado. El grupo 0 reúne 1.556 usos (20,1 % de los registros) con una mediana de caudal asignado de 8,1 L/s y una mediana concesionada de 40,0 L/s; este segmento suma 128.633 L/s, es decir, el 97,3 % del caudal total, y en él predominan los usos agrícolas del Magdalena. El grupo 1 agrupa 6.191 usos (79,9 %), con una mediana de 0,1 L/s, y apenas aporta el 2,7 % del caudal; su departamento más frecuente es La Guajira. En términos prácticos, el 20 % de los usos determina más del 97 % del volumen asignado: una estructura de tipo Pareto de gran utilidad para priorizar visitas de seguimiento, mediciones y revisiones de las concesiones."))
add(("sh", "Tablero en Power BI"))
add(("p", "El tablero integra los hallazgos anteriores en tres páginas. La primera presenta los indicadores clave (registros, caudal asignado en m³/s, participación del uso agrícola, número de fuentes distintas y concentración de las diez principales fuentes) junto con la distribución por departamento y por uso. La segunda permite explorar el territorio y las fuentes mediante un mapa de burbujas por municipio, un gráfico de barras de las principales fuentes, un mapa de árbol por departamento y uso, y una matriz de zona hidrográfica por tipo de uso con formato condicional. La tercera expone la calidad de los datos, con el porcentaje de registros sin clasificación económica, el de inconsistencias y el número de registros con caudal asignado cero, junto con una tabla de usos atípicos y la dispersión entre caudal concesionado y asignado en escala logarítmica, coloreada por tipo de uso. Los segmentadores sincronizados facilitan responder preguntas como cuánto caudal agrícola se asigna en el Cesar a una determinada autoridad o cuáles son los usuarios atípicos del Atlántico."))
add(("fig", "pbi_p2", ["pbi_p2.png"], 14.0, "Página Territorio del tablero: principales fuentes, mapa por municipio, mapa de árbol departamento–uso y matriz zona por tipo de uso."))
add(("fig", "pbi_p3", ["pbi_p3.png"], 14.0, "Página Calidad del tablero: indicadores de calidad, tabla de usos atípicos y dispersión entre caudal concesionado y asignado (log) por tipo de uso."))
add(("p", "Las {F:pbi_p2} y {F:pbi_p3} reproducen las páginas de territorio y de calidad. En la primera se aprecia visualmente la concentración del caudal en el Magdalena y en pocas fuentes; en la segunda, la magnitud de las brechas de información, que convierte la calidad del dato en un indicador de gestión por derecho propio."))
add(("sh", "Discusión y limitaciones"))
add(("p", "Los resultados confirman que el uso de aguas superficiales en la región Caribe es un fenómeno de alta concentración. La media no describe adecuadamente a la población de usos: la media del caudal asignado es más de 170 veces la mediana. Esta característica, común a los registros de licencias de agua de otros países [@bieber], obliga a emplear estadísticos robustos y a interpretar los totales como el resultado de unos pocos usuarios de gran escala. Desde la gestión, ello es una oportunidad: una proporción reducida de concesiones concentra casi todo el volumen, de modo que el seguimiento puede focalizarse con alta eficiencia."))
add(("p", "El contraste entre La Guajira y el Magdalena merece una lectura matizada. Los datos muestran que La Guajira tiene el mayor número de registros y las medianas más bajas, lo que es coherente con un uso predominantemente comunitario, doméstico y pecuario, y con la literatura que describe la escasez guajira como una condición vinculada a decisiones institucionales y a conflictos por el acceso, y no solo a factores climáticos [@vargas], [@botero]. No obstante, el conjunto registra únicamente usos formalizados mediante concesión; no incluye captaciones informales ni el suministro por carrotanques o pozos, por lo que no permite concluir sobre la suficiencia del agua en ese departamento. De forma análoga, la elevada participación del Magdalena debe leerse a la luz de la actividad agroexportadora de la zona bananera y de la palma."))
add(("p", "La calidad de la información es una limitación sustantiva. Que el 88,6 % de los registros carezca de clasificación económica impide vincular el uso del agua con la actividad productiva, y que el 17 % tenga caudal asignado de cero impide calcular la demanda real. Por otro lado, la presencia de un valor de 4.000.000 L/s sugiere que los mecanismos de validación en el origen son insuficientes. Dado que la calidad del registro condiciona la capacidad de los algoritmos para generalizar [@short], [@qian], mejorar la captura es un prerrequisito para aplicaciones predictivas."))
add(("p", "En cuanto a la técnica, el agrupamiento en dos segmentos es parsimonioso, pero deliberadamente simple: se basa solo en tres variables de caudal. Además, la naturaleza transversal del conjunto impide analizar tendencias temporales o estacionalidad, que sí abordan los estudios sobre extracciones de riego a lo largo de varios años [@hanley]. La infraestructura de canales y distritos de riego, relevante en esta región, plantea retos de control de las extracciones que se investigan con técnicas de ingeniería de control [@mehallel], lo que sugiere articular el análisis de datos con la operación hidráulica."))
add(("p", "Las limitaciones del estudio son las siguientes: el análisis depende de los datos reportados por cada autoridad, cuya cobertura y rigurosidad pueden diferir (la gran cantidad de registros de CORPOGUAJIRA puede reflejar tanto una mayor formalización como un criterio de registro distinto); se asume que los caudales se expresan en L/s según la documentación del conjunto; el conjunto es un único corte de información, por lo que los resultados describen una fotografía y no una dinámica; los ceros estructurales no se imputaron, lo que limita ciertos modelos supervisados; y la clasificación de atípicos por IQR es un criterio estadístico que no confirma por sí mismo que un valor sea erróneo."))

add(("h", "CONCLUSIONES"))
add(("p", "El análisis de 7.747 registros de uso de aguas superficiales en la región Caribe permite concluir que el recurso autorizado se concentra de forma muy marcada. El uso agrícola representa el 69,0 % del caudal asignado, el Magdalena el 42,7 %, el Bajo Magdalena el 55,6 %, los ríos el 77,3 % y las diez primeras fuentes el 55,5 %. La segmentación mediante K-Means confirma una estructura de dos grupos en la que cerca de una quinta parte de los usos explica más del 97 % del volumen. La Guajira se caracteriza por un número muy alto de usos pequeños, mientras que el Magdalena y el Cesar por usos agrícolas de gran escala. Se identificaron, asimismo, problemas de calidad relevantes: ausencia de clasificación económica, caudales asignados de cero e inconsistencias entre caudal asignado y concesionado."))
add(("p", "Respecto a los objetivos, el análisis exploratorio completo se ejecutó con Python y Streamlit sin eliminar registros (objetivos 1 y 2); los datos originales y los datos con la limpieza ejecutada quedaron almacenados y verificados en PostgreSQL Neon (objetivo 3); se determinó la concentración por territorio, uso, autoridad y fuente y se segmentaron los usos (objetivo 4); y se construyó un tablero en Power BI conectado directamente a la base (objetivo 5). Con base en los hallazgos se formulan las siguientes recomendaciones, ordenadas por viabilidad:"))
for t in ["Focalizar el seguimiento y control en el segmento de gran escala (grupo 0), que reúne aproximadamente el 20 % de los usos y más del 97 % del caudal.",
          "Priorizar el monitoreo hidrológico de las diez fuentes con mayor asignación (entre ellas los ríos Fundación, Sinú y Aracataca), que concentran más de la mitad del caudal regional y son críticas en temporada seca, cuando aumenta la susceptibilidad al desabastecimiento [@ideam].",
          "Establecer reglas de validación en el origen del registro: rechazo de caudales de diseño negativos, alerta cuando el caudal asignado exceda al concesionado, límites de plausibilidad para valores extremos y un listado normalizado de nombres de fuentes.",
          "Completar la clasificación CIIU y la descripción del uso en los registros pendientes (88,6 % y 96,5 %, respectivamente), comenzando por los usuarios de gran escala.",
          "Revisar los registros con caudal asignado de cero (17 % del total) para determinar si son usos inactivos, concesiones vencidas o información omitida.",
          "En La Guajira, complementar los registros de concesión con información sobre captaciones comunitarias e informales y reconocer los saberes locales sobre el agua [@vargas].",
          "Publicar series de versiones del conjunto de datos con fecha de corte y evaluar la incorporación de caudales medidos para contrastar lo autorizado con lo captado."]:
    add(("li", t))
add(("p", "Como trabajo futuro se propone integrar variables climáticas y de oferta hídrica por subzona para construir indicadores de presión (demanda autorizada frente a disponibilidad) y ensayar modelos supervisados que predigan el caudal asignado a partir de la actividad, la fuente y el territorio, en la línea de los estudios de aprendizaje automático sobre extracciones de agua [@short], [@qian]."))

add(("h", "CONTRIBUCIONES"))
for t in ["Un flujo de trabajo reproducible y documentado, desde el archivo CSV hasta el tablero, que conserva todos los registros originales y deja trazabilidad de cada decisión mediante banderas, tablas separadas de datos originales y limpios, y scripts versionados.",
          "Una caracterización cuantitativa de la concentración del uso de aguas superficiales en la región Caribe por territorio, uso, autoridad y fuente, con la identificación de una estructura de tipo Pareto (20 % de los usos, más del 97 % del caudal).",
          "Un diagnóstico de la calidad del registro público, con indicadores medibles y reglas de validación propuestas para mejorar la captura en el origen.",
          "Una aplicación en Streamlit y un tablero en Power BI conectados a la misma base de datos, utilizables por quienes toman decisiones sin conocimientos de programación."]:
    add(("li", t))
add(("refs",))

# ------------------------------------------------------------------ construccion
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
d = docx.Document(str(PLANTILLA))
body = d.element.body
final_sect = body.find(qn("w:sectPr"))
sect1 = None
for p in body.findall(qn("w:p")):
    pPr = p.find(qn("w:pPr"))
    if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
        sect1 = copy.deepcopy(pPr.find(qn("w:sectPr")))
        break
for el in list(body):
    if el is not final_sect:
        body.remove(el)
# la seccion final de la plantilla se conserva (2 columnas, continua)


def fonte(run, name="Helvetica", size=10, bold=None, italic=None, color=None):
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), name)
    run.font.size = Pt(size)
    if bold is not None: run.bold = bold
    if italic is not None: run.italic = italic
    if color: run.font.color.rgb = RGBColor.from_string(color)


def para(text="", align=WD_ALIGN_PARAGRAPH.JUSTIFY, name="Helvetica", size=10, bold=None, italic=None, after=6, before=0, color=None, keep_next=False):
    p = d.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_after, pf.space_before = Pt(after), Pt(before)
    pf.keep_with_next = keep_next
    if text:
        r = p.add_run(text); fonte(r, name, size, bold, italic, color)
    return p


# --- numeracion de citas, figuras y tablas
cite_order, fig_num, tbl_num = [], {}, {}
for it in S:
    if it[0] in ("p", "li", "sh", "h"):
        for grp in re.findall(r"\[@([^\]]+)\]", it[1]):
            for k in re.findall(r"[a-z0-9_]+", grp):
                if k not in cite_order: cite_order.append(k)
    if it[0] == "tbl":
        for row in it[4]:
            for c in row:
                for grp in re.findall(r"\[@([^\]]+)\]", c):
                    for k in re.findall(r"[a-z0-9_]+", grp):
                        if k not in cite_order: cite_order.append(k)
        for grp in re.findall(r"\[@([^\]]+)\]", it[6]):
            for k in re.findall(r"[a-z0-9_]+", grp):
                if k not in cite_order: cite_order.append(k)
    if it[0] in ("fig", "pend"):
        fig_num[it[1]] = len(fig_num) + 1
    if it[0] == "tbl":
        tbl_num[it[1]] = len(tbl_num) + 1
unused = [k for k in REFS if k not in cite_order]
cite_order += unused  # por si alguna referencia no se cito (no deberia)
num = {k: i + 1 for i, k in enumerate(cite_order)}


def resolver(t):
    t = re.sub(r"\[@([^\]]+)\]", lambda m: ", ".join(f"[{num[k]}]" for k in re.findall(r"[a-z0-9_]+", m.group(1))), t)
    t = re.sub(r"\{F:([a-z0-9_]+)\}", lambda m: f"Figura {fig_num[m.group(1)]}", t)
    t = re.sub(r"\{T:([a-z0-9_]+)\}", lambda m: f"Tabla {tbl_num[m.group(1)]}", t)
    # evita "[1], [2]" -> deja IEEE: [1], [2]
    return t


# --- portada y resumen (seccion 1, una columna)
para("PATRONES DE USO Y CONCENTRACIÓN DEL RECURSO HÍDRICO SUPERFICIAL EN LA REGIÓN CARIBE COLOMBIANA: UNA APROXIMACIÓN DESDE LA MINERÍA DE DATOS",
     WD_ALIGN_PARAGRAPH.CENTER, "Arial", 11, True, after=8)
para("[Nombre del autor]", WD_ALIGN_PARAGRAPH.CENTER, size=10, bold=True, italic=True, after=0)
para("[Institución, programa, ciudad, país, correo electrónico]", WD_ALIGN_PARAGRAPH.CENTER, size=10, italic=True, after=0)
para("Asesor: [Nombre del docente]. Asignatura: Minería de Datos. Noviembre de 2026", WD_ALIGN_PARAGRAPH.CENTER, size=10, italic=True, after=10)


def rotulado(rot, texto, after=6):
    p = para(align=WD_ALIGN_PARAGRAPH.JUSTIFY, after=after)
    r = p.add_run(rot + " "); fonte(r, bold=True)
    r = p.add_run(texto); fonte(r)
    return p


RESUMEN = ("Se analizan 7.747 registros de uso de aguas superficiales de la región Caribe colombiana, publicados como datos abiertos, con el fin de identificar patrones de concentración del caudal autorizado. Los datos se cargaron en PostgreSQL (Neon), se limpiaron y exploraron con Python y Streamlit sin eliminar ningún registro y se visualizaron en Power BI conectado directamente a la base de datos. El caudal asignado total es de 132.255 L/s; el 69,0 % corresponde al uso agrícola y el 42,7 % al Magdalena. La distribución es extremadamente asimétrica (asimetría de 22,5) y el agrupamiento K-Means separa un grupo de gran escala que, con el 20 % de los usos, concentra el 97,3 % del caudal. Se documentan fallas de calidad, como un 88,6 % de registros sin clasificación económica y 114 con caudal asignado mayor que el concesionado, y se formulan recomendaciones para focalizar el seguimiento y mejorar el registro.")
ABSTRACT = ("This study analyzes 7,747 surface water use records from the Colombian Caribbean region, published as open data, to identify concentration patterns in authorized flow. The data were loaded into PostgreSQL (Neon), cleaned and explored with Python and Streamlit without deleting any record, and visualized in Power BI connected directly to the database. Total allocated flow is 132,255 L/s, of which 69.0 % corresponds to agricultural use and 42.7 % to the department of Magdalena. The distribution is extremely skewed (skewness of 22.5), and K-Means clustering separates a large-scale group that, with 20 % of the uses, concentrates 97.3 % of the flow. Data quality problems are documented, such as 88.6 % of records lacking economic classification and 114 with allocated flow greater than the granted flow, and recommendations are made to focus monitoring and improve the registry.")
rotulado("Resumen:", RESUMEN)
rotulado("Palabras clave:", "aguas superficiales, minería de datos, análisis exploratorio de datos, región Caribe, concesiones de agua, Power BI.")
rotulado("Abstract:", ABSTRACT)
last_front = rotulado("Keywords:", "surface water, data mining, exploratory data analysis, Caribbean region, water licenses, Power BI.", after=10)
last_front._p.get_or_add_pPr().append(sect1)  # fin de la seccion 1 (una columna)

# --- cuerpo
SECT = {2: '<w:sectPr %s><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840" w:orient="portrait"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="1701" w:header="709" w:footer="709" w:gutter="0"/><w:cols w:space="708" w:num="2"/><w:docGrid w:linePitch="360"/></w:sectPr>' % nsdecls("w"),
        1: '<w:sectPr %s><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840" w:orient="portrait"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="1701" w:header="709" w:footer="709" w:gutter="0"/><w:cols w:space="708" w:num="1"/><w:docGrid w:linePitch="360"/></w:sectPr>' % nsdecls("w")}

# lista de (modo, [elementos]) para colocar los cortes de seccion
bloques = []  # cada bloque: ("txt"|"full", [elementos])


def nuevo(modo):
    if not bloques or bloques[-1][0] != modo:
        bloques.append((modo, []))
    return bloques[-1][1]


def moverse(el, modo):
    el.getparent().remove(el)
    nuevo(modo).append(el)


def caption(label, n, titulo, fuente="Elaboración propia."):
    p = para(align=WD_ALIGN_PARAGRAPH.CENTER, after=10, before=2)
    r = p.add_run(f"{label} {n}. "); fonte(r, size=9, bold=True)
    r = p.add_run(f"{titulo} {fuente}"); fonte(r, size=9, italic=True)
    return p


def tabla(it):
    _, clave, titulo, heads, filas, anchos, fuente = it
    cap = para(align=WD_ALIGN_PARAGRAPH.CENTER, after=3, before=4, keep_next=True)
    r = cap.add_run(f"Tabla {tbl_num[clave]}. "); fonte(r, size=9, bold=True)
    r = cap.add_run(titulo); fonte(r, size=9, bold=True)
    t = d.add_table(rows=1, cols=len(heads))
    t.alignment = 1
    tblPr = t._tbl.tblPr
    borders = parse_xml('<w:tblBorders %s><w:top w:val="single" w:sz="8" w:color="404040"/><w:bottom w:val="single" w:sz="8" w:color="404040"/><w:insideH w:val="single" w:sz="4" w:color="BFBFBF"/></w:tblBorders>' % nsdecls("w"))
    tblPr.append(borders)
    lay = parse_xml('<w:tblLayout %s w:type="fixed"/>' % nsdecls("w")); tblPr.append(lay)

    def celda(c, texto, bold=False, shade=None, align=WD_ALIGN_PARAGRAPH.LEFT):
        c.text = ""
        pp = c.paragraphs[0]; pp.alignment = align
        pp.paragraph_format.space_after = Pt(1); pp.paragraph_format.space_before = Pt(1)
        rr = pp.add_run(resolver(texto)); fonte(rr, size=8.5, bold=bold)
        if shade:
            tcPr = c._tc.get_or_add_tcPr()
            tcPr.append(parse_xml('<w:shd %s w:val="clear" w:color="auto" w:fill="%s"/>' % (nsdecls("w"), shade)))
    for i, h in enumerate(heads):
        celda(t.rows[0].cells[i], h, True, "DCE9F1")
    for fila in filas:
        cells = t.add_row().cells
        for i, v in enumerate(fila):
            numerico = i > 0 and re.fullmatch(r"[<\d.,\-—]+", v) is not None
            celda(cells[i], v, False, None, WD_ALIGN_PARAGRAPH.RIGHT if numerico else WD_ALIGN_PARAGRAPH.LEFT)
    for row in t.rows:
        for i, w in enumerate(anchos):
            row.cells[i].width = Cm(w)
    t.autofit = False
    src = para(align=WD_ALIGN_PARAGRAPH.CENTER, after=10, before=2)
    r = src.add_run("Fuente: " + resolver(fuente)); fonte(r, size=8, italic=True)
    for el in (cap._p, t._tbl, src._p):
        moverse(el, "full")


def figura(it):
    _, clave, imgs, ancho, titulo = it
    for k, im in enumerate(imgs):
        ruta = (FIG / im) if (FIG / im).exists() else (EV / im)
        p = para(align=WD_ALIGN_PARAGRAPH.CENTER, after=4 if k < len(imgs) - 1 else 2, keep_next=True)
        p.add_run().add_picture(str(ruta), width=Cm(ancho))
        moverse(p._p, "full")
    c = caption("Figura", fig_num[clave], titulo)
    moverse(c._p, "full")


def pendiente(it):
    _, clave, desc, titulo = it
    p = para(align=WD_ALIGN_PARAGRAPH.CENTER, after=2, keep_next=True)
    r = p.add_run(f"[REEMPLAZAR POR CAPTURA DE PANTALLA: {desc}]"); fonte(r, bold=True, color="C00000")
    moverse(p._p, "full")
    moverse(caption("Figura", fig_num[clave], titulo)._p, "full")


li_n = 0
for i_it, it in enumerate(S):
    tipo = it[0]
    prev = S[i_it - 1][0] if i_it else None
    if tipo == "h":
        p = para(it[1], WD_ALIGN_PARAGRAPH.JUSTIFY, "Arial", 11, True, after=6, before=10, keep_next=True); moverse(p._p, "txt")
    elif tipo == "sh":
        p = para(it[1], WD_ALIGN_PARAGRAPH.LEFT, "Helvetica", 10, True, italic=True, after=4, before=4, keep_next=True); moverse(p._p, "txt")
    elif tipo == "p":
        p = para(resolver(it[1])); moverse(p._p, "txt")
    elif tipo == "li":
        li_n = li_n + 1 if prev == "li" else 1
        p = para(f"{li_n}) " + resolver(it[1])); p.paragraph_format.left_indent = Cm(0.6); p.paragraph_format.first_line_indent = Cm(-0.6)
        p.paragraph_format.space_after = Pt(3)
        moverse(p._p, "txt")
    elif tipo == "tbl":
        tabla(it)
    elif tipo == "fig":
        figura(it)
    elif tipo == "pend":
        pendiente(it)
    elif tipo == "refs":
        p = para("REFERENCIAS BIBLIOGRÁFICAS", WD_ALIGN_PARAGRAPH.JUSTIFY, "Arial", 11, True, after=6, before=10, keep_next=True); moverse(p._p, "txt")
        for k in cite_order:
            n = num[k]
            p = para(align=WD_ALIGN_PARAGRAPH.LEFT, size=9, after=3)
            p.paragraph_format.left_indent = Cm(0.9); p.paragraph_format.first_line_indent = Cm(-0.9)
            r = p.add_run(f"[{n}]\t" + REFS[k]); fonte(r, size=9)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(0.9))
            moverse(p._p, "txt")

for modo, els in bloques:
    for el in els:
        final_sect.addprevious(el)
    # corte de seccion al final de cada bloque (excepto el ultimo, cuyo corte es la seccion final)
if len(bloques) > 1:
    for idx, (modo, els) in enumerate(bloques[:-1]):
        ult = els[-1]
        if ult.tag == qn("w:tbl"):
            # un corte no puede ir dentro de una tabla: se agrega un parrafo vacio diminuto
            pv = OxmlElement("w:p"); ult.addnext(pv); ult = pv
            ppr = pv.get_or_add_pPr()
            ppr.append(parse_xml('<w:spacing %s w:after="0" w:line="20" w:lineRule="exact"/>' % nsdecls("w")))
        pPr = ult.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr"); ult.insert(0, pPr)
        pPr.append(parse_xml(SECT[2 if modo == "txt" else 1]))
# el ultimo bloque es texto (referencias): lo cubre la seccion final (2 columnas, continua)

# pie de la lista numerada: enumeracion manual
d.core_properties.title = "Patrones de uso y concentración del recurso hídrico superficial en la región Caribe colombiana"
d.core_properties.author = ""
d.save(str(SALIDA))
print("OK", SALIDA, "| refs:", len(cite_order), "| figuras:", len(fig_num), "| tablas:", len(tbl_num))
