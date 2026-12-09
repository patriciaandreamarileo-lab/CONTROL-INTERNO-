import streamlit as st
import pandas as pd
import plotly.express as px
import unicodedata

from io import BytesIO

from modules.navegacion import configurar_navegacion
from modules.github_storage import github_download_file


# ============================================================
# 1. CONFIGURACIÓN
# ============================================================

st.set_page_config(
    page_title="Evolución de precios",
    page_icon="📈",
    layout="wide",
    initial_sidebar_state="expanded"
)

configurar_navegacion()

RUTA_PRECIOS = "data/Precios/precios.xlsx"
RUTA_MRP = "data/MRP/Planificacion_MRP.xlsm"

HOJA_PRECIOS = "Data"
HOJA_MATERIALES = "Diccionario MMPP"
HOJA_PROVEEDORES = "Prov  Valid"

PLANTAS = {
    "Río Loa": {
        "centro": "E024",
        "color": "#26834A"
    },
    "Prillex": {
        "centro": "E002",
        "color": "#D5A91B"
    },
    "Punta Teatinos": {
        "centro": "E026",
        "color": "#2675B8"
    }
}

CENTROS = {
    nombre: info["centro"]
    for nombre, info in PLANTAS.items()
}

MESES = {
    1: "Enero",
    2: "Febrero",
    3: "Marzo",
    4: "Abril",
    5: "Mayo",
    6: "Junio",
    7: "Julio",
    8: "Agosto",
    9: "Septiembre",
    10: "Octubre",
    11: "Noviembre",
    12: "Diciembre"
}


# ============================================================
# 2. ESTILOS
# ============================================================

st.markdown("""
<style>

.stApp {
    background-color: #F4F7FB;
}

.subtitulo {
    color: #718096;
    font-size: 15px;
    margin-bottom: 22px;
}

.plant-header {
    padding: 23px;
    border-radius: 10px;
    margin: 15px 0 25px 0;
    color: white;
}

.plant-header-label {
    font-size: 12px;
    font-weight: 600;
    letter-spacing: 1.5px;
}

.plant-header-title {
    font-size: 29px;
    font-weight: 700;
    margin-top: 5px;
}

.plant-header-subtitle {
    color: #E2E8F0;
    font-size: 14px;
    margin-top: 5px;
}

div.stButton > button {
    width: 100%;
    min-height: 44px;
    border-radius: 8px;
    font-weight: 700;
}

</style>
""", unsafe_allow_html=True)


# ============================================================
# 3. FUNCIONES AUXILIARES
# ============================================================

def normalizar_codigo(valor):

    if pd.isna(valor):
        return ""

    codigo = str(valor).strip()

    if codigo.endswith(".0"):
        codigo = codigo[:-2]

    return codigo.upper()


def normalizar_centro(serie):

    return (
        serie
        .fillna("")
        .astype(str)
        .str.strip()
        .str.upper()
    )


def normalizar_encabezado(valor):

    texto = str(valor).strip().lower()

    texto = unicodedata.normalize(
        "NFKD",
        texto
    ).encode("ascii", "ignore").decode("ascii")

    return " ".join(texto.split())


def convertir_numero(serie):

    return pd.to_numeric(
        serie,
        errors="coerce"
    )


def formato_clp(valor):

    if pd.isna(valor):
        return "—"

    return "$" + f"{valor:,.0f}".replace(",", ".")


def formato_numero(valor, decimales=2):

    if pd.isna(valor):
        return "—"

    return (
        f"{valor:,.{decimales}f}"
        .replace(",", "X")
        .replace(".", ",")
        .replace("X", ".")
    )


def buscar_columna(df, nombre):

    buscado = normalizar_encabezado(nombre)

    equivalencias = {
        normalizar_encabezado(col): col
        for col in df.columns
    }

    return equivalencias.get(buscado)


def validar_columnas(df, columnas, nombre_archivo):

    faltantes = [
        columna
        for columna in columnas
        if buscar_columna(df, columna) is None
    ]

    if faltantes:

        raise ValueError(
            f"En {nombre_archivo} faltan las columnas: "
            + ", ".join(faltantes)
        )


def obtener_columna(df, nombre):

    columna_real = buscar_columna(df, nombre)

    if columna_real is None:

        raise KeyError(
            f"No se encontró la columna '{nombre}'."
        )

    return columna_real


# ============================================================
# 4. DESCARGAR ARCHIVOS DESDE GITHUB
# ============================================================

@st.cache_data(ttl=60, show_spinner=False)
def descargar_precios():

    contenido = github_download_file(
        RUTA_PRECIOS
    )

    if contenido is None:

        raise FileNotFoundError(
            f"No se encontró {RUTA_PRECIOS} en GitHub."
        )

    return contenido


@st.cache_data(ttl=60, show_spinner=False)
def descargar_mrp():

    contenido = github_download_file(
        RUTA_MRP
    )

    if contenido is None:

        raise FileNotFoundError(
            f"No se encontró {RUTA_MRP} en GitHub."
        )

    return contenido


# ============================================================
# 5. CARGAR EXCEL SAP
# ============================================================

@st.cache_data(ttl=60, show_spinner=False)
def cargar_precios():

    contenido = descargar_precios()

    df = pd.read_excel(
        BytesIO(contenido),
        sheet_name=HOJA_PRECIOS,
        engine="openpyxl"
    )

    df.columns = [
        str(c).strip()
        for c in df.columns
    ]

    columnas_requeridas = [
        "Material",
        "Centro",
        "Clase de movimiento",
        "Ctd.en UM entrada",
        "Pedido",
        "Fecha contabiliz.",
        "Moneda",
        "Impte.mon.local",
        "Proveedor"
    ]

    validar_columnas(
        df,
        columnas_requeridas,
        "Excel SAP"
    )

    return df


# ============================================================
# 6. CARGAR DICCIONARIO MMPP
# ============================================================

@st.cache_data(ttl=60, show_spinner=False)
def cargar_diccionario_materiales():

    contenido = descargar_mrp()

    df = pd.read_excel(
        BytesIO(contenido),
        sheet_name=HOJA_MATERIALES,
        header=4,
        engine="openpyxl"
    )

    df.columns = [
        str(c).strip()
        for c in df.columns
    ]

    columnas_requeridas = [
        "Centro",
        "Material",
        "Descripción del material",
        "UM"
    ]

    validar_columnas(
        df,
        columnas_requeridas,
        HOJA_MATERIALES
    )

    df = df[
        columnas_requeridas
    ].copy()

    df["Centro"] = normalizar_centro(
        df["Centro"]
    )

    df["Material"] = (
        df["Material"].apply(normalizar_codigo)
    )

    df["Descripción del material"] = (
        df["Descripción del material"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    df["UM"] = (
        df["UM"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    # Catálogo de las tres plantas.
    # No depende de que existan compras SAP.

    df = df[
        df["Centro"].isin(CENTROS.values())
        & (df["Material"] != "")
    ].copy()

    df = df.drop_duplicates(
        subset=["Centro", "Material"],
        keep="first"
    )

    return df


# ============================================================
# 7. CARGAR PROVEEDORES VALIDADOS
# ============================================================

@st.cache_data(ttl=60, show_spinner=False)
def cargar_proveedores():

    contenido = descargar_mrp()

    df = pd.read_excel(
        BytesIO(contenido),
        sheet_name=HOJA_PROVEEDORES,
        header=4,
        engine="openpyxl"
    )

    df.columns = [
        str(c).strip()
        for c in df.columns
    ]

    columnas_requeridas = [
        "Centro",
        "Material",
        "Proveedor",
        "Acreedor"
    ]

    validar_columnas(
        df,
        columnas_requeridas,
        HOJA_PROVEEDORES
    )

    df = df[
        columnas_requeridas
    ].copy()

    df["Centro"] = normalizar_centro(
        df["Centro"]
    )

    df["Material"] = (
        df["Material"].apply(normalizar_codigo)
    )

    df["Acreedor"] = (
        df["Acreedor"].apply(normalizar_codigo)
    )

    df["Nombre proveedor"] = (
        df["Proveedor"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    df = df[
        df["Centro"].isin(CENTROS.values())
        & (df["Material"] != "")
        & (df["Acreedor"] != "")
        & (df["Nombre proveedor"] != "")
    ].copy()

    df = df.drop_duplicates(
        subset=[
            "Centro",
            "Material",
            "Acreedor"
        ],
        keep="first"
    )

    return df


# ============================================================
# 8. PREPARAR MOVIMIENTOS SAP 101 Y 102
# ============================================================

def preparar_movimientos(df):

    df = df.copy()

    df["Centro"] = normalizar_centro(
        df["Centro"]
    )

    df["Material"] = (
        df["Material"].apply(normalizar_codigo)
    )

    df["Codigo proveedor"] = (
        df["Proveedor"].apply(normalizar_codigo)
    )

    df["OC"] = (
        df["Pedido"].apply(normalizar_codigo)
    )

    if buscar_columna(df, "Descripción material"):

        col_descripcion = obtener_columna(
            df,
            "Descripción material"
        )

        df["Descripción Excel"] = (
            df[col_descripcion]
            .fillna("")
            .astype(str)
            .str.strip()
        )

    else:

        df["Descripción Excel"] = ""

    df["Moneda original"] = (
        df["Moneda"]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.upper()
    )

    df["Movimiento"] = convertir_numero(
        df["Clase de movimiento"]
    )

    df["Cantidad"] = convertir_numero(
        df["Ctd.en UM entrada"]
    )

    df["Importe local"] = convertir_numero(
        df["Impte.mon.local"]
    )

    df["Fecha"] = pd.to_datetime(
        df["Fecha contabiliz."],
        errors="coerce",
        dayfirst=True
    )

    # INCLUIR AMBOS MOVIMIENTOS: 101 Y 102.

    df = df[
        df["Movimiento"].isin([101, 102])
    ].copy()

    # Filtrar las tres plantas.

    df = df[
        df["Centro"].isin(CENTROS.values())
    ].copy()

    # No eliminar movimientos 102.
    # Tampoco eliminar cantidades negativas.
    # Se conservan los signos originales de SAP.

    df = df[
        (df["Material"] != "")
        & (df["OC"] != "")
        & (df["Fecha"].notna())
        & (df["Cantidad"].notna())
        & (df["Cantidad"] != 0)
    ].copy()

    # Precio unitario individual calculado con valor absoluto.
    # Esto permite comparar el precio de una compra y su reversa
    # sin transformar el precio unitario en un valor negativo.

    df["Precio unitario CLP"] = (
        df["Importe local"].abs()
        / df["Cantidad"].abs()
    )

    df.loc[
        df["Importe local"].isna()
        | (df["Importe local"] == 0)
        | (df["Precio unitario CLP"] <= 0),
        "Precio unitario CLP"
    ] = pd.NA

    return df


# ============================================================
# 9. CRUZAR MATERIALES Y PROVEEDORES
# ============================================================

def cruzar_maestros(
    datos,
    maestro_materiales,
    maestro_proveedores
):

    datos = datos.copy()

    # --------------------------------------------------------
    # CRUCE DE MATERIALES
    # Centro + código de material
    # --------------------------------------------------------

    datos = datos.merge(
        maestro_materiales[
            [
                "Centro",
                "Material",
                "Descripción del material",
                "UM"
            ]
        ],
        on=[
            "Centro",
            "Material"
        ],
        how="left",
        validate="many_to_one"
    )

    datos["Descripción"] = (
        datos["Descripción del material"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    # Si no se encuentra en el diccionario,
    # conservar descripción de SAP.

    datos.loc[
        datos["Descripción"] == "",
        "Descripción"
    ] = datos.loc[
        datos["Descripción"] == "",
        "Descripción Excel"
    ]

    datos["Descripción"] = (
        datos["Descripción"]
        .fillna("Descripción no disponible")
        .astype(str)
        .str.strip()
    )

    # --------------------------------------------------------
    # CRUCE DE PROVEEDORES
    # Centro + material + acreedor
    # --------------------------------------------------------

    proveedores = maestro_proveedores.rename(
        columns={
            "Acreedor": "Codigo proveedor"
        }
    )

    datos = datos.merge(
        proveedores[
            [
                "Centro",
                "Material",
                "Codigo proveedor",
                "Nombre proveedor"
            ]
        ],
        on=[
            "Centro",
            "Material",
            "Codigo proveedor"
        ],
        how="left",
        validate="many_to_one"
    )

    datos["Nombre proveedor"] = (
        datos["Nombre proveedor"].fillna(
            datos["Codigo proveedor"].apply(
                lambda x: (
                    f"Proveedor no encontrado ({x})"
                    if x
                    else "Proveedor sin código"
                )
            )
        )
    )

    return datos


# ============================================================
# 10. TOP 5 POR VARIACIÓN DE PRECIO
# ============================================================

def calcular_top5(datos):

    validos = datos.dropna(
        subset=["Precio unitario CLP"]
    ).copy()

    resultados = []

    for codigo, grupo in validos.groupby("Material"):

        if len(grupo) < 2:
            continue

        precio_minimo = grupo[
            "Precio unitario CLP"
        ].min()

        precio_maximo = grupo[
            "Precio unitario CLP"
        ].max()

        if pd.isna(precio_minimo) or precio_minimo <= 0:
            continue

        variacion = (
            (precio_maximo - precio_minimo)
            / precio_minimo
        ) * 100

        resultados.append({
            "Material": codigo,
            "Descripción": grupo["Descripción"].iloc[0],
            "Precio mínimo": precio_minimo,
            "Precio máximo": precio_maximo,
            "Variación (%)": variacion,
            "Número de movimientos": len(grupo)
        })

    if not resultados:
        return pd.DataFrame()

    return (
        pd.DataFrame(resultados)
        .sort_values(
            "Variación (%)",
            ascending=False
        )
        .head(5)
        .reset_index(drop=True)
    )


# ============================================================
# 11. EVOLUCIÓN MENSUAL
# ============================================================

def crear_grafico(datos, color):

    validos = datos.dropna(
        subset=["Importe local", "Cantidad"]
    ).copy()

    if validos.empty:
        return None

    validos["Periodo"] = (
        validos["Fecha"].dt.to_period("M")
    )

    # Se suman cantidades e importes con sus signos.
    # Las anulaciones compensan las entradas originales.

    mensual = (
        validos.groupby("Periodo")
        .agg(
            Importe_neto=("Importe local", "sum"),
            Cantidad_neta=("Cantidad", "sum"),
            Movimientos=("Movimiento", "count")
        )
        .reset_index()
    )

    # Evitar divisiones por cero cuando las anulaciones
    # compensan completamente las entradas del mes.

    mensual = mensual[
        (mensual["Cantidad_neta"].abs() > 0.000001)
        & (mensual["Importe_neto"].abs() > 0.000001)
    ].copy()

    if mensual.empty:
        return None

    mensual["Precio mensual CLP"] = (
        mensual["Importe_neto"]
        / mensual["Cantidad_neta"]
    )

    mensual["Precio mensual CLP"] = (
        mensual["Precio mensual CLP"].abs()
    )

    mensual["Fecha"] = (
        mensual["Periodo"].dt.to_timestamp()
    )

    mensual["Mes"] = (
        mensual["Fecha"].dt.month.map(MESES)
        + " "
        + mensual["Fecha"].dt.year.astype(str)
    )

    mensual = mensual.sort_values("Fecha")

    fig = px.line(
        mensual,
        x="Mes",
        y="Precio mensual CLP",
        markers=True,
        custom_data=[
            "Movimientos",
            "Cantidad_neta"
        ],
        labels={
            "Mes": "Mes",
            "Precio mensual CLP": "Precio unitario promedio (CLP)"
        }
    )

    fig.update_traces(
        mode="lines+markers",
        line=dict(
            color=color,
            width=3
        ),
        marker=dict(size=9),
        hovertemplate=(
            "<b>%{x}</b><br>"
            "Precio promedio: $%{y:,.0f}<br>"
            "Movimientos considerados: %{customdata[0]}<br>"
            "Cantidad neta: %{customdata[1]:,.2f}"
            "<extra></extra>"
        )
    )

    fig.update_layout(
        height=420,
        plot_bgcolor="white",
        paper_bgcolor="white",
        hovermode="x unified",
        showlegend=False,
        margin=dict(
            l=20,
            r=20,
            t=35,
            b=25
        ),
        xaxis_title="Mes",
        yaxis_title="Precio unitario promedio (CLP)"
    )

    fig.update_yaxes(
        tickformat="$,.0f",
        gridcolor="#E2E8F0"
    )

    return fig


# ============================================================
# 12. TABLA DE ÓRDENES DE COMPRA
# ============================================================

def crear_tabla_compras(datos):

    columnas = [
        "Fecha",
        "Movimiento",
        "OC",
        "Codigo proveedor",
        "Nombre proveedor",
        "Moneda original",
        "Cantidad",
        "Importe local",
        "Precio unitario CLP"
    ]

    tabla = datos[columnas].copy()

    tabla = tabla.rename(
        columns={
            "Fecha": "Fecha de contabilización",
            "Movimiento": "Clase de movimiento",
            "OC": "Orden de compra",
            "Codigo proveedor": "Código proveedor",
            "Nombre proveedor": "Proveedor",
            "Moneda original": "Moneda original",
            "Cantidad": "Cantidad",
            "Importe local": "Importe local (CLP)",
            "Precio unitario CLP": "Precio unitario (CLP)"
        }
    )

    tabla = tabla.sort_values(
        "Fecha de contabilización",
        ascending=False
    )

    tabla["Fecha de contabilización"] = (
        tabla["Fecha de contabilización"]
        .dt.strftime("%d-%m-%Y")
    )

    tabla["Cantidad"] = (
        tabla["Cantidad"]
        .apply(lambda x: formato_numero(x, 2))
    )

    tabla["Importe local (CLP)"] = (
        tabla["Importe local (CLP)"]
        .apply(formato_clp)
    )

    tabla["Precio unitario (CLP)"] = (
        tabla["Precio unitario (CLP)"]
        .apply(formato_clp)
    )

    return tabla


# ============================================================
# 13. ENCABEZADO
# ============================================================

st.title("📈 Evolución de precios")

st.markdown(
    '<div class="subtitulo">'
    'Análisis de variaciones y evolución mensual '
    'de precios de materias primas por planta.'
    '</div>',
    unsafe_allow_html=True
)


# ============================================================
# 14. ACTUALIZAR INFORMACIÓN
# ============================================================

col_actualizar, col_info = st.columns([1, 3])

with col_actualizar:

    if st.button(
        "🔄 Actualizar datos",
        use_container_width=True
    ):

        st.cache_data.clear()
        st.rerun()


# ============================================================
# 15. CARGAR ARCHIVOS
# ============================================================

try:

    with st.spinner("Cargando archivos desde GitHub..."):

        precios_originales = cargar_precios()

        maestro_materiales = (
            cargar_diccionario_materiales()
        )

        maestro_proveedores = (
            cargar_proveedores()
        )

except Exception as error:

    st.error(
        f"No fue posible cargar los archivos: {error}"
    )

    st.stop()


# ============================================================
# 16. PREPARAR INFORMACIÓN
# ============================================================

try:

    datos = preparar_movimientos(
        precios_originales
    )

    datos = cruzar_maestros(
        datos,
        maestro_materiales,
        maestro_proveedores
    )

except Exception as error:

    st.error(
        f"Error al preparar los datos: {error}"
    )

    st.stop()


# ============================================================
# 17. SELECCIÓN DE PLANTA
# ============================================================

st.divider()

st.subheader("Seleccionar planta")

if "planta_evolucion" not in st.session_state:

    st.session_state["planta_evolucion"] = "Río Loa"

col1, col2, col3 = st.columns(3)

with col1:

    if st.button(
        "RÍO LOA",
        key="planta_rio_loa",
        use_container_width=True
    ):

        st.session_state["planta_evolucion"] = "Río Loa"

with col2:

    if st.button(
        "PRILLEX",
        key="planta_prillex",
        use_container_width=True
    ):

        st.session_state["planta_evolucion"] = "Prillex"

with col3:

    if st.button(
        "PUNTA TEATINOS",
        key="planta_punta_teatinos",
        use_container_width=True
    ):

        st.session_state["planta_evolucion"] = "Punta Teatinos"


planta = st.session_state["planta_evolucion"]
centro = PLANTAS[planta]["centro"]
color = PLANTAS[planta]["color"]


# ============================================================
# 18. FILTRAR POR PLANTA
# ============================================================

datos_planta = datos[
    datos["Centro"] == centro
].copy()


# ============================================================
# 19. CATÁLOGO COMPLETO DE DICCIONARIO MMPP
# ============================================================

# Esta es la fuente principal del catálogo.
# No se eliminan materiales por no tener compras.

catalogo_planta = maestro_materiales[
    maestro_materiales["Centro"] == centro
].copy()

catalogo_planta = catalogo_planta.rename(
    columns={
        "Descripción del material": "Descripción"
    }
)

catalogo_planta = catalogo_planta[
    [
        "Centro",
        "Material",
        "Descripción",
        "UM"
    ]
].copy()

catalogo_planta["Material"] = (
    catalogo_planta["Material"].apply(normalizar_codigo)
)

catalogo_planta["Descripción"] = (
    catalogo_planta["Descripción"]
    .fillna("Descripción no disponible")
    .astype(str)
    .str.strip()
)

catalogo_planta["UM"] = (
    catalogo_planta["UM"]
    .fillna("")
    .astype(str)
    .str.strip()
)

catalogo_planta = catalogo_planta[
    catalogo_planta["Material"] != ""
].drop_duplicates(
    subset=["Centro", "Material"],
    keep="first"
)

catalogo_planta = catalogo_planta.sort_values(
    "Descripción"
).reset_index(drop=True)


# ============================================================
# 20. ENCABEZADO DE PLANTA
# ============================================================

st.markdown(
    f"""
    <div class="plant-header"
         style="background:linear-gradient(110deg,{color},#173B65);">

        <div class="plant-header-label">
            ANÁLISIS DE EVOLUCIÓN DE PRECIOS
        </div>

        <div class="plant-header-title">
            {planta.upper()}
        </div>

        <div class="plant-header-subtitle">
            Centro SAP: {centro}
        </div>

    </div>
    """,
    unsafe_allow_html=True
)


# ============================================================
# 21. INDICADORES GENERALES
# ============================================================

total_catalogo = catalogo_planta["Material"].nunique()

materiales_con_compra = datos_planta[
    "Material"
].nunique()

ordenes_compra = datos_planta[
    "OC"
].nunique()

registros_compra = len(datos_planta)

k1, k2, k3, k4 = st.columns(4)

k1.metric(
    "Materias primas en MRP",
    total_catalogo
)

k2.metric(
    "Materias primas con movimientos",
    materiales_con_compra
)

k3.metric(
    "Órdenes de compra",
    ordenes_compra
)

k4.metric(
    "Movimientos SAP 101 y 102",
    registros_compra
)


# ============================================================
# 22. DIAGNÓSTICO DE REGISTROS
# ============================================================

with st.expander("Verificación de registros cargados"):

    diagnostico = []

    for nombre, info in PLANTAS.items():

        centro_actual = info["centro"]

        registros = datos[
            datos["Centro"] == centro_actual
        ]

        catalogo = maestro_materiales[
            maestro_materiales["Centro"] == centro_actual
        ]

        movimientos_101 = registros[
            registros["Movimiento"] == 101
        ]

        movimientos_102 = registros[
            registros["Movimiento"] == 102
        ]

        precios_validos = registros.dropna(
            subset=["Precio unitario CLP"]
        )

        diagnostico.append({
            "Planta": nombre,
            "Centro": centro_actual,
            "Materiales en Diccionario MMPP": catalogo[
                "Material"
            ].nunique(),
            "Movimientos 101": len(movimientos_101),
            "Movimientos 102": len(movimientos_102),
            "Total movimientos": len(registros),
            "Materiales con precios": precios_validos[
                "Material"
            ].nunique()
        })

    st.dataframe(
        pd.DataFrame(diagnostico),
        use_container_width=True,
        hide_index=True
    )


# ============================================================
# 23. TOP 5
# ============================================================

st.divider()

st.subheader(
    "Top 5 materias primas con mayor variación de precios"
)

st.caption(
    "Variación calculada entre el precio unitario mínimo "
    "y máximo de cada material, considerando movimientos 101 y 102."
)

top5 = calcular_top5(
    datos_planta
)

if top5.empty:

    st.info(
        "No existen suficientes precios válidos "
        "para calcular el Top 5 de esta planta."
    )

else:

    tabla_top5 = top5.copy()

    tabla_top5.insert(
        0,
        "N°",
        range(1, len(tabla_top5) + 1)
    )

    tabla_top5["Precio mínimo"] = (
        tabla_top5["Precio mínimo"].apply(formato_clp)
    )

    tabla_top5["Precio máximo"] = (
        tabla_top5["Precio máximo"].apply(formato_clp)
    )

    tabla_top5["Variación (%)"] = (
        tabla_top5["Variación (%)"].apply(
            lambda x: f"{x:.2f}%"
        )
    )

    st.dataframe(
        tabla_top5[
            [
                "N°",
                "Material",
                "Descripción",
                "Precio mínimo",
                "Precio máximo",
                "Variación (%)",
                "Número de movimientos"
            ]
        ],
        use_container_width=True,
        hide_index=True
    )


# ============================================================
# 24. BUSCADOR Y SELECTOR
# ============================================================

st.divider()

st.subheader(
    "Análisis individual de materias primas"
)

st.caption(
    "El selector muestra todas las materias primas de "
    "Diccionario MMPP, tengan o no compras registradas."
)

catalogo_planta["Etiqueta"] = (
    catalogo_planta["Material"]
    + " -- "
    + catalogo_planta["Descripción"]
)

col_busqueda, col_selector = st.columns([1, 2])

with col_busqueda:

    busqueda = st.text_input(
        "Buscar",
        placeholder="Buscar",
        key=f"buscar_material_{centro}"
    )


catalogo_filtrado = catalogo_planta.copy()

if busqueda.strip():

    termino = busqueda.strip()

    catalogo_filtrado = catalogo_filtrado[
        catalogo_filtrado["Material"].str.contains(
            termino,
            case=False,
            na=False,
            regex=False
        )
        |
        catalogo_filtrado["Descripción"].str.contains(
            termino,
            case=False,
            na=False,
            regex=False
        )
    ]


if catalogo_filtrado.empty:

    st.warning(
        "No se encontraron materias primas con esa búsqueda."
    )

    st.stop()


with col_selector:

    seleccion = st.selectbox(
        "Seleccionar materia prima",
        options=catalogo_filtrado["Etiqueta"].tolist(),
        key=f"selector_material_{centro}_{busqueda}"
    )


material_seleccionado = catalogo_filtrado[
    catalogo_filtrado["Etiqueta"] == seleccion
].iloc[0]

codigo = material_seleccionado["Material"]
descripcion = material_seleccionado["Descripción"]
um = material_seleccionado["UM"]


# ============================================================
# 25. FILTRAR MATERIAL SELECCIONADO
# ============================================================

# Se utiliza centro y código.
# La descripción nunca determina si un material se conserva.

datos_material = datos_planta[
    datos_planta["Material"] == codigo
].copy()

datos_material = datos_material.sort_values(
    "Fecha"
).reset_index(drop=True)


st.divider()

st.markdown(
    f"### {descripcion}"
)

st.caption(
    f"Código de material: {codigo}"
    + (f" | Unidad de medida: {um}" if um else "")
)


# ============================================================
# 26. INDICADORES DE PRECIO
# ============================================================

precios_material = datos_material.dropna(
    subset=["Precio unitario CLP"]
).copy()

if precios_material.empty:

    st.warning(
        "Esta materia prima está registrada en Diccionario MMPP, "
        "pero no tiene precios válidos en los movimientos SAP. "
        "Se mantiene disponible en el catálogo."
    )

else:

    precio_minimo = precios_material[
        "Precio unitario CLP"
    ].min()

    precio_maximo = precios_material[
        "Precio unitario CLP"
    ].max()

    variacion_material = (
        (precio_maximo - precio_minimo)
        / precio_minimo
    ) * 100 if precio_minimo > 0 else 0

    a, b, c = st.columns(3)

    a.metric(
        "Precio mínimo",
        formato_clp(precio_minimo)
    )

    b.metric(
        "Precio máximo",
        formato_clp(precio_maximo)
    )

    c.metric(
        "Variación",
        f"{variacion_material:.2f}%"
    )


    # ========================================================
    # 27. GRÁFICO INDIVIDUAL
    # ========================================================

    st.divider()

    st.subheader(
        "Evolución mensual de precios"
    )

    st.caption(
        "Precio unitario promedio mensual. "
        "Los movimientos 101 y 102 se compensan mediante "
        "sus cantidades e importes con signo."
    )

    grafico = crear_grafico(
        precios_material,
        color
    )

    if grafico is not None:

        st.plotly_chart(
            grafico,
            use_container_width=True
        )

    else:

        st.info(
            "No es posible calcular un precio mensual neto. "
            "Las entradas y anulaciones pueden haberse compensado "
            "completamente durante los meses disponibles."
        )


# ============================================================
# 28. TABLA DE ÓRDENES DE COMPRA
# ============================================================

st.divider()

st.subheader(
    "Detalle de órdenes de compra"
)

if datos_material.empty:

    st.info(
        "No existen movimientos 101 o 102 registrados "
        "para esta materia prima en el Excel SAP. "
        "La materia prima permanece disponible en el selector."
    )

else:

    tabla_compras = crear_tabla_compras(
        datos_material
    )

    st.dataframe(
        tabla_compras,
        use_container_width=True,
        hide_index=True
    )

    csv = tabla_compras.to_csv(
        index=False
    ).encode("utf-8-sig")

    st.download_button(
        label="⬇️ Descargar detalle de compras",
        data=csv,
        file_name=f"compras_{centro}_{codigo}.csv",
        mime="text/csv",
        key=f"descargar_{centro}_{codigo}"
    )


# ============================================================
# 29. PROVEEDORES SIN COINCIDENCIA
# ============================================================

proveedores_sin_match = datos_planta[
    datos_planta["Nombre proveedor"].str.startswith(
        "Proveedor no encontrado",
        na=False
    )
][
    [
        "Centro",
        "Material",
        "Codigo proveedor"
    ]
].drop_duplicates()


if not proveedores_sin_match.empty:

    with st.expander(
        "Revisar proveedores sin coincidencia en el MRP"
    ):

        st.warning(
            "Estos códigos de proveedor no encontraron "
            "coincidencia en Prov  Valid para el centro, "
            "material y acreedor correspondientes."
        )

        st.dataframe(
            proveedores_sin_match.rename(
                columns={
                    "Centro": "Centro SAP",
                    "Material": "Código material",
                    "Codigo proveedor": "Código proveedor SAP"
                }
            ),
            use_container_width=True,
            hide_index=True
        )


# ============================================================
# 30. PIE DE PÁGINA
# ============================================================

st.markdown(
    f"""
    <div style="
        text-align:center;
        color:#8492A6;
        font-size:12px;
        margin-top:45px;
        padding:15px;
    ">
        ENAEX CHILE | EVOLUCIÓN DE PRECIOS
        | {planta.upper()}
    </div>
    """,
    unsafe_allow_html=True
)
