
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
    padding: 22px;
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

.material-title {
    font-size: 21px;
    font-weight: 700;
    margin-top: 15px;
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


def normalizar_nombre(valor):

    if pd.isna(valor):
        return ""

    texto = str(valor).strip().upper()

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

    nombre_normalizado = normalizar_encabezado(nombre)

    columnas = {
        normalizar_encabezado(c): c
        for c in df.columns
    }

    return columnas.get(nombre_normalizado)


def validar_columnas(df, columnas, nombre_archivo):

    faltantes = [
        columna
        for columna in columnas
        if buscar_columna(df, columna) is None
    ]

    if faltantes:

        raise ValueError(
            f"En {nombre_archivo} faltan estas columnas: "
            + ", ".join(faltantes)
        )


# ============================================================
# 4. DESCARGA DE ARCHIVOS DESDE GITHUB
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
# 5. CARGAR EXCEL DE PRECIOS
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
        "Descripción material",
        "Pedido",
        "Fecha contabiliz.",
        "Moneda",
        "Impte.mon.local",
        "Proveedor"
    ]

    validar_columnas(
        df,
        columnas_requeridas,
        "Excel de precios"
    )

    return df


# ============================================================
# 6. CARGAR DICCIONARIO DE MATERIAS PRIMAS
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
        df["UM"].fillna("").astype(str).str.strip()
    )

    df = df[
        df["Centro"].isin(
            [p["centro"] for p in PLANTAS.values()]
        )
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
        df["Centro"].isin(
            [p["centro"] for p in PLANTAS.values()]
        )
        & (df["Material"] != "")
        & (df["Acreedor"] != "")
        & (df["Nombre proveedor"] != "")
    ].copy()

    # Un mismo material puede tener más de un proveedor.
    # Se conserva la combinación centro-material-acreedor.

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
# 8. PREPARAR MOVIMIENTOS SAP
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

    df["Descripción Excel"] = (
        df["Descripción material"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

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

    # Solo movimientos de entrada 101.
    # Los movimientos 102 son anulaciones.

    df = df[
        df["Movimiento"] == 101
    ].copy()

    # Solo centros de las tres plantas.

    df = df[
        df["Centro"].isin(
            [p["centro"] for p in PLANTAS.values()]
        )
    ].copy()

    # No exigir importe positivo aquí:
    # se conservan los registros y luego se separan
    # los que tienen precio válido.

    df = df.dropna(
        subset=[
            "Material",
            "Fecha",
            "Cantidad",
            "OC"
        ]
    )

    df = df[
        (df["Material"] != "")
        & (df["Cantidad"] > 0)
    ].copy()

    # Precio unitario en CLP utilizando importe local SAP.

    df["Precio unitario CLP"] = (
        df["Importe local"] / df["Cantidad"]
    )

    df.loc[
        (df["Importe local"] <= 0)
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

    # Si el diccionario no tiene el material,
    # conservar la descripción de SAP.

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
# 10. CONSTRUIR TOP 5
# ============================================================

def calcular_top5(datos):

    validos = datos.dropna(
        subset=["Precio unitario CLP"]
    ).copy()

    resultados = []

    for codigo, grupo in validos.groupby("Material"):

        precio_minimo = grupo[
            "Precio unitario CLP"
        ].min()

        precio_maximo = grupo[
            "Precio unitario CLP"
        ].max()

        if precio_minimo <= 0:
            continue

        if precio_minimo == precio_maximo:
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
            "Número de compras": len(grupo)
        })

    if not resultados:
        return pd.DataFrame()

    resultado = pd.DataFrame(resultados)

    return (
        resultado
        .sort_values(
            "Variación (%)",
            ascending=False
        )
        .head(5)
        .reset_index(drop=True)
    )


# ============================================================
# 11. GRÁFICO MENSUAL
# ============================================================

def crear_grafico(datos, color):

    validos = datos.dropna(
        subset=["Precio unitario CLP"]
    ).copy()

    if validos.empty:
        return None

    validos["Periodo"] = (
        validos["Fecha"].dt.to_period("M")
    )

    mensual = (
        validos.groupby("Periodo")
        .agg(
            Importe=("Importe local", "sum"),
            Cantidad=("Cantidad", "sum"),
            Compras=("OC", "count")
        )
        .reset_index()
    )

    mensual["Precio mensual CLP"] = (
        mensual["Importe"] / mensual["Cantidad"]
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
            "Compras",
            "Cantidad"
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
            "Registros de compra: %{customdata[0]}<br>"
            "Cantidad: %{customdata[1]:,.2f}"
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
# 12. CONSTRUIR TABLA DE COMPRAS
# ============================================================

def crear_tabla_compras(datos):

    columnas = [
        "Fecha",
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
            "OC": "Orden de compra",
            "Codigo proveedor": "Código proveedor",
            "Nombre proveedor": "Proveedor",
            "Moneda original": "Moneda original",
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
# 13. ENCABEZADO DEL PANEL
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
# 15. CARGAR INFORMACIÓN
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
# 16. PREPARAR Y CRUZAR INFORMACIÓN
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


if datos.empty:

    st.warning(
        "No se encontraron movimientos de entrada válidos "
        "para las tres plantas."
    )

    st.stop()


# ============================================================
# 17. DIAGNÓSTICO DE CARGA POR PLANTA
# ============================================================

with st.expander("Verificación de registros cargados"):

    diagnostico = []

    for nombre, info in PLANTAS.items():

        centro_actual = info["centro"]

        registros = datos[
            datos["Centro"] == centro_actual
        ]

        precios_validos = registros.dropna(
            subset=["Precio unitario CLP"]
        )

        diagnostico.append({
            "Planta": nombre,
            "Centro": centro_actual,
            "Movimientos 101": len(registros),
            "Materiales encontrados": registros[
                "Material"
            ].nunique(),
            "Materiales con precio": precios_validos[
                "Material"
            ].nunique(),
            "Proveedores sin coincidencia": registros[
                "Nombre proveedor"
            ].str.startswith(
                "Proveedor no encontrado",
                na=False
            ).sum()
        })

    st.dataframe(
        pd.DataFrame(diagnostico),
        use_container_width=True,
        hide_index=True
    )

    st.caption(
        "Esta tabla permite comprobar cuántos registros "
        "se están recuperando por cada centro SAP."
    )


# ============================================================
# 18. SELECCIÓN DE PLANTA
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
# 19. FILTRAR POR PLANTA
# ============================================================

datos_planta = datos[
    datos["Centro"] == centro
].copy()

catalogo_planta = maestro_materiales[
    maestro_materiales["Centro"] == centro
].copy()


# Agregar materiales que aparezcan en SAP,
# aunque no estén en el diccionario del MRP.

materiales_sap = datos_planta[
    ["Centro", "Material", "Descripción"]
].drop_duplicates(
    subset=["Centro", "Material"]
)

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
]

catalogo_planta = pd.concat(
    [
        catalogo_planta,
        materiales_sap.assign(UM="")
    ],
    ignore_index=True
)

catalogo_planta = catalogo_planta.drop_duplicates(
    subset=["Centro", "Material"],
    keep="first"
)

catalogo_planta["Descripción"] = (
    catalogo_planta["Descripción"]
    .fillna("")
    .astype(str)
    .str.strip()
)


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

materiales_con_compra = datos_planta[
    "Material"
].nunique()

ordenes_compra = datos_planta[
    "OC"
].nunique()

registros_compra = len(datos_planta)

k1, k2, k3 = st.columns(3)

k1.metric(
    "Materias primas con compras",
    materiales_con_compra
)

k2.metric(
    "Órdenes de compra",
    ordenes_compra
)

k3.metric(
    "Registros SAP",
    registros_compra
)


# ============================================================
# 22. TOP 5 DE MAYOR VARIACIÓN
# ============================================================

st.divider()

st.subheader(
    "Top 5 materias primas con mayor variación de precios"
)

st.caption(
    "Variación calculada entre el precio unitario mínimo "
    "y máximo registrado para cada código de material."
)

top5 = calcular_top5(
    datos_planta
)

if top5.empty:

    st.info(
        "No hay suficientes precios válidos para calcular "
        "el Top 5 de esta planta."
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
                "Número de compras"
            ]
        ],
        use_container_width=True,
        hide_index=True
    )


# ============================================================
# 23. BUSCADOR DE MATERIAS PRIMAS
# ============================================================

st.divider()

st.subheader(
    "Análisis individual de materias primas"
)

st.caption(
    "Busca por código o nombre y selecciona la materia prima "
    "para revisar sus precios y órdenes de compra."
)

catalogo_planta = catalogo_planta[
    catalogo_planta["Material"] != ""
].copy()

catalogo_planta = catalogo_planta.sort_values(
    "Descripción"
).reset_index(drop=True)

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

    catalogo_filtrado = catalogo_filtrado[
        catalogo_filtrado["Material"].str.contains(
            busqueda.strip(),
            case=False,
            na=False,
            regex=False
        )
        |
        catalogo_filtrado["Descripción"].str.contains(
            busqueda.strip(),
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
# 24. FILTRAR MATERIAL SELECCIONADO
# ============================================================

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
# 25. INDICADORES DEL MATERIAL
# ============================================================

precios_material = datos_material.dropna(
    subset=["Precio unitario CLP"]
).copy()

if precios_material.empty:

    st.warning(
        "Esta materia prima está registrada en el MRP, "
        "pero no tiene compras con precios válidos "
        "en el archivo SAP."
    )

else:

    precio_minimo = precios_material[
        "Precio unitario CLP"
    ].min()

    precio_maximo = precios_material[
        "Precio unitario CLP"
    ].max()

    variacion = (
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
        f"{variacion:.2f}%"
    )


    # ========================================================
    # 26. GRÁFICO INDIVIDUAL
    # ========================================================

    st.divider()

    st.subheader(
        "Evolución mensual de precios"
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
            "No hay datos suficientes para construir el gráfico."
        )


# ============================================================
# 27. TABLA DE ÓRDENES DE COMPRA
# ============================================================

st.divider()

st.subheader(
    "Detalle de órdenes de compra"
)

if datos_material.empty:

    st.info(
        "No existen órdenes de compra registradas "
        "para esta materia prima en el archivo SAP."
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
# 28. PROVEEDORES SIN COINCIDENCIA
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
            "coincidencia en Prov  Valid para el centro "
            "y material correspondiente."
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
# 29. PIE DE PÁGINA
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
