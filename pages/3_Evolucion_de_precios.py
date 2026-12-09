import streamlit as st
import pandas as pd
import plotly.express as px

from io import BytesIO
from modules.github_storage import github_download_file


# ============================================================
# 1. CONFIGURACIÓN
# ============================================================

st.set_page_config(
    page_title="Evolución de precios",
    page_icon="📈",
    layout="wide"
)

RUTA_PRECIOS = "data/Precios/precios.xlsx"
RUTA_MRP = "data/MRP/Planificacion_MRP.xlsm"

HOJA_PRECIOS = "Data"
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
    margin-bottom: 20px;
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
    font-size: 28px;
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
        serie.fillna("")
        .astype(str)
        .str.strip()
        .str.upper()
    )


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


def validar_columnas(df, requeridas, nombre):

    faltantes = [
        columna
        for columna in requeridas
        if columna not in df.columns
    ]

    if faltantes:

        raise ValueError(
            f"En {nombre} faltan las columnas: "
            + ", ".join(faltantes)
        )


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
# 5. CARGAR EXCEL DE MOVIMIENTOS SAP
# ============================================================

@st.cache_data(ttl=60, show_spinner=False)
def cargar_excel_precios():

    contenido = descargar_precios()

    df = pd.read_excel(
        BytesIO(contenido),
        sheet_name=HOJA_PRECIOS,
        engine="openpyxl"
    )

    df.columns = [
        str(columna).strip()
        for columna in df.columns
    ]

    requeridas = [
        "Material",
        "Centro",
        "Clase de movimiento",
        "Un.medida de entrada",
        "Ctd.en UM entrada",
        "Descripción material",
        "Nombre 1",
        "Almacén",
        "Texto clase de mov.",
        "Pedido",
        "Documento material",
        "Lote",
        "Fecha contabiliz.",
        "Moneda",
        "Impte.mon.local",
        "Proveedor",
        "Referencia"
    ]

    validar_columnas(
        df,
        requeridas,
        "Excel SAP"
    )

    return df


# ============================================================
# 6. CARGAR PROVEEDORES DESDE PROV VALID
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
        str(columna).strip()
        for columna in df.columns
    ]

    requeridas = [
        "Centro",
        "Material",
        "Proveedor",
        "Acreedor"
    ]

    validar_columnas(
        df,
        requeridas,
        HOJA_PROVEEDORES
    )

    df = df[
        requeridas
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
        (df["Centro"] != "")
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
# 7. PREPARAR MOVIMIENTOS SAP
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

    df["Moneda original"] = (
        df["Moneda"]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.upper()
    )

    # Se conservan ambos movimientos.
    # No se eliminan las anulaciones ni sus signos.

    df = df[
        df["Movimiento"].isin([101, 102])
        & df["Centro"].isin(
            [info["centro"] for info in PLANTAS.values()]
        )
        & (df["Material"] != "")
    ].copy()

    # Precio unitario individual.
    # Se calcula con valores absolutos para que el precio
    # de una reversa no aparezca como un precio negativo.

    df["Precio unitario CLP"] = pd.NA

    validos = (
        df["Cantidad"].notna()
        & (df["Cantidad"] != 0)
        & df["Importe local"].notna()
        & (df["Importe local"] != 0)
    )

    df.loc[
        validos,
        "Precio unitario CLP"
    ] = (
        df.loc[validos, "Importe local"].abs()
        / df.loc[validos, "Cantidad"].abs()
    )

    df["Planta"] = df["Centro"].map({
        info["centro"]: nombre
        for nombre, info in PLANTAS.items()
    })

    return df


# ============================================================
# 8. CRUZAR PROVEEDORES
# ============================================================

def cruzar_proveedores(datos, proveedores):

    datos = datos.copy()

    proveedores = proveedores.rename(
        columns={
            "Acreedor": "Codigo proveedor"
        }
    )

    # Primer cruce: centro + material + código proveedor.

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

    # Segundo cruce de respaldo:
    # centro + acreedor, solamente si identifica
    # un único nombre de proveedor en ese centro.

    mapa_respaldo = (
        proveedores[
            [
                "Centro",
                "Codigo proveedor",
                "Nombre proveedor"
            ]
        ]
        .drop_duplicates()
        .groupby(
            ["Centro", "Codigo proveedor"]
        )["Nombre proveedor"]
        .agg(
            lambda x: (
                x.iloc[0]
                if x.nunique() == 1
                else None
            )
        )
        .reset_index()
    )

    mapa_respaldo = mapa_respaldo.rename(
        columns={
            "Nombre proveedor": "Proveedor respaldo"
        }
    )

    datos = datos.merge(
        mapa_respaldo,
        on=[
            "Centro",
            "Codigo proveedor"
        ],
        how="left",
        validate="many_to_one"
    )

    datos["Nombre proveedor"] = (
        datos["Nombre proveedor"]
        .fillna(datos["Proveedor respaldo"])
    )

    datos["Nombre proveedor"] = (
        datos["Nombre proveedor"].fillna(
            datos["Codigo proveedor"].apply(
                lambda codigo: (
                    f"Proveedor no encontrado ({codigo})"
                    if codigo
                    else "Proveedor sin código"
                )
            )
        )
    )

    datos = datos.drop(
        columns=["Proveedor respaldo"],
        errors="ignore"
    )

    return datos


# ============================================================
# 9. CATÁLOGO DE MATERIAS PRIMAS DESDE EL EXCEL SAP
# ============================================================

def construir_catalogo(datos_originales):

    catalogo = datos_originales.copy()

    catalogo["Centro"] = normalizar_centro(
        catalogo["Centro"]
    )

    catalogo["Material"] = (
        catalogo["Material"].apply(normalizar_codigo)
    )

    catalogo["Descripción material"] = (
        catalogo["Descripción material"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    catalogo["UM"] = (
        catalogo["Un.medida de entrada"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    # El catálogo se construye desde TODOS los registros
    # del Excel SAP, no desde los movimientos filtrados.
    # Así no depende de que exista un precio válido.

    catalogo = catalogo[
        catalogo["Centro"].isin(
            [info["centro"] for info in PLANTAS.values()]
        )
        & (catalogo["Material"] != "")
    ].copy()

    catalogo = (
        catalogo.sort_values(
            ["Centro", "Material", "Descripción material"]
        )
        .drop_duplicates(
            subset=["Centro", "Material"],
            keep="first"
        )
    )

    catalogo["Etiqueta"] = (
        catalogo["Material"]
        + " -- "
        + catalogo["Descripción material"]
    )

    return catalogo[
        [
            "Centro",
            "Material",
            "Descripción material",
            "UM",
            "Etiqueta"
        ]
    ].reset_index(drop=True)


# ============================================================
# 10. CALCULAR PRECIOS MENSUALES
# ============================================================

def calcular_precios_mensuales(datos):

    df = datos.copy()

    # Para el análisis mensual se requieren fecha,
    # cantidad e importe válidos.

    df = df.dropna(
        subset=[
            "Fecha",
            "Cantidad",
            "Importe local"
        ]
    ).copy()

    if df.empty:
        return pd.DataFrame()

    df["Periodo"] = (
        df["Fecha"].dt.to_period("M")
    )

    # Se suman importes y cantidades conservando signos.
    # Las anulaciones 102 compensan las entradas 101.

    mensual = (
        df.groupby(
            [
                "Centro",
                "Material",
                "Descripción material",
                "Periodo"
            ],
            dropna=False
        )
        .agg(
            Importe neto=("Importe local", "sum"),
            Cantidad neta=("Cantidad", "sum"),
            Movimientos=("Movimiento", "count")
        )
        .reset_index()
    )

    mensual = mensual[
        mensual["Cantidad neta"].abs() > 0.000001
    ].copy()

    mensual["Precio CLP"] = (
        mensual["Importe neto"].abs()
        / mensual["Cantidad neta"].abs()
    )

    mensual = mensual[
        mensual["Precio CLP"].notna()
        & (mensual["Precio CLP"] > 0)
    ].copy()

    mensual["Fecha mes"] = (
        mensual["Periodo"].dt.to_timestamp()
    )

    mensual["Mes"] = (
        mensual["Fecha mes"].dt.month.map(MESES)
        + " "
        + mensual["Fecha mes"].dt.year.astype(str)
    )

    return mensual.sort_values(
        "Fecha mes"
    ).reset_index(drop=True)


# ============================================================
# 11. CALCULAR TOP 5 POR VARIACIÓN MÍNIMO-MÁXIMO
# ============================================================

def calcular_top5(mensual):

    if mensual.empty:
        return pd.DataFrame()

    resultados = []

    for material, grupo in mensual.groupby("Material"):

        grupo = grupo.sort_values("Fecha mes")

        # Se necesitan al menos dos meses con precios válidos.

        if grupo["Precio CLP"].nunique() < 2:
            continue

        minimo = grupo["Precio CLP"].min()
        maximo = grupo["Precio CLP"].max()

        if pd.isna(minimo) or minimo <= 0:
            continue

        variacion = (
            (maximo - minimo) / minimo
        ) * 100

        resultados.append({
            "Material": material,
            "Descripción": grupo[
                "Descripción material"
            ].iloc[0],
            "Precio mínimo": minimo,
            "Precio máximo": maximo,
            "Variación (%)": variacion,
            "Meses con información": len(grupo)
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
# 12. GRÁFICO DE EVOLUCIÓN
# ============================================================

def crear_grafico(mensual, color):

    if mensual.empty:
        return None

    fig = px.line(
        mensual,
        x="Mes",
        y="Precio CLP",
        markers=True,
        custom_data=[
            "Movimientos",
            "Cantidad neta"
        ],
        labels={
            "Mes": "Mes",
            "Precio CLP": "Precio unitario promedio (CLP)"
        }
    )

    fig.update_traces(
        mode="lines+markers",
        line=dict(
            color=color,
            width=3
        ),
        marker=dict(
            size=9
        ),
        hovertemplate=(
            "<b>%{x}</b><br>"
            "Precio unitario: $%{y:,.0f}<br>"
            "Movimientos considerados: %{customdata[0]}<br>"
            "Cantidad neta: %{customdata[1]:,.2f}"
            "<extra></extra>"
        )
    )

    fig.update_layout(
        height=430,
        plot_bgcolor="white",
        paper_bgcolor="white",
        hovermode="x unified",
        showlegend=False,
        margin=dict(
            l=20,
            r=20,
            t=30,
            b=20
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
# 13. TABLA DE ÓRDENES DE COMPRA
# ============================================================

def construir_tabla_compras(datos):

    columnas = [
        "Fecha",
        "Centro",
        "Material",
        "Descripción material",
        "Movimiento",
        "OC",
        "Documento material",
        "Nombre proveedor",
        "Cantidad",
        "Un.medida de entrada",
        "Precio unitario CLP",
        "Moneda original",
        "Importe local",
        "Almacén",
        "Lote",
        "Referencia"
    ]

    tabla = datos[
        columnas
    ].copy()

    tabla = tabla.rename(
        columns={
            "Fecha": "Fecha de contabilización",
            "Centro": "Centro SAP",
            "Material": "Código material",
            "Descripción material": "Descripción",
            "Movimiento": "Movimiento SAP",
            "OC": "Orden de compra",
            "Documento material": "Documento material",
            "Nombre proveedor": "Proveedor",
            "Cantidad": "Cantidad",
            "Un.medida de entrada": "Unidad de medida",
            "Precio unitario CLP": "Precio unitario CLP",
            "Moneda original": "Moneda",
            "Importe local": "Importe local CLP",
            "Almacén": "Almacén",
            "Lote": "Lote",
            "Referencia": "Referencia"
        }
    )

    tabla = tabla.sort_values(
        "Fecha de contabilización",
        ascending=False,
        na_position="last"
    )

    tabla["Fecha de contabilización"] = (
        pd.to_datetime(
            tabla["Fecha de contabilización"],
            errors="coerce"
        ).dt.strftime("%d-%m-%Y")
    )

    tabla["Cantidad"] = (
        tabla["Cantidad"].apply(
            lambda x: formato_numero(x, 2)
        )
    )

    tabla["Precio unitario CLP"] = (
        tabla["Precio unitario CLP"].apply(formato_clp)
    )

    tabla["Importe local CLP"] = (
        tabla["Importe local CLP"].apply(formato_clp)
    )

    return tabla


# ============================================================
# 14. ENCABEZADO
# ============================================================

st.title("📈 Evolución de precios")

st.markdown(
    '<div class="subtitulo">'
    'Análisis de materias primas, órdenes de compra '
    'y evolución de precios por planta.'
    '</div>',
    unsafe_allow_html=True
)


# ============================================================
# 15. ACTUALIZAR INFORMACIÓN
# ============================================================

col_actualizar, col_espacio = st.columns([1, 3])

with col_actualizar:

    if st.button(
        "🔄 Actualizar información",
        use_container_width=True
    ):

        st.cache_data.clear()
        st.rerun()


# ============================================================
# 16. CARGAR INFORMACIÓN
# ============================================================

try:

    with st.spinner(
        "Cargando movimientos SAP y proveedores del MRP..."
    ):

        precios_originales = cargar_excel_precios()

        proveedores = cargar_proveedores()

        catalogo = construir_catalogo(
            precios_originales
        )

        movimientos = preparar_movimientos(
            precios_originales
        )

        movimientos = cruzar_proveedores(
            movimientos,
            proveedores
        )

        precios_mensuales = calcular_precios_mensuales(
            movimientos
        )

except Exception as error:

    st.error(
        f"No fue posible cargar la información: {error}"
    )

    st.info(
        "Verifica que existan los archivos "
        "data/Precios/precios.xlsx y "
        "data/MRP/Planificacion_MRP.xlsm en GitHub."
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
        key="btn_rio_loa",
        use_container_width=True
    ):

        st.session_state["planta_evolucion"] = "Río Loa"

with col2:

    if st.button(
        "PRILLEX",
        key="btn_prillex",
        use_container_width=True
    ):

        st.session_state["planta_evolucion"] = "Prillex"

with col3:

    if st.button(
        "PUNTA TEATINOS",
        key="btn_punta_teatinos",
        use_container_width=True
    ):

        st.session_state["planta_evolucion"] = "Punta Teatinos"


planta = st.session_state["planta_evolucion"]
centro = PLANTAS[planta]["centro"]
color = PLANTAS[planta]["color"]


# ============================================================
# 18. SEPARAR INFORMACIÓN POR CENTRO
# ============================================================

catalogo_planta = catalogo[
    catalogo["Centro"] == centro
].copy()

datos_planta = movimientos[
    movimientos["Centro"] == centro
].copy()

mensual_planta = precios_mensuales[
    precios_mensuales["Centro"] == centro
].copy()


# ============================================================
# 19. ENCABEZADO DE PLANTA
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
# 20. INDICADORES
# ============================================================

total_materiales = catalogo_planta[
    "Material"
].nunique()

materiales_con_movimientos = datos_planta[
    "Material"
].nunique()

total_ordenes = datos_planta[
    datos_planta["OC"] != ""
]["OC"].nunique()

total_movimientos = len(datos_planta)

k1, k2, k3, k4 = st.columns(4)

k1.metric(
    "Materias primas identificadas",
    total_materiales
)

k2.metric(
    "Materiales con movimientos",
    materiales_con_movimientos
)

k3.metric(
    "Órdenes de compra",
    total_ordenes
)

k4.metric(
    "Movimientos 101 y 102",
    total_movimientos
)


# ============================================================
# 21. DIAGNÓSTICO POR PLANTA
# ============================================================

with st.expander("Verificar materias primas y movimientos de las tres plantas"):

    filas = []

    for nombre, info in PLANTAS.items():

        c = info["centro"]

        cat = catalogo[
            catalogo["Centro"] == c
        ]

        mov = movimientos[
            movimientos["Centro"] == c
        ]

        filas.append({
            "Planta": nombre,
            "Centro": c,
            "Materias primas en Excel": cat[
                "Material"
            ].nunique(),
            "Movimientos 101": len(
                mov[mov["Movimiento"] == 101]
            ),
            "Movimientos 102": len(
                mov[mov["Movimiento"] == 102]
            ),
            "Total movimientos": len(mov)
        })

    st.dataframe(
        pd.DataFrame(filas),
        use_container_width=True,
        hide_index=True
    )


# ============================================================
# 22. TOP 5 MATERIAS PRIMAS
# ============================================================

st.divider()

st.subheader(
    "Top 5 materias primas con mayor variación de precios"
)

st.caption(
    "Variación calculada entre el precio mensual mínimo "
    "y máximo, considerando los movimientos 101 y 102."
)

top5 = calcular_top5(
    mensual_planta
)

if top5.empty:

    st.info(
        "No hay suficientes meses con precios válidos "
        "para calcular el Top 5."
    )

else:

    tabla_top = top5.copy()

    tabla_top.insert(
        0,
        "N°",
        range(1, len(tabla_top) + 1)
    )

    tabla_top["Precio mínimo"] = (
        tabla_top["Precio mínimo"].apply(formato_clp)
    )

    tabla_top["Precio máximo"] = (
        tabla_top["Precio máximo"].apply(formato_clp)
    )

    tabla_top["Variación (%)"] = (
        tabla_top["Variación (%)"].apply(
            lambda x: f"{x:.2f}%"
        )
    )

    st.dataframe(
        tabla_top,
        use_container_width=True,
        hide_index=True
    )


# ============================================================
# 23. BUSCADOR Y SELECTOR DE MATERIAS PRIMAS
# ============================================================

st.divider()

st.subheader(
    "Análisis individual de materias primas"
)

st.caption(
    "Se muestran todos los materiales identificados "
    "en el Excel SAP para el centro seleccionado."
)

col_buscar, col_selector = st.columns([1, 2])

with col_buscar:

    busqueda = st.text_input(
        "Buscar",
        placeholder="Buscar",
        key=f"buscar_{centro}"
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
        catalogo_filtrado["Descripción material"].str.contains(
            termino,
            case=False,
            na=False,
            regex=False
        )
    ]


if catalogo_filtrado.empty:

    st.warning(
        "No se encontraron materias primas con ese criterio."
    )

    st.stop()


with col_selector:

    opciones = catalogo_filtrado[
        "Etiqueta"
    ].tolist()

    seleccion = st.selectbox(
        "Materia prima",
        options=opciones,
        key=f"selector_{centro}_{busqueda}"
    )


material = catalogo_filtrado[
    catalogo_filtrado["Etiqueta"] == seleccion
].iloc[0]

codigo = material["Material"]
descripcion = material["Descripción material"]
unidad = material["UM"]


# ============================================================
# 24. FILTRAR MATERIAL SELECCIONADO
# ============================================================

datos_material = datos_planta[
    datos_planta["Material"] == codigo
].copy()

mensual_material = mensual_planta[
    mensual_planta["Material"] == codigo
].copy()


st.divider()

st.markdown(
    f"### {descripcion}"
)

st.caption(
    f"Código de material: {codigo}"
    + (f" | Unidad de medida: {unidad}" if unidad else "")
)


# ============================================================
# 25. INDICADORES DE PRECIO DEL MATERIAL
# ============================================================

if mensual_material.empty:

    st.warning(
        "Esta materia prima está identificada en el Excel SAP, "
        "pero no tiene precios mensuales válidos para graficar. "
        "Se mantiene disponible en el selector y en el detalle."
    )

else:

    minimo = mensual_material["Precio CLP"].min()
    maximo = mensual_material["Precio CLP"].max()

    variacion = (
        (maximo - minimo) / minimo
    ) * 100 if minimo > 0 else 0

    a, b, c = st.columns(3)

    a.metric(
        "Precio mínimo",
        formato_clp(minimo)
    )

    b.metric(
        "Precio máximo",
        formato_clp(maximo)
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

    st.caption(
        "Precio unitario mensual en CLP. "
        "Los movimientos 101 y 102 se consideran "
        "con sus cantidades e importes originales."
    )

    grafico = crear_grafico(
        mensual_material,
        color
    )

    if grafico is not None:

        st.plotly_chart(
            grafico,
            use_container_width=True
        )


# ============================================================
# 27. TABLA DETALLE DE COMPRAS
# ============================================================

st.divider()

st.subheader(
    "Detalle de órdenes de compra"
)

if datos_material.empty:

    st.info(
        "No existen movimientos 101 o 102 para esta materia prima. "
        "El material permanece en el catálogo."
    )

else:

    tabla = construir_tabla_compras(
        datos_material
    )

    st.dataframe(
        tabla,
        use_container_width=True,
        hide_index=True
    )

    csv = tabla.to_csv(
        index=False
    ).encode("utf-8-sig")

    st.download_button(
        "⬇️ Descargar detalle de compras",
        data=csv,
        file_name=f"compras_{centro}_{codigo}.csv",
        mime="text/csv",
        key=f"descargar_{centro}_{codigo}"
    )


# ============================================================
# 28. PROVEEDORES SIN COINCIDENCIA
# ============================================================

sin_proveedor = datos_planta[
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


if not sin_proveedor.empty:

    with st.expander(
        "Revisar proveedores sin coincidencia en Prov Valid"
    ):

        st.warning(
            "Estos códigos de proveedor no encontraron "
            "una coincidencia única en la hoja Prov Valid."
        )

        st.dataframe(
            sin_proveedor.rename(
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
