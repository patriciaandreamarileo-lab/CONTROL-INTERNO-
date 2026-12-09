import streamlit as st
import pandas as pd
import plotly.express as px
import requests
import base64
import io


# ============================================================
# CONFIGURACIÓN
# ============================================================

st.set_page_config(
    page_title="Evolución de precios",
    page_icon="📈",
    layout="wide"
)

ARCHIVO_GITHUB = "data/Precios/precios.xlsx"
HOJA_EXCEL = "Data"

CENTROS = {
    "Río Loa": "E024",
    "Prillex": "E002",
    "Punta Teatinos": "E026"
}

COLORES = {
    "Río Loa": "#26834A",
    "Prillex": "#E5B923",
    "Punta Teatinos": "#2675B8"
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
# ESTILOS
# ============================================================

st.markdown("""
<style>
    .titulo {
        font-size: 30px;
        font-weight: 700;
        margin-bottom: 4px;
    }

    .subtitulo {
        color: #777777;
        font-size: 15px;
        margin-bottom: 25px;
    }

    .franja-planta {
        padding: 14px;
        border-radius: 8px;
        color: white;
        text-align: center;
        font-size: 21px;
        font-weight: bold;
        margin-top: 12px;
        margin-bottom: 25px;
    }

    .material-titulo {
        font-size: 20px;
        font-weight: 700;
        margin-top: 15px;
        margin-bottom: 5px;
    }

    div.stButton > button {
        width: 100%;
        min-height: 45px;
        font-weight: 700;
        border-radius: 8px;
    }
</style>
""", unsafe_allow_html=True)


# ============================================================
# FUNCIONES DE FORMATO
# ============================================================

def formato_clp(valor):
    if pd.isna(valor):
        return "-"

    return "$" + f"{valor:,.0f}".replace(",", ".")


def formato_numero(valor, decimales=2):
    if pd.isna(valor):
        return "-"

    return (
        f"{valor:,.{decimales}f}"
        .replace(",", "X")
        .replace(".", ",")
        .replace("X", ".")
    )


def normalizar_codigo(serie):
    return (
        serie.astype("string")
        .str.strip()
        .str.replace(r"\.0$", "", regex=True)
    )


# ============================================================
# CONEXIÓN CON GITHUB
# ============================================================

@st.cache_data(ttl=600, show_spinner=False)
def descargar_excel_github():

    token = st.secrets.get("GITHUB_TOKEN")

    repositorio = st.secrets.get(
        "GITHUB_REPO",
        "patriciaandreamarileo-lab/CONTROL-INTERNO-"
    )

    rama = st.secrets.get(
        "GITHUB_BRANCH",
        "main"
    )

    if not token:
        raise ValueError(
            "No se encontró GITHUB_TOKEN en los Secrets de Streamlit."
        )

    url = (
        f"https://api.github.com/repos/"
        f"{repositorio}/contents/{ARCHIVO_GITHUB}"
    )

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28"
    }

    respuesta = requests.get(
        url,
        headers=headers,
        params={"ref": rama},
        timeout=60
    )

    if respuesta.status_code == 404:
        raise FileNotFoundError(
            f"No se encontró {ARCHIVO_GITHUB} en GitHub. "
            "Verifica que Administración esté guardando el archivo "
            "con esa ruta y nombre."
        )

    respuesta.raise_for_status()

    informacion = respuesta.json()

    contenido = informacion.get("content")

    if contenido:
        return base64.b64decode(contenido)

    # Alternativa para archivos grandes
    url_descarga = informacion.get("download_url")

    if not url_descarga:
        raise ValueError(
            "GitHub no entregó el contenido del archivo."
        )

    descarga = requests.get(
        url_descarga,
        headers=headers,
        timeout=120
    )

    descarga.raise_for_status()

    return descarga.content


# ============================================================
# LECTURA Y PREPARACIÓN DEL EXCEL
# ============================================================

def preparar_datos(contenido):

    df = pd.read_excel(
        io.BytesIO(contenido),
        sheet_name=HOJA_EXCEL
    )

    df.columns = [
        str(col).strip()
        for col in df.columns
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

    faltantes = [
        col for col in columnas_requeridas
        if col not in df.columns
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en el Excel: "
            + ", ".join(faltantes)
        )

    # Normalizar códigos
    df["Material"] = normalizar_codigo(
        df["Material"]
    )

    df["Centro"] = (
        df["Centro"]
        .astype("string")
        .str.strip()
        .str.upper()
    )

    df["OC"] = normalizar_codigo(
        df["Pedido"]
    )

    df["Proveedor"] = normalizar_codigo(
        df["Proveedor"]
    )

    # Conversión de datos numéricos
    df["Movimiento"] = pd.to_numeric(
        df["Clase de movimiento"],
        errors="coerce"
    )

    df["Cantidad"] = pd.to_numeric(
        df["Ctd.en UM entrada"],
        errors="coerce"
    )

    df["Importe local"] = pd.to_numeric(
        df["Impte.mon.local"],
        errors="coerce"
    )

    # Fecha
    df["Fecha"] = pd.to_datetime(
        df["Fecha contabiliz."],
        errors="coerce"
    )

    # Moneda original
    df["Moneda"] = (
        df["Moneda"]
        .astype("string")
        .str.strip()
        .str.upper()
    )

    # Descripción
    df["Descripción"] = (
        df["Descripción material"]
        .astype("string")
        .str.strip()
    )

    # ========================================================
    # FILTRAR MOVIMIENTOS
    # ========================================================

    # Solo movimientos 101
    df = df[
        df["Movimiento"] == 101
    ].copy()

    # Solo centros válidos
    df = df[
        df["Centro"].isin(CENTROS.values())
    ].copy()

    # Información fundamental
    df = df.dropna(
        subset=[
            "Material",
            "Centro",
            "Fecha",
            "Cantidad",
            "OC"
        ]
    )

    # Cantidades positivas
    df = df[
        df["Cantidad"] > 0
    ].copy()

    # ========================================================
    # CÁLCULO DE PRECIOS EN CLP
    # ========================================================

    # Impte.mon.local corresponde al importe en moneda local.
    # En este archivo los registros con moneda informada
    # aparecen en CLP.
    #
    # Si en futuras cargas aparecen otras monedas, se utiliza
    # el importe local informado por SAP para obtener el valor
    # equivalente en CLP, sin inventar tipos de cambio.

    df["Precio CLP"] = (
        df["Importe local"] / df["Cantidad"]
    )

    # Se excluyen precios no válidos del análisis
    df.loc[
        (df["Importe local"] <= 0)
        | (df["Precio CLP"] <= 0),
        "Precio CLP"
    ] = pd.NA

    # Periodo mensual
    df["Periodo"] = df["Fecha"].dt.to_period("M")

    df["Mes"] = (
        df["Fecha"].dt.month.map(MESES)
        + " "
        + df["Fecha"].dt.year.astype(str)
    )

    df["Orden mes"] = (
        df["Fecha"].dt.year * 100
        + df["Fecha"].dt.month
    )

    return df


# ============================================================
# CÁLCULO DEL TOP 5
# ============================================================

def calcular_top5(datos):

    validos = datos.dropna(
        subset=["Precio CLP"]
    ).copy()

    resultados = []

    for codigo, grupo in validos.groupby("Material"):

        precio_minimo = grupo["Precio CLP"].min()
        precio_maximo = grupo["Precio CLP"].max()

        if precio_minimo <= 0:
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
# GRÁFICO DE EVOLUCIÓN MENSUAL
# ============================================================

def crear_grafico(datos):

    datos = datos.dropna(
        subset=["Precio CLP"]
    ).copy()

    if datos.empty:
        return None

    # Precio promedio ponderado mensual
    mensual = (
        datos.groupby(
            ["Periodo", "Mes", "Orden mes"],
            as_index=False
        )
        .agg(
            Importe=("Importe local", "sum"),
            Cantidad=("Cantidad", "sum"),
            Compras=("OC", "count")
        )
    )

    mensual["Precio mensual"] = (
        mensual["Importe"] / mensual["Cantidad"]
    )

    mensual = mensual.sort_values(
        "Orden mes"
    )

    fig = px.line(
        mensual,
        x="Mes",
        y="Precio mensual",
        markers=True,
        custom_data=[
            "Compras",
            "Cantidad"
        ],
        labels={
            "Mes": "Mes",
            "Precio mensual": "Precio unitario promedio (CLP)"
        }
    )

    fig.update_traces(
        mode="lines+markers",
        line=dict(width=3),
        marker=dict(size=9),
        hovertemplate=(
            "<b>%{x}</b><br>"
            "Precio promedio: $%{y:,.0f}<br>"
            "Compras: %{customdata[0]}<br>"
            "Cantidad: %{customdata[1]:,.2f}"
            "<extra></extra>"
        )
    )

    fig.update_layout(
        height=390,
        hovermode="x unified",
        xaxis_title="Mes",
        yaxis_title="Precio unitario (CLP)",
        margin=dict(
            l=20,
            r=20,
            t=35,
            b=25
        )
    )

    fig.update_yaxes(
        tickformat="$,.0f"
    )

    return fig


# ============================================================
# TABLA DE ÓRDENES DE COMPRA
# ============================================================

def crear_tabla_compras(datos):

    columnas = [
        "Fecha",
        "OC",
        "Proveedor",
        "Moneda",
        "Cantidad",
        "Importe local",
        "Precio CLP"
    ]

    tabla = datos[columnas].copy()

    tabla = tabla.rename(
        columns={
            "Fecha": "Fecha de contabilización",
            "OC": "Orden de compra",
            "Proveedor": "Código proveedor",
            "Moneda": "Moneda original",
            "Importe local": "Importe local (CLP)",
            "Precio CLP": "Precio unitario (CLP)"
        }
    )

    tabla["Fecha de contabilización"] = (
        tabla["Fecha de contabilización"]
        .dt.strftime("%d-%m-%Y")
    )

    tabla["Cantidad"] = (
        tabla["Cantidad"]
        .apply(formato_numero)
    )

    tabla["Importe local (CLP)"] = (
        tabla["Importe local (CLP)"]
        .apply(formato_clp)
    )

    tabla["Precio unitario (CLP)"] = (
        tabla["Precio unitario (CLP)"]
        .apply(formato_clp)
    )

    tabla = tabla.sort_values(
        "Fecha de contabilización",
        ascending=False
    )

    return tabla


# ============================================================
# ENCABEZADO
# ============================================================

st.markdown(
    '<div class="titulo">📈 Evolución de precios</div>',
    unsafe_allow_html=True
)

st.markdown(
    '<div class="subtitulo">'
    'Análisis de variaciones y evolución mensual '
    'de precios de materias primas por planta.'
    '</div>',
    unsafe_allow_html=True
)


# ============================================================
# ACTUALIZAR INFORMACIÓN
# ============================================================

col_actualizar, col_estado = st.columns([1, 3])

with col_actualizar:

    if st.button(
        "🔄 Actualizar información",
        use_container_width=True
    ):
        descargar_excel_github.clear()
        st.rerun()


# ============================================================
# DESCARGAR ARCHIVO DESDE GITHUB
# ============================================================

try:

    with st.spinner(
        "Cargando archivo de movimientos SAP desde GitHub..."
    ):

        contenido = descargar_excel_github()

        datos = preparar_datos(contenido)

except FileNotFoundError as error:

    st.error(str(error))

    st.info(
        "Ingresa a Administración y verifica que el archivo "
        "de movimientos SAP se haya guardado en "
        "`data/Precios/precios.xlsx`."
    )

    st.stop()

except Exception as error:

    st.error(
        f"No fue posible cargar la información: {error}"
    )

    st.info(
        "Verifica los Secrets de GitHub y que el archivo "
        "esté disponible en el repositorio."
    )

    st.stop()


if datos.empty:

    st.warning(
        "El archivo no contiene movimientos 101 válidos."
    )

    st.stop()


st.success(
    f"Información cargada correctamente. "
    f"{len(datos):,} registros de entrada disponibles."
)


# ============================================================
# SELECTOR DE PLANTA
# ============================================================

st.divider()

st.subheader("Seleccionar planta")

if "planta_evolucion" not in st.session_state:
    st.session_state["planta_evolucion"] = "Río Loa"

col1, col2, col3 = st.columns(3)

with col1:
    if st.button(
        "RÍO LOA",
        key="planta_rio",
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
        key="planta_punta",
        use_container_width=True
    ):
        st.session_state["planta_evolucion"] = "Punta Teatinos"


planta = st.session_state["planta_evolucion"]
centro = CENTROS[planta]
color = COLORES[planta]

st.markdown(
    f"""
    <div class="franja-planta"
         style="background-color:{color};">
        {planta.upper()}
    </div>
    """,
    unsafe_allow_html=True
)


# ============================================================
# FILTRAR POR PLANTA
# ============================================================

datos_planta = datos[
    datos["Centro"] == centro
].copy()


if datos_planta.empty:

    st.warning(
        f"No se encontraron movimientos para {planta}."
    )

    st.stop()


# ============================================================
# INDICADORES
# ============================================================

total_materiales = datos_planta["Material"].nunique()

total_ordenes = datos_planta["OC"].nunique()

total_registros = len(datos_planta)

k1, k2, k3 = st.columns(3)

k1.metric(
    "Materias primas",
    f"{total_materiales:,}".replace(",", ".")
)

k2.metric(
    "Órdenes de compra",
    f"{total_ordenes:,}".replace(",", ".")
)

k3.metric(
    "Registros de entrada",
    f"{total_registros:,}".replace(",", ".")
)


# ============================================================
# TOP 5 MATERIAS PRIMAS
# ============================================================

st.divider()

st.subheader(
    "Top 5 materias primas con mayor variación de precios"
)

top5 = calcular_top5(datos_planta)

if top5.empty:

    st.warning(
        "No existen precios válidos para calcular "
        "la variación de precios de esta planta."
    )

    st.stop()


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

tabla_top = tabla_top.rename(
    columns={
        "Material": "Código",
        "Descripción": "Materia prima",
        "Número de compras": "N° de compras"
    }
)

st.dataframe(
    tabla_top,
    use_container_width=True,
    hide_index=True
)


# ============================================================
# GRÁFICOS Y TABLAS INDIVIDUALES
# ============================================================

st.divider()

st.subheader(
    "Evolución mensual de las materias primas"
)

st.caption(
    "Cada gráfico muestra el precio promedio ponderado mensual "
    "de las compras registradas. Los puntos representan los meses "
    "con información disponible."
)


for indice, fila in top5.iterrows():

    codigo = fila["Material"]
    descripcion = fila["Descripción"]

    datos_material = datos_planta[
        datos_planta["Material"] == codigo
    ].copy()

    datos_material = datos_material.sort_values(
        "Fecha"
    )

    st.markdown(
        f"""
        <div class="material-titulo">
            {indice + 1}. {descripcion}
        </div>
        """,
        unsafe_allow_html=True
    )

    st.caption(
        f"Código de material: {codigo}"
    )

    precio_minimo = fila["Precio mínimo"]
    precio_maximo = fila["Precio máximo"]
    variacion = fila["Variación (%)"]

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

    # Gráfico
    grafico = crear_grafico(
        datos_material
    )

    if grafico is not None:

        st.plotly_chart(
            grafico,
            use_container_width=True
        )

    else:

        st.info(
            "No hay precios válidos para construir el gráfico."
        )

    # Tabla
    st.markdown(
        "**Detalle de órdenes de compra**"
    )

    tabla = crear_tabla_compras(
        datos_material
    )

    st.dataframe(
        tabla,
        use_container_width=True,
        hide_index=True
    )

    # Descargar tabla individual
    csv = tabla.to_csv(
        index=False
    ).encode("utf-8-sig")

    st.download_button(
        label="⬇️ Descargar detalle de compras",
        data=csv,
        file_name=f"compras_{centro}_{codigo}.csv",
        mime="text/csv",
        key=f"descargar_{centro}_{codigo}"
    )

    st.divider()


# ============================================================
# NOTA FINAL
# ============================================================

st.caption(
    "Fuente: archivo de movimientos SAP almacenado en GitHub. "
    "Se consideran movimientos 101 y se excluyen los movimientos 102. "
    "La variación se calcula entre el precio unitario mínimo y máximo. "
    "El importe local de SAP se utiliza para expresar los precios en CLP. "
    "El proveedor se identifica mediante el código disponible en el Excel."
)
