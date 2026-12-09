import base64
import io
import requests
import pandas as pd
import streamlit as st
import plotly.express as px


# ============================================================
# CONFIGURACIÓN GENERAL
# Archivo: pages/3_Evolucion_de_precios.py
# ============================================================

st.set_page_config(
    page_title="Evolución de precios",
    page_icon="💲",
    layout="wide"
)

CENTROS = {
    "Río Loa": "E024",
    "Prillex": "E002",
    "Punta Teatinos": "E026",
}

ARCHIVO_PRECIOS = "data/Precios/precios.xlsx"
ARCHIVO_MRP = "data/MRP/Planificacion_MRP.xlsm"

HOJA_PRECIOS = "Data"
HOJA_CATALOGO = "Diccionario MMPP"
HOJA_PROVEEDORES = "Prov  Valid"

COLORES = {
    "Río Loa": "#26834A",
    "Prillex": "#E5B923",
    "Punta Teatinos": "#2675B8",
}


# ============================================================
# FUNCIONES GENERALES
# ============================================================

def obtener_secret(nombre, valor_defecto=None):
    try:
        return st.secrets[nombre]
    except Exception:
        return valor_defecto


def normalizar_codigo(serie):
    """
    Convierte códigos numéricos o texto a string,
    eliminando el .0 de los valores que vienen como float.
    """
    return (
        serie.astype("string")
        .str.strip()
        .str.replace(r"\.0$", "", regex=True)
        .str.replace(r"\s+", "", regex=True)
    )


def normalizar_columnas(df):
    df = df.copy()
    df.columns = [str(col).strip() for col in df.columns]
    return df


def convertir_numero(serie):
    """
    Convierte valores numéricos sin modificar los valores originales
    que ya vienen correctamente desde Excel.
    """
    return pd.to_numeric(serie, errors="coerce")


# ============================================================
# CONEXIÓN CON GITHUB
# ============================================================

def descargar_archivo_github(ruta):
    """
    Descarga archivos privados desde GitHub.

    Se utiliza la API de GitHub y, si el archivo supera el límite
    de contenido incluido en la respuesta JSON, se descarga
    utilizando download_url.
    
    Esta función no utiliza caché para evitar mostrar versiones antiguas.
    """

    token = obtener_secret("GITHUB_TOKEN")
    repositorio = obtener_secret(
        "GITHUB_REPO",
        "patriciaandreamarileo-lab/CONTROL-INTERNO-"
    )
    rama = obtener_secret("GITHUB_BRANCH", "main")

    if not token:
        raise RuntimeError(
            "No se encontró GITHUB_TOKEN en los Secrets de Streamlit."
        )

    url = (
        f"https://api.github.com/repos/{repositorio}"
        f"/contents/{ruta}"
    )

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }

    respuesta = requests.get(
        url,
        headers=headers,
        params={"ref": rama},
        timeout=60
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
            f"No se pudo obtener el contenido del archivo {ruta} desde GitHub."
        )

    descarga = requests.get(
        url_descarga,
        headers={
            "Authorization": f"Bearer {token}",
            "Accept": "application/vnd.github.raw",
        },
        timeout=120
    )

    descarga.raise_for_status()

    if not descarga.content:
        raise ValueError(f"El archivo {ruta} está vacío.")

    return descarga.content


def cargar_excel_github(ruta, hoja, header=0):
    contenido = descargar_archivo_github(ruta)

    return pd.read_excel(
        io.BytesIO(contenido),
        sheet_name=hoja,
        header=header,
        engine="openpyxl"
    )


# ============================================================
# CARGA DEL CATÁLOGO DE MATERIAS PRIMAS
# ============================================================

def cargar_catalogo():
    """
    Obtiene todas las materias primas desde la hoja
    Diccionario MMPP del archivo MRP.

    El encabezado está ubicado en la fila 5 de Excel,
    por lo que se utiliza header=4.
    """

    catalogo = cargar_excel_github(
        ARCHIVO_MRP,
        HOJA_CATALOGO,
        header=4
    )

    catalogo = normalizar_columnas(catalogo)

    columnas_requeridas = [
        "Centro",
        "Material",
        "Descripción del material",
        "UM"
    ]

    faltantes = [
        col for col in columnas_requeridas
        if col not in catalogo.columns
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en Diccionario MMPP: "
            + ", ".join(faltantes)
        )

    catalogo = catalogo[columnas_requeridas].copy()

    catalogo["Centro"] = (
        catalogo["Centro"]
        .astype("string")
        .str.strip()
        .str.upper()
    )

    catalogo["Material"] = normalizar_codigo(
        catalogo["Material"]
    )

    catalogo["Descripción material"] = (
        catalogo["Descripción del material"]
        .astype("string")
        .str.strip()
    )

    catalogo["UM"] = (
        catalogo["UM"]
        .astype("string")
        .str.strip()
    )

    catalogo = catalogo.dropna(
        subset=["Centro", "Material"]
    )

    catalogo = catalogo[
        catalogo["Centro"].isin(CENTROS.values())
    ].copy()

    catalogo = catalogo.drop_duplicates(
        subset=["Centro", "Material"],
        keep="first"
    )

    catalogo["Planta"] = catalogo["Centro"].map(
        {v: k for k, v in CENTROS.items()}
    )

    return catalogo


# ============================================================
# CARGA DE PROVEEDORES
# ============================================================

def cargar_proveedores():
    """
    Lee la hoja Prov Valid del MRP.

    Relación:
    Acreedor = código del proveedor.
    Proveedor = nombre del proveedor.
    """

    proveedores = cargar_excel_github(
        ARCHIVO_MRP,
        HOJA_PROVEEDORES,
        header=4
    )

    proveedores = normalizar_columnas(proveedores)

    columnas = ["Acreedor", "Proveedor"]

    faltantes = [
        col for col in columnas
        if col not in proveedores.columns
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en Prov Valid: "
            + ", ".join(faltantes)
        )

    proveedores = proveedores[columnas].copy()

    proveedores["Acreedor"] = normalizar_codigo(
        proveedores["Acreedor"]
    )

    proveedores["Proveedor"] = (
        proveedores["Proveedor"]
        .astype("string")
        .str.strip()
    )

    proveedores = proveedores.dropna(
        subset=["Acreedor"]
    )

    proveedores = proveedores.drop_duplicates(
        subset=["Acreedor"],
        keep="first"
    )

    return dict(
        zip(
            proveedores["Acreedor"],
            proveedores["Proveedor"]
        )
    )


# ============================================================
# PREPARACIÓN DE LAS COMPRAS
# ============================================================

def preparar_precios(df, mapa_proveedores):
    """
    Prepara los registros de compras del Excel SAP.

    Se consideran únicamente los movimientos 101.
    Los movimientos 102 corresponden a anulaciones y no
    se incorporan como compras.

    No se realizan conversiones de moneda.
    El importe se toma desde Impte.mon.local y se muestra
    como precio en CLP.
    """

    df = normalizar_columnas(df)

    columnas_requeridas = [
        "Material",
        "Centro",
        "Clase de movimiento",
        "Ctd.en UM entrada",
        "Descripción material",
        "Pedido",
        "Fecha contabiliz.",
        "Impte.mon.local",
        "Proveedor",
    ]

    faltantes = [
        col for col in columnas_requeridas
        if col not in df.columns
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en el Excel de precios: "
            + ", ".join(faltantes)
        )

    df = df.copy()

    df["Material"] = normalizar_codigo(df["Material"])

    df["Centro"] = (
        df["Centro"]
        .astype("string")
        .str.strip()
        .str.upper()
    )

    df["Clase de movimiento"] = convertir_numero(
        df["Clase de movimiento"]
    )

    df["Cantidad"] = convertir_numero(
        df["Ctd.en UM entrada"]
    )

    df["Importe_CLP"] = convertir_numero(
        df["Impte.mon.local"]
    )

    df["Fecha"] = pd.to_datetime(
        df["Fecha contabiliz."],
        errors="coerce",
        dayfirst=True
    )

    df["Proveedor"] = normalizar_codigo(
        df["Proveedor"]
    )

    df["OC"] = (
        df["Pedido"]
        .astype("string")
        .str.replace(r"\.0$", "", regex=True)
        .str.strip()
    )

    # Solo movimientos de entrada 101
    df = df[
        df["Clase de movimiento"] == 101
    ].copy()

    # Centros válidos
    df = df[
        df["Centro"].isin(CENTROS.values())
    ].copy()

    # Se eliminan registros sin información básica
    df = df.dropna(
        subset=[
            "Material",
            "Centro",
            "Fecha",
            "Cantidad",
            "OC"
        ]
    )

    # Se excluyen cantidades iguales a cero
    df = df[df["Cantidad"] != 0].copy()

    # Precio unitario en CLP
    # Si el importe es cero o no está disponible,
    # se conserva la compra, pero el precio queda vacío.
    df["Precio_CLP"] = (
        df["Importe_CLP"].abs()
        / df["Cantidad"].abs()
    )

    df.loc[
        df["Importe_CLP"].isna()
        | (df["Importe_CLP"] == 0),
        "Precio_CLP"
    ] = pd.NA

    df["Nombre proveedor"] = df["Proveedor"].map(
        mapa_proveedores
    )

    df["Nombre proveedor"] = (
        df["Nombre proveedor"]
        .fillna("Proveedor no encontrado en MRP")
    )

    df["Planta"] = df["Centro"].map(
        {v: k for k, v in CENTROS.items()}
    )

    df["Mes"] = (
        df["Fecha"]
        .dt.to_period("M")
        .dt.to_timestamp()
    )

    return df


# ============================================================
# CÁLCULO DE VARIACIONES
# ============================================================

def calcular_variaciones(datos):
    """
    Calcula la variación entre el primer y último precio
    disponible de cada materia prima.
    """

    filas = []

    datos_validos = datos.dropna(
        subset=["Precio_CLP"]
    ).copy()

    datos_validos = datos_validos[
        datos_validos["Precio_CLP"] > 0
    ]

    for (codigo, descripcion), grupo in datos_validos.groupby(
        ["Material", "Descripción material"]
    ):

        grupo = grupo.sort_values("Fecha")

        primero = grupo.iloc[0]
        ultimo = grupo.iloc[-1]

        precio_inicial = primero["Precio_CLP"]
        precio_reciente = ultimo["Precio_CLP"]

        if (
            pd.isna(precio_inicial)
            or pd.isna(precio_reciente)
            or precio_inicial == 0
        ):
            continue

        variacion = (
            (precio_reciente / precio_inicial) - 1
        ) * 100

        filas.append({
            "Código": codigo,
            "Materia prima": descripcion,
            "Primer precio": precio_inicial,
            "Último precio": precio_reciente,
            "Variación (%)": variacion,
            "Cantidad de compras": len(grupo),
        })

    return pd.DataFrame(filas)


# ============================================================
# FORMATO DE VALORES
# ============================================================

def formato_clp(valor):
    if pd.isna(valor):
        return "Sin información"

    return "$" + f"{valor:,.0f}".replace(",", ".")


def formato_cantidad(valor):
    if pd.isna(valor):
        return "-"

    return f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


# ============================================================
# ESTILOS
# ============================================================

st.markdown(
    """
    <style>
    .titulo-principal {
        font-size: 30px;
        font-weight: 700;
        margin-bottom: 0px;
    }

    .subtitulo {
        color: #777777;
        font-size: 15px;
        margin-bottom: 25px;
    }

    .franja-planta {
        padding: 13px 18px;
        border-radius: 8px;
        color: white;
        font-size: 21px;
        font-weight: 700;
        margin-top: 10px;
        margin-bottom: 22px;
        text-align: center;
    }

    div.stButton > button {
        width: 100%;
        min-height: 48px;
        border-radius: 8px;
        font-weight: 700;
        border: 1px solid #d9d9d9;
    }

    </style>
    """,
    unsafe_allow_html=True
)


# ============================================================
# ENCABEZADO
# ============================================================

st.markdown(
    '<div class="titulo-principal">'
    '💲 Evolución de precios de materias primas'
    '</div>',
    unsafe_allow_html=True
)

st.markdown(
    '<div class="subtitulo">'
    'Consulta y análisis histórico de precios por planta, '
    'materia prima y orden de compra.'
    '</div>',
    unsafe_allow_html=True
)


# ============================================================
# CARGA DE INFORMACIÓN
# ============================================================

if st.button("🔄 Actualizar información desde GitHub"):
    st.cache_data.clear()
    st.rerun()


try:
    with st.spinner("Conectando con GitHub y cargando información..."):

        precios_raw = cargar_excel_github(
            ARCHIVO_PRECIOS,
            HOJA_PRECIOS,
            header=0
        )

        catalogo = cargar_catalogo()

        mapa_proveedores = cargar_proveedores()

        precios = preparar_precios(
            precios_raw,
            mapa_proveedores
        )

except Exception as error:

    st.error(
        f"No fue posible cargar la información: {error}"
    )

    st.info(
        "Verifica que los siguientes archivos estén actualizados "
        "en GitHub:\n\n"
        "- data/Precios/precios.xlsx\n"
        "- data/MRP/Planificacion_MRP.xlsm\n\n"
        "También verifica los Secrets GITHUB_TOKEN, "
        "GITHUB_REPO y GITHUB_BRANCH."
    )

    st.stop()


# ============================================================
# SELECCIÓN DE PLANTA
# ============================================================

if "planta_precios" not in st.session_state:
    st.session_state["planta_precios"] = "Río Loa"


col1, col2, col3 = st.columns(3)

with col1:
    if st.button(
        "RÍO LOA",
        key="btn_rio_loa"
    ):
        st.session_state["planta_precios"] = "Río Loa"

with col2:
    if st.button(
        "PRILLEX",
        key="btn_prillex"
    ):
        st.session_state["planta_precios"] = "Prillex"

with col3:
    if st.button(
        "PUNTA TEATINOS",
        key="btn_punta_teatinos"
    ):
        st.session_state["planta_precios"] = "Punta Teatinos"


planta = st.session_state["planta_precios"]
centro = CENTROS[planta]
color_planta = COLORES[planta]


st.markdown(
    f"""
    <div class="franja-planta"
         style="background-color:{color_planta};">
        {planta.upper()}
    </div>
    """,
    unsafe_allow_html=True
)


# ============================================================
# FILTRO POR PLANTA
# ============================================================

catalogo_planta = catalogo[
    catalogo["Centro"] == centro
].copy()

compras_planta = precios[
    precios["Centro"] == centro
].copy()


if catalogo_planta.empty:
    st.warning(
        f"No se encontraron materias primas en el catálogo del MRP "
        f"para {planta} ({centro})."
    )
    st.stop()


# ============================================================
# INDICADORES GENERALES
# ============================================================

total_materiales = catalogo_planta["Material"].nunique()

materiales_comprados = compras_planta["Material"].nunique()

total_compras = len(compras_planta)

materiales_sin_compras = max(
    total_materiales - materiales_comprados,
    0
)

m1, m2, m3, m4 = st.columns(4)

m1.metric(
    "Materias primas en catálogo",
    f"{total_materiales:,}".replace(",", ".")
)

m2.metric(
    "Materias primas con compras",
    f"{materiales_comprados:,}".replace(",", ".")
)

m3.metric(
    "Materias primas sin compras",
    f"{materiales_sin_compras:,}".replace(",", ".")
)

m4.metric(
    "Registros de compras",
    f"{total_compras:,}".replace(",", ".")
)


st.divider()


# ============================================================
# TOP 5 MATERIAS PRIMAS CON MAYOR VARIACIÓN
# ============================================================

st.subheader(
    "Top 5 materias primas con mayor variación de precios"
)

variaciones = calcular_variaciones(compras_planta)

if not variaciones.empty:

    top5 = (
        variaciones
        .assign(
            Variacion_absoluta=lambda x: x["Variación (%)"].abs()
        )
        .sort_values(
            "Variacion_absoluta",
            ascending=False
        )
        .head(5)
        .drop(columns=["Variacion_absoluta"])
    )

    tabla_top5 = top5.copy()

    tabla_top5["Primer precio"] = tabla_top5[
        "Primer precio"
    ].apply(formato_clp)

    tabla_top5["Último precio"] = tabla_top5[
        "Último precio"
    ].apply(formato_clp)

    tabla_top5["Variación (%)"] = tabla_top5[
        "Variación (%)"
    ].apply(lambda x: f"{x:+.2f}%")

    st.dataframe(
        tabla_top5,
        use_container_width=True,
        hide_index=True
    )

else:

    st.info(
        "No hay suficientes registros con precios válidos "
        "para calcular variaciones en esta planta."
    )


st.divider()


# ============================================================
# BUSCADOR DE MATERIAS PRIMAS
# ============================================================

st.subheader("Consulta de una materia prima")

st.caption(
    "El buscador considera todas las materias primas del MRP, "
    "incluidas aquellas que todavía no tienen compras registradas."
)


busqueda = st.text_input(
    "Buscar por código o nombre de materia prima",
    placeholder="Ej.: 50002390 o nitrato de amonio"
)


opciones = catalogo_planta[
    [
        "Material",
        "Descripción material",
        "UM"
    ]
].drop_duplicates(
    subset=["Material"]
).copy()


if busqueda.strip():

    texto = busqueda.strip()

    opciones = opciones[
        opciones["Material"].str.contains(
            texto,
            case=False,
            na=False
        )
        |
        opciones["Descripción material"].str.contains(
            texto,
            case=False,
            na=False
        )
    ]


opciones = opciones.sort_values(
    ["Material", "Descripción material"]
)


if opciones.empty:

    st.warning(
        "No se encontraron materias primas con ese criterio."
    )

    st.stop()


opciones["Opción"] = (
    opciones["Material"]
    + " -- "
    + opciones["Descripción material"].fillna("")
)


seleccion = st.selectbox(
    "Selecciona una materia prima",
    opciones["Opción"].tolist()
)


codigo = seleccion.split(" -- ", 1)[0]


material_info = catalogo_planta[
    catalogo_planta["Material"] == codigo
].iloc[0]


detalle = compras_planta[
    compras_planta["Material"] == codigo
].copy()


detalle = detalle.sort_values("Fecha")


# ============================================================
# INFORMACIÓN DE LA MATERIA PRIMA
# ============================================================

st.divider()

st.markdown("### Información de la materia prima")

i1, i2, i3 = st.columns(3)

i1.metric(
    "Código",
    codigo
)

i2.metric(
    "Unidad de medida",
    str(material_info["UM"])
)

i3.metric(
    "Planta",
    planta
)


st.write(
    "**Descripción:**",
    material_info["Descripción material"]
)


# ============================================================
# EVOLUCIÓN DE PRECIOS
# ============================================================

st.markdown("### Evolución histórica de precios")


detalle_con_precio = detalle.dropna(
    subset=["Precio_CLP"]
).copy()

detalle_con_precio = detalle_con_precio[
    detalle_con_precio["Precio_CLP"] > 0
]


if detalle_con_precio.empty:

    st.info(
        "Esta materia prima está registrada en el catálogo del MRP, "
        "pero no tiene compras con precios válidos en el archivo SAP "
        "para la planta seleccionada."
    )

else:

    detalle_con_precio = detalle_con_precio.sort_values(
        "Fecha"
    )

    primero = detalle_con_precio.iloc[0]
    ultimo = detalle_con_precio.iloc[-1]

    precio_inicial = primero["Precio_CLP"]
    precio_reciente = ultimo["Precio_CLP"]

    if precio_inicial != 0:

        variacion = (
            (precio_reciente / precio_inicial) - 1
        ) * 100

    else:
        variacion = 0

    p1, p2, p3 = st.columns(3)

    p1.metric(
        "Primer precio registrado",
        formato_clp(precio_inicial)
    )

    p2.metric(
        "Último precio registrado",
        formato_clp(precio_reciente)
    )

    p3.metric(
        "Variación del período",
        f"{variacion:+.2f}%"
    )


    # Gráfico de evolución
    fig = px.line(
        detalle_con_precio.sort_values("Fecha"),
        x="Fecha",
        y="Precio_CLP",
        markers=True,
        hover_data={
            "OC": True,
            "Nombre proveedor": True,
            "Cantidad": True,
            "Precio_CLP": ":,.0f",
            "Fecha": True,
        },
        title=(
            f"Evolución de precios: {codigo} - "
            f"{material_info['Descripción material']}"
        ),
        labels={
            "Precio_CLP": "Precio unitario (CLP)",
            "Fecha": "Fecha de contabilización",
        }
    )

    fig.update_layout(
        xaxis_title="Fecha de contabilización",
        yaxis_title="Precio unitario (CLP)",
        hovermode="x unified",
        margin=dict(
            l=20,
            r=20,
            t=60,
            b=20
        )
    )

    fig.update_traces(
        line=dict(width=3),
        marker=dict(size=8)
    )

    st.plotly_chart(
        fig,
        use_container_width=True
    )


# ============================================================
# DETALLE DE ÓRDENES DE COMPRA
# ============================================================

st.divider()

st.markdown("### Detalle de órdenes de compra")


if detalle.empty:

    st.info(
        "No existen registros de compras para esta materia prima "
        "en la planta seleccionada."
    )

else:

    columnas_detalle = [
        "Fecha",
        "Nombre proveedor",
        "OC",
        "Cantidad",
        "Precio_CLP",
    ]

    tabla_detalle = detalle[
        columnas_detalle
    ].copy()

    tabla_detalle = tabla_detalle.rename(
        columns={
            "Fecha": "Fecha contabilización",
            "Nombre proveedor": "Proveedor",
            "OC": "Orden de compra",
            "Cantidad": "Cantidad",
            "Precio_CLP": "Precio unitario (CLP)",
        }
    )

    tabla_detalle["Fecha contabilización"] = (
        pd.to_datetime(
            tabla_detalle["Fecha contabilización"]
        ).dt.strftime("%d-%m-%Y")
    )

    tabla_detalle["Cantidad"] = (
        tabla_detalle["Cantidad"]
        .apply(formato_cantidad)
    )

    tabla_detalle["Precio unitario (CLP)"] = (
        tabla_detalle["Precio unitario (CLP)"]
        .apply(formato_clp)
    )

    tabla_detalle = tabla_detalle.sort_values(
        "Fecha contabilización",
        ascending=False
    )

    st.dataframe(
        tabla_detalle,
        use_container_width=True,
        hide_index=True
    )

    # Descarga de información
    csv = tabla_detalle.to_csv(
        index=False
    ).encode("utf-8-sig")

    st.download_button(
        label="⬇️ Descargar detalle de órdenes de compra",
        data=csv,
        file_name=f"evolucion_precios_{centro}_{codigo}.csv",
        mime="text/csv"
    )


# ============================================================
# INFORMACIÓN FINAL
# ============================================================

st.divider()

st.caption(
    "Fuente: archivo de movimientos SAP y archivo MRP de Enaex. "
    "Los precios unitarios se calculan a partir del importe en moneda "
    "local y la cantidad registrada en cada movimiento de entrada 101. "
    "Los movimientos 102 no se consideran compras."
)
