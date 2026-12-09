import base64
import io
import requests
import pandas as pd
import streamlit as st
import plotly.express as px

# ============================================================
# CONFIGURACIÓN
# ============================================================

st.set_page_config(
    page_title="Evolución de precios",
    page_icon="💲",
    layout="wide"
)

CENTROS = {
    "Río Loa": "E024",
    "Prillex": "E002",
    "Punta Teatinos": "E026"
}

COLORES = {
    "Río Loa": "#27834A",
    "Prillex": "#D5A51C",
    "Punta Teatinos": "#2878C7"
}

# IMPORTANTE:
# Agregar aquí los códigos de materiales clasificados para
# compras en USD, una vez validada la lista original.
#
# No se deduce la moneda desde la columna Moneda de SAP,
# porque el archivo de precios entregado registra importes CLP.

MATERIALES_USD = {
    "E024": set(),
    "E002": set(),
    "E026": set()
}

REPO_DEFAULT = "patriciaandreamarileo-lab/CONTROL-INTERNO-"


# ============================================================
# SECRETS Y DESCARGA DESDE GITHUB
# ============================================================

def obtener_secret(nombre, defecto=None):
    try:
        return st.secrets[nombre]
    except Exception:
        return defecto


@st.cache_data(ttl=900, show_spinner=False)
def descargar_github(ruta):

    token = obtener_secret("GITHUB_TOKEN")
    repo = obtener_secret("GITHUB_REPO", REPO_DEFAULT)
    branch = obtener_secret("GITHUB_BRANCH", "main")

    if not token:
        raise ValueError("No se encontró GITHUB_TOKEN en Secrets.")

    url = f"https://api.github.com/repos/{repo}/contents/{ruta}"

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28"
    }

    respuesta = requests.get(
        url,
        headers=headers,
        params={"ref": branch},
        timeout=60
    )

    respuesta.raise_for_status()
    archivo = respuesta.json()

    contenido = archivo.get("content")
    encoding = archivo.get("encoding")

    if contenido and encoding == "base64":
        return base64.b64decode(contenido)

    # Descarga alternativa para archivos grandes
    download_url = archivo.get("download_url")

    if download_url:
        descarga = requests.get(
            download_url,
            headers={
                "Authorization": f"Bearer {token}"
            },
            timeout=120
        )

        descarga.raise_for_status()

        if descarga.content:
            return descarga.content

    raise ValueError(
        f"No se pudo descargar {ruta} desde GitHub."
    )


# ============================================================
# LECTURA DE ARCHIVOS
# ============================================================

@st.cache_data(ttl=900, show_spinner=False)
def cargar_precios():

    contenido = descargar_github(
        "data/Precios/precios.xlsx"
    )

    return pd.read_excel(
        io.BytesIO(contenido),
        sheet_name="Data"
    )


@st.cache_data(ttl=900, show_spinner=False)
def cargar_mrp():

    contenido = descargar_github(
        "data/MRP/Planificacion_MRP.xlsm"
    )

    diccionario = pd.read_excel(
        io.BytesIO(contenido),
        sheet_name="Diccionario MMPP",
        header=4,
        engine="openpyxl"
    )

    proveedores = pd.read_excel(
        io.BytesIO(contenido),
        sheet_name="Prov  Valid",
        header=4,
        engine="openpyxl"
    )

    return diccionario, proveedores


# ============================================================
# NORMALIZACIÓN DE CÓDIGOS
# ============================================================

def codigo_texto(valor):

    if pd.isna(valor):
        return None

    try:
        numero = float(valor)

        if numero.is_integer():
            return str(int(numero))

    except (ValueError, TypeError):
        pass

    return str(valor).strip().replace(" ", "")


def limpiar_texto(valor):

    if pd.isna(valor):
        return ""

    return str(valor).strip()


# ============================================================
# PREPARAR CATÁLOGO DEL MRP
# ============================================================

def preparar_catalogo(diccionario):

    diccionario = diccionario.copy()

    requeridas = [
        "Centro",
        "Material",
        "Descripción del material"
    ]

    faltantes = [
        c for c in requeridas
        if c not in diccionario.columns
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en Diccionario MMPP: "
            + ", ".join(faltantes)
        )

    diccionario["Centro"] = (
        diccionario["Centro"]
        .astype(str)
        .str.strip()
        .str.upper()
    )

    diccionario["Material"] = (
        diccionario["Material"]
        .apply(codigo_texto)
    )

    diccionario["Descripción del material"] = (
        diccionario["Descripción del material"]
        .apply(limpiar_texto)
    )

    diccionario = diccionario[
        diccionario["Centro"].isin(CENTROS.values())
    ].copy()

    diccionario = diccionario[
        diccionario["Material"].notna()
        & (diccionario["Material"] != "")
    ]

    diccionario = diccionario[
        diccionario["Descripción del material"] != ""
    ]

    # Evitar duplicados por centro y material.
    diccionario = diccionario.drop_duplicates(
        subset=["Centro", "Material"],
        keep="first"
    )

    return diccionario


# ============================================================
# PREPARAR PROVEEDORES
# ============================================================

def preparar_proveedores(proveedores):

    proveedores = proveedores.copy()

    requeridas = [
        "Acreedor",
        "Proveedor"
    ]

    faltantes = [
        c for c in requeridas
        if c not in proveedores.columns
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en Prov Valid: "
            + ", ".join(faltantes)
        )

    proveedores["Acreedor"] = (
        proveedores["Acreedor"]
        .apply(codigo_texto)
    )

    proveedores["Proveedor"] = (
        proveedores["Proveedor"]
        .apply(limpiar_texto)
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
# PREPARAR EXCEL DE PRECIOS
# ============================================================

def preparar_precios(df, mapa_proveedores):

    df = df.copy()

    requeridas = [
        "Material",
        "Centro",
        "Clase de movimiento",
        "Ctd.en UM entrada",
        "Descripción material",
        "Pedido",
        "Fecha contabiliz.",
        "Impte.mon.local",
        "Proveedor"
    ]

    faltantes = [
        c for c in requeridas
        if c not in df.columns
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en el Excel de precios: "
            + ", ".join(faltantes)
        )

    df["Material"] = (
        df["Material"].apply(codigo_texto)
    )

    df["Centro"] = (
        df["Centro"]
        .astype(str)
        .str.strip()
        .str.upper()
    )

    df["Clase de movimiento"] = pd.to_numeric(
        df["Clase de movimiento"],
        errors="coerce"
    )

    df["Cantidad"] = pd.to_numeric(
        df["Ctd.en UM entrada"],
        errors="coerce"
    )

    df["Importe CLP"] = pd.to_numeric(
        df["Impte.mon.local"],
        errors="coerce"
    )

    df["Fecha"] = pd.to_datetime(
        df["Fecha contabiliz."],
        errors="coerce"
    )

    df["Proveedor"] = (
        df["Proveedor"].apply(codigo_texto)
    )

    df["Pedido"] = (
        df["Pedido"]
        .apply(codigo_texto)
    )

    df["Descripción material"] = (
        df["Descripción material"]
        .apply(limpiar_texto)
    )

    # Considerar solamente entradas reales de mercancía.
    # El movimiento 102 corresponde a una anulación y no
    # debe sumarse como si fuera una compra adicional.
    df = df[
        df["Clase de movimiento"] == 101
    ].copy()

    df = df[
        df["Centro"].isin(CENTROS.values())
    ].copy()

    df = df.dropna(
        subset=[
            "Material",
            "Fecha",
            "Cantidad",
            "Importe CLP"
        ]
    )

    df = df[
        (df["Cantidad"] > 0)
        & (df["Importe CLP"] > 0)
    ].copy()

    # Cada posición/documento se mantiene como observación
    # individual. No se mezclan posiciones de una misma OC.
    df["Precio CLP"] = (
        df["Importe CLP"] / df["Cantidad"]
    )

    df["Nombre proveedor"] = (
        df["Proveedor"].map(mapa_proveedores)
    )

    df["Nombre proveedor"] = (
        df["Nombre proveedor"].fillna(
            "Proveedor no encontrado en MRP"
        )
    )

    df["Moneda análisis"] = df.apply(
        lambda fila: (
            "USD"
            if fila["Material"] in MATERIALES_USD.get(
                fila["Centro"], set()
            )
            else "CLP"
        ),
        axis=1
    )

    # En este Excel, el importe local está en CLP.
    # No se presenta como USD original.
    df["Precio análisis"] = df["Precio CLP"]

    df["Precio unitario"] = df["Precio CLP"]

    return df


# ============================================================
# UNIR CATÁLOGO CON PRECIOS
# ============================================================

def construir_base(catalogo, precios):

    base = catalogo.merge(
        precios,
        on=["Centro", "Material"],
        how="left",
        suffixes=("_MRP", "_SAP")
    )

    base["Descripción"] = (
        base["Descripción del material"]
        .fillna(base.get("Descripción material"))
    )

    base["Tiene compras"] = base["Fecha"].notna()

    return base


# ============================================================
# VARIACIÓN DE PRECIOS
# ============================================================

def calcular_top5(datos):

    filas = []

    con_precios = datos[
        datos["Fecha"].notna()
    ].copy()

    for (material, descripcion), grupo in con_precios.groupby(
        ["Material", "Descripción"],
        dropna=False
    ):

        grupo = grupo.sort_values("Fecha")

        if len(grupo) < 2:
            continue

        primero = grupo.iloc[0]
        ultimo = grupo.iloc[-1]

        precio_inicial = primero["Precio unitario"]
        precio_final = ultimo["Precio unitario"]

        if (
            pd.isna(precio_inicial)
            or pd.isna(precio_final)
            or precio_inicial == 0
        ):
            continue

        variacion = (
            (precio_final / precio_inicial) - 1
        ) * 100

        filas.append({
            "Código": str(material),
            "Materia prima": descripcion,
            "Precio inicial": precio_inicial,
            "Precio reciente": precio_final,
            "Variación (%)": variacion,
            "Moneda": "CLP",
            "Compras": len(grupo)
        })

    resultado = pd.DataFrame(filas)

    if resultado.empty:
        return resultado

    resultado["Variación absoluta"] = (
        resultado["Variación (%)"].abs()
    )

    resultado = resultado.sort_values(
        "Variación absoluta",
        ascending=False
    ).head(5)

    return resultado.drop(
        columns=["Variación absoluta"]
    )


# ============================================================
# INTERFAZ
# ============================================================

st.title("💲 Evolución de precios de materias primas")

st.caption(
    "Análisis de precios por planta, materia prima, "
    "orden de compra y proveedor."
)


# ============================================================
# CARGAR INFORMACIÓN
# ============================================================

try:

    with st.spinner("Cargando información desde GitHub..."):

        precios_raw = cargar_precios()

        diccionario_raw, proveedores_raw = cargar_mrp()

        catalogo = preparar_catalogo(
            diccionario_raw
        )

        mapa_proveedores = preparar_proveedores(
            proveedores_raw
        )

        precios = preparar_precios(
            precios_raw,
            mapa_proveedores
        )

        base = construir_base(
            catalogo,
            precios
        )

except Exception as error:

    st.error(
        f"No fue posible cargar la información: {error}"
    )

    st.info(
        "Verifica que los archivos estén guardados en GitHub "
        "en data/Precios/precios.xlsx y "
        "data/MRP/Planificacion_MRP.xlsm."
    )

    st.stop()


# ============================================================
# TRES TARJETAS DE SELECCIÓN
# ============================================================

st.subheader("Selecciona una planta")

if "planta_precios" not in st.session_state:
    st.session_state.planta_precios = "Río Loa"

col1, col2, col3 = st.columns(3)

plantas_columnas = [
    (col1, "Río Loa"),
    (col2, "Prillex"),
    (col3, "Punta Teatinos")
]

for columna, nombre in plantas_columnas:

    centro_tarjeta = CENTROS[nombre]

    cantidad_materiales = catalogo[
        catalogo["Centro"] == centro_tarjeta
    ]["Material"].nunique()

    cantidad_compras = precios[
        precios["Centro"] == centro_tarjeta
    ].shape[0]

    seleccionado = (
        st.session_state.planta_precios == nombre
    )

    with columna:

        color = COLORES[nombre]

        fondo = (
            "#EAF2F8"
            if seleccionado
            else "#FFFFFF"
        )

        st.markdown(
            f"""
            <div style="
                background:{fondo};
                border:2px solid {color};
                border-radius:12px;
                padding:15px;
                text-align:center;
                margin-bottom:8px;
            ">
                <h3 style="color:{color}; margin:0;">
                    {nombre}
                </h3>
                <p style="margin:5px 0 0 0; color:#64748B;">
                    {centro_tarjeta}
                </p>
                <p style="margin:5px 0 0 0;">
                    {cantidad_materiales} materias primas
                </p>
                <p style="margin:0;">
                    {cantidad_compras} registros de compra
                </p>
            </div>
            """,
            unsafe_allow_html=True
        )

        if st.button(
            "Seleccionada" if seleccionado else "Seleccionar",
            key=f"btn_{centro_tarjeta}",
            use_container_width=True
        ):

            st.session_state.planta_precios = nombre
            st.rerun()


planta = st.session_state.planta_precios
centro = CENTROS[planta]

datos = base[
    base["Centro"] == centro
].copy()

datos_precios = datos[
    datos["Fecha"].notna()
].copy()


# ============================================================
# INDICADORES
# ============================================================

st.divider()

total_materiales = datos["Material"].nunique()

materiales_con_compras = datos_precios[
    "Material"
].nunique()

materiales_sin_compras = (
    total_materiales - materiales_con_compras
)

total_ordenes = datos_precios["Pedido"].nunique()

m1, m2, m3, m4 = st.columns(4)

m1.metric(
    "Materias primas del catálogo",
    f"{total_materiales:,}"
)

m2.metric(
    "Materias primas con compras",
    f"{materiales_con_compras:,}"
)

m3.metric(
    "Materias primas sin compras",
    f"{materiales_sin_compras:,}"
)

m4.metric(
    "Órdenes de compra",
    f"{total_ordenes:,}"
)


# ============================================================
# TOP 5 EN TABLA
# ============================================================

st.divider()

st.subheader(
    "Top 5 materias primas con mayor variación de precios"
)

top5 = calcular_top5(datos_precios)

if top5.empty:

    st.info(
        "No hay suficientes registros de compra para calcular "
        "variaciones de precios en esta planta."
    )

else:

    tabla_top = top5.copy()

    tabla_top["Precio inicial"] = (
        tabla_top["Precio inicial"]
        .map(lambda x: f"${x:,.2f}")
    )

    tabla_top["Precio reciente"] = (
        tabla_top["Precio reciente"]
        .map(lambda x: f"${x:,.2f}")
    )

    tabla_top["Variación (%)"] = (
        tabla_top["Variación (%)"]
        .map(lambda x: f"{x:+.2f}%")
    )

    st.dataframe(
        tabla_top,
        use_container_width=True,
        hide_index=True
    )


# ============================================================
# BUSCADOR DE MATERIAS PRIMAS
# ============================================================

st.divider()

st.subheader("Consulta de una materia prima")

busqueda = st.text_input(
    "Buscar por código o nombre",
    placeholder="Escribe un código o nombre de materia prima"
)

opciones = datos[
    ["Material", "Descripción"]
].drop_duplicates().copy()

opciones["Material"] = (
    opciones["Material"].astype(str)
)

opciones["Opción"] = (
    opciones["Material"]
    + " -- "
    + opciones["Descripción"].astype(str)
)

if busqueda.strip():

    opciones = opciones[
        opciones["Material"].str.contains(
            busqueda.strip(),
            case=False,
            na=False
        )
        |
        opciones["Descripción"].str.contains(
            busqueda.strip(),
            case=False,
            na=False
        )
    ]

opciones = opciones.sort_values(
    ["Material", "Descripción"]
)

if opciones.empty:

    st.warning(
        "No se encontraron materias primas."
    )

    st.stop()


seleccion = st.selectbox(
    "Materia prima",
    opciones["Opción"].tolist()
)

codigo = seleccion.split(" -- ", 1)[0]

detalle = datos_precios[
    datos_precios["Material"].astype(str) == codigo
].copy()

detalle = detalle.sort_values("Fecha")


# ============================================================
# INFORMACIÓN DEL MATERIAL
# ============================================================

fila_catalogo = datos[
    datos["Material"].astype(str) == codigo
].iloc[0]

st.markdown(
    f"**Código:** {codigo}  \n"
    f"**Descripción:** {fila_catalogo['Descripción']}"
)

if detalle.empty:

    st.warning(
        "Esta materia prima pertenece al catálogo de la planta, "
        "pero no tiene compras registradas en el Excel de precios "
        "actualmente cargado."
    )

    st.stop()


# ============================================================
# INDICADORES DEL MATERIAL
# ============================================================

primer_registro = detalle.iloc[0]
ultimo_registro = detalle.iloc[-1]

precio_inicial = primer_registro["Precio unitario"]
precio_actual = ultimo_registro["Precio unitario"]

if precio_inicial != 0:

    variacion_material = (
        (precio_actual / precio_inicial) - 1
    ) * 100

else:

    variacion_material = 0


a, b, c, d = st.columns(4)

a.metric(
    "Registros de compra",
    len(detalle)
)

b.metric(
    "Primera contabilización",
    primer_registro["Fecha"].strftime("%d-%m-%Y")
)

c.metric(
    "Última contabilización",
    ultimo_registro["Fecha"].strftime("%d-%m-%Y")
)

d.metric(
    "Variación del período",
    f"{variacion_material:+.2f}%"
)


# ============================================================
# GRÁFICO DE EVOLUCIÓN
# ============================================================

st.divider()

st.subheader(
    "Evolución histórica de precios"
)

fig = px.line(
    detalle,
    x="Fecha",
    y="Precio unitario",
    color="Moneda análisis",
    markers=True,
    hover_data={
        "Pedido": True,
        "Nombre proveedor": True,
        "Cantidad": True,
        "Precio unitario": ":,.2f",
        "Fecha": "|%d-%m-%Y"
    },
    labels={
        "Fecha": "Fecha de contabilización",
        "Precio unitario": "Precio unitario (CLP)",
        "Moneda análisis": "Moneda"
    }
)

fig.update_traces(
    line=dict(width=3),
    marker=dict(size=8)
)

fig.update_layout(
    height=450,
    plot_bgcolor="white",
    paper_bgcolor="white",
    xaxis_title="Fecha de contabilización",
    yaxis_title="Precio unitario (CLP)",
    hovermode="closest"
)

st.plotly_chart(
    fig,
    use_container_width=True
)


# ============================================================
# TABLA DE ÓRDENES DE COMPRA
# ============================================================

st.divider()

st.subheader("Detalle de órdenes de compra")

columnas_detalle = [
    "Material",
    "Descripción material",
    "Pedido",
    "Fecha",
    "Cantidad",
    "Precio unitario",
    "Importe CLP",
    "Moneda",
    "Proveedor",
    "Nombre proveedor"
]

tabla = detalle[
    [c for c in columnas_detalle if c in detalle.columns]
].copy()

tabla = tabla.rename(
    columns={
        "Material": "Código material",
        "Descripción material": "Materia prima",
        "Pedido": "N.º de OC",
        "Fecha": "Fecha contabilización",
        "Cantidad": "Cantidad recibida",
        "Precio unitario": "Precio unitario CLP",
        "Importe CLP": "Importe contabilizado CLP",
        "Moneda": "Moneda SAP",
        "Proveedor": "Código proveedor",
        "Nombre proveedor": "Proveedor"
    }
)

tabla["Fecha contabilización"] = (
    tabla["Fecha contabilización"]
    .dt.strftime("%d-%m-%Y")
)

st.dataframe(
    tabla.sort_values(
        "Fecha contabilización",
        ascending=False
    ),
    use_container_width=True,
    hide_index=True
)


# ============================================================
# MATERIAS PRIMAS SIN COMPRAS
# ============================================================

with st.expander(
    "Ver materias primas del catálogo sin compras registradas"
):

    sin_compras = datos[
        ~datos["Material"].isin(
            datos_precios["Material"].unique()
        )
    ][
        ["Material", "Descripción"]
    ].drop_duplicates()

    sin_compras = sin_compras.rename(
        columns={
            "Material": "Código material",
            "Descripción": "Materia prima"
        }
    )

    st.dataframe(
        sin_compras.sort_values("Código material"),
        use_container_width=True,
        hide_index=True
    )


# ============================================================
# DESCARGA
# ============================================================

csv = tabla.to_csv(
    index=False
).encode("utf-8-sig")

st.download_button(
    "Descargar detalle de compras",
    data=csv,
    file_name=f"precios_{centro}_{codigo}.csv",
    mime="text/csv"
)


# ============================================================
# PIE DE PÁGINA
# ============================================================

st.markdown(
    """
    <div style="
        text-align:center;
        color:#8492A6;
        font-size:12px;
        margin-top:40px;
        padding:15px;
    ">
        ENAEX CHILE | EVOLUCIÓN DE PRECIOS DE MATERIAS PRIMAS
    </div>
    """,
    unsafe_allow_html=True
)
