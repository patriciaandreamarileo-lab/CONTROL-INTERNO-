import base64
import io
import requests
import pandas as pd
import streamlit as st
import plotly.express as px

# ============================================================
# 1. CONFIGURACIÓN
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
    "Río Loa": "#269653",
    "Prillex": "#E0A500",
    "Punta Teatinos": "#2878D0"
}

REPO_DEFAULT = "patriciaandreamarileo-lab/CONTROL-INTERNO-"

# Lista USD pendiente de incorporar con la clasificación
# original validada. No se deduce la moneda desde SAP.
MATERIALES_USD = {
    "E024": set(),
    "E002": set(),
    "E026": set()
}


# ============================================================
# 2. CONEXIÓN CON GITHUB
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
        raise ValueError(
            "No se encontró GITHUB_TOKEN en los Secrets."
        )

    url = (
        f"https://api.github.com/repos/"
        f"{repo}/contents/{ruta}"
    )

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28"
    }

    response = requests.get(
        url,
        headers=headers,
        params={"ref": branch},
        timeout=60
    )

    response.raise_for_status()

    archivo = response.json()

    contenido = archivo.get("content")
    encoding = archivo.get("encoding")

    # Archivos pequeños
    if contenido and encoding == "base64":
        return base64.b64decode(contenido)

    # Archivos grandes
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
# 3. CARGA DE EXCEL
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
# 4. NORMALIZACIÓN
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


def normalizar_fecha(serie):

    return pd.to_datetime(
        serie,
        errors="coerce"
    )


# ============================================================
# 5. CATÁLOGO DE MATERIAS PRIMAS
# ============================================================

def preparar_catalogo(diccionario):

    df = diccionario.copy()

    requeridas = [
        "Centro",
        "Material",
        "Descripción del material"
    ]

    faltantes = [
        c for c in requeridas
        if c not in df.columns
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en Diccionario MMPP: "
            + ", ".join(faltantes)
        )

    df["Centro"] = (
        df["Centro"]
        .astype(str)
        .str.strip()
        .str.upper()
    )

    df["Material"] = df["Material"].apply(
        codigo_texto
    )

    df["Descripción"] = (
        df["Descripción del material"]
        .apply(limpiar_texto)
    )

    df = df[
        df["Centro"].isin(CENTROS.values())
    ].copy()

    df = df[
        df["Material"].notna()
        & (df["Material"] != "")
        & (df["Descripción"] != "")
    ].copy()

    df = df.drop_duplicates(
        subset=["Centro", "Material"],
        keep="first"
    )

    return df


# ============================================================
# 6. PROVEEDORES
# ============================================================

def preparar_proveedores(proveedores):

    df = proveedores.copy()

    requeridas = [
        "Acreedor",
        "Proveedor"
    ]

    faltantes = [
        c for c in requeridas
        if c not in df.columns
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en Prov Valid: "
            + ", ".join(faltantes)
        )

    df["Acreedor"] = df["Acreedor"].apply(
        codigo_texto
    )

    df["Proveedor"] = df["Proveedor"].apply(
        limpiar_texto
    )

    df = df.dropna(
        subset=["Acreedor"]
    )

    df = df.drop_duplicates(
        subset=["Acreedor"],
        keep="first"
    )

    return dict(
        zip(
            df["Acreedor"],
            df["Proveedor"]
        )
    )


# ============================================================
# 7. PRECIOS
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

    df["Material"] = df["Material"].apply(
        codigo_texto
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

    df["Fecha"] = normalizar_fecha(
        df["Fecha contabiliz."]
    )

    df["Pedido"] = df["Pedido"].apply(
        codigo_texto
    )

    df["Proveedor"] = df["Proveedor"].apply(
        codigo_texto
    )

    df["Descripción SAP"] = (
        df["Descripción material"]
        .apply(limpiar_texto)
    )

    # Solo entradas 101.
    # Las anulaciones 102 no se contabilizan como compras.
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

    # Precio unitario contable en CLP.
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
        lambda r: (
            "USD"
            if r["Material"] in MATERIALES_USD.get(
                r["Centro"], set()
            )
            else "CLP"
        ),
        axis=1
    )

    # El importe del Excel está en moneda local CLP.
    # No se presenta como precio USD original.
    df["Precio unitario"] = df["Precio CLP"]

    return df


# ============================================================
# 8. TOP 5
# ============================================================

def calcular_top5(datos):

    filas = []

    for (material, descripcion), grupo in datos.groupby(
        ["Material", "Descripción"],
        dropna=False
    ):

        grupo = grupo.sort_values("Fecha")

        # Se necesitan al menos dos observaciones.
        if len(grupo) < 2:
            continue

        inicial = grupo.iloc[0]["Precio unitario"]
        reciente = grupo.iloc[-1]["Precio unitario"]

        if pd.isna(inicial) or inicial == 0:
            continue

        variacion = (
            (reciente / inicial) - 1
        ) * 100

        filas.append({
            "Código": str(material),
            "Materia prima": descripcion,
            "Precio inicial": inicial,
            "Precio reciente": reciente,
            "Variación (%)": variacion,
            "Compras": len(grupo)
        })

    resultado = pd.DataFrame(filas)

    if resultado.empty:
        return resultado

    resultado["Orden"] = (
        resultado["Variación (%)"].abs()
    )

    resultado = resultado.sort_values(
        "Orden",
        ascending=False
    ).head(5)

    return resultado.drop(
        columns=["Orden"]
    )


# ============================================================
# 9. ENCABEZADO
# ============================================================

st.title("💲 Evolución de precios de materias primas")

st.caption(
    "Análisis de precios por planta, materia prima, "
    "orden de compra y proveedor."
)


# ============================================================
# 10. CARGA DE INFORMACIÓN
# ============================================================

try:

    with st.spinner("Cargando información..."):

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

except Exception as e:

    st.error(
        f"No fue posible cargar la información: {e}"
    )

    st.stop()


# ============================================================
# 11. SELECCIÓN DE PLANTA
# DISEÑO COMO LA IMAGEN 3
# ============================================================

st.markdown(
    """
    <style>
    div.stButton > button {
        border-radius: 9px;
        min-height: 42px;
        font-weight: 500;
    }
    </style>
    """,
    unsafe_allow_html=True
)

if "planta_precios" not in st.session_state:
    st.session_state.planta_precios = "Río Loa"

col1, col2, col3 = st.columns(3)

with col1:
    if st.button(
        "RÍO LOA",
        key="seleccionar_rio",
        use_container_width=True
    ):
        st.session_state.planta_precios = "Río Loa"

with col2:
    if st.button(
        "PRILLEX",
        key="seleccionar_prillex",
        use_container_width=True
    ):
        st.session_state.planta_precios = "Prillex"

with col3:
    if st.button(
        "PUNTA TEATINOS",
        key="seleccionar_teatinos",
        use_container_width=True
    ):
        st.session_state.planta_precios = "Punta Teatinos"


planta = st.session_state.planta_precios
centro = CENTROS[planta]
color = COLORES[planta]

# Franja de color de ancho completo
st.markdown(
    f"""
    <div style="
        background-color:{color};
        color:white;
        border-radius:10px;
        padding:18px 20px;
        margin-top:18px;
        margin-bottom:22px;
        font-size:20px;
        font-weight:700;
    ">
        {planta.upper()}
        <span style="font-size:14px; font-weight:400;">
            | Centro {centro}
        </span>
    </div>
    """,
    unsafe_allow_html=True
)

# Los botones actualizan el estado al siguiente rerun.
# Este rerun permite que cambien la franja y los datos.
if st.session_state.get("_ultima_planta") != planta:
    st.session_state["_ultima_planta"] = planta


# ============================================================
# 12. DATOS DE LA PLANTA
# ============================================================

datos_catalogo = catalogo[
    catalogo["Centro"] == centro
].copy()

datos_precios = precios[
    precios["Centro"] == centro
].copy()

# Cruce de precios con catálogo.
# LEFT JOIN: no elimina materiales sin compras.
datos = datos_catalogo.merge(
    datos_precios,
    on=["Centro", "Material"],
    how="left",
    suffixes=("_MRP", "_SAP")
)

# La descripción oficial siempre viene del diccionario MRP.
datos["Descripción"] = datos["Descripción"]

datos["Tiene compras"] = datos["Fecha"].notna()


# ============================================================
# 13. INDICADORES
# ============================================================

total_materiales = datos_catalogo["Material"].nunique()

materiales_con_compra = datos_precios[
    "Material"
].nunique()

materiales_sin_compra = max(
    total_materiales - materiales_con_compra,
    0
)

total_registros = len(datos_precios)

total_ordenes = datos_precios[
    "Pedido"
].nunique()

m1, m2, m3, m4 = st.columns(4)

m1.metric(
    "Materias primas",
    f"{total_materiales:,}"
)

m2.metric(
    "Materias primas con compras",
    f"{materiales_con_compra:,}"
)

m3.metric(
    "Materias primas sin compras",
    f"{materiales_sin_compra:,}"
)

m4.metric(
    "Órdenes de compra",
    f"{total_ordenes:,}"
)


# ============================================================
# 14. TOP 5 EN TABLA
# ============================================================

st.divider()

st.subheader(
    "Top 5 materias primas con mayor variación de precios"
)

top5 = calcular_top5(datos_precios.merge(
    datos_catalogo[
        ["Centro", "Material", "Descripción"]
    ],
    on=["Centro", "Material"],
    how="left"
))

if top5.empty:

    st.info(
        "No hay suficientes compras de una misma materia prima "
        "para calcular variaciones en esta planta."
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
# 15. BUSCADOR DE MATERIAS PRIMAS
# ============================================================

st.divider()

st.subheader("Consulta de una materia prima")

busqueda = st.text_input(
    "Buscar por código o nombre",
    placeholder="Escribe un código o nombre de materia prima"
)

opciones = datos_catalogo[
    ["Material", "Descripción"]
].drop_duplicates().copy()

opciones["Material"] = (
    opciones["Material"].astype(str)
)

opciones["Opción"] = (
    opciones["Material"]
    + " -- "
    + opciones["Descripción"]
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
        "No se encontraron materias primas con ese criterio."
    )

else:

    seleccion = st.selectbox(
        "Materia prima",
        opciones["Opción"].tolist()
    )

    codigo = seleccion.split(" -- ", 1)[0]

    # Datos de catálogo, incluso si no existen compras.
    material_catalogo = datos_catalogo[
        datos_catalogo["Material"].astype(str) == codigo
    ].iloc[0]

    detalle = datos_precios[
        datos_precios["Material"].astype(str) == codigo
    ].copy()

    detalle = detalle.sort_values("Fecha")

    # ========================================================
    # 16. INFORMACIÓN GENERAL DEL MATERIAL
    # ========================================================

    st.markdown(
        f"""
        **Código:** {codigo}

        **Descripción:** {material_catalogo['Descripción']}
        """
    )

    if "UM" in material_catalogo.index:
        st.caption(
            f"Unidad de medida: {material_catalogo['UM']}"
        )

    if detalle.empty:

        st.warning(
            "Esta materia prima pertenece al catálogo de la planta, "
            "pero no tiene compras registradas en el Excel de precios "
            "actualmente cargado."
        )

        # No detener la página: el catálogo y el resto del panel
        # siguen visibles.
        st.info(
            "Cuando el Excel de precios incluya compras de este "
            "material, aquí aparecerán sus indicadores, evolución "
            "histórica y detalle de órdenes de compra."
        )

    else:

        # ====================================================
        # 17. INDICADORES DEL MATERIAL
        # ====================================================

        primero = detalle.iloc[0]
        ultimo = detalle.iloc[-1]

        precio_inicial = primero["Precio unitario"]
        precio_actual = ultimo["Precio unitario"]

        variacion = (
            (precio_actual / precio_inicial - 1) * 100
            if precio_inicial != 0
            else 0
        )

        a, b, c, d = st.columns(4)

        a.metric(
            "Registros de compra",
            len(detalle)
        )

        b.metric(
            "Primera contabilización",
            primero["Fecha"].strftime("%d-%m-%Y")
        )

        c.metric(
            "Última contabilización",
            ultimo["Fecha"].strftime("%d-%m-%Y")
        )

        d.metric(
            "Variación del período",
            f"{variacion:+.2f}%"
        )

        # ====================================================
        # 18. EVOLUCIÓN DE PRECIOS
        # ====================================================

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
                "Precio unitario": "Precio unitario CLP",
                "Moneda análisis": "Clasificación"
            }
        )

        fig.update_traces(
            line=dict(width=3),
            marker=dict(size=8)
        )

        fig.update_layout(
            height=430,
            plot_bgcolor="white",
            paper_bgcolor="white",
            xaxis_title="Fecha de contabilización",
            yaxis_title="Precio unitario CLP",
            hovermode="closest"
        )

        st.plotly_chart(
            fig,
            use_container_width=True
        )

        # ====================================================
        # 19. DETALLE DE ÓRDENES
        # ====================================================

        st.divider()

        st.subheader(
            "Detalle de órdenes de compra"
        )

        columnas = [
            "Material",
            "Descripción SAP",
            "Pedido",
            "Fecha",
            "Cantidad",
            "Precio unitario",
            "Importe CLP",
            "Proveedor",
            "Nombre proveedor"
        ]

        tabla = detalle[
            [c for c in columnas if c in detalle.columns]
        ].copy()

        tabla = tabla.rename(
            columns={
                "Material": "Código material",
                "Descripción SAP": "Materia prima",
                "Pedido": "N.º de OC",
                "Fecha": "Fecha contabilización",
                "Cantidad": "Cantidad recibida",
                "Precio unitario": "Precio unitario CLP",
                "Importe CLP": "Importe contabilizado CLP",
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
# 20. CATÁLOGO SIN COMPRAS
# ============================================================

with st.expander(
    "Ver materias primas del catálogo sin compras registradas"
):

    materiales_comprados = set(
        datos_precios["Material"].dropna().astype(str)
    )

    sin_compras = datos_catalogo[
        ~datos_catalogo["Material"].astype(str).isin(
            materiales_comprados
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
# 21. PIE DE PÁGINA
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
