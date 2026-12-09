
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
        raise ValueError("No se encontró GITHUB_TOKEN.")

    url = f"https://api.github.com/repos/{repo}/contents/{ruta}"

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

    if contenido and archivo.get("encoding") == "base64":
        return base64.b64decode(contenido)

    download_url = archivo.get("download_url")

    if download_url:
        descarga = requests.get(
            download_url,
            headers={"Authorization": f"Bearer {token}"},
            timeout=120
        )
        descarga.raise_for_status()

        if descarga.content:
            return descarga.content

    raise ValueError(
        f"No se pudo descargar {ruta} desde GitHub."
    )


# ============================================================
# 3. CARGA DE ARCHIVOS
# ============================================================

@st.cache_data(ttl=900, show_spinner=False)
def cargar_precios():

    contenido = descargar_github(
        "data/Precios/precios.xlsx"
    )

    return pd.read_excel(
        io.BytesIO(contenido),
        sheet_name="Data",
        engine="openpyxl"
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


def texto_limpio(valor):

    if pd.isna(valor):
        return ""

    return str(valor).strip()


def normalizar_centro(valor):

    if pd.isna(valor):
        return ""

    return str(valor).strip().upper()


# ============================================================
# 5. CATÁLOGO DE MATERIAS PRIMAS
# ============================================================

def preparar_catalogo(df):

    df = df.copy()

    requeridas = [
        "Centro",
        "Material",
        "Descripción del material"
    ]

    faltantes = [
        c for c in requeridas if c not in df.columns
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en Diccionario MMPP: "
            + ", ".join(faltantes)
        )

    df["Centro"] = df["Centro"].apply(normalizar_centro)
    df["Material"] = df["Material"].apply(codigo_texto)

    df["Descripción"] = (
        df["Descripción del material"].apply(texto_limpio)
    )

    df = df[
        df["Centro"].isin(CENTROS.values())
    ].copy()

    df = df.dropna(subset=["Material"])

    df = df[
        (df["Material"] != "")
        & (df["Descripción"] != "")
    ]

    df = df.drop_duplicates(
        subset=["Centro", "Material"],
        keep="first"
    )

    return df


# ============================================================
# 6. PROVEEDORES
# ============================================================

def preparar_proveedores(df):

    df = df.copy()

    requeridas = ["Acreedor", "Proveedor"]

    faltantes = [
        c for c in requeridas if c not in df.columns
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en Prov Valid: "
            + ", ".join(faltantes)
        )

    df["Acreedor"] = df["Acreedor"].apply(codigo_texto)
    df["Proveedor"] = df["Proveedor"].apply(texto_limpio)

    df = df.dropna(subset=["Acreedor"])

    df = df.drop_duplicates(
        subset=["Acreedor"],
        keep="first"
    )

    return dict(zip(df["Acreedor"], df["Proveedor"]))


# ============================================================
# 7. PREPARACIÓN DE COMPRAS
# ============================================================

def preparar_precios(df, mapa_proveedores):

    df = df.copy()

    requeridas = [
        "Material",
        "Centro",
        "Ctd.en UM entrada",
        "Descripción material",
        "Pedido",
        "Fecha contabiliz.",
        "Impte.mon.local",
        "Proveedor"
    ]

    faltantes = [
        c for c in requeridas if c not in df.columns
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en el Excel de precios: "
            + ", ".join(faltantes)
        )

    # Códigos como texto
    df["Material"] = df["Material"].apply(codigo_texto)
    df["Centro"] = df["Centro"].apply(normalizar_centro)
    df["Pedido"] = df["Pedido"].apply(codigo_texto)
    df["Proveedor"] = df["Proveedor"].apply(codigo_texto)

    # Datos numéricos
    df["Cantidad"] = pd.to_numeric(
        df["Ctd.en UM entrada"],
        errors="coerce"
    )

    df["Importe CLP"] = pd.to_numeric(
        df["Impte.mon.local"],
        errors="coerce"
    )

    # Fecha de contabilización
    df["Fecha"] = pd.to_datetime(
        df["Fecha contabiliz."],
        errors="coerce",
        dayfirst=True
    )

    df["Descripción SAP"] = (
        df["Descripción material"].apply(texto_limpio)
    )

    # Normalizar movimiento si existe
    if "Clase de movimiento" in df.columns:

        df["Movimiento"] = (
            df["Clase de movimiento"]
            .astype(str)
            .str.replace(".0", "", regex=False)
            .str.strip()
        )

        # Excluir anulaciones, pero no exigir exclusivamente 101.
        df = df[
            ~df["Movimiento"].isin(["102", "106"])
        ].copy()

    # Solo centros que pertenecen a las tres plantas
    df = df[
        df["Centro"].isin(CENTROS.values())
    ].copy()

    # Una compra debe tener OC, material, fecha, cantidad e importe.
    df = df.dropna(
        subset=[
            "Material",
            "Pedido",
            "Fecha",
            "Cantidad",
            "Importe CLP"
        ]
    )

    df = df[
        (df["Pedido"] != "")
        & (df["Cantidad"] > 0)
        & (df["Importe CLP"] > 0)
    ].copy()

    # Precio unitario en CLP
    df["Precio unitario"] = (
        df["Importe CLP"] / df["Cantidad"]
    )

    # Nombre del proveedor
    df["Nombre proveedor"] = (
        df["Proveedor"].map(mapa_proveedores)
    )

    df["Nombre proveedor"] = (
        df["Nombre proveedor"].fillna(
            "Proveedor no encontrado en MRP"
        )
    )

    return df


# ============================================================
# 8. TOP 5 MATERIAS PRIMAS
# ============================================================

def calcular_top5(df):

    filas = []

    for (material, descripcion), grupo in df.groupby(
        ["Material", "Descripción"],
        dropna=False
    ):

        grupo = grupo.sort_values("Fecha")

        if len(grupo) < 2:
            continue

        inicial = grupo.iloc[0]["Precio unitario"]
        reciente = grupo.iloc[-1]["Precio unitario"]

        if pd.isna(inicial) or inicial <= 0:
            continue

        variacion = (
            (reciente / inicial) - 1
        ) * 100

        filas.append({
            "Código": str(material),
            "Materia prima": descripcion,
            "Precio inicial CLP": inicial,
            "Precio reciente CLP": reciente,
            "Variación (%)": variacion,
            "Cantidad de compras": len(grupo)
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

    return resultado.drop(columns=["Orden"])


# ============================================================
# 9. TÍTULO
# ============================================================

st.title("💲 Evolución de precios de materias primas")

st.caption(
    "Análisis de precios por planta, materia prima, "
    "orden de compra y proveedor."
)


# ============================================================
# 10. CARGA
# ============================================================

try:

    with st.spinner("Cargando archivos desde GitHub..."):

        precios_raw = cargar_precios()

        diccionario_raw, proveedores_raw = cargar_mrp()

        catalogo = preparar_catalogo(diccionario_raw)

        mapa_proveedores = preparar_proveedores(
            proveedores_raw
        )

        precios = preparar_precios(
            precios_raw,
            mapa_proveedores
        )

except Exception as e:

    st.error(f"No fue posible cargar la información: {e}")
    st.stop()


# ============================================================
# 11. DIAGNÓSTICO DE REGISTROS
# ============================================================

with st.expander("Diagnóstico de compras leídas"):

    diagnostico = []

    for nombre, centro_codigo in CENTROS.items():

        registros = precios[
            precios["Centro"] == centro_codigo
        ]

        diagnostico.append({
            "Planta": nombre,
            "Centro": centro_codigo,
            "Registros de compra": len(registros),
            "Materias primas": registros["Material"].nunique(),
            "Órdenes de compra": registros["Pedido"].nunique()
        })

    st.dataframe(
        pd.DataFrame(diagnostico),
        use_container_width=True,
        hide_index=True
    )

    st.caption(
        "Este diagnóstico muestra los registros que superaron "
        "los filtros de compra del archivo de precios."
    )


# ============================================================
# 12. SELECCIÓN DE PLANTA
# ============================================================

if "planta_precios" not in st.session_state:
    st.session_state.planta_precios = "Río Loa"

col1, col2, col3 = st.columns(3)

with col1:
    if st.button("RÍO LOA", use_container_width=True):
        st.session_state.planta_precios = "Río Loa"
        st.rerun()

with col2:
    if st.button("PRILLEX", use_container_width=True):
        st.session_state.planta_precios = "Prillex"
        st.rerun()

with col3:
    if st.button("PUNTA TEATINOS", use_container_width=True):
        st.session_state.planta_precios = "Punta Teatinos"
        st.rerun()


planta = st.session_state.planta_precios
centro = CENTROS[planta]
color = COLORES[planta]

st.markdown(
    f"""
    <div style="
        background:{color};
        color:white;
        border-radius:10px;
        padding:18px 20px;
        margin-top:18px;
        margin-bottom:22px;
        font-size:20px;
        font-weight:700;
    ">
        {planta.upper()}
        <span style="font-size:14px;font-weight:400;">
            | Centro {centro}
        </span>
    </div>
    """,
    unsafe_allow_html=True
)


# ============================================================
# 13. DATOS DE LA PLANTA
# ============================================================

datos_catalogo = catalogo[
    catalogo["Centro"] == centro
].copy()

datos_precios = precios[
    precios["Centro"] == centro
].copy()

# Agregar descripción oficial del MRP a las compras.
datos_precios = datos_precios.merge(
    datos_catalogo[
        ["Centro", "Material", "Descripción"]
    ],
    on=["Centro", "Material"],
    how="left"
)

# Para materiales que no aparezcan en el catálogo,
# conservar la descripción de SAP.
datos_precios["Descripción"] = (
    datos_precios["Descripción"]
    .fillna(datos_precios["Descripción SAP"])
)


# ============================================================
# 14. INDICADORES
# ============================================================

total_materiales = datos_catalogo["Material"].nunique()

materiales_con_compras = datos_precios[
    "Material"
].nunique()

materiales_sin_compras = max(
    total_materiales - materiales_con_compras,
    0
)

total_ordenes = datos_precios["Pedido"].nunique()

m1, m2, m3, m4 = st.columns(4)

m1.metric("Materias primas", f"{total_materiales:,}")
m2.metric("Materias primas con compras", f"{materiales_con_compras:,}")
m3.metric("Materias primas sin compras", f"{materiales_sin_compras:,}")
m4.metric("Órdenes de compra", f"{total_ordenes:,}")


# ============================================================
# 15. TOP 5 EN TABLA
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

    tabla_top["Precio inicial CLP"] = (
        tabla_top["Precio inicial CLP"]
        .map(lambda x: f"${x:,.2f}")
    )

    tabla_top["Precio reciente CLP"] = (
        tabla_top["Precio reciente CLP"]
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
# 16. BUSCADOR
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

opciones["Material"] = opciones["Material"].astype(str)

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

    st.warning("No se encontraron materias primas.")

else:

    seleccion = st.selectbox(
        "Materia prima",
        opciones["Opción"].tolist()
    )

    codigo = seleccion.split(" -- ", 1)[0]

    material_catalogo = datos_catalogo[
        datos_catalogo["Material"].astype(str) == codigo
    ].iloc[0]

    detalle = datos_precios[
        datos_precios["Material"].astype(str) == codigo
    ].copy()

    detalle = detalle.sort_values("Fecha")

    st.markdown(
        f"""
        **Código:** {codigo}

        **Descripción:** {material_catalogo['Descripción']}
        """
    )

    if detalle.empty:

        st.warning(
            "Esta materia prima pertenece al catálogo de la planta, "
            "pero no tiene compras registradas en el Excel de precios."
        )

        st.info(
            "Cuando existan compras registradas, se mostrarán "
            "los indicadores, el gráfico histórico y el detalle."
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

        a.metric("Registros de compra", len(detalle))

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
        # 18. GRÁFICO HISTÓRICO
        # ====================================================

        st.divider()

        st.subheader("Evolución histórica de precios")

        fig = px.line(
            detalle,
            x="Fecha",
            y="Precio unitario",
            markers=True,
            hover_data=[
                "Pedido",
                "Nombre proveedor",
                "Cantidad",
                "Precio unitario"
            ],
            labels={
                "Fecha": "Fecha de contabilización",
                "Precio unitario": "Precio unitario CLP"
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
            yaxis_title="Precio unitario CLP"
        )

        st.plotly_chart(
            fig,
            use_container_width=True
        )

        # ====================================================
        # 19. DETALLE DE ÓRDENES DE COMPRA
        # ====================================================

        st.divider()

        st.subheader("Detalle de órdenes de compra")

        columnas = [
            "Material",
            "Descripción",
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
                "Descripción": "Materia prima",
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
# 20. MATERIAS PRIMAS SIN COMPRAS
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
# 21. PIE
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
