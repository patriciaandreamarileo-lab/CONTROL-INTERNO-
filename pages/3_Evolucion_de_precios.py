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

RUTA_PRECIOS = "data/Precios/precios.xlsx"
RUTA_MRP = "data/MRP/Planificacion_MRP.xlsm"


# ============================================================
# 2. SECRETS Y CONEXIÓN CON GITHUB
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

    # Archivos que GitHub entrega codificados en base64
    if contenido and encoding == "base64":
        return base64.b64decode(contenido)

    # Alternativa para archivos grandes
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
        f"GitHub no devolvió contenido para {ruta}."
    )


# ============================================================
# 3. CARGA DE ARCHIVOS
# ============================================================

@st.cache_data(ttl=900, show_spinner=False)
def cargar_precios():

    contenido = descargar_github(RUTA_PRECIOS)

    return pd.read_excel(
        io.BytesIO(contenido),
        sheet_name="Data",
        engine="openpyxl"
    )


@st.cache_data(ttl=900, show_spinner=False)
def cargar_mrp():

    contenido = descargar_github(RUTA_MRP)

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
# 4. FUNCIONES DE NORMALIZACIÓN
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


def normalizar_centro(valor):

    if pd.isna(valor):
        return ""

    return str(valor).strip().upper()


def normalizar_columnas(df):

    df = df.copy()

    df.columns = [
        str(col).strip()
        for col in df.columns
    ]

    return df


# ============================================================
# 5. CATÁLOGO DE MATERIAS PRIMAS DEL MRP
# ============================================================

def preparar_catalogo(df):

    df = normalizar_columnas(df)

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

    df["Centro"] = df["Centro"].apply(
        normalizar_centro
    )

    df["Material"] = df["Material"].apply(
        codigo_texto
    )

    df["Descripción"] = (
        df["Descripción del material"]
        .apply(limpiar_texto)
    )

    if "UM" in df.columns:
        df["Unidad de medida"] = (
            df["UM"].apply(limpiar_texto)
        )
    else:
        df["Unidad de medida"] = ""

    df = df[
        df["Centro"].isin(CENTROS.values())
    ].copy()

    df = df.dropna(
        subset=["Material"]
    )

    df = df[
        (df["Material"] != "")
        & (df["Descripción"] != "")
    ].copy()

    # Una materia prima se identifica por centro y código.
    df = df.drop_duplicates(
        subset=["Centro", "Material"],
        keep="first"
    )

    return df


# ============================================================
# 6. PROVEEDORES DEL MRP
# ============================================================

def preparar_proveedores(df):

    df = normalizar_columnas(df)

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

    df = df[
        df["Acreedor"] != ""
    ].copy()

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
# 7. PREPARACIÓN DE COMPRAS SAP
# ============================================================

def preparar_precios(df, mapa_proveedores):

    df = normalizar_columnas(df)

    requeridas = [
        "Material",
        "Centro",
        "Clase de movimiento",
        "Ctd.en UM entrada",
        "Descripción material",
        "Pedido",
        "Documento material",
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

    # --------------------------------------------------------
    # Normalizar códigos
    # --------------------------------------------------------

    df["Material"] = df["Material"].apply(
        codigo_texto
    )

    df["Centro"] = df["Centro"].apply(
        normalizar_centro
    )

    df["OC"] = df["Pedido"].apply(
        codigo_texto
    )

    df["Documento material"] = (
        df["Documento material"].apply(codigo_texto)
    )

    df["Proveedor"] = df["Proveedor"].apply(
        codigo_texto
    )

    # --------------------------------------------------------
    # Normalizar valores numéricos
    # --------------------------------------------------------

    df["Movimiento"] = pd.to_numeric(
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

    # --------------------------------------------------------
    # Fecha de contabilización
    # --------------------------------------------------------

    df["Fecha"] = pd.to_datetime(
        df["Fecha contabiliz."],
        errors="coerce",
        dayfirst=True
    )

    df["Descripción SAP"] = (
        df["Descripción material"]
        .apply(limpiar_texto)
    )

    # --------------------------------------------------------
    # Diagnóstico de movimientos originales
    # --------------------------------------------------------

    df["Centro"] = df["Centro"].astype(str)

    movimientos = df[
        df["Centro"].isin(CENTROS.values())
    ].copy()

    # --------------------------------------------------------
    # Conservar entradas 101
    # --------------------------------------------------------

    compras = movimientos[
        movimientos["Movimiento"] == 101
    ].copy()

    # No se eliminan compras por tener importe cero.
    # Se mantienen siempre que tengan material, OC,
    # fecha y cantidad válida.
    compras = compras.dropna(
        subset=[
            "Material",
            "OC",
            "Fecha",
            "Cantidad"
        ]
    )

    compras = compras[
        (compras["Material"] != "")
        & (compras["OC"] != "")
        & (compras["Cantidad"] > 0)
    ].copy()

    # --------------------------------------------------------
    # Precio unitario
    # --------------------------------------------------------

    # Si el importe es cero o no está disponible,
    # la compra se conserva, pero el precio queda vacío.
    compras["Precio unitario CLP"] = pd.NA

    mascara_precio = (
        compras["Importe CLP"].notna()
        & (compras["Importe CLP"] > 0)
        & (compras["Cantidad"] > 0)
    )

    compras.loc[
        mascara_precio,
        "Precio unitario CLP"
    ] = (
        compras.loc[mascara_precio, "Importe CLP"]
        / compras.loc[mascara_precio, "Cantidad"]
    )

    compras["Precio unitario CLP"] = pd.to_numeric(
        compras["Precio unitario CLP"],
        errors="coerce"
    )

    # --------------------------------------------------------
    # Nombre del proveedor
    # --------------------------------------------------------

    compras["Nombre proveedor"] = (
        compras["Proveedor"].map(mapa_proveedores)
    )

    compras["Nombre proveedor"] = (
        compras["Nombre proveedor"].fillna(
            "Proveedor no encontrado en MRP"
        )
    )

    # --------------------------------------------------------
    # Nombre de la planta
    # --------------------------------------------------------

    mapa_plantas = {
        v: k for k, v in CENTROS.items()
    }

    compras["Planta"] = (
        compras["Centro"].map(mapa_plantas)
    )

    return compras, movimientos


# ============================================================
# 8. VARIACIÓN DE PRECIOS
# ============================================================

def calcular_top5(df):

    filas = []

    # Solo se consideran registros con precio calculable.
    datos = df.dropna(
        subset=["Precio unitario CLP"]
    ).copy()

    for (material, descripcion), grupo in datos.groupby(
        ["Material", "Descripción"],
        dropna=False
    ):

        grupo = grupo.sort_values("Fecha")

        if len(grupo) < 2:
            continue

        primero = grupo.iloc[0]
        ultimo = grupo.iloc[-1]

        precio_inicial = primero["Precio unitario CLP"]
        precio_final = ultimo["Precio unitario CLP"]

        if (
            pd.isna(precio_inicial)
            or pd.isna(precio_final)
            or precio_inicial <= 0
        ):
            continue

        variacion = (
            (precio_final / precio_inicial) - 1
        ) * 100

        filas.append({
            "Código": str(material),
            "Materia prima": descripcion,
            "Precio inicial CLP": precio_inicial,
            "Precio reciente CLP": precio_final,
            "Variación (%)": variacion,
            "Registros con precio": len(grupo)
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
# 9. TÍTULO
# ============================================================

st.title(
    "💲 Evolución de precios de materias primas"
)

st.caption(
    "Análisis de precios por planta, materia prima, "
    "orden de compra y proveedor."
)


# ============================================================
# 10. CARGAR INFORMACIÓN
# ============================================================

try:

    with st.spinner(
        "Cargando información desde GitHub..."
    ):

        precios_raw = cargar_precios()

        diccionario_raw, proveedores_raw = cargar_mrp()

        catalogo = preparar_catalogo(
            diccionario_raw
        )

        mapa_proveedores = preparar_proveedores(
            proveedores_raw
        )

        precios, movimientos_raw = preparar_precios(
            precios_raw,
            mapa_proveedores
        )

except Exception as error:

    st.error(
        f"No fue posible cargar la información: {error}"
    )

    st.info(
        "Verifica que los archivos estén actualizados en GitHub "
        "en data/Precios/precios.xlsx y "
        "data/MRP/Planificacion_MRP.xlsm."
    )

    st.stop()


# ============================================================
# 11. DIAGNÓSTICO DE COMPRAS
# ============================================================

with st.expander(
    "Diagnóstico de registros del Excel de precios"
):

    diagnostico = []

    for nombre, centro_codigo in CENTROS.items():

        originales = movimientos_raw[
            movimientos_raw["Centro"] == centro_codigo
        ]

        entradas_101 = originales[
            originales["Movimiento"] == 101
        ]

        anulaciones_102 = originales[
            originales["Movimiento"] == 102
        ]

        compras_validas = precios[
            precios["Centro"] == centro_codigo
        ]

        diagnostico.append({
            "Planta": nombre,
            "Centro": centro_codigo,
            "Filas originales": len(originales),
            "Entradas 101": len(entradas_101),
            "Anulaciones 102": len(anulaciones_102),
            "Compras consideradas": len(compras_validas),
            "Materiales distintos": compras_validas["Material"].nunique(),
            "Órdenes de compra": compras_validas["OC"].nunique()
        })

    st.dataframe(
        pd.DataFrame(diagnostico),
        use_container_width=True,
        hide_index=True
    )

    st.caption(
        "Cada fila de entrada 101 se conserva como un registro "
        "de compra. Las anulaciones 102 se excluyen."
    )


# ============================================================
# 12. SELECCIÓN DE PLANTA
# ============================================================

st.divider()

st.subheader("Selecciona una planta")

if "planta_precios" not in st.session_state:
    st.session_state.planta_precios = "Río Loa"

col1, col2, col3 = st.columns(3)

with col1:

    if st.button(
        "RÍO LOA",
        key="btn_rio_loa",
        use_container_width=True
    ):

        st.session_state.planta_precios = "Río Loa"
        st.rerun()

with col2:

    if st.button(
        "PRILLEX",
        key="btn_prillex",
        use_container_width=True
    ):

        st.session_state.planta_precios = "Prillex"
        st.rerun()

with col3:

    if st.button(
        "PUNTA TEATINOS",
        key="btn_punta_teatinos",
        use_container_width=True
    ):

        st.session_state.planta_precios = "Punta Teatinos"
        st.rerun()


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
        <span style="font-size:14px;font-weight:400;">
            | Centro {centro}
        </span>
    </div>
    """,
    unsafe_allow_html=True
)


# ============================================================
# 13. FILTRAR INFORMACIÓN POR PLANTA
# ============================================================

datos_catalogo = catalogo[
    catalogo["Centro"] == centro
].copy()

datos_precios = precios[
    precios["Centro"] == centro
].copy()

# Incorporar descripción oficial del MRP a cada compra.
datos_precios = datos_precios.merge(
    datos_catalogo[
        ["Centro", "Material", "Descripción"]
    ],
    on=["Centro", "Material"],
    how="left"
)

# Si el material no aparece en el catálogo,
# utilizar la descripción del Excel SAP.
datos_precios["Descripción"] = (
    datos_precios["Descripción"]
    .fillna(datos_precios["Descripción SAP"])
)


# ============================================================
# 14. INDICADORES
# ============================================================

total_materiales = (
    datos_catalogo["Material"].nunique()
)

# Cada fila 101 válida representa un registro de compra.
total_compras = len(datos_precios)

materiales_con_compras = (
    datos_precios["Material"].nunique()
)

materiales_sin_compras = max(
    total_materiales - materiales_con_compras,
    0
)

total_ordenes = (
    datos_precios["OC"].nunique()
)

m1, m2, m3, m4 = st.columns(4)

m1.metric(
    "Materias primas",
    f"{total_materiales:,}"
)

m2.metric(
    "Registros de compra",
    f"{total_compras:,}"
)

m3.metric(
    "Materias primas con compras",
    f"{materiales_con_compras:,}"
)

m4.metric(
    "Órdenes de compra",
    f"{total_ordenes:,}"
)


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
        "No hay suficientes registros con precios calculables "
        "para determinar variaciones en esta planta."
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
# 16. BUSCADOR DE MATERIAS PRIMAS
# ============================================================

st.divider()

st.subheader(
    "Consulta de una materia prima"
)

busqueda = st.text_input(
    "Buscar por código o nombre",
    placeholder="Escribe un código o nombre de materia prima"
)

# El catálogo se obtiene del MRP, no del Excel de compras.
# Así aparecen también los materiales sin compras registradas.
opciones = datos_catalogo[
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
    ].copy()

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

    material_catalogo = datos_catalogo[
        datos_catalogo["Material"].astype(str) == codigo
    ].iloc[0]

    detalle = datos_precios[
        datos_precios["Material"].astype(str) == codigo
    ].copy()

    detalle = detalle.sort_values("Fecha")

    # --------------------------------------------------------
    # Información general
    # --------------------------------------------------------

    st.markdown(
        f"""
        **Código:** {codigo}

        **Descripción:** {material_catalogo['Descripción']}

        **Unidad de medida:** {material_catalogo['Unidad de medida']}
        """
    )

    if detalle.empty:

        st.warning(
            "Esta materia prima pertenece al catálogo de la planta, "
            "pero no tiene compras registradas en el Excel de precios."
        )

        st.info(
            "Cuando se registren entradas de mercancía para este "
            "material, aparecerán aquí su evolución y sus órdenes "
            "de compra."
        )

    else:

        # ----------------------------------------------------
        # Indicadores del material
        # ----------------------------------------------------

        compras_con_precio = detalle.dropna(
            subset=["Precio unitario CLP"]
        ).copy()

        total_registros_material = len(detalle)

        total_ordenes_material = detalle["OC"].nunique()

        a, b, c, d = st.columns(4)

        a.metric(
            "Registros de compra",
            f"{total_registros_material:,}"
        )

        b.metric(
            "Órdenes de compra",
            f"{total_ordenes_material:,}"
        )

        if not compras_con_precio.empty:

            primero = compras_con_precio.iloc[0]
            ultimo = compras_con_precio.iloc[-1]

            precio_inicial = primero["Precio unitario CLP"]
            precio_actual = ultimo["Precio unitario CLP"]

            if precio_inicial > 0:

                variacion = (
                    (precio_actual / precio_inicial) - 1
                ) * 100

            else:
                variacion = 0

            c.metric(
                "Último precio unitario",
                f"${precio_actual:,.2f}"
            )

            d.metric(
                "Variación del período",
                f"{variacion:+.2f}%"
            )

        else:

            c.metric(
                "Registros con precio",
                "0"
            )

            d.metric(
                "Variación del período",
                "No disponible"
            )

        # ----------------------------------------------------
        # Gráfico de evolución
        # ----------------------------------------------------

        st.divider()

        st.subheader(
            "Evolución histórica de precios"
        )

        if compras_con_precio.empty:

            st.info(
                "Existen registros de compra, pero no hay importes "
                "positivos para calcular un precio unitario."
            )

        else:

            fig = px.line(
                compras_con_precio,
                x="Fecha",
                y="Precio unitario CLP",
                markers=True,
                hover_data={
                    "OC": True,
                    "Documento material": True,
                    "Nombre proveedor": True,
                    "Cantidad": True,
                    "Precio unitario CLP": ":,.2f",
                    "Fecha": "|%d-%m-%Y"
                },
                labels={
                    "Fecha": "Fecha de contabilización",
                    "Precio unitario CLP": "Precio unitario (CLP)"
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
                yaxis_title="Precio unitario (CLP)",
                hovermode="closest"
            )

            st.plotly_chart(
                fig,
                use_container_width=True
            )

        # ----------------------------------------------------
        # Detalle de órdenes de compra
        # ----------------------------------------------------

        st.divider()

        st.subheader(
            "Detalle de órdenes de compra"
        )

        columnas_detalle = [
            "Fecha",
            "OC",
            "Documento material",
            "Material",
            "Descripción",
            "Nombre proveedor",
            "Proveedor",
            "Cantidad",
            "Importe CLP",
            "Precio unitario CLP"
        ]

        tabla = detalle[
            [
                c for c in columnas_detalle
                if c in detalle.columns
            ]
        ].copy()

        tabla = tabla.rename(
            columns={
                "Fecha": "Fecha contabilización",
                "OC": "Orden de compra",
                "Documento material": "Documento material",
                "Material": "Código material",
                "Descripción": "Materia prima",
                "Nombre proveedor": "Proveedor",
                "Proveedor": "Código proveedor",
                "Cantidad": "Cantidad recibida",
                "Importe CLP": "Importe contabilizado CLP",
                "Precio unitario CLP": "Precio unitario CLP"
            }
        )

        tabla["Fecha contabilización"] = (
            pd.to_datetime(
                tabla["Fecha contabilización"],
                errors="coerce"
            ).dt.strftime("%d-%m-%Y")
        )

        tabla = tabla.sort_values(
            "Fecha contabilización",
            ascending=False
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
            "Descargar detalle de compras",
            data=csv,
            file_name=f"precios_{centro}_{codigo}.csv",
            mime="text/csv"
        )


# ============================================================
# 17. MATERIAS PRIMAS SIN COMPRAS
# ============================================================

with st.expander(
    "Ver materias primas del catálogo sin compras registradas"
):

    materiales_comprados = set(
        datos_precios["Material"]
        .dropna()
        .astype(str)
    )

    sin_compras = datos_catalogo[
        ~datos_catalogo["Material"].astype(str).isin(
            materiales_comprados
        )
    ][
        ["Material", "Descripción", "Unidad de medida"]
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
# 18. PIE DE PÁGINA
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
