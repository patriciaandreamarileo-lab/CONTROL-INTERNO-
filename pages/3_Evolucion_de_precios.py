import streamlit as st
import pandas as pd
import plotly.express as px
import unicodedata

from io import BytesIO

from modules.navegacion import configurar_navegacion
from modules.github_storage import github_download_file


# =====================================================
# 1. CONFIGURACIÓN GENERAL
# =====================================================

st.set_page_config(
    page_title="Evolución de precios",
    page_icon="📈",
    layout="wide",
    initial_sidebar_state="expanded"
)

configurar_navegacion()

RUTA_PRECIOS = "data/Precios/precios.xlsx"
RUTA_MRP = "data/MRP/Planificacion_MRP.xlsm"

PLANTAS = {
    "Río Loa": {
        "centro": "E024",
        "color": "#26834A",
        "ubicacion": "Calama"
    },
    "Prillex": {
        "centro": "E002",
        "color": "#D5A91B",
        "ubicacion": "Mejillones"
    },
    "Punta Teatinos": {
        "centro": "E026",
        "color": "#2675B8",
        "ubicacion": "La Serena"
    }
}


# =====================================================
# 2. ESTILOS
# =====================================================

st.markdown("""
<style>

.stApp {
    background-color: #F4F7FB;
}

.plant-description {
    color: #64748B;
    font-size: 15px;
    margin-bottom: 20px;
}

.plant-header {
    padding: 25px;
    border-radius: 12px;
    margin-bottom: 25px;
}

.plant-header-label {
    color: #E2E8F0;
    font-size: 13px;
    font-weight: 600;
    letter-spacing: 1.5px;
}

.plant-header-title {
    color: white;
    font-size: 30px;
    font-weight: 700;
    margin-top: 5px;
}

.plant-header-subtitle {
    color: #E2E8F0;
    font-size: 15px;
    margin-top: 5px;
}

.material-title {
    font-size: 21px;
    font-weight: 700;
    margin-top: 15px;
    margin-bottom: 5px;
}

div.stButton > button {
    border-radius: 8px;
    min-height: 45px;
    font-weight: 700;
}

</style>
""", unsafe_allow_html=True)


# =====================================================
# 3. FUNCIONES AUXILIARES
# =====================================================

def limpiar_texto(serie):

    return (
        serie
        .fillna("")
        .astype(str)
        .str.strip()
        .str.replace(r"\.0$", "", regex=True)
    )


def normalizar_codigo(valor):

    if pd.isna(valor):
        return ""

    codigo = str(valor).strip()

    if codigo.endswith(".0"):
        codigo = codigo[:-2]

    return codigo.upper()


def normalizar_encabezado(valor):

    texto = str(valor).strip().lower()

    texto = unicodedata.normalize(
        "NFKD",
        texto
    ).encode("ascii", "ignore").decode("ascii")

    return " ".join(texto.split())


def normalizar_material(valor):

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


def formato_numero(valor, decimales=2):

    if pd.isna(valor):
        return "—"

    return (
        f"{valor:,.{decimales}f}"
        .replace(",", "X")
        .replace(".", ",")
        .replace("X", ".")
    )


def formato_clp(valor):

    if pd.isna(valor):
        return "—"

    return "$" + f"{valor:,.0f}".replace(",", ".")


def unir_codigos(valores):

    codigos = set()

    for valor in valores:

        if pd.isna(valor):
            continue

        partes = str(valor).split("/")

        for parte in partes:

            codigo = parte.strip()

            if codigo:
                codigos.add(codigo)

    return " / ".join(sorted(codigos))


# =====================================================
# 4. CARGAR ARCHIVO DE PRECIOS DESDE GITHUB
# =====================================================

@st.cache_data(ttl=60)
def cargar_precios():

    contenido = github_download_file(
        RUTA_PRECIOS
    )

    if contenido is None:

        raise Exception(
            f"No se encontró el archivo {RUTA_PRECIOS} en GitHub."
        )

    df = pd.read_excel(
        BytesIO(contenido),
        sheet_name="Data",
        engine="openpyxl"
    )

    df.columns = [
        str(columna).strip()
        for columna in df.columns
    ]

    return df


# =====================================================
# 5. CARGAR MAESTROS DEL MRP
# =====================================================

@st.cache_data(ttl=60)
def cargar_maestros_mrp():

    contenido = github_download_file(
        RUTA_MRP
    )

    if contenido is None:

        raise Exception(
            f"No se encontró el archivo {RUTA_MRP} en GitHub."
        )

    archivo = BytesIO(contenido)

    excel = pd.ExcelFile(
        archivo,
        engine="openpyxl"
    )

    hoja_encontrada = None
    fila_encabezado = None
    columnas_encontradas = {}

    columnas_necesarias = [
        "acreedor",
        "proveedor",
        "material",
        "descripcion del material"
    ]

    for nombre_hoja in excel.sheet_names:

        df_original = pd.read_excel(
            excel,
            sheet_name=nombre_hoja,
            header=None
        )

        for i in range(len(df_original)):

            encabezados = [
                normalizar_encabezado(valor)
                for valor in df_original.iloc[i].tolist()
            ]

            if all(
                columna in encabezados
                for columna in columnas_necesarias
            ):

                hoja_encontrada = nombre_hoja
                fila_encabezado = i

                columnas_encontradas = {
                    columna: encabezados.index(columna)
                    for columna in columnas_necesarias
                }

                break

        if hoja_encontrada is not None:
            break

    if hoja_encontrada is None:

        raise Exception(
            "No se encontró en el MRP una hoja que contenga "
            "Acreedor, Proveedor, Material y "
            "Descripción del material."
        )

    df_original = pd.read_excel(
        excel,
        sheet_name=hoja_encontrada,
        header=None
    )

    datos_mrp = df_original.iloc[
        fila_encabezado + 1:
    ].copy()

    datos_mrp = datos_mrp[
        [
            columnas_encontradas["acreedor"],
            columnas_encontradas["proveedor"],
            columnas_encontradas["material"],
            columnas_encontradas["descripcion del material"]
        ]
    ].copy()

    datos_mrp.columns = [
        "Acreedor",
        "Proveedor",
        "Material",
        "Descripción MRP"
    ]

    datos_mrp["Acreedor"] = (
        datos_mrp["Acreedor"]
        .apply(normalizar_codigo)
    )

    datos_mrp["Proveedor"] = (
        datos_mrp["Proveedor"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    datos_mrp["Material"] = (
        datos_mrp["Material"]
        .apply(normalizar_codigo)
    )

    datos_mrp["Descripción MRP"] = (
        datos_mrp["Descripción MRP"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    datos_mrp = datos_mrp[
        (datos_mrp["Material"] != "")
        & (datos_mrp["Descripción MRP"] != "")
    ].copy()

    maestro_proveedores = datos_mrp[
        ["Acreedor", "Proveedor"]
    ].copy()

    maestro_proveedores = maestro_proveedores[
        (maestro_proveedores["Acreedor"] != "")
        & (maestro_proveedores["Proveedor"] != "")
    ].drop_duplicates(
        subset=["Acreedor"],
        keep="first"
    )

    maestro_materiales = datos_mrp[
        ["Material", "Descripción MRP"]
    ].copy()

    maestro_materiales = maestro_materiales.drop_duplicates(
        subset=["Material"],
        keep="first"
    )

    return maestro_proveedores, maestro_materiales


# =====================================================
# 6. ENCABEZADO
# =====================================================

st.title("Evolución de precios")

st.markdown(
    '<div class="plant-description">'
    'Análisis histórico de precios de compra de materias '
    'primas de las plantas de Enaex Chile.'
    '</div>',
    unsafe_allow_html=True
)


# =====================================================
# 7. BOTÓN DE ACTUALIZACIÓN
# =====================================================

col_actualizar, col_estado = st.columns([1, 3])

with col_actualizar:

    if st.button(
        "🔄 Actualizar datos",
        use_container_width=True
    ):

        st.cache_data.clear()
        st.rerun()


# =====================================================
# 8. CARGAR ARCHIVOS
# =====================================================

try:

    with st.spinner("Cargando información desde GitHub..."):

        datos_originales = cargar_precios()

        maestro_proveedores, maestro_materiales = (
            cargar_maestros_mrp()
        )

except Exception as error:

    st.error(
        f"No fue posible cargar la información: {error}"
    )

    st.info(
        "Verifica que los archivos estén disponibles en GitHub "
        "y que las rutas coincidan con las configuradas."
    )

    st.stop()


if datos_originales.empty:

    st.error(
        "El archivo de precios no contiene registros."
    )

    st.stop()


# =====================================================
# 9. VALIDAR COLUMNAS
# =====================================================

columnas_requeridas = [
    "Material",
    "Centro",
    "Clase de movimiento",
    "Fecha contabiliz.",
    "Pedido",
    "Moneda",
    "Impte.mon.local",
    "Ctd.en UM entrada",
    "Proveedor"
]

faltantes = [
    columna
    for columna in columnas_requeridas
    if columna not in datos_originales.columns
]

if faltantes:

    st.error(
        "Faltan columnas necesarias en el Excel de precios: "
        + ", ".join(faltantes)
    )

    st.stop()


# =====================================================
# 10. PREPARAR DATOS GENERALES
# =====================================================

datos = datos_originales.copy()

datos["Centro"] = (
    limpiar_texto(datos["Centro"])
    .str.upper()
)

datos["Material"] = (
    datos["Material"]
    .apply(normalizar_codigo)
)

datos["Codigo proveedor"] = (
    datos["Proveedor"]
    .apply(normalizar_codigo)
)

if "Descripción material" in datos.columns:

    datos["Descripción Excel"] = limpiar_texto(
        datos["Descripción material"]
    )

elif "Descripción del material" in datos.columns:

    datos["Descripción Excel"] = limpiar_texto(
        datos["Descripción del material"]
    )

else:

    datos["Descripción Excel"] = ""


datos["Pedido"] = limpiar_texto(
    datos["Pedido"]
)

datos["Moneda"] = (
    limpiar_texto(datos["Moneda"])
    .str.upper()
)

datos["Fecha"] = pd.to_datetime(
    datos["Fecha contabiliz."],
    errors="coerce",
    dayfirst=True
)

datos["Cantidad"] = convertir_numero(
    datos["Ctd.en UM entrada"]
)

datos["Importe"] = convertir_numero(
    datos["Impte.mon.local"]
)

datos["Clase de movimiento"] = convertir_numero(
    datos["Clase de movimiento"]
)


# =====================================================
# 11. CRUCE CON EL MAESTRO DE PROVEEDORES
# =====================================================

maestro_proveedores_limpio = maestro_proveedores.rename(
    columns={
        "Proveedor": "Nombre proveedor"
    }
).copy()

datos = datos.merge(
    maestro_proveedores_limpio,
    left_on="Codigo proveedor",
    right_on="Acreedor",
    how="left"
)

datos = datos.drop(
    columns=["Acreedor"],
    errors="ignore"
)

datos["Nombre proveedor"] = (
    datos["Nombre proveedor"].fillna(
        datos["Codigo proveedor"].apply(
            lambda x: f"Proveedor no encontrado ({x})"
        )
    )
)


# =====================================================
# 12. CRUCE CON EL MAESTRO DE MATERIALES
# =====================================================

datos = datos.merge(
    maestro_materiales,
    on="Material",
    how="left"
)

datos["Descripción"] = (
    datos["Descripción MRP"]
    .fillna("")
    .astype(str)
    .str.strip()
)

datos.loc[
    datos["Descripción"] == "",
    "Descripción"
] = datos.loc[
    datos["Descripción"] == "",
    "Descripción Excel"
]

datos = datos[
    datos["Descripción"].astype(str).str.strip() != ""
].copy()

datos["Clave material"] = (
    datos["Descripción"]
    .apply(normalizar_material)
)


# =====================================================
# 13. FILTRAR MOVIMIENTOS SAP
# =====================================================

# Se consideran únicamente movimientos de entrada 101.
# Los movimientos 102 corresponden a anulaciones.

datos = datos[
    datos["Clase de movimiento"] == 101
].copy()

datos = datos.dropna(
    subset=[
        "Material",
        "Centro",
        "Fecha",
        "Cantidad",
        "Importe"
    ]
)

datos = datos[
    (datos["Cantidad"] > 0)
    & (datos["Importe"] > 0)
].copy()


if datos.empty:

    st.warning(
        "No existen movimientos válidos para analizar."
    )

    st.stop()


# =====================================================
# 14. CALCULAR PRECIO UNITARIO EN CLP
# =====================================================

# Se utiliza Impte.mon.local, que corresponde al importe
# en moneda local de SAP.
#
# Para las operaciones de las plantas chilenas se utiliza
# el importe local para expresar el precio unitario en CLP.
#
# La columna Moneda original se conserva para consulta.

datos["Precio unitario CLP"] = (
    datos["Importe"].abs()
    / datos["Cantidad"].abs()
)

datos = datos[
    datos["Precio unitario CLP"] > 0
].copy()


# =====================================================
# 15. SELECCIÓN DE PLANTA
# =====================================================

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
ubicacion = PLANTAS[planta]["ubicacion"]


# =====================================================
# 16. FILTRAR INFORMACIÓN POR PLANTA
# =====================================================

datos_planta = datos[
    datos["Centro"] == centro
].copy()


if datos_planta.empty:

    st.warning(
        f"No se encontraron registros para {planta} "
        f"(centro {centro})."
    )

    st.stop()


# =====================================================
# 17. CONSOLIDAR MATERIALES Y ÓRDENES DE COMPRA
# =====================================================

agrupacion = [
    "Clave material",
    "Pedido",
    "Moneda",
    "Codigo proveedor",
    "Nombre proveedor"
]

datos_precios = (
    datos_planta
    .groupby(
        agrupacion,
        dropna=False
    )
    .agg(
        Fecha=("Fecha", "min"),
        Cantidad=("Cantidad", "sum"),
        Importe=("Importe", "sum"),
        Codigos_material=("Material", unir_codigos),
        Descripción=("Descripción", "first")
    )
    .reset_index()
)

datos_precios["Precio unitario CLP"] = (
    datos_precios["Importe"].abs()
    / datos_precios["Cantidad"].abs()
)

datos_precios = datos_precios[
    (datos_precios["Cantidad"] > 0)
    & (datos_precios["Precio unitario CLP"] > 0)
    & (datos_precios["Fecha"].notna())
].copy()

datos_precios = datos_precios.sort_values(
    "Fecha"
).reset_index(drop=True)


if datos_precios.empty:

    st.warning(
        "No existen precios unitarios válidos para esta planta."
    )

    st.stop()


# =====================================================
# 18. ENCABEZADO DE PLANTA
# =====================================================

encabezado = f"""
<div class="plant-header"
     style="background:linear-gradient(110deg,{color},#173B65);">

    <div class="plant-header-label">
        ANÁLISIS INDIVIDUAL
    </div>

    <div class="plant-header-title">
        {planta.upper()}
    </div>

    <div class="plant-header-subtitle">
        {ubicacion} | Enaex Chile | Centro {centro}
    </div>

</div>
"""

st.markdown(
    encabezado,
    unsafe_allow_html=True
)


# =====================================================
# 19. INDICADORES GENERALES
# =====================================================

total_materiales = datos_precios[
    "Clave material"
].nunique()

total_ordenes = datos_precios[
    "Pedido"
].nunique()

total_registros = len(datos_precios)

k1, k2, k3 = st.columns(3)

k1.metric(
    "Materias primas",
    total_materiales
)

k2.metric(
    "Órdenes de compra",
    total_ordenes
)

k3.metric(
    "Registros de compra",
    total_registros
)


# =====================================================
# 20. TOP 5 MATERIAS PRIMAS CON MAYOR VARIACIÓN
# =====================================================

st.divider()

st.subheader(
    "Top 5 materias primas con mayores variaciones de precios"
)

st.markdown(
    "Se identifican las materias primas que presentan "
    "la mayor diferencia porcentual entre su precio mínimo "
    "y máximo registrado."
)

resultados_ranking = []

ranking_base = datos_precios.sort_values(
    "Fecha"
).copy()

for clave_material, grupo in ranking_base.groupby(
    "Clave material"
):

    grupo = grupo.sort_values("Fecha")

    precio_minimo = grupo["Precio unitario CLP"].min()
    precio_maximo = grupo["Precio unitario CLP"].max()

    if precio_minimo <= 0:
        continue

    if precio_minimo == precio_maximo:
        continue

    variacion = (
        (precio_maximo - precio_minimo)
        / precio_minimo
    ) * 100

    resultados_ranking.append({

        "Clave material": clave_material,

        "Código(s)": unir_codigos(
            grupo["Codigos_material"]
        ),

        "Materia prima": grupo["Descripción"].iloc[0],

        "Precio mínimo": precio_minimo,

        "Precio máximo": precio_maximo,

        "Variación (%)": variacion,

        "Número de compras": len(grupo)

    })


ranking = pd.DataFrame(resultados_ranking)

if not ranking.empty:

    ranking = ranking.sort_values(
        "Variación (%)",
        ascending=False
    ).head(5).copy()

    tabla_ranking = ranking.copy()

    tabla_ranking.insert(
        0,
        "N°",
        range(1, len(tabla_ranking) + 1)
    )

    tabla_ranking["Precio mínimo"] = (
        tabla_ranking["Precio mínimo"]
        .apply(formato_clp)
    )

    tabla_ranking["Precio máximo"] = (
        tabla_ranking["Precio máximo"]
        .apply(formato_clp)
    )

    tabla_ranking["Variación (%)"] = (
        tabla_ranking["Variación (%)"]
        .apply(lambda x: f"{x:.2f}%")
    )

    tabla_ranking = tabla_ranking[
        [
            "N°",
            "Código(s)",
            "Materia prima",
            "Precio mínimo",
            "Precio máximo",
            "Variación (%)",
            "Número de compras"
        ]
    ]

    st.dataframe(
        tabla_ranking,
        use_container_width=True,
        hide_index=True
    )

else:

    st.info(
        "No hay suficientes registros para calcular "
        "variaciones de precios."
    )


# =====================================================
# 21. BUSCADOR Y SELECTOR DE MATERIAS PRIMAS
# =====================================================

st.divider()

st.subheader(
    "Análisis individual de materias primas"
)

st.markdown(
    "Busca una materia prima por su código o nombre "
    "para consultar la evolución de sus precios."
)

catalogo = (
    datos_precios
    .groupby(
        "Clave material",
        as_index=False
    )
    .agg(
        Descripción=("Descripción", "first"),
        Codigos_material=("Codigos_material", unir_codigos)
    )
)

catalogo = catalogo.sort_values(
    "Descripción"
).reset_index(drop=True)

catalogo["Etiqueta"] = (
    catalogo["Codigos_material"].astype(str)
    + " -- "
    + catalogo["Descripción"].astype(str)
)

col_busqueda, col_selector = st.columns([1, 2])

with col_busqueda:

    busqueda = st.text_input(
        "Buscar",
        placeholder="Buscar",
        key=f"buscar_{centro}"
    )

catalogo_filtrado = catalogo.copy()

if busqueda:

    catalogo_filtrado = catalogo_filtrado[
        catalogo_filtrado["Codigos_material"].str.contains(
            busqueda,
            case=False,
            na=False,
            regex=False
        )
        |
        catalogo_filtrado["Descripción"].str.contains(
            busqueda,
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
        catalogo_filtrado["Etiqueta"].tolist(),
        key=f"selector_{centro}_{busqueda}"
    )

material_seleccionado = catalogo_filtrado[
    catalogo_filtrado["Etiqueta"] == seleccion
].iloc[0]

clave_seleccionada = material_seleccionado[
    "Clave material"
]

detalle = datos_precios[
    datos_precios["Clave material"] == clave_seleccionada
].copy()

detalle = detalle.sort_values(
    "Fecha"
).reset_index(drop=True)

st.markdown(
    f"### {material_seleccionado['Descripción']}"
)

st.caption(
    "Código(s) de material: "
    + str(material_seleccionado["Codigos_material"])
)


# =====================================================
# 22. INDICADORES DEL MATERIAL
# =====================================================

precio_minimo = detalle["Precio unitario CLP"].min()
precio_maximo = detalle["Precio unitario CLP"].max()

variacion_material = (
    (precio_maximo - precio_minimo)
    / precio_minimo
) * 100 if precio_minimo > 0 else 0

col1, col2, col3 = st.columns(3)

col1.metric(
    "Precio mínimo",
    formato_clp(precio_minimo)
)

col2.metric(
    "Precio máximo",
    formato_clp(precio_maximo)
)

col3.metric(
    "Variación",
    f"{variacion_material:.2f}%"
)


# =====================================================
# 23. INFORMACIÓN DE COMPRAS
# =====================================================

col1, col2, col3 = st.columns(3)

col1.metric(
    "Órdenes de compra",
    detalle["Pedido"].nunique()
)

col2.metric(
    "Primer registro",
    detalle["Fecha"].min().strftime("%d-%m-%Y")
)

col3.metric(
    "Último registro",
    detalle["Fecha"].max().strftime("%d-%m-%Y")
)


# =====================================================
# 24. GRÁFICO DE EVOLUCIÓN MENSUAL
# =====================================================

st.divider()

st.subheader(
    "Evolución mensual de precios"
)

st.markdown(
    "El gráfico presenta el precio promedio ponderado "
    "de las compras registradas en cada mes."
)

detalle["Periodo"] = detalle["Fecha"].dt.to_period("M")

mensual = (
    detalle.groupby("Periodo", as_index=False)
    .agg(
        Importe=("Importe", "sum"),
        Cantidad=("Cantidad", "sum"),
        Compras=("Pedido", "count")
    )
)

mensual["Precio mensual CLP"] = (
    mensual["Importe"] / mensual["Cantidad"]
)

mensual["Fecha"] = mensual["Periodo"].dt.to_timestamp()

mensual["Mes"] = (
    mensual["Fecha"].dt.month.map({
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
    })
    + " "
    + mensual["Fecha"].dt.year.astype(str)
)

mensual = mensual.sort_values("Fecha")

figura = px.line(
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

figura.update_traces(
    mode="lines+markers",
    line=dict(
        color=color,
        width=3
    ),
    marker=dict(size=10),
    hovertemplate=(
        "<b>%{x}</b><br>"
        "Precio promedio: $%{y:,.0f}<br>"
        "Órdenes de compra: %{customdata[0]}<br>"
        "Cantidad: %{customdata[1]:,.2f}"
        "<extra></extra>"
    )
)

figura.update_layout(
    height=430,
    plot_bgcolor="white",
    paper_bgcolor="white",
    font=dict(
        family="Arial",
        size=12,
        color="#334155"
    ),
    hovermode="x unified",
    showlegend=False,
    margin=dict(
        l=20,
        r=20,
        t=35,
        b=30
    ),
    xaxis_title="Mes",
    yaxis_title="Precio unitario promedio (CLP)"
)

figura.update_yaxes(
    tickformat="$,.0f",
    showgrid=True,
    gridcolor="#E2E8F0"
)

figura.update_xaxes(
    showgrid=False
)

st.plotly_chart(
    figura,
    use_container_width=True
)


# =====================================================
# 25. TABLA DE DETALLE DE ÓRDENES DE COMPRA
# =====================================================

st.divider()

st.subheader(
    "Detalle de órdenes de compra"
)

st.markdown(
    "A continuación se presentan los registros utilizados "
    "para construir el gráfico de evolución de precios."
)

tabla_detalle = detalle[
    [
        "Codigos_material",
        "Descripción",
        "Pedido",
        "Fecha",
        "Precio unitario CLP",
        "Moneda",
        "Cantidad",
        "Importe",
        "Nombre proveedor"
    ]
].copy()

tabla_detalle = tabla_detalle.rename(
    columns={
        "Codigos_material": "Código(s) de material",
        "Descripción": "Nombre del material",
        "Pedido": "N.º de OC",
        "Fecha": "Fecha de contabilización",
        "Precio unitario CLP": "Precio unitario (CLP)",
        "Moneda": "Moneda original",
        "Cantidad": "Cantidad",
        "Importe": "Importe local (CLP)",
        "Nombre proveedor": "Proveedor"
    }
)

tabla_detalle = tabla_detalle.sort_values(
    "Fecha de contabilización",
    ascending=True
)

tabla_detalle["Fecha de contabilización"] = (
    tabla_detalle["Fecha de contabilización"]
    .dt.strftime("%d-%m-%Y")
)

tabla_detalle["Precio unitario (CLP)"] = (
    tabla_detalle["Precio unitario (CLP)"]
    .apply(formato_clp)
)

tabla_detalle["Importe local (CLP)"] = (
    tabla_detalle["Importe local (CLP)"]
    .apply(formato_clp)
)

tabla_detalle["Cantidad"] = (
    tabla_detalle["Cantidad"]
    .apply(lambda x: formato_numero(x, 2))
)

st.dataframe(
    tabla_detalle,
    use_container_width=True,
    hide_index=True
)


# =====================================================
# 26. DESCARGAR DETALLE
# =====================================================

csv = tabla_detalle.to_csv(
    index=False
).encode("utf-8-sig")

st.download_button(
    label="⬇️ Descargar detalle de órdenes de compra",
    data=csv,
    file_name=f"evolucion_precios_{centro}_{clave_seleccionada}.csv",
    mime="text/csv"
)


# =====================================================
# 27. PROVEEDORES SIN COINCIDENCIA
# =====================================================

proveedores_planta_sin_match = (
    datos_planta.loc[
        datos_planta["Nombre proveedor"].str.startswith(
            "Proveedor no encontrado",
            na=False
        ),
        ["Codigo proveedor"]
    ]
    .drop_duplicates()
)

if not proveedores_planta_sin_match.empty:

    with st.expander(
        "Revisar códigos de proveedores sin coincidencia"
    ):

        st.warning(
            "Algunos códigos de proveedor del Excel de precios "
            "no se encontraron en la columna Acreedor del MRP."
        )

        st.dataframe(
            proveedores_planta_sin_match.rename(
                columns={
                    "Codigo proveedor":
                    "Código de proveedor sin coincidencia"
                }
            ),
            use_container_width=True,
            hide_index=True
        )


# =====================================================
# 28. PIE DE PÁGINA
# =====================================================

st.markdown(
    f"""
    <div style="
        text-align:center;
        color:#8492A6;
        font-size:12px;
        margin-top:45px;
        padding:15px;
    ">
        ENAEX CHILE | EVOLUCIÓN DE PRECIOS DE MATERIAS PRIMAS
        | {planta.upper()}
    </div>
    """,
    unsafe_allow_html=True
)
