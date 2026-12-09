import streamlit as st
import pandas as pd
import plotly.graph_objects as go

from modules.github_storage import github_download_file
from modules.mrp_reader import leer_mrp

from io import BytesIO


# =====================================================
# 1. CONFIGURACIÓN
# =====================================================

ARCHIVO_MRP = "data/MRP/Planificacion_MRP.xlsm"

ARCHIVO_SAP = "data/Consumo_SAP/consumo_sap.xlsx"

PLANTAS = {
    "Río Loa": {
        "centro": "E024",
        "color": "#299653"
    },
    "Prillex": {
        "centro": "E002",
        "color": "#E8BE32"
    },
    "Punta Teatinos": {
        "centro": "E026",
        "color": "#347CC5"
    }
}

COLORES = {
    "real": "#3478C9",
    "proyectado": "#E8A52B"
}

MESES = [
    "enero", "febrero", "marzo", "abril",
    "mayo", "junio", "julio", "agosto",
    "septiembre", "octubre", "noviembre", "diciembre"
]


# =====================================================
# 2. ESTILOS
# =====================================================

st.markdown("""
<style>

.page-title {
    color: #173B59;
    font-size: 29px;
    font-weight: 800;
    margin-bottom: 8px;
}

.page-description {
    color: #718096;
    font-size: 14px;
    margin-bottom: 25px;
}

.section-heading {
    color: #173B59;
    font-size: 19px;
    font-weight: 750;
    margin-top: 28px;
    margin-bottom: 14px;
}

.kpi-card {
    background: white;
    border: 1px solid #DFE6ED;
    border-radius: 11px;
    padding: 19px;
    min-height: 125px;
}

.kpi-label {
    color: #718096;
    font-size: 13px;
    margin-bottom: 12px;
}

.kpi-value {
    color: #173B59;
    font-size: 26px;
    font-weight: 800;
}

</style>
""", unsafe_allow_html=True)


# =====================================================
# 3. ENCABEZADO
# =====================================================

st.markdown(
    '<div class="page-title">CONSUMO PROMEDIO</div>',
    unsafe_allow_html=True
)

st.markdown("""
<div class="page-description">
Consulta el consumo histórico de materias primas,
los movimientos registrados en SAP y las proyecciones
de consumo de cada planta.
</div>
""", unsafe_allow_html=True)


# =====================================================
# 4. SELECCIÓN DE PLANTA
# =====================================================

if "planta_consumo" not in st.session_state:
    st.session_state.planta_consumo = "Río Loa"

col1, col2, col3 = st.columns(3, gap="medium")

with col1:
    if st.button(
        "RÍO LOA",
        key="consumo_rio",
        use_container_width=True
    ):
        st.session_state.planta_consumo = "Río Loa"

with col2:
    if st.button(
        "PRILLEX",
        key="consumo_prillex",
        use_container_width=True
    ):
        st.session_state.planta_consumo = "Prillex"

with col3:
    if st.button(
        "PUNTA TEATINOS",
        key="consumo_teatinos",
        use_container_width=True
    ):
        st.session_state.planta_consumo = "Punta Teatinos"


planta = st.session_state.planta_consumo
config = PLANTAS[planta]
centro = config["centro"]

st.markdown(f"""
<div style="
    background:{config['color']};
    color:white;
    padding:13px 18px;
    border-radius:9px;
    font-size:19px;
    font-weight:750;
    margin-top:15px;
    margin-bottom:20px;
">
    {planta.upper()}
    <span style="font-size:13px;font-weight:400;">
        | Centro {centro}
    </span>
</div>
""", unsafe_allow_html=True)


# =====================================================
# 5. FUNCIONES AUXILIARES
# =====================================================

def normalizar_columna(nombre):

    return " ".join(
        str(nombre).replace("\n", " ").split()
    ).strip().casefold()


def buscar_columna(df, nombre):

    buscado = normalizar_columna(nombre)

    for columna in df.columns:

        if normalizar_columna(columna) == buscado:
            return columna

    raise KeyError(
        f"No se encontró la columna '{nombre}'. "
        f"Columnas disponibles: {list(df.columns)}"
    )


def convertir_numero(serie):

    return pd.to_numeric(
        serie,
        errors="coerce"
    )


def convertir_bytes(archivo):

    if isinstance(archivo, bytes):
        return archivo

    if isinstance(archivo, bytearray):
        return bytes(archivo)

    if hasattr(archivo, "getvalue"):
        return archivo.getvalue()

    if hasattr(archivo, "read"):
        return archivo.read()

    raise TypeError(
        "El archivo descargado de GitHub no tiene un formato válido."
    )


def nombre_mes(fecha):

    return (
        MESES[fecha.month - 1].capitalize()
        + " "
        + str(fecha.year)
    )


# =====================================================
# 6. CARGAR ARCHIVOS
# =====================================================

@st.cache_data(ttl=60)
def cargar_archivos():

    archivo_mrp = github_download_file(ARCHIVO_MRP)

    archivo_sap = github_download_file(ARCHIVO_SAP)

    if archivo_mrp is None:
        raise FileNotFoundError(
            "No se encontró el archivo MRP en GitHub."
        )

    if archivo_sap is None:
        raise FileNotFoundError(
            "No se encontró el archivo de consumo SAP en GitHub."
        )

    contenido_mrp = convertir_bytes(archivo_mrp)
    contenido_sap = convertir_bytes(archivo_sap)

    datos_mrp = leer_mrp(contenido_mrp)

    datos_sap = pd.read_excel(
        BytesIO(contenido_sap),
        sheet_name=0
    )

    return datos_mrp, datos_sap


try:

    datos_mrp, sap = cargar_archivos()

except Exception as e:

    st.error(f"Error al cargar los archivos: {e}")

    st.info(
        "Comprueba que los archivos MRP y SAP estén cargados "
        "desde Administración en GitHub."
    )

    st.stop()



# =====================================================
# 7. IDENTIFICAR COLUMNAS SAP
# =====================================================

try:
    col_material = buscar_columna(sap, "Material")
    col_centro = buscar_columna(sap, "Centro")
    col_movimiento = buscar_columna(sap, "Clase de movimiento")
    col_cantidad = buscar_columna(sap, "Ctd.en UM entrada")
    col_fecha = buscar_columna(sap, "Fecha contabiliz.")
    col_descripcion = buscar_columna(sap, "Descripción material")
    col_um = buscar_columna(sap, "Un.medida de entrada")

except KeyError as e:
    st.error(f"Error identificando columnas SAP: {e}")
    st.stop()


# =====================================================
# 8. NORMALIZAR Y FILTRAR MOVIMIENTOS
# =====================================================

sap[col_centro] = (
    sap[col_centro]
    .astype(str)
    .str.strip()
    .str.upper()
)

# IMPORTANTE:
# Excel entrega los movimientos como 261.0 y 262.0.
# Convertimos a números antes de filtrar.

sap["_movimiento"] = pd.to_numeric(
    sap[col_movimiento],
    errors="coerce"
)

sap["_cantidad_original"] = pd.to_numeric(
    sap[col_cantidad],
    errors="coerce"
)

sap["_fecha"] = pd.to_datetime(
    sap[col_fecha],
    errors="coerce",
    dayfirst=True
)

sap = sap[
    (sap[col_centro] == centro)
    & (sap["_movimiento"].isin([261, 262]))
].copy()

sap = sap.dropna(
    subset=["_cantidad_original", "_fecha"]
).copy()


if sap.empty:
    st.warning(
        f"No se encontraron movimientos 261 y 262 "
        f"para el centro {centro}."
    )
    st.stop()


# =====================================================
# 9. PREPARAR DATOS
# =====================================================

sap["_material"] = (
    sap[col_material]
    .astype(str)
    .str.replace(r"\.0$", "", regex=True)
    .str.strip()
)

sap["_mes"] = (
    sap["_fecha"]
    .dt.to_period("M")
    .dt.to_timestamp()
)

# Mostrar información de control durante la validación

st.caption(
    f"Registros SAP encontrados: {len(sap):,} | "
    f"Movimiento 261: {(sap['_movimiento'] == 261).sum():,} | "
    f"Movimiento 262: {(sap['_movimiento'] == 262).sum():,}"
)

# =====================================================
# 10. CALCULAR CONSUMO NETO
# =====================================================

# Se suman los movimientos 261 y 262 respetando
# sus signos originales.
#
# 261: normalmente negativo.
# 262: normalmente positivo.
#
# Primero se calcula el neto por material y mes.
# Después se muestra su magnitud positiva.

consumo_material_mes = (
    sap.groupby(
        ["_mes", "_material"],
        as_index=False
    )["_cantidad_original"]
    .sum()
)

consumo_material_mes["_consumo_neto"] = (
    consumo_material_mes["_cantidad_original"] * -1
)

consumo_material_mes["_consumo_positivo"] = (
    consumo_material_mes["_consumo_neto"].abs()
)


# =====================================================
# 11. CONSUMO HISTÓRICO MENSUAL
# =====================================================

historico = (
    consumo_material_mes
    .groupby("_mes")["_consumo_positivo"]
    .sum()
    .sort_index()
)

# Completar meses sin movimientos con cero

fecha_inicio = historico.index.min()
fecha_final = historico.index.max()

todos_los_meses = pd.date_range(
    start=fecha_inicio,
    end=fecha_final,
    freq="MS"
)

historico = historico.reindex(
    todos_los_meses,
    fill_value=0
)

historico.index.name = "Mes"


# =====================================================
# 12. INDICADORES GENERALES
# =====================================================

st.markdown(
    '<div class="section-heading">Indicadores generales</div>',
    unsafe_allow_html=True
)


# Consumo acumulado a la fecha

consumo_acumulado = historico.sum()

# Cantidad de registros SAP 261 y 262

cantidad_movimientos = len(sap)

# Stock actual desde la hoja NS del MRP

ns = datos_mrp["NS"].copy()

col_ns_centro = buscar_columna(ns, "Centro")

col_ns_material = buscar_columna(ns, "Material")

col_ns_stock = buscar_columna(ns, "Stock Actual")

col_ns_activa = buscar_columna(ns, "MMPP Activa")

ns[col_ns_centro] = (
    ns[col_ns_centro]
    .astype(str)
    .str.strip()
    .str.upper()
)

ns = ns[
    ns[col_ns_centro] == centro
].copy()

activos = (
    ns[col_ns_activa]
    .astype(str)
    .str.strip()
    .str.upper()
)

ns = ns[
    activos.isin(["SI", "SÍ"])
].copy()

ns = ns.drop_duplicates(
    subset=[col_ns_centro, col_ns_material],
    keep="first"
)

stock_actual = convertir_numero(
    ns[col_ns_stock]
).sum(min_count=1)


k1, k2, k3 = st.columns(3, gap="medium")


with k1:

    valor_stock = (
        f"{stock_actual:,.2f}"
        if pd.notna(stock_actual)
        else "N/D"
    )

    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">Stock actual</div>
        <div class="kpi-value">{valor_stock}</div>
    </div>
    """, unsafe_allow_html=True)


with k2:

    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">Consumo acumulado a la fecha</div>
        <div class="kpi-value">
            {consumo_acumulado:,.2f}
        </div>
    </div>
    """, unsafe_allow_html=True)


with k3:

    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">Movimientos SAP (261 y 262)</div>
        <div class="kpi-value">
            {cantidad_movimientos:,}
        </div>
    </div>
    """, unsafe_allow_html=True)


st.caption(
    "Nota: el stock se presenta como suma de cantidades de "
    "materias primas activas, aunque puede incluir distintas unidades "
    "de medida (KG, UN, etc.)."
)


# =====================================================
# 13. GRÁFICO DE CONSUMO HISTÓRICO
# =====================================================

st.markdown(
    '<div class="section-heading">Consumo histórico mensual</div>',
    unsafe_allow_html=True
)

historico_df = historico.reset_index()

historico_df.columns = [
    "Fecha",
    "Consumo"
]

historico_df["Mes"] = historico_df["Fecha"].apply(
    nombre_mes
)

fig_historico = go.Figure()

fig_historico.add_trace(
    go.Scatter(
        x=historico_df["Fecha"],
        y=historico_df["Consumo"],
        mode="lines+markers",
        name="Consumo real",
        line=dict(
            color=COLORES["real"],
            width=3
        ),
        marker=dict(
            size=8
        ),
        hovertemplate=(
            "%{x|%B %Y}<br>"
            "Consumo: %{y:,.2f}"
            "<extra></extra>"
        )
    )
)

fig_historico.update_layout(
    height=390,
    xaxis_title="Mes",
    yaxis_title="Consumo",
    hovermode="x unified",
    margin=dict(t=25, b=20, l=15, r=15),
    paper_bgcolor="rgba(0,0,0,0)",
    plot_bgcolor="white",
    legend=dict(
        orientation="h",
        y=1.12
    )
)

fig_historico.update_xaxes(
    tickformat="%b %Y",
    gridcolor="#E8EDF2"
)

fig_historico.update_yaxes(
    rangemode="tozero",
    gridcolor="#E8EDF2"
)

st.plotly_chart(
    fig_historico,
    use_container_width=True,
    config={"displayModeBar": False}
)


# =====================================================
# 14. TABLA DE CONSUMO HISTÓRICO
# =====================================================

st.markdown(
    '<div class="section-heading">Detalle del consumo histórico</div>',
    unsafe_allow_html=True
)

tabla_historica = historico_df[
    ["Mes", "Consumo"]
].copy()

tabla_historica["Consumo"] = (
    tabla_historica["Consumo"].round(2)
)

st.dataframe(
    tabla_historica,
    hide_index=True,
    use_container_width=True
)


# =====================================================
# 15. PROYECCIÓN: PROMEDIO MÓVIL DE TRES MESES
# =====================================================

st.markdown(
    '<div class="section-heading">Proyección de consumo</div>',
    unsafe_allow_html=True
)

# La proyección parte del último mes registrado en SAP.

valores_reales = historico.tolist()

fechas_reales = historico.index.tolist()

proyeccion_valores = []

proyeccion_fechas = []

ventana = valores_reales[-3:].copy()

for i in range(4):

    promedio = sum(ventana) / len(ventana)

    promedio = max(0, promedio)

    siguiente_fecha = (
        fechas_reales[-1]
        + pd.DateOffset(months=i + 1)
    )

    proyeccion_fechas.append(
        siguiente_fecha
    )

    proyeccion_valores.append(
        promedio
    )

    # Incorporar el valor proyectado a la ventana
    # para calcular el siguiente mes.

    ventana.append(promedio)

    ventana = ventana[-3:]


# =====================================================
# 16. CONSTRUIR GRÁFICO UNIFICADO
# =====================================================

fig_proyeccion = go.Figure()


# Consumo real

fig_proyeccion.add_trace(
    go.Scatter(
        x=fechas_reales,
        y=valores_reales,
        mode="lines+markers",
        name="Consumo real",
        line=dict(
            color=COLORES["real"],
            width=3
        ),
        marker=dict(
            size=8
        ),
        hovertemplate=(
            "%{x|%B %Y}<br>"
            "Consumo real: %{y:,.2f}"
            "<extra></extra>"
        )
    )
)


# Proyección unida al último consumo real

fechas_linea_proyectada = [
    fechas_reales[-1]
] + proyeccion_fechas

valores_linea_proyectada = [
    valores_reales[-1]
] + proyeccion_valores


fig_proyeccion.add_trace(
    go.Scatter(
        x=fechas_linea_proyectada,
        y=valores_linea_proyectada,
        mode="lines+markers",
        name="Consumo proyectado",
        line=dict(
            color=COLORES["proyectado"],
            width=3,
            dash="dash"
        ),
        marker=dict(
            size=9,
            symbol="diamond"
        ),
        hovertemplate=(
            "%{x|%B %Y}<br>"
            "Consumo proyectado: %{y:,.2f}"
            "<extra></extra>"
        )
    )
)


# Línea vertical que separa datos reales y proyección

fig_proyeccion.add_vline(
    x=fechas_reales[-1].timestamp() * 1000,
    line_dash="dot",
    line_color="#8A96A3",
    annotation_text="Inicio proyección",
    annotation_position="top"
)


fig_proyeccion.update_layout(
    height=420,
    xaxis_title="Mes",
    yaxis_title="Consumo",
    hovermode="x unified",
    margin=dict(t=45, b=20, l=15, r=15),
    paper_bgcolor="rgba(0,0,0,0)",
    plot_bgcolor="white",
    legend=dict(
        orientation="h",
        y=1.12
    )
)

fig_proyeccion.update_xaxes(
    tickformat="%b %Y",
    gridcolor="#E8EDF2"
)

fig_proyeccion.update_yaxes(
    rangemode="tozero",
    gridcolor="#E8EDF2"
)

st.plotly_chart(
    fig_proyeccion,
    use_container_width=True,
    config={"displayModeBar": False}
)


# =====================================================
# 17. TABLA DE PROYECCIÓN
# =====================================================

tabla_proyeccion = pd.DataFrame({

    "Mes proyectado": [
        nombre_mes(fecha)
        for fecha in proyeccion_fechas
    ],

    "Consumo proyectado": proyeccion_valores

})

st.markdown(
    '<div class="section-heading">Detalle de la proyección</div>',
    unsafe_allow_html=True
)

st.dataframe(
    tabla_proyeccion.round(2),
    hide_index=True,
    use_container_width=True
)


# =====================================================
# 18. INFORMACIÓN FINAL
# =====================================================

st.divider()

st.caption(
    f"Planta: {planta} | Centro: {centro} | "
    f"Último mes SAP: {nombre_mes(fechas_reales[-1])}"
)

st.caption(
    "Fuente: movimientos SAP 261 y 262. "
    "Proyección: promedio móvil de los últimos tres meses."
)

