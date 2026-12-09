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
# 9. PREPARAR CATÁLOGO DE MATERIAS PRIMAS
# =====================================================

ns = datos_mrp["NS"].copy()

col_ns_centro = buscar_columna(ns, "Centro")
col_ns_material = buscar_columna(ns, "Material")
col_ns_stock = buscar_columna(ns, "Stock Actual")
col_ns_activa = buscar_columna(ns, "MMPP Activa")

col_ns_descripcion = buscar_columna(
    ns, "Descripción del material"
)

# Normalizar códigos para evitar diferencias de formato

def normalizar_codigo(serie):
    return (
        serie.astype(str)
        .str.replace(r"\.0$", "", regex=True)
        .str.strip()
    )


sap["_material"] = normalizar_codigo(sap[col_material])

ns["_material"] = normalizar_codigo(ns[col_ns_material])

ns[col_ns_centro] = (
    ns[col_ns_centro]
    .astype(str)
    .str.strip()
    .str.upper()
)

# Filtrar MRP por centro

ns_planta = ns[
    ns[col_ns_centro] == centro
].copy()

# Catálogo SAP

catalogo_sap = (
    sap.groupby("_material")[col_descripcion]
    .first()
    .reset_index()
)

catalogo_sap.columns = ["Código", "Descripción SAP"]

# Catálogo MRP

catalogo_mrp = (
    ns_planta.groupby("_material")[col_ns_descripcion]
    .first()
    .reset_index()
)

catalogo_mrp.columns = ["Código", "Descripción MRP"]

catalogo = catalogo_mrp.merge(
    catalogo_sap,
    on="Código",
    how="outer"
)

catalogo["Descripción"] = (
    catalogo["Descripción MRP"]
    .fillna(catalogo["Descripción SAP"])
    .fillna("Sin descripción")
)

catalogo = catalogo[
    catalogo["Código"].notna()
    & (catalogo["Código"] != "")
].drop_duplicates(subset=["Código"])

catalogo = catalogo.sort_values(
    "Descripción"
)



# =====================================================
# 10. BUSCADOR Y SELECTOR DE MATERIA PRIMA
# =====================================================

st.markdown(
    '<div class="section-heading">Seleccionar materia prima</div>',
    unsafe_allow_html=True
)

# Preparar catálogo

opciones = catalogo["Código"].astype(str).tolist()

mapa_descripciones = dict(
    zip(
        catalogo["Código"].astype(str),
        catalogo["Descripción"].fillna("Sin descripción")
    )
)

if not opciones:
    st.warning(
        "No se encontraron materias primas para esta planta."
    )
    st.stop()


# Reiniciar selección al cambiar de planta

if st.session_state.get("centro_consumo_anterior") != centro:

    st.session_state["centro_consumo_anterior"] = centro

    st.session_state["busqueda_material"] = ""

    st.session_state["material_consumo"] = opciones[0]


# =====================================================
# BARRA 1: BUSCAR POR CÓDIGO O NOMBRE
# =====================================================

busqueda = st.text_input(
    "Buscar por código o nombre de materia prima",
    placeholder="Escribe el código o nombre de la materia prima...",
    key="busqueda_material"
)

# Filtrar por código o descripción

if busqueda.strip():

    termino = busqueda.strip().casefold()

    catalogo_filtrado = catalogo[
        catalogo["Código"].astype(str).str.casefold().str.contains(
            termino,
            na=False
        )
        |
        catalogo["Descripción"].astype(str).str.casefold().str.contains(
            termino,
            na=False
        )
    ].copy()

else:

    catalogo_filtrado = catalogo.copy()


opciones_filtradas = (
    catalogo_filtrado["Código"]
    .astype(str)
    .tolist()
)


# =====================================================
# BARRA 2: LISTA DESPLEGABLE
# =====================================================

st.markdown(
    "**Seleccionar materia prima**"
)

if not opciones_filtradas:

    st.warning(
        "No se encontraron materias primas con ese código o nombre."
    )

    st.stop()


# Conservar selección si todavía está disponible

material_anterior = st.session_state.get(
    "material_consumo"
)

if material_anterior not in opciones_filtradas:

    material_anterior = opciones_filtradas[0]


indice = opciones_filtradas.index(material_anterior)


material_seleccionado = st.selectbox(
    "Código -- Nombre de la materia prima",
    options=opciones_filtradas,
    index=indice,
    format_func=lambda codigo: (
        f"{codigo} -- {mapa_descripciones.get(codigo, 'Sin descripción')}"
    ),
    key="selector_material_consumo"
)

st.session_state["material_consumo"] = material_seleccionado


# =====================================================
# MOSTRAR MATERIAL SELECCIONADO
# =====================================================

descripcion_material = mapa_descripciones.get(
    material_seleccionado,
    "Sin descripción"
)

st.markdown(f"""
<div style="
    background:#FFFFFF;
    border:1px solid #DFE6ED;
    border-radius:9px;
    padding:15px;
    margin-top:10px;
">
    <div style="color:#718096;font-size:12px;">
        MATERIAL SELECCIONADO
    </div>

    <div style="
        font-size:20px;
        font-weight:750;
        color:#173B59;
    ">
        {material_seleccionado}
    </div>

    <div style="color:#64748B;">
        {descripcion_material}
    </div>
</div>
""", unsafe_allow_html=True)

# =====================================================
# 11. FILTRAR SAP POR MATERIAL SELECCIONADO
# =====================================================

sap_material = sap[
    sap["_material"] == material_seleccionado
].copy()

# Los movimientos se mantienen separados
# hasta calcular el consumo neto.

if sap_material.empty:

    st.warning(
        "Esta materia prima no tiene movimientos SAP "
        "261 o 262 registrados para el centro seleccionado."
    )

    consumo_acumulado = 0
    cantidad_movimientos = 0
    historico = pd.Series(dtype=float)

else:

    # Consumo neto mensual por material
    # 261 negativo y 262 positivo.

    consumo_mensual = (
        sap_material.groupby("_mes")["_cantidad_original"]
        .sum()
        .sort_index()
    )

    # Mostrar consumo en positivo.
    # Primero se compensan las anulaciones 262.

    historico = consumo_mensual.abs()

    # Completar meses intermedios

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

    consumo_acumulado = historico.sum()

    cantidad_movimientos = len(sap_material)


# =====================================================
# 12. STOCK ACTUAL DEL MATERIAL SELECCIONADO
# =====================================================

stock_material = ns_planta[
    ns_planta["_material"] == material_seleccionado
].copy()

stock_material = stock_material.drop_duplicates(
    subset=["_material"],
    keep="first"
)

if not stock_material.empty:

    stock_actual = convertir_numero(
        stock_material[col_ns_stock]
    ).iloc[0]

else:

    stock_actual = 0


# =====================================================
# 13. INDICADORES INDIVIDUALES
# =====================================================

st.markdown(
    '<div class="section-heading">Indicadores generales</div>',
    unsafe_allow_html=True
)

k1, k2, k3 = st.columns(3, gap="medium")

with k1:

    stock_texto = (
        f"{stock_actual:,.2f}"
        if pd.notna(stock_actual)
        else "N/D"
    )

    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">Stock actual</div>
        <div class="kpi-value">{stock_texto}</div>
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


# =====================================================
# 14. GRÁFICO HISTÓRICO INDIVIDUAL
# =====================================================

st.markdown(
    '<div class="section-heading">Consumo histórico mensual</div>',
    unsafe_allow_html=True
)

if not historico.empty:

    historico_df = historico.reset_index()

    historico_df.columns = ["Fecha", "Consumo"]

    fig_historico = go.Figure()

    fig_historico.add_trace(
        go.Scatter(
            x=historico_df["Fecha"],
            y=historico_df["Consumo"],
            mode="lines+markers",
            name="Consumo real",
            line=dict(color="#3478C9", width=3),
            marker=dict(size=8),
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
        plot_bgcolor="white"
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

else:

    st.info(
        "No existen consumos históricos para esta materia prima."
    )


# =====================================================
# 15. TABLA DETALLADA DEL CONSUMO
# =====================================================

st.markdown(
    '<div class="section-heading">Detalle del consumo histórico</div>',
    unsafe_allow_html=True
)

if not historico.empty:

    tabla_historica = pd.DataFrame({
        "Mes": [
            nombre_mes(fecha)
            for fecha in historico.index
        ],
        "Consumo": historico.values
    })

    tabla_historica["Consumo"] = (
        tabla_historica["Consumo"].round(2)
    )

    st.dataframe(
        tabla_historica,
        hide_index=True,
        use_container_width=True
    )

else:

    st.info("No hay información para mostrar.")


# =====================================================
# 16. PROYECCIÓN DE CONSUMO
# =====================================================

st.markdown(
    '<div class="section-heading">Proyección de consumo</div>',
    unsafe_allow_html=True
)

if len(historico) > 0:

    valores_reales = historico.tolist()

    fechas_reales = historico.index.tolist()

    # Promedio móvil de los últimos tres meses
    # Se requieren tres meses reales para proyectar.

    if len(valores_reales) >= 3:

        ventana = valores_reales[-3:].copy()

        proyeccion_valores = []
        proyeccion_fechas = []

        for i in range(4):

            promedio = sum(ventana[-3:]) / 3

            siguiente_fecha = (
                fechas_reales[-1]
                + pd.DateOffset(months=i + 1)
            )

            proyeccion_fechas.append(
                siguiente_fecha
            )

            proyeccion_valores.append(
                max(0, promedio)
            )

            ventana.append(max(0, promedio))

        # Gráfico combinado

        fig_proyeccion = go.Figure()

        fig_proyeccion.add_trace(
            go.Scatter(
                x=fechas_reales,
                y=valores_reales,
                mode="lines+markers",
                name="Consumo real",
                line=dict(color="#3478C9", width=3),
                marker=dict(size=8)
            )
        )

        fig_proyeccion.add_trace(
            go.Scatter(
                x=[fechas_reales[-1]] + proyeccion_fechas,
                y=[valores_reales[-1]] + proyeccion_valores,
                mode="lines+markers",
                name="Consumo proyectado",
                line=dict(
                    color="#E8A52B",
                    width=3,
                    dash="dash"
                ),
                marker=dict(
                    size=9,
                    symbol="diamond"
                )
            )
        )

        fig_proyeccion.update_layout(
            height=420,
            xaxis_title="Mes",
            yaxis_title="Consumo",
            hovermode="x unified",
            margin=dict(t=35, b=20, l=15, r=15),
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="white"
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

        # Tabla de proyección

        tabla_proyeccion = pd.DataFrame({
            "Mes proyectado": [
                nombre_mes(fecha)
                for fecha in proyeccion_fechas
            ],
            "Consumo proyectado": proyeccion_valores
        })

        st.markdown(
            '<div class="section-heading">'
            'Detalle de la proyección</div>',
            unsafe_allow_html=True
        )

        st.dataframe(
            tabla_proyeccion.round(2),
            hide_index=True,
            use_container_width=True
        )

    else:

        st.warning(
            "Se necesitan al menos tres meses de consumo "
            "histórico para generar la proyección."
        )

else:

    st.warning(
        "No es posible generar una proyección sin consumo histórico."
    )


# =====================================================
# 17. INFORMACIÓN FINAL
# =====================================================

st.divider()

st.caption(
    f"Planta: {planta} | Centro: {centro} | "
    f"Material: {material_seleccionado}"
)

st.caption(
    "Fuente: SAP, movimientos 261 y 262. "
    "Consumo calculado neto por mes y mostrado en positivo. "
    "Proyección: promedio móvil de los últimos tres meses."
)

