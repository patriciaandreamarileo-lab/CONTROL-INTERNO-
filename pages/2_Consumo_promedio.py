import streamlit as st
import pandas as pd
import plotly.graph_objects as go

from modules.github_storage import github_download_file
from io import BytesIO


# =========================================================
# 1. CONFIGURACIÓN
# =========================================================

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

MESES = [
    "enero", "febrero", "marzo", "abril",
    "mayo", "junio", "julio", "agosto",
    "septiembre", "octubre", "noviembre", "diciembre"
]


# =========================================================
# 2. ESTILOS
# =========================================================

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


# =========================================================
# 3. FUNCIONES AUXILIARES
# =========================================================

def normalizar_columna(nombre):

    return " ".join(
        str(nombre).replace("\n", " ").split()
    ).strip().casefold()


def buscar_columna(df, alternativas):

    if isinstance(alternativas, str):
        alternativas = [alternativas]

    columnas = {
        normalizar_columna(c): c
        for c in df.columns
    }

    for nombre in alternativas:

        buscado = normalizar_columna(nombre)

        if buscado in columnas:
            return columnas[buscado]

    raise KeyError(
        f"No se encontró ninguna de estas columnas: "
        f"{alternativas}. Columnas disponibles: "
        f"{list(df.columns)}"
    )


def normalizar_codigo(serie):

    return (
        serie.astype(str)
        .str.replace(r"\.0$", "", regex=True)
        .str.strip()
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
        "El archivo descargado desde GitHub no es válido."
    )


def nombre_mes(fecha):

    return (
        MESES[fecha.month - 1].capitalize()
        + " "
        + str(fecha.year)
    )


def mostrar_numero(valor):

    if pd.isna(valor):
        return "N/D"

    return f"{valor:,.2f}"


# =========================================================
# 4. CARGA DE ARCHIVOS DESDE GITHUB
# =========================================================

@st.cache_data(ttl=60, show_spinner=False)
def cargar_archivos_github():

    archivo_mrp = github_download_file(ARCHIVO_MRP)
    archivo_sap = github_download_file(ARCHIVO_SAP)

    if archivo_mrp is None:
        raise FileNotFoundError(
            f"No se encontró {ARCHIVO_MRP} en GitHub."
        )

    if archivo_sap is None:
        raise FileNotFoundError(
            f"No se encontró {ARCHIVO_SAP} en GitHub."
        )

    bytes_mrp = convertir_bytes(archivo_mrp)
    bytes_sap = convertir_bytes(archivo_sap)

    # MRP: hoja NS, encabezados en fila 10 de Excel.

    mrp = pd.read_excel(
        BytesIO(bytes_mrp),
        sheet_name="NS",
        header=9,
        engine="openpyxl"
    )

    # SAP: hoja Data.

    excel_sap = pd.ExcelFile(
        BytesIO(bytes_sap),
        engine="openpyxl"
    )

    hoja_sap = (
        "Data"
        if "Data" in excel_sap.sheet_names
        else excel_sap.sheet_names[0]
    )

    sap = pd.read_excel(
        excel_sap,
        sheet_name=hoja_sap
    )

    return mrp, sap


# =========================================================
# 5. ENCABEZADO PRINCIPAL
# =========================================================

st.markdown(
    '<div class="page-title">CONSUMO PROMEDIO</div>',
    unsafe_allow_html=True
)

st.markdown("""
<div class="page-description">
Consulta el consumo histórico individual de cada materia prima,
los movimientos registrados en SAP y las proyecciones de consumo
de cada planta.
</div>
""", unsafe_allow_html=True)


# =========================================================
# 6. SELECCIÓN DE PLANTA
# =========================================================

if "planta_consumo" not in st.session_state:
    st.session_state["planta_consumo"] = "Río Loa"

col1, col2, col3 = st.columns(3, gap="medium")

with col1:

    if st.button(
        "RÍO LOA",
        key="consumo_rio",
        use_container_width=True
    ):
        st.session_state["planta_consumo"] = "Río Loa"

with col2:

    if st.button(
        "PRILLEX",
        key="consumo_prillex",
        use_container_width=True
    ):
        st.session_state["planta_consumo"] = "Prillex"

with col3:

    if st.button(
        "PUNTA TEATINOS",
        key="consumo_teatinos",
        use_container_width=True
    ):
        st.session_state["planta_consumo"] = "Punta Teatinos"


planta = st.session_state["planta_consumo"]
config = PLANTAS[planta]
centro = config["centro"]


# =========================================================
# 7. ENCABEZADO DE PLANTA CON COLOR DINÁMICO
# =========================================================

color_planta = PLANTAS = {
    "Río Loa": {
        "centro": "E024",
        "color": "#26834A"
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
encabezado_html = (
    f'<div style="background:{color_planta};'
    f'padding:24px;border-radius:10px;margin:15px 0 25px 0;color:white;">'
    f'<div style="font-size:12px;font-weight:600;letter-spacing:1.5px;">'
    f'ANÁLISIS DE CONSUMO PROMEDIO</div>'
    f'<div style="font-size:29px;font-weight:700;margin-top:6px;">'
    f'{planta.upper()}</div>'
    f'<div style="font-size:14px;color:white;margin-top:5px;">'
    f'Centro SAP: {centro}</div>'
    f'</div>'
)

st.markdown(
    encabezado_html,
    unsafe_allow_html=True
)

# =========================================================
# 8. LEER ARCHIVOS
# =========================================================

try:

    with st.spinner("Cargando archivos desde GitHub..."):

        mrp, sap = cargar_archivos_github()

except Exception as e:

    st.error(f"Error al cargar los archivos: {e}")

    st.info(
        "Comprueba que los archivos estén guardados "
        "correctamente en GitHub desde Administración."
    )

    st.stop()


# =========================================================
# 9. IDENTIFICAR COLUMNAS DEL MRP
# =========================================================

try:

    col_mrp_centro = buscar_columna(mrp, "Centro")

    col_mrp_material = buscar_columna(mrp, "Material")

    col_mrp_descripcion = buscar_columna(
        mrp, "Descripción del material"
    )

    col_mrp_stock = buscar_columna(
        mrp, "Stock Actual"
    )

    col_mrp_activa = buscar_columna(
        mrp, "MMPP Activa"
    )

except KeyError as e:

    st.error(f"Error leyendo la hoja NS del MRP: {e}")
    st.stop()


# =========================================================
# 10. IDENTIFICAR COLUMNAS SAP
# =========================================================

try:

    col_sap_material = buscar_columna(sap, "Material")

    col_sap_centro = buscar_columna(sap, "Centro")

    col_sap_movimiento = buscar_columna(
        sap, "Clase de movimiento"
    )

    col_sap_cantidad = buscar_columna(
        sap, "Ctd.en UM entrada"
    )

    col_sap_fecha = buscar_columna(
        sap, "Fecha contabiliz."
    )

    col_sap_descripcion = buscar_columna(
        sap, "Descripción material"
    )

except KeyError as e:

    st.error(f"Error leyendo las columnas SAP: {e}")
    st.stop()


# =========================================================
# 11. NORMALIZAR MRP
# =========================================================

mrp[col_mrp_centro] = (
    mrp[col_mrp_centro]
    .astype(str)
    .str.strip()
    .str.upper()
)

mrp["_material"] = normalizar_codigo(
    mrp[col_mrp_material]
)

mrp["_stock"] = convertir_numero(
    mrp[col_mrp_stock]
)

mrp["_activa"] = (
    mrp[col_mrp_activa]
    .astype(str)
    .str.strip()
    .str.upper()
)

# Filtrar exclusivamente el centro seleccionado.

mrp_planta = mrp[
    (mrp[col_mrp_centro] == centro)
    & (mrp["_activa"].isin(["SI", "SÍ"]))
].copy()

# Una materia prima por código y centro.

mrp_planta = mrp_planta.drop_duplicates(
    subset=["_material"],
    keep="first"
)


# =========================================================
# 12. NORMALIZAR SAP
# =========================================================

sap[col_sap_centro] = (
    sap[col_sap_centro]
    .astype(str)
    .str.strip()
    .str.upper()
)

sap["_material"] = normalizar_codigo(
    sap[col_sap_material]
)

sap["_movimiento"] = convertir_numero(
    sap[col_sap_movimiento]
)

sap["_cantidad_original"] = convertir_numero(
    sap[col_sap_cantidad]
)

sap["_fecha"] = pd.to_datetime(
    sap[col_sap_fecha],
    errors="coerce",
    dayfirst=True
)

# Filtrar por centro y movimientos.

sap = sap[
    (sap[col_sap_centro] == centro)
    & (sap["_movimiento"].isin([261, 262]))
].copy()

sap = sap.dropna(
    subset=[
        "_material",
        "_cantidad_original",
        "_fecha"
    ]
).copy()

if sap.empty:

    st.warning(
        f"No se encontraron movimientos 261 y 262 "
        f"para el centro {centro}."
    )

    st.stop()

sap["_mes"] = (
    sap["_fecha"]
    .dt.to_period("M")
    .dt.to_timestamp()
)


# =========================================================
# 13. INFORMACIÓN DE CONTROL SAP
# =========================================================

cantidad_261 = int(
    (sap["_movimiento"] == 261).sum()
)

cantidad_262 = int(
    (sap["_movimiento"] == 262).sum()
)

st.caption(
    f"Registros SAP encontrados: {len(sap):,} | "
    f"Movimiento 261: {cantidad_261:,} | "
    f"Movimiento 262: {cantidad_262:,}"
)


# =========================================================
# 14. CATÁLOGO DE MATERIAS PRIMAS
# =========================================================

# Catálogo de materiales activos del MRP.

catalogo_mrp = mrp_planta[
    ["_material", col_mrp_descripcion]
].copy()

catalogo_mrp.columns = [
    "Código",
    "Descripción MRP"
]

# Catálogo de materiales registrados en SAP.

catalogo_sap = (
    sap.groupby("_material")[col_sap_descripcion]
    .first()
    .reset_index()
)

catalogo_sap.columns = [
    "Código",
    "Descripción SAP"
]

# Unir ambas fuentes.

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

catalogo["Código"] = (
    catalogo["Código"]
    .astype(str)
    .str.strip()
)

catalogo = catalogo[
    (catalogo["Código"] != "")
    & (catalogo["Código"] != "nan")
].drop_duplicates(
    subset=["Código"]
)

catalogo = catalogo.sort_values(
    "Descripción"
).reset_index(drop=True)

if catalogo.empty:

    st.warning(
        "No existen materias primas para el centro seleccionado."
    )

    st.stop()


# =========================================================
# 15. BARRA DE BÚSQUEDA
# =========================================================

st.markdown(
    '<div class="section-heading">Seleccionar materia prima</div>',
    unsafe_allow_html=True
)

busqueda = st.text_input(
    "Buscar por código o nombre de materia prima",
    placeholder="Escribe el código o nombre de la materia prima...",
    key=f"busqueda_material_{centro}"
)

if busqueda.strip():

    termino = busqueda.strip().casefold()

    catalogo_filtrado = catalogo[
        catalogo["Código"].str.casefold().str.contains(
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


if catalogo_filtrado.empty:

    st.warning(
        "No se encontraron materias primas con ese código o nombre."
    )

    st.stop()


# =========================================================
# 16. BARRA DESPLEGABLE
# =========================================================

catalogo_filtrado["Opción"] = (
    catalogo_filtrado["Código"]
    + " -- "
    + catalogo_filtrado["Descripción"].astype(str)
)

opciones = catalogo_filtrado["Opción"].tolist()

mapa_codigos = dict(
    zip(
        catalogo_filtrado["Opción"],
        catalogo_filtrado["Código"]
    )
)

# La clave cambia cuando cambia la búsqueda.
# Así se evita conservar una selección que ya no está filtrada.

clave_selector = (
    f"selector_material_{centro}_{busqueda}"
)

seleccion = st.selectbox(
    "Seleccionar materia prima",
    options=opciones,
    index=0,
    key=clave_selector
)

material_seleccionado = mapa_codigos[seleccion]

descripcion_material = catalogo_filtrado.loc[
    catalogo_filtrado["Opción"] == seleccion,
    "Descripción"
].iloc[0]


# =========================================================
# 17. MATERIAL SELECCIONADO
# =========================================================

st.markdown("**Materia prima seleccionada**")

st.info(
    f"**{material_seleccionado}** -- {descripcion_material}"
)


# =========================================================
# 18. FILTRAR SAP POR MATERIAL
# =========================================================

sap_material = sap[
    sap["_material"] == material_seleccionado
].copy()


# =========================================================
# 19. CONSUMO NETO POR MES
# =========================================================

if not sap_material.empty:

    # Se suman primero los movimientos con sus signos originales.
    # 261 negativo y 262 positivo.
    #
    # Después se obtiene la magnitud positiva del consumo neto.
    #
    # No se suman los valores absolutos individuales porque
    # eso contabilizaría incorrectamente las anulaciones.

    detalle_mensual = (
        sap_material.groupby(
            ["_mes", "_movimiento"]
        )["_cantidad_original"]
        .agg(["sum", "count"])
        .unstack(fill_value=0)
    )

    consumo_neto_mensual = (
        sap_material.groupby("_mes")["_cantidad_original"]
        .sum()
        .sort_index()
    )

    consumo_mensual = consumo_neto_mensual.abs()

    fecha_inicio = consumo_mensual.index.min()
    fecha_final = consumo_mensual.index.max()

    todos_los_meses = pd.date_range(
        start=fecha_inicio,
        end=fecha_final,
        freq="MS"
    )

    consumo_mensual = consumo_mensual.reindex(
        todos_los_meses,
        fill_value=0
    )

    consumo_mensual.index.name = "Mes"

    # Consumo acumulado neto de todo el período.

    consumo_acumulado = abs(
        sap_material["_cantidad_original"].sum()
    )

    cantidad_movimientos = len(sap_material)

else:

    consumo_mensual = pd.Series(
        dtype=float
    )

    consumo_mensual.index = pd.DatetimeIndex(
        [],
        name="Mes"
    )

    consumo_acumulado = 0
    cantidad_movimientos = 0


# =========================================================
# 20. STOCK ACTUAL INDIVIDUAL
# =========================================================

stock_material = mrp_planta[
    mrp_planta["_material"] == material_seleccionado
]

if not stock_material.empty:

    stock_actual = stock_material["_stock"].iloc[0]

else:

    stock_actual = None


# =========================================================
# 21. INDICADORES GENERALES
# =========================================================

st.markdown(
    '<div class="section-heading">Indicadores generales</div>',
    unsafe_allow_html=True
)

k1, k2, k3 = st.columns(3, gap="medium")

with k1:

    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">Stock actual</div>
        <div class="kpi-value">
            {mostrar_numero(stock_actual)}
        </div>
    </div>
    """, unsafe_allow_html=True)

with k2:

    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">Consumo acumulado a la fecha</div>
        <div class="kpi-value">
            {mostrar_numero(consumo_acumulado)}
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


# =========================================================
# 22. GRÁFICO DE CONSUMO HISTÓRICO
# =========================================================

st.markdown(
    '<div class="section-heading">Consumo histórico mensual</div>',
    unsafe_allow_html=True
)

if not consumo_mensual.empty:

    historico_df = consumo_mensual.reset_index()

    historico_df.columns = [
        "Fecha",
        "Consumo"
    ]

    fig_historico = go.Figure()

    fig_historico.add_trace(
        go.Scatter(
            x=historico_df["Fecha"],
            y=historico_df["Consumo"],
            mode="lines+markers",
            name="Consumo real",
            line=dict(
                color="#3478C9",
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
        margin=dict(
            t=25,
            b=20,
            l=15,
            r=15
        ),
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
        "Esta materia prima no tiene movimientos SAP registrados."
    )


# =========================================================
# 23. TABLA DE CONSUMO HISTÓRICO
# =========================================================

st.markdown(
    '<div class="section-heading">Detalle del consumo histórico</div>',
    unsafe_allow_html=True
)

if not consumo_mensual.empty:

    filas_tabla = []

    for fecha, consumo in consumo_mensual.items():

        movimientos_mes = sap_material[
            sap_material["_mes"] == fecha
        ]

        mov_261 = movimientos_mes[
            movimientos_mes["_movimiento"] == 261
        ]

        mov_262 = movimientos_mes[
            movimientos_mes["_movimiento"] == 262
        ]

        # Magnitudes positivas para mostrar.
        # La compensación ya se calculó en consumo.

        cantidad_261_mes = abs(
            mov_261["_cantidad_original"].sum()
        )

        cantidad_262_mes = abs(
            mov_262["_cantidad_original"].sum()
        )

        neto = abs(
            movimientos_mes["_cantidad_original"].sum()
        )

        filas_tabla.append({

            "Mes": nombre_mes(fecha),

            "Movimientos 261": len(mov_261),

            "Cantidad 261": cantidad_261_mes,

            "Movimientos 262": len(mov_262),

            "Cantidad 262": cantidad_262_mes,

            "Consumo neto": neto

        })

    tabla_historica = pd.DataFrame(filas_tabla)

    columnas_numericas = [
        "Cantidad 261",
        "Cantidad 262",
        "Consumo neto"
    ]

    tabla_historica[columnas_numericas] = (
        tabla_historica[columnas_numericas].round(2)
    )

    st.dataframe(
        tabla_historica,
        hide_index=True,
        use_container_width=True
    )

else:

    st.info("No hay información histórica para mostrar.")


# =========================================================
# 24. PROYECCIÓN DE CONSUMO
# =========================================================

st.markdown(
    '<div class="section-heading">Proyección de consumo</div>',
    unsafe_allow_html=True
)

if len(consumo_mensual) >= 3:

    valores_reales = consumo_mensual.tolist()

    fechas_reales = consumo_mensual.index.tolist()

    ventana = valores_reales[-3:].copy()

    proyeccion_valores = []
    proyeccion_fechas = []

    for i in range(4):

        # Promedio móvil de los tres últimos meses.

        promedio = sum(ventana[-3:]) / 3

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

        # Incorporar el valor proyectado a la ventana.

        ventana.append(promedio)

    # =====================================================
    # 25. GRÁFICO REAL + PROYECTADO
    # =====================================================

    fig_proyeccion = go.Figure()

    fig_proyeccion.add_trace(
        go.Scatter(
            x=fechas_reales,
            y=valores_reales,
            mode="lines+markers",
            name="Consumo real",
            line=dict(
                color="#3478C9",
                width=3
            ),
            marker=dict(
                size=8
            )
        )
    )

    # La proyección parte del último dato real.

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
        margin=dict(
            t=35,
            b=20,
            l=15,
            r=15
        ),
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
    # 26. TABLA DE PROYECCIÓN
    # =====================================================

    st.markdown(
        '<div class="section-heading">Detalle de la proyección</div>',
        unsafe_allow_html=True
    )

    tabla_proyeccion = pd.DataFrame({

        "Mes proyectado": [
            nombre_mes(fecha)
            for fecha in proyeccion_fechas
        ],

        "Consumo proyectado": proyeccion_valores

    })

    tabla_proyeccion["Consumo proyectado"] = (
        tabla_proyeccion["Consumo proyectado"].round(2)
    )

    st.dataframe(
        tabla_proyeccion,
        hide_index=True,
        use_container_width=True
    )

elif not consumo_mensual.empty:

    st.warning(
        "Se necesitan al menos tres meses de consumo histórico "
        "para generar la proyección."
    )

else:

    st.info(
        "No es posible proyectar sin movimientos históricos."
    )


# =========================================================
# 27. INFORMACIÓN FINAL
# =========================================================

st.divider()

st.caption(
    f"Planta: {planta} | Centro: {centro} | "
    f"Material: {material_seleccionado} | "
    f"Descripción: {descripcion_material}"
)

st.caption(
    "Fuente: MRP, hoja NS, y movimientos SAP 261 y 262. "
    "Los movimientos se compensan respetando sus signos "
    "y el consumo se presenta en positivo."
)

st.caption(
    "Proyección: promedio móvil de los últimos tres meses "
    "reales y proyectados, para los cuatro meses siguientes."
)
