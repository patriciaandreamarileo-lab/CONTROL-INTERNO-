import streamlit as st
import pandas as pd
import plotly.express as px

from modules.github_storage import github_download_file
from modules.mrp_reader import leer_mrp


# =====================================================
# 1. CONFIGURACIÓN
# =====================================================

ARCHIVO_MRP = "data/MRP/Planificacion_MRP.xlsm"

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

.kpi-card {
    background: white;
    border: 1px solid #DFE6ED;
    border-radius: 11px;
    padding: 19px;
    min-height: 115px;
}

.kpi-label {
    color: #718096;
    font-size: 13px;
    margin-bottom: 10px;
}

.kpi-value {
    color: #173B59;
    font-size: 27px;
    font-weight: 800;
}

.section-heading {
    color: #173B59;
    font-size: 19px;
    font-weight: 750;
    margin-top: 28px;
    margin-bottom: 14px;
}

div.stButton > button {
    min-height: 45px;
    border-radius: 8px;
    font-weight: 700;
}

</style>
""", unsafe_allow_html=True)


# =====================================================
# 3. ENCABEZADO PRINCIPAL
# =====================================================

st.markdown(
    '<div class="page-title">ANÁLISIS POR PLANTA</div>',
    unsafe_allow_html=True
)

st.markdown("""
<div class="page-description">
Consulta los indicadores de inventario, nivel de servicio,
cobertura y situación de las materias primas de cada planta.
</div>
""", unsafe_allow_html=True)


# =====================================================
# 4. SELECCIÓN DE PLANTA
# =====================================================

if "planta_seleccionada" not in st.session_state:
    st.session_state.planta_seleccionada = "Río Loa"


col1, col2, col3 = st.columns(3, gap="medium")

with col1:

    if st.button(
        "RÍO LOA",
        key="seleccionar_rio",
        use_container_width=True
    ):
        st.session_state.planta_seleccionada = "Río Loa"

with col2:

    if st.button(
        "PRILLEX",
        key="seleccionar_prillex",
        use_container_width=True
    ):
        st.session_state.planta_seleccionada = "Prillex"

with col3:

    if st.button(
        "PUNTA TEATINOS",
        key="seleccionar_teatinos",
        use_container_width=True
    ):
        st.session_state.planta_seleccionada = "Punta Teatinos"


planta_nombre = st.session_state.planta_seleccionada

config = PLANTAS[planta_nombre]

centro = config["centro"]

color_planta = config["color"]


# =====================================================
# 5. ENCABEZADO DE PLANTA CON DEGRADADO
# =====================================================

encabezado_html = f"""
<div style="
    background: linear-gradient(
        110deg,
        {color_planta} 0%,
        #173B65 100%
    );
    color: white;
    padding: 24px;
    border-radius: 10px;
    margin-top: 15px;
    margin-bottom: 25px;
">

    <div style="
        font-size: 12px;
        font-weight: 600;
        letter-spacing: 1.5px;
    ">
        ANÁLISIS POR PLANTA
    </div>

    <div style="
        font-size: 29px;
        font-weight: 700;
        margin-top: 6px;
    ">
        {planta_nombre.upper()}
    </div>

    <div style="
        font-size: 14px;
        color: white;
        margin-top: 5px;
    ">
        Centro SAP: {centro}
    </div>

</div>
"""

st.markdown(
    encabezado_html,
    unsafe_allow_html=True
)


# =====================================================
# 6. CARGA DEL MRP
# =====================================================

@st.cache_data(ttl=60)
def cargar_mrp():

    archivo = github_download_file(ARCHIVO_MRP)

    if archivo is None:
        return None

    return leer_mrp(archivo)


try:

    datos = cargar_mrp()

except Exception as e:

    st.error(f"Error al leer el archivo MRP: {e}")
    st.stop()


if datos is None:

    st.warning(
        "No se encontró el archivo MRP en GitHub. "
        "Realiza la carga desde Administración."
    )

    st.stop()


# =====================================================
# 7. FUNCIONES AUXILIARES
# =====================================================

def normalizar_nombre_columna(nombre):

    return " ".join(
        str(nombre).replace("\n", " ").split()
    ).strip().casefold()


def buscar_columna(df, nombre):

    buscado = normalizar_nombre_columna(nombre)

    for columna in df.columns:

        if normalizar_nombre_columna(columna) == buscado:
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


# =====================================================
# 8. IDENTIFICACIÓN DE COLUMNAS Y CENTRO
# =====================================================

ns = datos["NS"].copy()

col_centro = buscar_columna(ns, "Centro")
col_material = buscar_columna(ns, "Material")

col_descripcion = buscar_columna(
    ns, "Descripción del material"
)

col_um = buscar_columna(ns, "UM")

col_stock = buscar_columna(
    ns, "Stock Actual"
)

col_cobertura = buscar_columna(
    ns, "Cobertura [Días]"
)

col_clasificacion = buscar_columna(
    ns, "NS Corregido"
)

col_consumo = buscar_columna(
    ns, "Consumo X̅"
)

col_activa = buscar_columna(
    ns, "MMPP Activa"
)

col_riesgo = buscar_columna(
    ns, "Riesgo MMPP"
)


# Normalizar centro

ns[col_centro] = (
    ns[col_centro]
    .astype(str)
    .str.strip()
    .str.upper()
)


# Filtrar exclusivamente el centro seleccionado

ns = ns[
    ns[col_centro] == centro.upper()
].copy()


if ns.empty:

    st.warning(
        f"No se encontraron registros para el centro {centro}."
    )

    st.stop()


# IMPORTANTE:
# Guardar todos los materiales del centro ANTES
# de filtrar las materias primas activas.

ns_todas = ns.copy()


# =====================================================
# 9. MATERIAS PRIMAS ACTIVAS Y ÚNICAS
# =====================================================

activa = (
    ns[col_activa]
    .astype(str)
    .str.strip()
    .str.upper()
)

ns = ns[
    activa.isin(["SI", "SÍ"])
].copy()


# Normalizar código de material

ns[col_material] = (
    ns[col_material]
    .astype(str)
    .str.strip()
)

ns = ns[
    ns[col_material].notna()
    & (ns[col_material] != "")
    & (ns[col_material].str.lower() != "nan")
].copy()


# Evitar contar dos veces el mismo material
# dentro del mismo centro.

ns = ns.drop_duplicates(
    subset=[col_centro, col_material],
    keep="first"
).copy()


if ns.empty:

    st.warning(
        f"No existen materias primas activas para {centro}."
    )

    st.stop()


# =====================================================
# 10. CONVERSIÓN DE DATOS NUMÉRICOS
# =====================================================

ns["_stock"] = convertir_numero(
    ns[col_stock]
)

ns["_cobertura_dias"] = convertir_numero(
    ns[col_cobertura]
)

ns["_consumo"] = convertir_numero(
    ns[col_consumo]
)

ns["_riesgo"] = convertir_numero(
    ns[col_riesgo]
)

ns["_clasificacion"] = (
    ns[col_clasificacion]
    .astype(str)
    .str.strip()
    .str.upper()
)


# =====================================================
# 11. CÁLCULO DEL NIVEL DE SERVICIO
# =====================================================

riesgo_eb = ns.loc[
    ns["_clasificacion"] == "EB",
    "_riesgo"
].sum()

riesgo_sb = ns.loc[
    ns["_clasificacion"] == "SB",
    "_riesgo"
].sum()

riesgo_bb = ns.loc[
    ns["_clasificacion"] == "BB",
    "_riesgo"
].sum()


numerador = riesgo_eb + (0.5 * riesgo_sb)

denominador = (
    riesgo_bb
    + riesgo_eb
    + riesgo_sb
)

if denominador > 0:

    nivel = numerador / denominador

else:

    nivel = None


# =====================================================
# 12. INDICADORES GENERALES Y GRÁFICO ALINEADOS
# =====================================================

# Cálculos de indicadores

nivel_texto = (
    f"{nivel:.1%}"
    if nivel is not None
    else "N/D"
)

cantidad_materiales = ns[col_material].nunique()

coberturas_kpi = convertir_numero(
    ns_todas[col_cobertura]
)

materias_menos_10 = ns_todas[
    coberturas_kpi.notna()
    & (coberturas_kpi < 10)
][col_material].nunique()


# Distribución horizontal

col_indicadores, col_grafico = st.columns(
    [1, 2.2],
    gap="large"
)


# =====================================================
# IZQUIERDA: INDICADORES
# =====================================================

with col_indicadores:

    st.markdown(
        '<div class="section-heading" style="margin-top:0;">'
        'Indicadores generales</div>',
        unsafe_allow_html=True
    )

    # Tarjeta 1

    st.markdown(f"""
    <div class="kpi-card"
         style="height:130px; margin-bottom:14px;">
        <div class="kpi-label">Nivel de servicio</div>
        <div class="kpi-value">{nivel_texto}</div>
    </div>
    """, unsafe_allow_html=True)

    # Tarjeta 2

    st.markdown(f"""
    <div class="kpi-card"
         style="height:130px; margin-bottom:14px;">
        <div class="kpi-label">
            Cantidad de materias primas
        </div>
        <div class="kpi-value">{cantidad_materiales}</div>
    </div>
    """, unsafe_allow_html=True)

    # Tarjeta 3

    st.markdown(f"""
    <div class="kpi-card"
         style="height:130px;">
        <div class="kpi-label">
            Materias primas con menos de 10 días de cobertura
        </div>
        <div class="kpi-value" style="color:#D62828;">
            {materias_menos_10}
        </div>
    </div>
    """, unsafe_allow_html=True)


# =====================================================
# DERECHA: GRÁFICO CIRCULAR
# =====================================================

with col_grafico:

    st.markdown(
        '<div class="section-heading" style="margin-top:0;">'
        'Clasificación de materias primas</div>',
        unsafe_allow_html=True
    )

    conteo = pd.Series({
        "EB": int(
            ns.loc[
                ns["_clasificacion"] == "EB",
                col_material
            ].nunique()
        ),
        "BB": int(
            ns.loc[
                ns["_clasificacion"] == "BB",
                col_material
            ].nunique()
        ),
        "SB": int(
            ns.loc[
                ns["_clasificacion"] == "SB",
                col_material
            ].nunique()
        )
    })

    datos_grafico = pd.DataFrame({
        "Clasificación": conteo.index,
        "Cantidad": conteo.values
    })

    colores = {
        "EB": "#299653",
        "BB": "#D62828",
        "SB": "#3478C9"
    }

    grafico = px.pie(
        datos_grafico,
        names="Clasificación",
        values="Cantidad",
        hole=0.48,
        color="Clasificación",
        color_discrete_map=colores
    )

    grafico.update_traces(
        textposition="inside",
        textinfo="label+value+percent"
    )

    grafico.update_layout(
        height=430,
        showlegend=True,
        legend_title_text="Clasificación",
        margin=dict(t=5, b=5, l=5, r=5),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)"
    )

    st.plotly_chart(
        grafico,
        use_container_width=True,
        config={"displayModeBar": False}
    )


# =====================================================
# 13. CINCO MATERIAS PRIMAS CON MENOR STOCK
# =====================================================

st.markdown(
    '<div class="section-heading">'
    '5 materias primas con menor stock'
    '</div>',
    unsafe_allow_html=True
)


menor_stock = ns.dropna(
    subset=["_stock"]
).copy()

menor_stock = menor_stock.sort_values(
    "_stock",
    ascending=True
)

menor_stock = menor_stock.drop_duplicates(
    subset=[col_centro, col_material]
).head(5)


if not menor_stock.empty:

    tabla_menor = pd.DataFrame({

        "Código": menor_stock[col_material],

        "Materia prima": menor_stock[col_descripcion],

        "Unidad": menor_stock[col_um],

        "Stock actual": menor_stock["_stock"],

        "Cobertura (días)": menor_stock["_cobertura_dias"]

    })

    st.dataframe(
        tabla_menor,
        hide_index=True,
        use_container_width=True
    )

else:

    st.info(
        "No hay información de stock disponible."
    )


# =====================================================
# 14. CINCO MATERIAS CON MAYOR STOCK Y MENOR CONSUMO
# =====================================================

st.markdown(
    '<div class="section-heading">'
    '5 materias primas con mayor stock y menor consumo'
    '</div>',
    unsafe_allow_html=True
)


mayor_stock = ns.dropna(
    subset=["_stock", "_consumo"]
).copy()

mayor_stock = mayor_stock[
    mayor_stock["_stock"] > 0
]

mayor_stock = mayor_stock.sort_values(
    ["_consumo", "_stock"],
    ascending=[True, False]
)

mayor_stock = mayor_stock.drop_duplicates(
    subset=[col_centro, col_material]
).head(5)


if not mayor_stock.empty:

    tabla_mayor = pd.DataFrame({

        "Código": mayor_stock[col_material],

        "Materia prima": mayor_stock[col_descripcion],

        "Unidad": mayor_stock[col_um],

        "Stock actual": mayor_stock["_stock"],

        "Consumo promedio": mayor_stock["_consumo"],

        "Cobertura (días)": mayor_stock["_cobertura_dias"]

    })

    st.dataframe(
        tabla_mayor,
        hide_index=True,
        use_container_width=True
    )

else:

    st.info(
        "No hay información suficiente de stock y consumo."
    )


# =====================================================
# 15. ALERTAS DE COBERTURA
# =====================================================

st.markdown(
    '<div class="section-heading">'
    'Alertas de cobertura'
    '</div>',
    unsafe_allow_html=True
)


# IMPORTANTE:
# Las alertas utilizan ns_todas, no ns.
# Por tanto, incluyen materias primas activas e inactivas.

alertas = ns_todas.copy()


# Convertir cobertura y stock a números

alertas["_cobertura_dias"] = convertir_numero(
    alertas[col_cobertura]
)

alertas["_stock"] = convertir_numero(
    alertas[col_stock]
)


# Incluir todos los materiales del centro con
# cobertura numérica inferior a 10 días.

alertas = alertas[
    alertas["_cobertura_dias"].notna()
    & (alertas["_cobertura_dias"] < 10)
].copy()


# Ordenar desde la menor cobertura

alertas = alertas.sort_values(
    "_cobertura_dias",
    ascending=True
)


if not alertas.empty:

    cantidad_alertas = alertas[col_material].nunique()

    st.markdown(f"""
    <div style="
        background:#FDE8E8;
        border-left:6px solid #D62828;
        padding:17px;
        border-radius:8px;
        color:#991B1B;
        margin-bottom:15px;
    ">
        <strong>⚠️ ALERTA DE COBERTURA</strong>
        <br>
        Se encontraron {cantidad_alertas} materias primas
        con menos de 10 días de cobertura.
    </div>
    """, unsafe_allow_html=True)


    tabla_alertas = pd.DataFrame({

        "Código": alertas[col_material],

        "Materia prima": alertas[col_descripcion],

        "Unidad": alertas[col_um],

        "Stock actual": alertas["_stock"],

        "Cobertura (días)": alertas["_cobertura_dias"]

    })


    st.dataframe(
        tabla_alertas,
        hide_index=True,
        use_container_width=True
    )


else:

    st.success(
        "No existen materias primas con menos de 10 días de cobertura."
    )


# =====================================================
# 16. FECHA DE ACTUALIZACIÓN
# =====================================================

st.divider()

fecha_actualizacion = datos.get(
    "fecha_actualizacion",
    "No disponible"
)

st.caption(
    f"Planta: {planta_nombre} | "
    f"Centro: {centro} | "
    f"Fecha MRP: {fecha_actualizacion}"
)
