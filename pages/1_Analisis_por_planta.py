import streamlit as st
import pandas as pd
import plotly.express as px

from modules.github_storage import github_download_file
from modules.mrp_reader import (
    leer_mrp,
    resumen_planta,
    CENTROS
)

from io import BytesIO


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

.plant-label {
    font-size: 17px;
    font-weight: 750;
    margin-bottom: 10px;
}

</style>
""", unsafe_allow_html=True)


# =====================================================
# 3. ENCABEZADO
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


st.markdown(
    f"""
    <div style="
        background:{color_planta};
        color:white;
        padding:13px 18px;
        border-radius:9px;
        font-size:19px;
        font-weight:750;
        margin-top:15px;
        margin-bottom:20px;
    ">
        {planta_nombre.upper()}
        <span style="font-size:13px;font-weight:400;">
            | Centro {centro}
        </span>
    </div>
    """,
    unsafe_allow_html=True
)


# =====================================================
# 5. CARGA DE INFORMACIÓN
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
        "Todavía no hay un archivo MRP cargado en el repositorio. "
        "Cuando se realice la primera carga desde Administración, "
        "los indicadores aparecerán automáticamente."
    )

    st.stop()


# =====================================================
# 6. DATOS DE LA PLANTA
# =====================================================

ns = datos["NS"].copy()

ns = ns[
    ns["Centro"].astype(str).str.strip() == centro
].copy()


if ns.empty:

    st.warning(
        f"No se encontraron materias primas para el centro {centro}."
    )

    st.stop()


resumen = resumen_planta(datos, centro)


# =====================================================
# 7. PREPARACIÓN DE COLUMNAS
# =====================================================

for columna in [
    "Stock Actual",
    "Riesgo MMPP",
    "Consumo X̅",
    "Cobertura [Días]"
]:

    if columna in ns.columns:

        ns[columna] = pd.to_numeric(
            ns[columna],
            errors="coerce"
        )


# =====================================================
# 8. INDICADORES PRINCIPALES
# =====================================================

st.markdown(
    '<div class="section-heading">Indicadores generales</div>',
    unsafe_allow_html=True
)

k1, k2, k3 = st.columns(3, gap="medium")


nivel = resumen["nivel_servicio"]

nivel_texto = (
    f"{nivel:.1%}"
    if nivel is not None
    else "N/D"
)

with k1:

    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">Nivel de servicio</div>
        <div class="kpi-value">{nivel_texto}</div>
    </div>
    """, unsafe_allow_html=True)


with k2:

    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">Cantidad de materias primas</div>
        <div class="kpi-value">
            {resumen["cantidad_materiales"]}
        </div>
    </div>
    """, unsafe_allow_html=True)


cobertura = pd.to_numeric(
    ns["Cobertura [Días]"],
    errors="coerce"
)

stock_negativo = int((cobertura < 0).sum())

with k3:

    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">
            Materias primas con menos de 0 días
        </div>
        <div class="kpi-value" style="color:#D64545;">
            {stock_negativo}
        </div>
    </div>
    """, unsafe_allow_html=True)


# =====================================================
# 9. GRÁFICO CIRCULAR
# =====================================================

st.markdown(
    '<div class="section-heading">Clasificación de materias primas</div>',
    unsafe_allow_html=True
)

col_grafico, col_detalle = st.columns(
    [1.2, 1],
    gap="large"
)

clasificacion = (
    ns["NS Corregido"]
    .astype(str)
    .str.strip()
    .str.upper()
)

conteo = pd.Series({
    "SB": int((clasificacion == "SB").sum()),
    "EB": int((clasificacion == "EB").sum()),
    "BB": int((clasificacion == "BB").sum())
})

with col_grafico:

    grafico = px.pie(
        names=conteo.index,
        values=conteo.values,
        hole=0.48,
        color=conteo.index,
        color_discrete_map={
            "SB": "#299653",
            "EB": "#E8BE32",
            "BB": "#347CC5"
        }
    )

    grafico.update_traces(
        textposition="inside",
        textinfo="label+value+percent",
        hole=0.48
    )

    grafico.update_layout(
        showlegend=True,
        margin=dict(t=15, b=15, l=15, r=15),
        height=310,
        legend_title_text="Clasificación"
    )

    st.plotly_chart(
        grafico,
        use_container_width=True
    )


with col_detalle:

    st.markdown("**Detalle de clasificación**")

    for categoria, valor, color in [
        ("SB", conteo["SB"], "#299653"),
        ("EB", conteo["EB"], "#E8BE32"),
        ("BB", conteo["BB"], "#347CC5")
    ]:

        st.markdown(f"""
        <div style="
            background:white;
            border-left:5px solid {color};
            padding:16px;
            border-radius:7px;
            margin-bottom:12px;
        ">
            <span style="color:#718096;font-size:13px;">
                Clasificación {categoria}
            </span>
            <div style="
                color:#173B59;
                font-size:23px;
                font-weight:750;
            ">
                {valor} materias primas
            </div>
        </div>
        """, unsafe_allow_html=True)


# =====================================================
# 10. CINCO MATERIAS PRIMAS CON MENOR STOCK
# =====================================================

st.markdown(
    '<div class="section-heading">5 materias primas con menor stock</div>',
    unsafe_allow_html=True
)

menor_stock = ns.dropna(
    subset=["Stock Actual"]
).copy()

menor_stock = menor_stock.sort_values(
    "Stock Actual",
    ascending=True
).head(5)

if not menor_stock.empty:

    tabla_menor = menor_stock[
        [
            "Material",
            "Descripción del material",
            "UM",
            "Stock Actual",
            "Cobertura [Días]"
        ]
    ].copy()

    tabla_menor = tabla_menor.rename(
        columns={
            "Material": "Código",
            "Descripción del material": "Materia prima",
            "UM": "Unidad",
            "Stock Actual": "Stock actual",
            "Cobertura [Días]": "Cobertura (días)"
        }
    )

    st.dataframe(
        tabla_menor,
        hide_index=True,
        use_container_width=True
    )

else:

    st.info("No hay datos de stock disponibles.")


# =====================================================
# 11. CINCO MATERIAS CON MAYOR STOCK Y MENOR CONSUMO
# =====================================================

st.markdown(
    '<div class="section-heading">5 materias primas con mayor stock y menor consumo</div>',
    unsafe_allow_html=True
)

mayor_stock_bajo_consumo = ns.dropna(
    subset=["Stock Actual", "Consumo X̅"]
).copy()

mayor_stock_bajo_consumo = mayor_stock_bajo_consumo[
    mayor_stock_bajo_consumo["Stock Actual"] > 0
]

mayor_stock_bajo_consumo = mayor_stock_bajo_consumo.sort_values(
    ["Consumo X̅", "Stock Actual"],
    ascending=[True, False]
).head(5)

if not mayor_stock_bajo_consumo.empty:

    tabla_mayor = mayor_stock_bajo_consumo[
        [
            "Material",
            "Descripción del material",
            "UM",
            "Stock Actual",
            "Consumo X̅",
            "Cobertura [Días]"
        ]
    ].copy()

    tabla_mayor = tabla_mayor.rename(
        columns={
            "Material": "Código",
            "Descripción del material": "Materia prima",
            "UM": "Unidad",
            "Stock Actual": "Stock actual",
            "Consumo X̅": "Consumo promedio",
            "Cobertura [Días]": "Cobertura (días)"
        }
    )

    st.dataframe(
        tabla_mayor,
        hide_index=True,
        use_container_width=True
    )

else:

    st.info(
        "No hay suficientes datos de stock y consumo."
    )


# =====================================================
# 12. ALERTA DE COBERTURA MENOR A 10 DÍAS
# =====================================================

st.markdown(
    '<div class="section-heading">Alertas de cobertura</div>',
    unsafe_allow_html=True
)

alertas = ns[
    (ns["Cobertura [Días]"] < 10)
    & (ns["Cobertura [Días]"].notna())
].copy()

alertas = alertas.sort_values(
    "Cobertura [Días]",
    ascending=True
)


if not alertas.empty:

    st.markdown(f"""
    <div style="
        background:#FDE8E8;
        border-left:6px solid #D62828;
        padding:17px;
        border-radius:8px;
        color:#991B1B;
        margin-bottom:15px;
    ">
        <strong>⚠️ ALERTA DE STOCK</strong>
        <br>
        Se encontraron {len(alertas)} materias primas
        con menos de 10 días de cobertura.
    </div>
    """, unsafe_allow_html=True)

    tabla_alertas = alertas[
        [
            "Material",
            "Descripción del material",
            "Stock Actual",
            "Cobertura [Días]"
        ]
    ].copy()

    tabla_alertas = tabla_alertas.rename(
        columns={
            "Material": "Código",
            "Descripción del material": "Materia prima",
            "Stock Actual": "Stock actual",
            "Cobertura [Días]": "Cobertura (días)"
        }
    )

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
# 13. FECHA DE ACTUALIZACIÓN
# =====================================================

st.divider()

st.caption(
    f"Planta: {planta_nombre} | Centro: {centro} | "
    f"Fecha MRP: {datos['fecha_actualizacion'] or 'No disponible'}"
)

