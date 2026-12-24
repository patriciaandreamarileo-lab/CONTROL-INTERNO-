import streamlit as st

# =====================================================
# CONFIGURACIÓN VISUAL
# =====================================================

st.markdown("""
<style>

.block-container {
    padding-top: 1.5rem;
    padding-bottom: 2rem;
    max-width: 1500px;
}

/* TARJETAS */

div[data-testid="stVerticalBlockBorderWrapper"] {
    border-radius: 11px;
}

.panel-card {
    background-color: #FFFFFF;
    border: 1px solid #D9E0E8;
    border-radius: 11px;
    padding: 20px 16px;
    min-height: 245px;
    box-sizing: border-box;
}

.panel-icon {
    font-size: 34px;
    margin-bottom: 18px;
}

.panel-card h3 {
    color: #173B59;
    font-size: 19px;
    font-weight: 750;
    margin: 0 0 18px 0;
}

.panel-card p {
    color: #61758A;
    font-size: 14px;
    line-height: 1.65;
    margin: 0;
}

div.stButton > button {
    width: 100%;
    min-height: 43px;
    background-color: #FFFFFF;
    color: #173B59;
    border: 1px solid #D9E0E8;
    border-radius: 7px;
    font-weight: 600;
}

div.stButton > button:hover {
    background-color: #EAF1F7;
    border-color: #245B7C;
    color: #173B59;
}

</style>
""", unsafe_allow_html=True)


# =====================================================
# ENCABEZADO
# =====================================================

st.html("""
<div style="
    background: linear-gradient(120deg, #173B59, #245B7C);
    padding: 35px 30px;
    border-radius: 14px;
    margin-bottom: 32px;
    color: white;
">

    <h1 style="
        color: white;
        font-size: 29px;
        font-weight: 750;
        margin: 0;
    ">
        DASHBOARD DE CONTROL INTERNO DE MMPP
    </h1>

    <p style="
        color: #E0EAF2;
        font-size: 15px;
        margin: 12px 0 0 0;
    ">
        Herramienta de seguimiento, análisis y control
        de materias primas.
    </p>

</div>
""")


# =====================================================
# TÍTULO DE PANELES
# =====================================================

st.markdown(
    "<h3 style='color:#173B59;'>Paneles de control</h3>",
    unsafe_allow_html=True
)

st.write(
    "Selecciona el módulo que deseas consultar para acceder "
    "a los análisis de materias primas."
)

st.write("")


# =====================================================
# FUNCIÓN PARA CREAR TARJETAS
# =====================================================

def crear_tarjeta(icono, titulo, descripcion, boton, destino, key):

    st.html(f"""
    <div class="panel-card">

        <div class="panel-icon">{icono}</div>

        <h3>{titulo}</h3>

        <p>{descripcion}</p>

    </div>
    """)

    if st.button(
        f"➡️  {boton}",
        key=key,
        use_container_width=True
    ):
        st.switch_page(destino)


# =====================================================
# PRIMERA FILA: TRES TARJETAS
# =====================================================

col1, col2, col3 = st.columns(
    3,
    gap="medium"
)

with col1:

    crear_tarjeta(
        "🏭",
        "Análisis por planta",
        "Consulta los indicadores de inventario, cobertura, nivel de servicio y situación de las materias primas de las tres plantas.",
        "Ingresar al análisis",
        "pages/1_Analisis_por_planta.py",
        "planta"
    )


with col2:

    crear_tarjeta(
        "📊",
        "Consumo promedio",
        "Analiza el comportamiento histórico del consumo, sus variaciones mensuales y las proyecciones de las materias primas.",
        "Ingresar al consumo",
        "pages/2_Consumo_promedio.py",
        "consumo"
    )


with col3:

    crear_tarjeta(
        "📈",
        "Evolución de precios",
        "Visualiza la evolución de los precios de compra, las variaciones de las órdenes de compra y el comportamiento de los proveedores.",
        "Ingresar a precios",
        "pages/3_Evolucion_de_precios.py",
        "precios"
    )


# =====================================================
# SEGUNDA FILA: DOS TARJETAS
# =====================================================

col4, col5 = st.columns(
    2,
    gap="medium"
)

with col4:

    crear_tarjeta(
        "💹",
        "Promedios de consumo y precios",
        "Consulta los promedios históricos de consumo y precios de compra de las materias primas, utilizando filtros para analizar su comportamiento.",
        "Ingresar a promedios",
        "pages/5_promedios.py",
        "promedios"
    )


with col5:

    crear_tarjeta(
        "⚙️",
        "Administración",
        "Gestiona y actualiza los archivos de planificación MRP, consumo SAP y precios de compra utilizados en el dashboard.",
        "Ingresar a administración",
        "pages/4_Administracion.py",
        "admin"
    )


# =====================================================
# PIE DE PÁGINA
# =====================================================

st.html("""
<div style="
    text-align:center;
    color:#8493A3;
    font-size:12px;
    margin-top:45px;
">
    DASHBOARD DE CONTROL INTERNO DE MMPP
</div>
""")
