
import streamlit as st

# =====================================================
# ENCABEZADO
# =====================================================

st.markdown("""
<style>

.main-title {
    background: linear-gradient(120deg, #173B59, #245B7C);
    padding: 35px 32px;
    border-radius: 14px;
    margin-bottom: 35px;
    color: white;
}

.main-title h1 {
    color: white;
    font-size: 29px;
    font-weight: 750;
    margin: 0;
}

.main-title p {
    color: #E0EAF2;
    font-size: 15px;
    margin: 12px 0 0 0;
}

/* TARJETAS */

.panel-card {
    background: #FFFFFF;
    border: 1px solid #DCE4ED;
    border-radius: 11px;
    padding: 22px 17px;
    min-height: 275px;
    box-shadow: 0 2px 7px rgba(20, 50, 75, 0.04);
}

.panel-icon {
    font-size: 34px;
    margin-bottom: 22px;
}

.panel-card h3 {
    color: #173B59;
    font-size: 19px;
    font-weight: 750;
    margin-bottom: 17px;
}

.panel-card p {
    color: #61758A;
    font-size: 14px;
    line-height: 1.65;
}

/* Botones de acceso */

div.stButton > button {
    background-color: #FFFFFF;
    color: #173B59;
    border: 1px solid #DCE4ED;
    border-radius: 7px;
    font-weight: 600;
    width: 100%;
    min-height: 43px;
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

st.markdown("""
<div class="main-title">

    <h1>DASHBOARD DE CONTROL INTERNO DE MMPP</h1>

    <p>
        Herramienta de seguimiento, análisis y control
        de materias primas.
    </p>

</div>
""", unsafe_allow_html=True)


# =====================================================
# TÍTULO DE PANELES
# =====================================================

st.subheader("Paneles de control")

st.write(
    "Selecciona el módulo que deseas consultar "
    "para acceder a los análisis de materias primas."
)

st.write("")


# =====================================================
# TARJETAS
# =====================================================

col1, col2, col3, col4 = st.columns(4, gap="medium")


# PANEL 1: ANÁLISIS POR PLANTA

with col1:

    st.markdown("""
    <div class="panel-card">
        <div class="panel-icon">🏭</div>
        <h3>Análisis por planta</h3>
        <p>
            Consulta los indicadores de inventario,
            cobertura, nivel de servicio y situación
            de las materias primas de las tres plantas.
        </p>
    </div>
    """, unsafe_allow_html=True)

    if st.button(
        "➡️  Ingresar al análisis",
        key="btn_planta"
    ):
        st.switch_page("pages/1_Analisis_por_planta.py")


# PANEL 2: CONSUMO PROMEDIO

with col2:

    st.markdown("""
    <div class="panel-card">
        <div class="panel-icon">📊</div>
        <h3>Consumo promedio</h3>
        <p>
            Analiza el comportamiento histórico del
            consumo, sus variaciones mensuales y las
            proyecciones de las materias primas.
        </p>
    </div>
    """, unsafe_allow_html=True)

    if st.button(
        "➡️  Ingresar al consumo",
        key="btn_consumo"
    ):
        st.switch_page("pages/2_Consumo_promedio.py")


# PANEL 3: EVOLUCIÓN DE PRECIOS

with col3:

    st.markdown("""
    <div class="panel-card">
        <div class="panel-icon">📈</div>
        <h3>Evolución de precios</h3>
        <p>
            Visualiza la evolución de los precios de
            compra, las variaciones de las órdenes de
            compra y el comportamiento de los proveedores.
        </p>
    </div>
    """, unsafe_allow_html=True)

    if st.button(
        "➡️  Ingresar a precios",
        key="btn_precios"
    ):
        st.switch_page("pages/3_Evolucion_de_precios.py")


# PANEL 4: ADMINISTRACIÓN

with col4:

    st.markdown("""
    <div class="panel-card">
        <div class="panel-icon">⚙️</div>
        <h3>Administración</h3>
        <p>
            Gestiona y actualiza los archivos de
            planificación MRP, consumo SAP y precios
            de compra utilizados en el dashboard.
        </p>
    </div>
    """, unsafe_allow_html=True)

    if st.button(
        "➡️  Ingresar a administración",
        key="btn_admin"
    ):
        st.switch_page("pages/4_Administracion.py")


# =====================================================
# PIE DE PÁGINA
# =====================================================

st.markdown("""
<div style="
    text-align:center;
    color:#8493A3;
    font-size:12px;
    margin-top:45px;
">
    DASHBOARD DE CONTROL INTERNO DE MMPP
</div>
""", unsafe_allow_html=True)
