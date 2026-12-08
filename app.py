import streamlit as st

# =====================================================
# CONFIGURACIÓN
# =====================================================

st.set_page_config(
    page_title="Control Interno MMPP",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# =====================================================
# ESTILOS
# =====================================================

st.markdown("""
<style>

.stApp {
    background-color: #F4F7FB;
}

header[data-testid="stHeader"] {
    background-color: transparent;
}

.block-container {
    padding-top: 2rem;
    padding-bottom: 3rem;
    max-width: 1450px;
}

.main-header {
    background: linear-gradient(120deg, #173B59, #245B7C);
    padding: 38px 35px;
    border-radius: 16px;
    margin-bottom: 30px;
    color: white;
}

.main-header h1 {
    color: white;
    font-size: 32px;
    font-weight: 750;
    margin-bottom: 8px;
}

.main-header p {
    color: #DCEAF4;
    font-size: 15px;
    margin-bottom: 0;
}

.section-title {
    color: #173B59;
    font-size: 22px;
    font-weight: 700;
    margin-top: 20px;
    margin-bottom: 18px;
}

.panel-card {
    background-color: white;
    border: 1px solid #E2E8F0;
    border-radius: 14px;
    padding: 25px 22px;
    min-height: 155px;
    box-shadow: 0 3px 12px rgba(25, 55, 80, 0.05);
    margin-bottom: 10px;
}

.panel-icon {
    font-size: 30px;
    margin-bottom: 12px;
}

.panel-card h3 {
    color: #173B59;
    font-size: 18px;
    margin-bottom: 8px;
}

.panel-card p {
    color: #718096;
    font-size: 13px;
    line-height: 1.5;
}

.footer {
    text-align: center;
    color: #8795A5;
    font-size: 12px;
    padding-top: 40px;
}

div[data-testid="stPageLink"] a {
    background-color: #173B59;
    color: white;
    border-radius: 8px;
    padding: 8px 14px;
    text-decoration: none;
    font-weight: 600;
}

div[data-testid="stPageLink"] a:hover {
    background-color: #245B7C;
    color: white;
}

</style>
""", unsafe_allow_html=True)


# =====================================================
# ENCABEZADO
# =====================================================

st.markdown("""
<div class="main-header">

    <h1>
        DASHBOARD DE CONTROL INTERNO DE MMPP
    </h1>

    <p>
        Herramienta de seguimiento, análisis y control
        de materias primas
    </p>

</div>
""", unsafe_allow_html=True)


# =====================================================
# PANELES PRINCIPALES
# =====================================================

st.markdown(
    '<div class="section-title">Paneles de control</div>',
    unsafe_allow_html=True
)

col1, col2 = st.columns(2, gap="large")

with col1:

    st.markdown("""
    <div class="panel-card">
        <div class="panel-icon">🏭</div>
        <h3>Análisis por planta</h3>
        <p>
            Consulta el nivel de servicio, clasificación
            de materias primas, stock, cobertura y alertas
            de las tres plantas.
        </p>
    </div>
    """, unsafe_allow_html=True)

    st.page_link(
        "pages/1_Analisis_por_planta.py",
        label="Ingresar al análisis por planta",
        icon="🏭",
        use_container_width=True
    )

with col2:

    st.markdown("""
    <div class="panel-card">
        <div class="panel-icon">📈</div>
        <h3>Consumo promedio</h3>
        <p>
            Visualiza el consumo histórico obtenido
            desde SAP, los movimientos y las proyecciones
            de consumo.
        </p>
    </div>
    """, unsafe_allow_html=True)

    st.page_link(
        "pages/2_Consumo_promedio.py",
        label="Ingresar al consumo promedio",
        icon="📈",
        use_container_width=True
    )


col3, col4 = st.columns(2, gap="large")

with col3:

    st.markdown("""
    <div class="panel-card">
        <div class="panel-icon">💰</div>
        <h3>Evolución de precios</h3>
        <p>
            Analiza las variaciones de precios,
            las órdenes de compra y la evolución
            de cada materia prima en CLP y USD.
        </p>
    </div>
    """, unsafe_allow_html=True)

    st.page_link(
        "pages/3_Evolucion_de_precios.py",
        label="Ingresar a evolución de precios",
        icon="💰",
        use_container_width=True
    )

with col4:

    st.markdown("""
    <div class="panel-card">
        <div class="panel-icon">⚙️</div>
        <h3>Administración</h3>
        <p>
            Acceso restringido para administradoras.
            Permite cargar y actualizar los archivos
            utilizados por el dashboard.
        </p>
    </div>
    """, unsafe_allow_html=True)

    st.page_link(
        "pages/4_Administracion.py",
        label="Ingresar a administración",
        icon="⚙️",
        use_container_width=True
    )


# =====================================================
# PIE DE PÁGINA
# =====================================================

st.markdown("""
<div class="footer">
    DASHBOARD DE CONTROL INTERNO DE MMPP
    <br>
    Sistema de análisis y seguimiento de materias primas
</div>
""", unsafe_allow_html=True)

