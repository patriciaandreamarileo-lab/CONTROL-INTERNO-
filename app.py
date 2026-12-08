import streamlit as st

from modules.navegacion import ejecutar_navegacion


# =====================================================
# 1. CONFIGURACIÓN GENERAL
# =====================================================

st.set_page_config(
    page_title="Dashboard de Control Interno MMPP",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)


# =====================================================
# 2. ESTILOS GENERALES
# =====================================================

st.markdown("""
<style>

/* FONDO GENERAL */

.stApp {
    background-color: #F3F6FA;
}

/* PANEL LATERAL */

[data-testid="stSidebar"] {
    background-color: #173B59;
}

[data-testid="stSidebar"] > div {
    background-color: #173B59;
}

/* TEXTOS DEL PANEL LATERAL */

[data-testid="stSidebar"] * {
    color: #FFFFFF;
}

/* OPCIONES DE NAVEGACIÓN */

[data-testid="stSidebarNav"] a {
    color: #FFFFFF !important;
    border-radius: 7px;
    margin: 4px 8px;
}

/* OPCIÓN SELECCIONADA */

[data-testid="stSidebarNav"] a[aria-current="page"] {
    background-color: #28618A !important;
    color: #FFFFFF !important;
    font-weight: 700;
}

/* EFECTO AL PASAR EL CURSOR */

[data-testid="stSidebarNav"] a:hover {
    background-color: #245B7C !important;
}

/* CONTENIDO PRINCIPAL */

.block-container {
    padding-top: 1.5rem;
    padding-bottom: 3rem;
}

/* OCULTAR PIE DE STREAMLIT */

footer {
    visibility: hidden;
}

</style>
""", unsafe_allow_html=True)


# =====================================================
# 3. EJECUTAR NAVEGACIÓN
# =====================================================

ejecutar_navegacion()
