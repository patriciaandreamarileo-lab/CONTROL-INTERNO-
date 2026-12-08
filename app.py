import streamlit as st

st.set_page_config(
    page_title="Dashboard de Control Interno MMPP",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Navegación personalizada
paginas = [
    st.Page(
        "pages/0_Inicio.py",
        title="Inicio",
        icon="🏠",
        default=True
    ),
    st.Page(
        "pages/1_Analisis_por_planta.py",
        title="Análisis por planta",
        icon="🏭"
    ),
    st.Page(
        "pages/2_Consumo_promedio.py",
        title="Consumo promedio",
        icon="📊"
    ),
    st.Page(
        "pages/3_Evolucion_de_precios.py",
        title="Evolución de precios",
        icon="📈"
    ),
    st.Page(
        "pages/4_Administracion.py",
        title="Administración",
        icon="⚙️"
    )
]

navegacion = st.navigation(paginas)

# Estilos globales
st.markdown("""
<style>

/* Fondo general */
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

/* Texto del panel lateral */
[data-testid="stSidebar"] * {
    color: #FFFFFF;
}

/* Opciones de navegación */
[data-testid="stSidebarNav"] a {
    color: #FFFFFF !important;
    border-radius: 7px;
    margin: 4px 8px;
}

/* Opción seleccionada */
[data-testid="stSidebarNav"] a[aria-current="page"] {
    background-color: #28618A !important;
    color: #FFFFFF !important;
    font-weight: 700;
}

/* Hover */
[data-testid="stSidebarNav"] a:hover {
    background-color: #245B7C !important;
}

/* Botón de contraer menú */
[data-testid="stSidebarCollapseButton"] {
    color: white;
}

/* Contenido */
.block-container {
    padding-top: 2rem;
    padding-bottom: 3rem;
}

/* Ocultar elementos innecesarios */
footer {
    visibility: hidden;
}

</style>
""", unsafe_allow_html=True)

navegacion.run()
