
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import requests
import re
import unicodedata

from io import BytesIO
from datetime import date

from modules.github_storage import github_download_file
from modules.navegacion import configurar_navegacion


# ============================================================
# 1. CONFIGURACIÓN GENERAL
# ============================================================

st.set_page_config(
    page_title="Promedios | Enaex Chile",
    page_icon="📊",
    layout="wide"
)

configurar_navegacion()

RUTA_CONSUMO = "data/Consumo_SAP/consumo_sap.xlsx"
RUTA_PRECIOS = "data/Precios/precios.xlsx"

CENTROS = {
    "Río Loa": "E024",
    "Prillex": "E002",
    "Punta Teatinos": "E026"
}

MESES = {
    1: "Enero",
    2: "Febrero",
    3: "Marzo",
    4: "Abril",
    5: "Mayo",
    6: "Junio",
    7: "Julio",
    8: "Agosto",
    9: "Septiembre",
    10: "Octubre",
    11: "Noviembre",
    12: "Diciembre"
}

MESES_LISTA = list(MESES.values())

# Degradados de las tarjetas de plantas.

COLORES_PLANTAS = {
    "Río Loa": {
        "inicio": "#25834F",
        "fin": "#173B59",
        "centro": "E024"
    },
    "Prillex": {
        "inicio": "#E0B52F",
        "fin": "#173B59",
        "centro": "E002"
    },
    "Punta Teatinos": {
        "inicio": "#2875B9",
        "fin": "#173B59",
        "centro": "E026"
    }
}

# Clasificación de materiales que se analizan en USD.

MATERIALES_USD = {
    "E002": {
        "20012178", "20013593", "40002791", "40003233",
        "40003251", "50002887", "50004243", "50004257",
        "50004563", "50004673", "50006074"
    },
    "E024": {
        "40003253", "40003267", "40003276", "40003290",
        "40003309", "40003393", "40003395", "40003397",
        "40003398", "50002390", "50002396", "50002409",
        "50003973", "50006075", "50006112", "50006114",
        "50006115", "50006124", "50006126", "50006128",
        "50006129", "50006131", "50006132", "50006133",
        "50006135", "50006210", "50006216", "50006217",
        "50006219", "50006230", "50006231", "50006232"
    },
    "E026": {
        "40000499", "40000510", "40000559", "50002390",
        "50002396", "50002406", "50002449", "50002661",
        "50002716", "50004243", "50006016", "50006252",
        "50006253"
    }
}

URL_DOLAR = "https://mindicador.cl/api/dolar/{anio}"


# ============================================================
# 2. DISEÑO GENERAL
# ============================================================

st.markdown("""
<style>

.stApp {
    background-color: #F3F7FA;
}

.main .block-container {
    max-width: 1600px;
    padding-top: 1.4rem;
    padding-bottom: 3rem;
}

h1, h2, h3 {
    color: #173C5B;
}

.descripcion {
    color: #718096;
    font-size: 15px;
}

div[data-testid="stMetric"] {
    background-color: white;
    padding: 17px;
    border-radius: 11px;
    border: 1px solid #DCE5EF;
}

div.stButton > button {
    min-height: 46px;
    border-radius: 9px;
    font-weight: 650;
    border: 1px solid #D5E1EA;
    transition: 0.2s;
}

div.stButton > button:hover {
    border-color: #245A91;
    color: #245A91;
    background-color: #EDF5FB;
}

/* TARJETAS PRINCIPALES */

.tarjeta-principal {
    min-height: 220px;
    padding: 28px;
    border-radius: 16px;
    color: white;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
    box-shadow: 0 4px 12px rgba(23, 59, 89, 0.10);
}

.tarjeta-principal h2 {
    color: white;
    font-size: 27px;
    margin: 15px 0 8px 0;
}

.tarjeta-principal p {
    color: white;
    font-size: 14px;
    margin: 0;
}

/* TARJETAS DE PLANTAS */

.tarjeta-planta {
    min-height: 145px;
    padding: 19px;
    border-radius: 14px;
    color: white;
    box-shadow: 0 4px 12px rgba(23, 59, 89, 0.10);
    border: 2px solid transparent;
    margin-bottom: 8px;
}

.tarjeta-planta.seleccionada {
    border: 3px solid #173B59;
    box-shadow: 0 5px 16px rgba(23, 59, 89, 0.22);
}

.tarjeta-planta h3 {
    color: white;
    font-size: 19px;
    margin: 0;
}

.tarjeta-planta p {
    color: white;
    font-size: 13px;
    margin: 8px 0 0 0;
}

.tarjeta-icono {
    font-size: 27px;
    margin-bottom: 13px;
}

/* PANEL DE ANÁLISIS */

.st-key-panel_analisis {
    background-color: #E8F4FC;
    padding: 23px;
    border-radius: 14px;
    border: 1px solid #D5E8F5;
}

.st-key-panel_analisis h2,
.st-key-panel_analisis h3 {
    color: #173C5B;
}

</style>
""", unsafe_allow_html=True)


# ============================================================
# 3. FUNCIONES GENERALES
# ============================================================

def normalizar_codigo(valor):

    if pd.isna(valor):
        return ""

    texto = str(valor).strip()

    if texto.endswith(".0"):
        texto = texto[:-2]

    return texto.replace(" ", "")


def normalizar_texto(valor):

    if valor is None:
        return ""

    texto = str(valor).strip().lower()

    texto = unicodedata.normalize(
        "NFKD", texto
    ).encode(
        "ASCII", "ignore"
    ).decode("ASCII")

    return " ".join(
        re.sub(r"[^a-z0-9]+", " ", texto).split()
    )


def convertir_numero(valor):

    if pd.isna(valor):
        return np.nan

    if isinstance(valor, (int, float, np.number)):
        return float(valor)

    texto = str(valor).strip()

    if texto in ["", "-", "None", "nan"]:
        return np.nan

    texto = texto.replace(" ", "")

    if "," in texto and "." in texto:

        if texto.rfind(",") > texto.rfind("."):
            texto = texto.replace(".", "").replace(",", ".")
        else:
            texto = texto.replace(",", "")

    elif "," in texto:
        texto = texto.replace(",", ".")

    try:
        return float(texto)
    except ValueError:
        return np.nan


def formato_numero(valor, decimales=2):

    if pd.isna(valor):
        return "—"

    texto = f"{valor:,.{decimales}f}"

    return (
        texto.replace(",", "X")
        .replace(".", ",")
        .replace("X", ".")
    )


def buscar_columna(df, alternativas):

    columnas = {
        normalizar_texto(col): col
        for col in df.columns
    }

    for alternativa in alternativas:

        clave = normalizar_texto(alternativa)

        if clave in columnas:
            return columnas[clave]

    return None


def limpiar_columnas(df):

    df = df.copy()

    df.columns = [
        str(c).strip()
        for c in df.columns
    ]

    return df


# ============================================================
# 4. CARGA DE ARCHIVOS DESDE GITHUB
# ============================================================

@st.cache_data(ttl=600, show_spinner=False)
def cargar_excel_github(ruta):

    contenido = github_download_file(ruta)

    if contenido is None:
        raise FileNotFoundError(
            f"No se encontró el archivo: {ruta}"
        )

    if not contenido:
        raise ValueError(
            f"El archivo está vacío: {ruta}"
        )

    return pd.read_excel(
        BytesIO(contenido),
        sheet_name="Data",
        engine="openpyxl"
    )


# ============================================================
# 5. DÓLAR OBSERVADO
# ============================================================

@st.cache_data(ttl=86400, show_spinner=False)
def obtener_dolar(anios):

    registros = []

    for anio in sorted(set(anios)):

        respuesta = requests.get(
            URL_DOLAR.format(anio=int(anio)),
            timeout=30
        )

        respuesta.raise_for_status()

        serie = respuesta.json().get("serie", [])

        for item in serie:

            fecha = pd.to_datetime(
                item.get("fecha"),
                errors="coerce",
                utc=True
            )

            if pd.notna(fecha):
                fecha = fecha.tz_convert(None).normalize()

            valor = pd.to_numeric(
                item.get("valor"),
                errors="coerce"
            )

            if pd.notna(fecha) and pd.notna(valor):

                registros.append({
                    "Fecha_TC": fecha,
                    "USD_CLP": float(valor)
                })

    if not registros:
        raise ValueError(
            "No fue posible obtener el dólar observado."
        )

    resultado = pd.DataFrame(registros)

    return (
        resultado
        .dropna(subset=["Fecha_TC"])
        .drop_duplicates("Fecha_TC")
        .sort_values("Fecha_TC")
        .reset_index(drop=True)
    )


# ============================================================
# 6. PROCESAR CONSUMO SAP
# ============================================================

@st.cache_data(ttl=600, show_spinner=False)
def preparar_consumo(df):

    df = limpiar_columnas(df)

    columnas = {
        "Material": buscar_columna(df, ["Material"]),
        "Centro": buscar_columna(df, ["Centro"]),
        "Movimiento": buscar_columna(df, ["Clase de movimiento"]),
        "Cantidad": buscar_columna(df, ["Ctd.en UM entrada"]),
        "Fecha": buscar_columna(df, ["Fecha contabiliz."]),
        "Descripcion": buscar_columna(df, ["Descripción material"]),
        "Unidad": buscar_columna(df, ["Un.medida de entrada"])
    }

    obligatorias = [
        "Material", "Centro", "Movimiento", "Cantidad", "Fecha"
    ]

    faltantes = [
        c for c in obligatorias
        if columnas[c] is None
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en consumo SAP: "
            + ", ".join(faltantes)
        )

    resultado = pd.DataFrame()

    resultado["Material"] = (
        df[columnas["Material"]].apply(normalizar_codigo)
    )

    resultado["Centro"] = (
        df[columnas["Centro"]]
        .astype(str).str.strip().str.upper()
    )

    resultado["Movimiento"] = (
        df[columnas["Movimiento"]]
        .astype(str)
        .str.replace(r"\.0$", "", regex=True)
        .str.strip()
    )

    resultado["Cantidad SAP"] = (
        df[columnas["Cantidad"]].apply(convertir_numero)
    )

    resultado["Fecha"] = pd.to_datetime(
        df[columnas["Fecha"]],
        errors="coerce",
        dayfirst=True
    )

    resultado["Descripcion"] = (
        df[columnas["Descripcion"]].fillna("").astype(str).str.strip()
        if columnas["Descripcion"]
        else ""
    )

    resultado["Unidad"] = (
        df[columnas["Unidad"]].fillna("Sin unidad").astype(str).str.strip()
        if columnas["Unidad"]
        else "Sin unidad"
    )

    resultado = resultado.dropna(
        subset=["Fecha", "Cantidad SAP"]
    )

    resultado = resultado[
        resultado["Centro"].isin(CENTROS.values())
        & resultado["Movimiento"].isin(["261", "262"])
        & (resultado["Material"] != "")
    ].copy()

    resultado["Mes"] = (
        resultado["Fecha"].dt.to_period("M").dt.to_timestamp()
    )

    return resultado


# ============================================================
# 7. PROCESAR PRECIOS SAP
# ============================================================

@st.cache_data(ttl=600, show_spinner=False)
def preparar_precios(df, tc):

    df = limpiar_columnas(df)

    columnas = {
        "Material": buscar_columna(df, ["Material"]),
        "Centro": buscar_columna(df, ["Centro"]),
        "Movimiento": buscar_columna(df, ["Clase de movimiento"]),
        "Cantidad": buscar_columna(df, ["Ctd.en UM entrada"]),
        "Descripcion": buscar_columna(df, ["Descripción material"]),
        "Pedido": buscar_columna(df, ["Pedido"]),
        "Fecha": buscar_columna(df, ["Fecha contabiliz."]),
        "Importe": buscar_columna(df, ["Impte.mon.local"]),
        "Proveedor": buscar_columna(df, ["Proveedor"])
    }

    faltantes = [
        nombre for nombre, columna in columnas.items()
        if columna is None
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en precios SAP: "
            + ", ".join(faltantes)
        )

    datos = pd.DataFrame()

    datos["Material"] = (
        df[columnas["Material"]].apply(normalizar_codigo)
    )

    datos["Centro"] = (
        df[columnas["Centro"]]
        .astype(str).str.strip().str.upper()
    )

    datos["Movimiento"] = pd.to_numeric(
        df[columnas["Movimiento"]],
        errors="coerce"
    )

    datos["Cantidad"] = (
        df[columnas["Cantidad"]].apply(convertir_numero)
    )

    datos["Importe_CLP"] = (
        df[columnas["Importe"]].apply(convertir_numero)
    )

    datos["Descripcion"] = (
        df[columnas["Descripcion"]].fillna("").astype(str).str.strip()
    )

    datos["OC"] = (
        df[columnas["Pedido"]]
        .astype("string")
        .str.replace(r"\.0$", "", regex=True)
        .str.strip()
    )

    datos["Proveedor"] = (
        df[columnas["Proveedor"]].apply(normalizar_codigo)
    )

    datos["Fecha"] = pd.to_datetime(
        df[columnas["Fecha"]],
        errors="coerce",
        dayfirst=True,
        utc=True
    ).dt.tz_convert(None)

    datos = datos.dropna(
        subset=["Fecha", "Cantidad", "Importe_CLP"]
    )

    datos = datos[
        datos["Movimiento"].isin([101, 102])
        & datos["Centro"].isin(CENTROS.values())
        & (datos["Material"] != "")
        & (datos["Cantidad"] != 0)
    ].copy()

    llaves = [
        "Material",
        "Centro",
        "Descripcion",
        "OC",
        "Fecha",
        "Proveedor"
    ]

    agrupado = (
        datos.groupby(
            llaves,
            dropna=False,
            as_index=False
        )
        .agg(
            Cantidad=("Cantidad", "sum"),
            Importe_CLP=("Importe_CLP", "sum")
        )
    )

    agrupado = agrupado[
        agrupado["Cantidad"].abs() > 0.000001
    ].copy()

    agrupado["Precio_CLP"] = (
        agrupado["Importe_CLP"].abs()
        / agrupado["Cantidad"].abs()
    )

    agrupado = agrupado[
        agrupado["Precio_CLP"].notna()
        & (agrupado["Precio_CLP"] > 0)
    ].copy()

    agrupado = agrupado.sort_values("Fecha")

    tc = tc.sort_values("Fecha_TC")

    agrupado = pd.merge_asof(
        agrupado,
        tc,
        left_on="Fecha",
        right_on="Fecha_TC",
        direction="backward"
    )

    agrupado["Moneda"] = agrupado.apply(
        lambda fila:
        "USD"
        if fila["Material"] in MATERIALES_USD.get(fila["Centro"], set())
        else "CLP",
        axis=1
    )

    agrupado["Precio unitario"] = np.where(
        agrupado["Moneda"] == "USD",
        agrupado["Precio_CLP"] / agrupado["USD_CLP"],
        agrupado["Precio_CLP"]
    )

    agrupado["Planta"] = agrupado["Centro"].map(
        {v: k for k, v in CENTROS.items()}
    )

    return agrupado


# ============================================================
# 8. CARGA GENERAL DE DATOS
# ============================================================

@st.cache_data(ttl=600, show_spinner=False)
def cargar_datos():

    consumo_raw = cargar_excel_github(RUTA_CONSUMO)
    precios_raw = cargar_excel_github(RUTA_PRECIOS)

    consumo = preparar_consumo(consumo_raw)

    columna_fecha = buscar_columna(
        precios_raw,
        ["Fecha contabiliz."]
    )

    if columna_fecha is None:
        raise ValueError(
            "No se encontró la fecha de contabilización en precios."
        )

    fechas = pd.to_datetime(
        precios_raw[columna_fecha],
        errors="coerce",
        dayfirst=True
    ).dropna()

    if fechas.empty:
        raise ValueError(
            "No existen fechas válidas en el archivo de precios."
        )

    anios = list(
        range(
            int(fechas.min().year),
            max(date.today().year, int(fechas.max().year)) + 1
        )
    )

    dolar = obtener_dolar(anios)

    precios = preparar_precios(
        precios_raw,
        dolar
    )

    return consumo, precios


# ============================================================
# 9. ESTADO DE NAVEGACIÓN
# ============================================================

if "tipo_promedios" not in st.session_state:
    st.session_state.tipo_promedios = None

if "planta_promedios" not in st.session_state:
    st.session_state.planta_promedios = None

if "material_promedios" not in st.session_state:
    st.session_state.material_promedios = None


def volver_inicio():

    st.session_state.tipo_promedios = None
    st.session_state.planta_promedios = None
    st.session_state.material_promedios = None


def volver_analisis():

    st.session_state.tipo_promedios = None
    st.session_state.planta_promedios = None
    st.session_state.material_promedios = None


# ============================================================
# 10. ENCABEZADO DE LA PÁGINA
# ============================================================

st.markdown(
    """
    <h1 style="color:#173C5B;margin-bottom:5px;">
        Promedios de consumo y precios
    </h1>
    <p class="descripcion">
        Análisis histórico de materias primas por planta.
    </p>
    """,
    unsafe_allow_html=True
)


# ============================================================
# 11. PRIMER NIVEL: CONSUMO Y PRECIOS
# ============================================================

if st.session_state.tipo_promedios is None:

    st.markdown(
        """
        <div style="
            background:#E8F4FC;
            padding:18px 22px;
            border-radius:12px;
            margin:20px 0;
        ">
            <h3 style="margin:0;color:#173C5B;">
                Selecciona el análisis que deseas consultar
            </h3>
            <p style="margin:6px 0 0;color:#61778A;">
                Elige entre promedios de consumo o promedios de precios.
            </p>
        </div>
        """,
        unsafe_allow_html=True
    )

    col1, col2 = st.columns(2, gap="large")

    with col1:

        st.markdown("""
        <div class="tarjeta-principal"
             style="background:linear-gradient(110deg,#25834F,#173B59);">
            <div>
                <div style="font-size:38px;">📊</div>
                <h2>CONSUMO</h2>
                <p>
                    Consulta el consumo mensual real y el promedio
                    de cada materia prima.
                </p>
            </div>
            <div style="text-align:right;font-size:27px;">↗</div>
        </div>
        """, unsafe_allow_html=True)

        if st.button(
            "INGRESAR A CONSUMO →",
            key="ir_consumo",
            use_container_width=True
        ):
            st.session_state.tipo_promedios = "consumo"
            st.rerun()

    with col2:

        st.markdown("""
        <div class="tarjeta-principal"
             style="background:linear-gradient(110deg,#2875B9,#173B59);">
            <div>
                <div style="font-size:38px;">💰</div>
                <h2>PRECIOS</h2>
                <p>
                    Consulta precios promedio, mínimos y máximos
                    de las compras realizadas.
                </p>
            </div>
            <div style="text-align:right;font-size:27px;">↗</div>
        </div>
        """, unsafe_allow_html=True)

        if st.button(
            "INGRESAR A PRECIOS →",
            key="ir_precios",
            use_container_width=True
        ):
            st.session_state.tipo_promedios = "precios"
            st.rerun()

    st.stop()


# ============================================================
# 12. SEGUNDO NIVEL: SELECCIÓN DE PLANTA
# ============================================================

col_volver, col_titulo = st.columns([1, 5])

with col_volver:

    if st.button("← Volver", key="volver_inicio"):
        volver_inicio()
        st.rerun()

tipo = st.session_state.tipo_promedios

titulo_tipo = (
    "Promedios de consumo"
    if tipo == "consumo"
    else "Promedios de precios"
)

with col_titulo:
    st.markdown(f"## {titulo_tipo}")

st.markdown(
    """
    <div style="
        background:#E8F4FC;
        padding:15px 20px;
        border-radius:12px;
        margin:12px 0 20px;
    ">
        <b style="color:#173C5B;">Selecciona una planta</b>
        <p style="color:#61778A;margin:5px 0 0;">
            Selecciona una planta para consultar sus materias primas.
        </p>
    </div>
    """,
    unsafe_allow_html=True
)


# ============================================================
# 13. LAS TRES TARJETAS DE PLANTAS
# ============================================================

columnas_plantas = st.columns(3, gap="medium")

for i, planta_nombre in enumerate(CENTROS.keys()):

    color = COLORES_PLANTAS[planta_nombre]

    seleccionada = (
        st.session_state.planta_promedios == planta_nombre
    )

    clase = (
        "tarjeta-planta seleccionada"
        if seleccionada
        else "tarjeta-planta"
    )

    with columnas_plantas[i]:

        st.markdown(
            f"""
            <div class="{clase}" style="
                background:linear-gradient(
                    110deg,
                    {color['inicio']},
                    {color['fin']}
                );
            ">
                <div class="tarjeta-icono">🏭</div>
                <h3>{planta_nombre.upper()}</h3>
                <p>Centro SAP: {color['centro']}</p>
                <p style="text-align:right;font-size:21px;">↗</p>
            </div>
            """,
            unsafe_allow_html=True
        )

        if st.button(
            (
                "✓ Planta seleccionada"
                if seleccionada
                else f"Seleccionar {planta_nombre}"
            ),
            key=f"seleccionar_{planta_nombre}",
            use_container_width=True
        ):

            st.session_state.planta_promedios = planta_nombre
            st.session_state.material_promedios = None
            st.rerun()


# ============================================================
# 14. CARGA DE DATOS
# ============================================================

if st.session_state.planta_promedios is None:

    st.info(
        "Selecciona una de las tres plantas para continuar."
    )

    st.stop()

planta = st.session_state.planta_promedios
centro = CENTROS[planta]

try:

    with st.spinner("Cargando información desde GitHub..."):

        consumo, precios = cargar_datos()

except Exception as error:

    st.error(
        f"No fue posible cargar la información: {error}"
    )

    st.info(
        "Verifica las rutas de los archivos y la conexión con GitHub."
    )

    st.stop()


consumo_planta = consumo[
    consumo["Centro"] == centro
].copy()

precios_planta = precios[
    precios["Centro"] == centro
].copy()


# ============================================================
# 15. BUSCADOR DE MATERIA PRIMA
# ============================================================

if tipo == "consumo":
    fuente_catalogo = consumo_planta
else:
    fuente_catalogo = precios_planta

if fuente_catalogo.empty:

    st.warning(
        f"No existen registros de {tipo} para {planta}."
    )

    st.stop()

catalogo = (
    fuente_catalogo[
        ["Material", "Descripcion"]
    ]
    .copy()
    .fillna("")
)

catalogo["Material"] = (
    catalogo["Material"].apply(normalizar_codigo)
)

catalogo["Descripcion"] = (
    catalogo["Descripcion"].astype(str).str.strip()
)

catalogo = (
    catalogo
    .sort_values("Descripcion")
    .drop_duplicates("Material", keep="first")
)

catalogo["Descripcion"] = (
    catalogo["Descripcion"].replace("", "Sin descripción")
)

catalogo["Opcion"] = (
    catalogo["Material"]
    + " — "
    + catalogo["Descripcion"]
)


# ============================================================
# 16. PANEL CELESTE DE ANÁLISIS
# ============================================================

with st.container(key="panel_analisis"):

    st.markdown("### Buscar materia prima")

    busqueda = st.text_input(
        "Buscar por código SAP o nombre",
        placeholder="Escribe el código SAP o el nombre de la materia prima",
        key=f"busqueda_{tipo}_{centro}"
    )

    catalogo_filtrado = catalogo.copy()

    if busqueda.strip():

        termino = normalizar_texto(busqueda)

        mascara = (
            catalogo_filtrado["Material"]
            .apply(normalizar_texto)
            .str.contains(termino, na=False)
            |
            catalogo_filtrado["Descripcion"]
            .apply(normalizar_texto)
            .str.contains(termino, na=False)
        )

        catalogo_filtrado = catalogo_filtrado[mascara]

    if catalogo_filtrado.empty:

        st.warning("No se encontraron materias primas.")
        st.stop()

    opciones = catalogo_filtrado["Opcion"].tolist()

    if (
        st.session_state.material_promedios
        not in opciones
    ):
        st.session_state.material_promedios = opciones[0]

    seleccion = st.selectbox(
        "Materia prima",
        opciones,
        index=opciones.index(
            st.session_state.material_promedios
        ),
        key=f"selector_material_{tipo}_{centro}"
    )

    st.session_state.material_promedios = seleccion

    codigo = seleccion.split(" — ", 1)[0]
    descripcion = seleccion.split(" — ", 1)[1]

    st.divider()

    st.markdown(
        f"### {codigo} | {descripcion}"
    )


    # ========================================================
    # 17. ANÁLISIS DE CONSUMO
    # ========================================================

    if tipo == "consumo":

        datos = consumo_planta[
            consumo_planta["Material"] == codigo
        ].copy()

        if datos.empty:

            st.info(
                "No existen movimientos de consumo para esta materia prima."
            )

        else:

            unidades = sorted(
                datos["Unidad"].dropna().unique().tolist()
            )

            if len(unidades) > 1:

                unidad = st.selectbox(
                    "Unidad de medida",
                    unidades,
                    key=f"unidad_{centro}_{codigo}"
                )

                datos = datos[
                    datos["Unidad"] == unidad
                ].copy()

            else:

                unidad = (
                    unidades[0]
                    if unidades
                    else "Sin unidad"
                )

            anios_disponibles = sorted(
                datos["Fecha"].dt.year.dropna().unique().tolist()
            )

            if not anios_disponibles:

                st.info("No existen fechas válidas para este material.")
                st.stop()

            anio_actual = date.today().year

            indice_anio = (
                anios_disponibles.index(anio_actual)
                if anio_actual in anios_disponibles
                else len(anios_disponibles) - 1
            )

            anio = st.selectbox(
                "Seleccionar año",
                anios_disponibles,
                index=indice_anio,
                key=f"anio_consumo_{centro}_{codigo}"
            )

            datos_anio = datos[
                datos["Fecha"].dt.year == anio
            ].copy()

            # Consumo mensual SAP.
            # Los meses sin movimientos se completan con cero.

            consumo_mensual = (
                datos_anio
                .groupby(datos_anio["Fecha"].dt.month)["Cantidad SAP"]
                .sum()
                .reindex(range(1, 13), fill_value=0)
            )

            # Mostrar consumo positivo.

            consumo_mensual = -consumo_mensual

            st.markdown("### Consumo mensual real")

            # Tabla con los meses como columnas.
            # Solo se presenta la materia prima seleccionada.

            tabla_anual = pd.DataFrame(
                [
                    [
                        (
                            f"{formato_numero(consumo_mensual.loc[m])} "
                            f"{unidad}"
                        )
                        for m in range(1, 13)
                    ]
                ],
                columns=MESES_LISTA,
                index=[f"{codigo} — {descripcion}"]
            )

            tabla_anual.index.name = "Materia prima"

            st.dataframe(
                tabla_anual,
                use_container_width=True
            )

            # ------------------------------------------------
            # PROMEDIO POR PERÍODO
            # ------------------------------------------------

            st.divider()

            st.markdown("### Promedio de consumo por período")

            col1, col2 = st.columns(2)

            with col1:

                mes_inicio = st.selectbox(
                    "Mes inicial",
                    MESES_LISTA,
                    index=0,
                    key=f"mes_inicio_consumo_{centro}_{codigo}"
                )

            with col2:

                mes_fin = st.selectbox(
                    "Mes final",
                    MESES_LISTA,
                    index=11,
                    key=f"mes_fin_consumo_{centro}_{codigo}"
                )

            numero_inicio = MESES_LISTA.index(mes_inicio) + 1
            numero_fin = MESES_LISTA.index(mes_fin) + 1

            if numero_inicio > numero_fin:

                st.error(
                    "El mes inicial no puede ser posterior al mes final."
                )

            else:

                meses_periodo = list(
                    range(numero_inicio, numero_fin + 1)
                )

                valores_periodo = consumo_mensual.loc[
                    meses_periodo
                ]

                total = valores_periodo.sum()

                promedio = total / len(meses_periodo)

                tabla_periodo = pd.DataFrame({
                    "Mes": [
                        MESES[m] for m in meses_periodo
                    ],
                    "Consumo real": [
                        valores_periodo.loc[m]
                        for m in meses_periodo
                    ]
                })

                tabla_periodo["Consumo real"] = (
                    tabla_periodo["Consumo real"].apply(
                        lambda x: f"{formato_numero(x)} {unidad}"
                    )
                )

                col_tabla, col_promedio = st.columns([2, 1])

                with col_tabla:

                    st.markdown("#### Detalle del período")

                    st.dataframe(
                        tabla_periodo,
                        use_container_width=True,
                        hide_index=True
                    )

                with col_promedio:

                    st.markdown("#### Resultado")

                    st.metric(
                        "Consumo total",
                        f"{formato_numero(total)} {unidad}"
                    )

                    st.metric(
                        "Promedio mensual",
                        f"{formato_numero(promedio)} {unidad}"
                    )

                    st.metric(
                        "Meses considerados",
                        len(meses_periodo)
                    )

                st.caption(
                    "El promedio considera todos los meses seleccionados, "
                    "incluyendo los meses sin movimientos SAP, cuyo "
                    "consumo se contabiliza como cero."
                )


    # ========================================================
    # 18. ANÁLISIS DE PRECIOS
    # ========================================================

    else:

        datos = precios_planta[
            precios_planta["Material"] == codigo
        ].copy()

        if datos.empty:

            st.info(
                "No existen compras válidas para esta materia prima."
            )

        else:

            monedas = sorted(
                datos["Moneda"].dropna().unique().tolist()
            )

            moneda = st.selectbox(
                "Moneda de análisis",
                monedas,
                key=f"moneda_{centro}_{codigo}"
            )

            datos = datos[
                datos["Moneda"] == moneda
            ].copy()

            anios_disponibles = sorted(
                datos["Fecha"].dt.year.dropna().unique().tolist()
            )

            if not anios_disponibles:

                st.info("No existen fechas válidas para los precios.")
                st.stop()

            anio_actual = date.today().year

            indice_anio = (
                anios_disponibles.index(anio_actual)
                if anio_actual in anios_disponibles
                else len(anios_disponibles) - 1
            )

            anio = st.selectbox(
                "Seleccionar año",
                anios_disponibles,
                index=indice_anio,
                key=f"anio_precios_{centro}_{codigo}_{moneda}"
            )

            datos_anio = datos[
                datos["Fecha"].dt.year == anio
            ].copy()

            # Precio promedio por mes.

            precios_mensuales = (
                datos_anio
                .assign(
                    NumeroMes=datos_anio["Fecha"].dt.month
                )
                .groupby("NumeroMes")["Precio unitario"]
                .mean()
                .reindex(range(1, 13))
            )

            st.markdown("### Precios mensuales")

            tabla_precios = pd.DataFrame(
                [
                    [
                        (
                            f"{formato_numero(precios_mensuales.loc[m])} "
                            f"{moneda}"
                            if pd.notna(precios_mensuales.loc[m])
                            else "Sin compras"
                        )
                        for m in range(1, 13)
                    ]
                ],
                columns=MESES_LISTA,
                index=[f"{codigo} — {descripcion}"]
            )

            tabla_precios.index.name = "Materia prima"

            st.dataframe(
                tabla_precios,
                use_container_width=True
            )

            # ------------------------------------------------
            # PROMEDIO DE PRECIOS POR PERÍODO
            # ------------------------------------------------

            st.divider()

            st.markdown("### Promedio de precios por período")

            col1, col2 = st.columns(2)

            with col1:

                mes_inicio = st.selectbox(
                    "Mes inicial",
                    MESES_LISTA,
                    index=0,
                    key=f"mes_inicio_precio_{centro}_{codigo}_{moneda}"
                )

            with col2:

                mes_fin = st.selectbox(
                    "Mes final",
                    MESES_LISTA,
                    index=11,
                    key=f"mes_fin_precio_{centro}_{codigo}_{moneda}"
                )

            numero_inicio = MESES_LISTA.index(mes_inicio) + 1
            numero_fin = MESES_LISTA.index(mes_fin) + 1

            if numero_inicio > numero_fin:

                st.error(
                    "El mes inicial no puede ser posterior al mes final."
                )

            else:

                datos_periodo = datos_anio[
                    datos_anio["Fecha"].dt.month.between(
                        numero_inicio,
                        numero_fin
                    )
                ].copy()

                precios_validos = datos_periodo[
                    "Precio unitario"
                ].dropna()

                tabla_periodo = pd.DataFrame({
                    "Mes": [
                        MESES[m]
                        for m in range(numero_inicio, numero_fin + 1)
                    ],
                    "Precio promedio": [
                        (
                            f"{formato_numero(precios_mensuales.loc[m])} "
                            f"{moneda}"
                            if pd.notna(precios_mensuales.loc[m])
                            else "Sin compras"
                        )
                        for m in range(numero_inicio, numero_fin + 1)
                    ]
                })

                col_tabla, col_promedio = st.columns([2, 1])

                with col_tabla:

                    st.markdown("#### Detalle del período")

                    st.dataframe(
                        tabla_periodo,
                        use_container_width=True,
                        hide_index=True
                    )

                with col_promedio:

                    st.markdown("#### Resultado")

                    if precios_validos.empty:

                        st.warning(
                            "No existen compras en el período seleccionado."
                        )

                    else:

                        promedio = precios_validos.mean()
                        minimo = precios_validos.min()
                        maximo = precios_validos.max()

                        st.metric(
                            "Precio promedio",
                            f"{formato_numero(promedio)} {moneda}"
                        )

                        st.metric(
                            "Precio mínimo",
                            f"{formato_numero(minimo)} {moneda}"
                        )

                        st.metric(
                            "Precio máximo",
                            f"{formato_numero(maximo)} {moneda}"
                        )

                        st.caption(
                            f"Promedio simple de {len(precios_validos)} "
                            "registros de compra."
                        )

            # ------------------------------------------------
            # GRÁFICO DE PRECIOS
            # ------------------------------------------------

            datos_grafico = (
                datos_anio
                .assign(
                    Mes=datos_anio["Fecha"]
                    .dt.to_period("M")
                    .dt.to_timestamp()
                )
                .groupby("Mes", as_index=False)
                .agg(
                    Precio_promedio=("Precio unitario", "mean")
                )
                .sort_values("Mes")
            )

            if not datos_grafico.empty:

                fig = px.line(
                    datos_grafico,
                    x="Mes",
                    y="Precio_promedio",
                    markers=True,
                    title=f"Evolución mensual del precio promedio ({moneda})",
                    labels={
                        "Mes": "Mes",
                        "Precio_promedio": f"Precio ({moneda})"
                    }
                )

                fig.update_traces(
                    line=dict(color="#245A91", width=3),
                    marker=dict(size=9)
                )

                fig.update_layout(
                    height=380,
                    paper_bgcolor="white",
                    plot_bgcolor="white",
                    xaxis=dict(
                        tickformat="%b",
                        showgrid=False
                    ),
                    yaxis=dict(
                        gridcolor="#E2E8F0"
                    )
                )

                st.plotly_chart(
                    fig,
                    use_container_width=True
                )

            # ------------------------------------------------
            # DETALLE DE COMPRAS
            # ------------------------------------------------

            with st.expander("Ver detalle de compras"):

                columnas_detalle = [
                    "Fecha",
                    "OC",
                    "Proveedor",
                    "Cantidad",
                    "Precio_CLP",
                    "USD_CLP",
                    "Precio unitario",
                    "Moneda"
                ]

                detalle = datos[
                    [
                        c for c in columnas_detalle
                        if c in datos.columns
                    ]
                ].copy()

                detalle = detalle.rename(columns={
                    "Fecha": "Fecha de contabilización",
                    "OC": "Orden de compra",
                    "Proveedor": "Código proveedor",
                    "Cantidad": "Cantidad comprada",
                    "Precio_CLP": "Precio unitario CLP",
                    "USD_CLP": "Tipo de cambio",
                    "Precio unitario": "Precio unitario de análisis"
                })

                detalle = detalle.sort_values(
                    "Fecha de contabilización",
                    ascending=False
                )

                st.dataframe(
                    detalle,
                    use_container_width=True,
                    hide_index=True
                )

            if moneda == "USD":

                st.info(
                    "Los precios USD se estiman convirtiendo el importe "
                    "contable en CLP mediante el dólar observado de la "
                    "fecha de contabilización. No representan "
                    "necesariamente el precio original pactado en USD."
                )


# ============================================================
# 19. PIE DE PÁGINA
# ============================================================

st.divider()

st.caption(
    "ENAEX CHILE | PROMEDIOS DE CONSUMO Y PRECIOS"
)
