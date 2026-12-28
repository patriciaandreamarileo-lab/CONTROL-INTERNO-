
import streamlit as st
import pandas as pd
import numpy as np
import requests
import re
import unicodedata

from io import BytesIO
from datetime import date

from modules.github_storage import descargar_archivo_github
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

ORDEN_MESES = list(MESES.keys())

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
# 2. COLORES
# ============================================================

COLORES_PLANTAS = {
    "Río Loa": "#25834F",
    "Prillex": "#E0B52F",
    "Punta Teatinos": "#2875B9"
}


# ============================================================
# 3. DISEÑO
# ============================================================

st.markdown("""
<style>

/* FONDO GENERAL */

.stApp {
    background-color: #FFFFFF;
}

.main .block-container {
    padding-top: 1.2rem;
    padding-bottom: 3rem;
    max-width: 1600px;
}

/* TÍTULOS */

h1, h2, h3 {
    color: #173C5B;
}

/* DESCRIPCIONES */

.descripcion {
    color: #718096;
    font-size: 15px;
    margin-bottom: 25px;
}

/* MÉTRICAS */

div[data-testid="stMetric"] {
    background: #FFFFFF;
    padding: 18px;
    border-radius: 10px;
    border: 1px solid #DCE5EF;
}

/* BOTONES GENERALES */

div.stButton > button {
    width: 100%;
    min-height: 46px;
    background-color: #FFFFFF;
    color: #263746;
    border: 1px solid #D9E0E8;
    border-radius: 10px;
    font-weight: 600;
    transition: all 0.2s ease;
}

div.stButton > button:hover {
    background-color: #F5F7F9;
    border-color: #AAB8C5;
    color: #173B59;
}

/* TARJETAS PRINCIPALES: CONSUMO Y PRECIOS */

div.st-key-card_consumo button,
div.st-key-card_precios button {
    min-height: 160px;
    background: #FFFFFF;
    color: #173B59;
    border: 1px solid #D9E0E8;
    border-radius: 12px;
    font-size: 23px;
    font-weight: 700;
    box-shadow: none;
}

div.st-key-card_consumo button:hover,
div.st-key-card_precios button:hover {
    background: #F5F7F9;
    color: #173B59;
    border-color: #AAB8C5;
}

/* TARJETAS DE PLANTAS: SIN DEGRADADOS NI COLORES */

div.st-key-btn_rio_loa button,
div.st-key-btn_prillex button,
div.st-key-btn_punta_teatinos button {
    background: #FFFFFF;
    color: #173B59;
    border: 1px solid #D9E0E8;
    min-height: 75px;
    border-radius: 10px;
    font-weight: 700;
    box-shadow: none;
}

div.st-key-btn_rio_loa button:hover,
div.st-key-btn_prillex button:hover,
div.st-key-btn_punta_teatinos button:hover {
    background: #F5F7F9;
    color: #173B59;
    border-color: #AAB8C5;
}

/* TABLAS */

div[data-testid="stDataFrame"] {
    border: 1px solid #E1E7ED;
    border-radius: 8px;
}

/* SELECTORES */

div[data-baseweb="select"] {
    border-radius: 8px;
}

/* SEPARADORES */

hr {
    border-color: #E1E7ED;
}

</style>
""", unsafe_allow_html=True)


# ============================================================
# 4. FUNCIONES GENERALES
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
# 5. CARGA DE ARCHIVOS DESDE GITHUB
# ============================================================

@st.cache_data(ttl=600, show_spinner=False)
def cargar_excel_github(ruta):

    contenido = descargar_archivo_github(ruta)

    if contenido is None:
        raise FileNotFoundError(
            f"No se encontró el archivo {ruta} en GitHub."
        )

    if not isinstance(contenido, bytes) or not contenido:
        raise ValueError(
            f"El archivo {ruta} está vacío o no se pudo descargar."
        )

    return pd.read_excel(
        BytesIO(contenido),
        sheet_name="Data",
        engine="openpyxl"
    )


# ============================================================
# 6. OBTENER DÓLAR OBSERVADO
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
# 7. PROCESAR CONSUMO SAP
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

    faltantes = [
        nombre
        for nombre in [
            "Material", "Centro", "Movimiento", "Cantidad", "Fecha"
        ]
        if columnas[nombre] is None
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

    resultado["Año"] = resultado["Fecha"].dt.year
    resultado["Numero mes"] = resultado["Fecha"].dt.month

    return resultado


# ============================================================
# 8. PROCESAR PRECIOS SAP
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
        nombre
        for nombre, columna in columnas.items()
        if columna is None
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en el archivo de precios: "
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

    agrupado = agrupado.dropna(
        subset=["Fecha"]
    ).sort_values("Fecha")

    tc = tc.copy()

    tc["Fecha_TC"] = pd.to_datetime(
        tc["Fecha_TC"],
        errors="coerce"
    )

    tc = tc.dropna(
        subset=["Fecha_TC", "USD_CLP"]
    ).sort_values("Fecha_TC")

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

    agrupado["Unidad precio"] = (
        agrupado["Moneda"].map({
            "USD": "USD/unidad",
            "CLP": "CLP/unidad"
        })
    )

    agrupado["Planta"] = agrupado["Centro"].map(
        {v: k for k, v in CENTROS.items()}
    )

    agrupado["Año"] = agrupado["Fecha"].dt.year
    agrupado["Numero mes"] = agrupado["Fecha"].dt.month

    return agrupado


# ============================================================
# 9. FUNCIONES DE TABLAS Y PROMEDIOS
# ============================================================

def construir_tabla_consumo(
    datos, codigo, descripcion, unidad, anio
):

    datos_anio = datos[
        (datos["Material"] == codigo)
        & (datos["Unidad"] == unidad)
        & (datos["Año"] == anio)
    ].copy()

    mensual = (
        datos_anio
        .groupby("Numero mes")["Cantidad SAP"]
        .sum()
        .to_dict()
    )

    valores = {}

    for mes in ORDEN_MESES:

        cantidad = mensual.get(mes, 0)

        # Se presenta el consumo positivo.
        valores[MESES[mes]] = -cantidad

    tabla = pd.DataFrame([valores])

    tabla.insert(
        0,
        "Materia prima",
        f"{codigo} | {descripcion}"
    )

    return tabla


def construir_tabla_precios(datos, codigo, anio, moneda):

    datos_anio = datos[
        (datos["Material"] == codigo)
        & (datos["Año"] == anio)
        & (datos["Moneda"] == moneda)
    ].copy()

    mensual = (
        datos_anio
        .groupby("Numero mes")["Precio unitario"]
        .mean()
        .to_dict()
    )

    valores = {}

    for mes in ORDEN_MESES:

        precio = mensual.get(mes)

        if precio is None or pd.isna(precio):
            valores[MESES[mes]] = "Sin compras"
        else:
            valores[MESES[mes]] = formato_numero(precio)

    return pd.DataFrame([valores])


def calcular_periodo_consumo(
    datos, codigo, unidad, anio, mes_inicio, mes_fin
):

    meses_periodo = list(range(mes_inicio, mes_fin + 1))

    datos_periodo = datos[
        (datos["Material"] == codigo)
        & (datos["Unidad"] == unidad)
        & (datos["Año"] == anio)
        & (datos["Numero mes"].isin(meses_periodo))
    ].copy()

    mensual = (
        datos_periodo
        .groupby("Numero mes")["Cantidad SAP"]
        .sum()
        .to_dict()
    )

    consumos = [
        -mensual.get(mes, 0)
        for mes in meses_periodo
    ]

    total = sum(consumos)

    promedio = (
        total / len(meses_periodo)
        if meses_periodo
        else 0
    )

    return total, promedio, len(meses_periodo)


def calcular_periodo_precios(
    datos, codigo, anio, mes_inicio, mes_fin, moneda
):

    meses_periodo = list(range(mes_inicio, mes_fin + 1))

    datos_periodo = datos[
        (datos["Material"] == codigo)
        & (datos["Año"] == anio)
        & (datos["Numero mes"].isin(meses_periodo))
        & (datos["Moneda"] == moneda)
    ].copy()

    mensual = (
        datos_periodo
        .groupby("Numero mes")["Precio unitario"]
        .mean()
        .to_dict()
    )

    precios_mensuales = [
        mensual[mes]
        for mes in meses_periodo
        if mes in mensual and pd.notna(mensual[mes])
    ]

    promedio = (
        float(np.mean(precios_mensuales))
        if precios_mensuales
        else np.nan
    )

    minimo = (
        float(np.min(precios_mensuales))
        if precios_mensuales
        else np.nan
    )

    maximo = (
        float(np.max(precios_mensuales))
        if precios_mensuales
        else np.nan
    )

    return promedio, minimo, maximo, len(precios_mensuales)


# ============================================================
# 10. ENCABEZADO PRINCIPAL
# ============================================================

st.markdown(
    """
    <h1 style="color:#173C5B; margin-bottom:8px;">
        💹 Promedios de consumo y precios
    </h1>
    """,
    unsafe_allow_html=True
)

st.markdown(
    """
    <div class="descripcion">
        Consulta los promedios históricos de consumo y precios
        de compra por materia prima y período seleccionado.
    </div>
    """,
    unsafe_allow_html=True
)

if st.button("🔄 Actualizar datos"):

    st.cache_data.clear()
    st.rerun()


# ============================================================
# 11. CARGAR INFORMACIÓN
# ============================================================

try:

    with st.spinner("Cargando archivos desde GitHub..."):

        consumo_raw = cargar_excel_github(RUTA_CONSUMO)
        precios_raw = cargar_excel_github(RUTA_PRECIOS)

        consumo = preparar_consumo(consumo_raw)

        columna_fecha_precios = buscar_columna(
            precios_raw,
            ["Fecha contabiliz."]
        )

        if columna_fecha_precios is None:
            raise ValueError(
                "No se encontró la columna Fecha contabiliz. en precios."
            )

        fechas_precios = pd.to_datetime(
            precios_raw[columna_fecha_precios],
            errors="coerce",
            dayfirst=True,
            utc=True
        ).dt.tz_convert(None)

        fechas_validas = fechas_precios.dropna()

        if fechas_validas.empty:
            raise ValueError(
                "No existen fechas válidas en el archivo de precios."
            )

        anios_dolar = range(
            int(fechas_validas.min().year),
            int(max(date.today().year, fechas_validas.max().year)) + 1
        )

        dolar = obtener_dolar(list(anios_dolar))

        precios = preparar_precios(
            precios_raw,
            dolar
        )

except Exception as error:

    st.error(
        f"No fue posible cargar la información: {error}"
    )

    st.info(
        "Verifica que los archivos estén guardados en GitHub "
        "en data/Consumo_SAP/consumo_sap.xlsx y "
        "data/Precios/precios.xlsx."
    )

    st.stop()


# ============================================================
# 12. PANTALLA PRINCIPAL: CONSUMO Y PRECIOS
# ============================================================

if "vista_promedios" not in st.session_state:
    st.session_state["vista_promedios"] = None

if "planta_promedios" not in st.session_state:
    st.session_state["planta_promedios"] = "Río Loa"


if st.session_state["vista_promedios"] is None:

    st.markdown("## Selecciona el tipo de análisis")

    st.markdown(
        """
        <p style="color:#718096; font-size:15px;">
            Selecciona una de las siguientes opciones
            para comenzar el análisis.
        </p>
        """,
        unsafe_allow_html=True
    )

    st.write("")

    col1, col2 = st.columns(2, gap="large")

    with col1:

        if st.button(
            "📊  CONSUMO",
            key="card_consumo",
            use_container_width=True
        ):

            st.session_state["vista_promedios"] = "Consumo"
            st.rerun()

    with col2:

        if st.button(
            "💰  PRECIOS",
            key="card_precios",
            use_container_width=True
        ):

            st.session_state["vista_promedios"] = "Precios"
            st.rerun()

    st.stop()


# ============================================================
# 13. ENCABEZADO DE ANÁLISIS
# ============================================================

vista = st.session_state["vista_promedios"]

col_titulo, col_volver = st.columns([5, 1])

with col_titulo:

    if vista == "Consumo":
        st.markdown("## 📊 Análisis de consumo")
    else:
        st.markdown("## 💰 Análisis de precios")

with col_volver:

    if st.button("← Volver", key="volver_inicio"):
        st.session_state["vista_promedios"] = None
        st.rerun()


# ============================================================
# 14. SELECCIÓN DE PLANTA
# ============================================================

st.markdown("### Seleccionar planta")

col1, col2, col3 = st.columns(3, gap="medium")

with col1:

    if st.button(
        "🏭  RÍO LOA",
        key="btn_rio_loa",
        use_container_width=True
    ):

        st.session_state["planta_promedios"] = "Río Loa"
        st.rerun()

with col2:

    if st.button(
        "🏭  PRILLEX",
        key="btn_prillex",
        use_container_width=True
    ):

        st.session_state["planta_promedios"] = "Prillex"
        st.rerun()

with col3:

    if st.button(
        "🏭  PUNTA TEATINOS",
        key="btn_punta_teatinos",
        use_container_width=True
    ):

        st.session_state["planta_promedios"] = "Punta Teatinos"
        st.rerun()


planta = st.session_state["planta_promedios"]
centro = CENTROS[planta]


# ============================================================
# 15. ENCABEZADO VISUAL DE PLANTA CON DEGRADADO
# ============================================================

COLORES_DEGRADADO = {
    "Río Loa": ("#25834F", "#173B59"),
    "Prillex": ("#E0B52F", "#173B59"),
    "Punta Teatinos": ("#2875B9", "#173B59")
}

color_inicio, color_fin = COLORES_DEGRADADO[planta]

html_planta = f"""
<div style="background:linear-gradient(110deg, {color_inicio}, {color_fin}); padding:25px 30px; border-radius:13px; margin-top:20px; margin-bottom:25px; min-height:135px; box-sizing:border-box;">

<div style="color:#FFFFFF; font-size:12px; font-weight:750; letter-spacing:1.5px; margin-bottom:15px;">
ANÁLISIS DE {vista.upper()}
</div>

<h2 style="color:#FFFFFF; font-size:28px; font-weight:750; margin:0 0 12px 0;">
{planta.upper()}
</h2>

<p style="color:#FFFFFF; font-size:14px; margin:0;">
Centro SAP: {centro}
</p>

</div>
"""

st.html(html_planta)
# ============================================================
# 16. FILTRAR INFORMACIÓN DE LA PLANTA
# ============================================================

consumo_planta = consumo[
    consumo["Centro"] == centro
].copy()

precios_planta = precios[
    precios["Centro"] == centro
].copy()


# ============================================================
# 17. CATÁLOGO DE MATERIAS PRIMAS
# ============================================================

catalogos = []

for df in [consumo_planta, precios_planta]:

    if not df.empty:

        catalogo_aux = df[
            ["Material", "Descripcion"]
        ].copy()

        catalogos.append(catalogo_aux)

if not catalogos:

    st.warning(
        f"No existen registros para {planta}."
    )

    st.stop()

catalogo = pd.concat(
    catalogos,
    ignore_index=True
)

catalogo["Material"] = (
    catalogo["Material"].apply(normalizar_codigo)
)

catalogo["Descripcion"] = (
    catalogo["Descripcion"].fillna("").astype(str).str.strip()
)

catalogo = (
    catalogo.sort_values("Descripcion")
    .drop_duplicates("Material", keep="first")
)

catalogo["Descripcion"] = (
    catalogo["Descripcion"].replace("", "Sin descripción")
)

catalogo["Opcion"] = (
    catalogo["Material"]
    + " -- "
    + catalogo["Descripcion"]
)


# ============================================================
# 18. BUSCADOR DE MATERIA PRIMA
# ============================================================

st.markdown("### Buscar materia prima")

busqueda = st.text_input(
    "Código SAP o descripción",
    placeholder="Ejemplo: 50002390 o nitrato de amonio",
    key=f"busqueda_{vista}_{centro}"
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

    catalogo_filtrado = catalogo_filtrado[
        mascara
    ]

if catalogo_filtrado.empty:

    st.warning(
        "No se encontraron materias primas con esa búsqueda."
    )

    st.stop()

seleccion = st.selectbox(
    "Seleccionar materia prima",
    catalogo_filtrado["Opcion"].tolist(),
    key=f"material_{vista}_{centro}"
)

codigo = seleccion.split(" -- ", 1)[0]
descripcion = seleccion.split(" -- ", 1)[1]

st.divider()

st.markdown(
    f"### {codigo} | {descripcion}"
)

st.caption(
    f"Planta: {planta} | Centro SAP: {centro}"
)



# ============================================================
# 19. FILTRO DE DATOS DE LA MATERIA PRIMA
# ============================================================

if vista == "Consumo":

    datos_material = consumo_planta[
        consumo_planta["Material"] == codigo
    ].copy()

    if datos_material.empty:
        st.info("No existen registros de consumo para esta materia prima.")
        st.stop()

    unidades = sorted(
        datos_material["Unidad"].dropna().unique().tolist()
    )

    if not unidades:
        unidades = ["Sin unidad"]

    if len(unidades) > 1:
        unidad = st.selectbox(
            "Unidad de medida",
            unidades,
            key=f"unidad_{centro}_{codigo}"
        )
    else:
        unidad = unidades[0]

    datos_material = datos_material[
        datos_material["Unidad"] == unidad
    ].copy()

else:

    datos_material = precios_planta[
        precios_planta["Material"] == codigo
    ].copy()

    if datos_material.empty:
        st.info("No existen compras para esta materia prima.")
        st.stop()

    monedas_disponibles = sorted(
        datos_material["Moneda"].dropna().unique().tolist()
    )

    if not monedas_disponibles:
        st.warning("No fue posible identificar la moneda de los precios.")
        st.stop()

    moneda = st.selectbox(
        "Moneda de análisis",
        monedas_disponibles,
        key=f"moneda_{centro}_{codigo}"
    )


# ============================================================
# 20. SELECCIÓN DE AÑOS Y MESES
# ============================================================

st.divider()
st.markdown("## Período de análisis")

st.markdown("### Seleccionar año")

col_anio1, col_anio2 = st.columns(2)

with col_anio1:
    seleccionar_2026 = st.checkbox(
        "2026",
        value=True,
        key=f"anio_2026_{vista}_{centro}_{codigo}"
    )

with col_anio2:
    seleccionar_2027 = st.checkbox(
        "2027",
        value=False,
        key=f"anio_2027_{vista}_{centro}_{codigo}"
    )

anios_seleccionados = []

if seleccionar_2026:
    anios_seleccionados.append(2026)

if seleccionar_2027:
    anios_seleccionados.append(2027)

if not anios_seleccionados:
    st.warning("Debes seleccionar al menos un año.")
    st.stop()


st.markdown("### Seleccionar meses")

st.caption(
    "Marca uno o varios meses para consultar sus valores "
    "y comparar los mismos meses entre años."
)

meses_seleccionados = []

for fila in range(2):

    columnas_meses = st.columns(6)

    for posicion in range(6):

        numero_mes = fila * 6 + posicion + 1

        with columnas_meses[posicion]:

            seleccionado = st.checkbox(
                MESES[numero_mes],
                value=True,
                key=f"mes_{numero_mes}_{vista}_{centro}_{codigo}"
            )

            if seleccionado:
                meses_seleccionados.append(numero_mes)

meses_seleccionados.sort()

if not meses_seleccionados:
    st.warning("Debes seleccionar al menos un mes.")
    st.stop()


nombres_meses = [
    MESES[m] for m in meses_seleccionados
]


# ============================================================
# 21. CONSTRUIR TABLA DE CONSUMO Y COMPARACIÓN
# ============================================================

if vista == "Consumo":

    st.divider()
    st.markdown("## Consumo mensual")

    registros = []

    for anio in anios_seleccionados:

        fila = {
            "Año": str(anio)
        }

        datos_anio = datos_material[
            datos_material["Año"] == anio
        ].copy()

        mensual = (
            datos_anio[
                datos_anio["Numero mes"].isin(meses_seleccionados)
            ]
            .groupby("Numero mes")["Cantidad SAP"]
            .sum()
            .to_dict()
        )

        consumos = []

        for mes in meses_seleccionados:

            # El consumo se presenta positivo.
            valor = -mensual.get(mes, 0)
            consumos.append(valor)

            fila[MESES[mes]] = formato_numero(valor)

        registros.append(fila)

    tabla_consumo = pd.DataFrame(registros)

    # Comparación entre los dos años seleccionados.
    if len(anios_seleccionados) == 2:

        anio_base = anios_seleccionados[0]
        anio_comparar = anios_seleccionados[1]

        datos_base = datos_material[
            datos_material["Año"] == anio_base
        ]

        datos_comparar = datos_material[
            datos_material["Año"] == anio_comparar
        ]

        mensual_base = (
            datos_base.groupby("Numero mes")["Cantidad SAP"]
            .sum().to_dict()
        )

        mensual_comparar = (
            datos_comparar.groupby("Numero mes")["Cantidad SAP"]
            .sum().to_dict()
        )

        fila_diferencia = {"Año": "Diferencia"}
        fila_variacion = {"Año": "Variación %"}

        for mes in meses_seleccionados:

            valor_base = -mensual_base.get(mes, 0)
            valor_comparar = -mensual_comparar.get(mes, 0)

            diferencia = valor_comparar - valor_base

            fila_diferencia[MESES[mes]] = formato_numero(
                diferencia
            )

            if valor_base != 0:

                variacion = (
                    (valor_comparar - valor_base)
                    / abs(valor_base)
                ) * 100

                fila_variacion[MESES[mes]] = (
                    formato_numero(variacion) + "%"
                )

            elif valor_comparar == 0:

                fila_variacion[MESES[mes]] = "0,00%"

            else:

                fila_variacion[MESES[mes]] = "N/A"

        tabla_consumo = pd.concat(
            [
                tabla_consumo,
                pd.DataFrame([
                    fila_diferencia,
                    fila_variacion
                ])
            ],
            ignore_index=True
        )

    st.dataframe(
        tabla_consumo,
        use_container_width=True,
        hide_index=True
    )

    st.caption(
        "Los meses sin movimientos SAP se consideran como cero. "
        "La diferencia corresponde al segundo año seleccionado "
        "menos el primero."
    )

    # --------------------------------------------------------
    # RESUMEN DE CONSUMO POR AÑO
    # --------------------------------------------------------

    st.divider()
    st.markdown("## Promedio de consumo del período")

    columnas_metricas = st.columns(len(anios_seleccionados))

    for i, anio in enumerate(anios_seleccionados):

        datos_anio = datos_material[
            (datos_material["Año"] == anio)
            & (
                datos_material["Numero mes"].isin(
                    meses_seleccionados
                )
            )
        ]

        mensual = (
            datos_anio.groupby("Numero mes")["Cantidad SAP"]
            .sum().to_dict()
        )

        consumos = [
            -mensual.get(mes, 0)
            for mes in meses_seleccionados
        ]

        total = sum(consumos)
        promedio = total / len(meses_seleccionados)

        with columnas_metricas[i]:

            st.markdown(f"### {anio}")

            st.metric(
                "Consumo total",
                f"{formato_numero(total)} {unidad}"
            )

            st.metric(
                "Promedio mensual",
                f"{formato_numero(promedio)} {unidad}"
            )

    st.caption(
        "El promedio considera todos los meses seleccionados, "
        "incluyendo aquellos sin movimientos."
    )


# ============================================================
# 22. TABLA DE PRECIOS Y COMPARACIÓN
# ============================================================

else:

    st.divider()
    st.markdown("## Evolución mensual de precios")

    registros = []
    precios_por_anio = {}

    for anio in anios_seleccionados:

        fila = {
            "Año": str(anio)
        }

        datos_anio = datos_material[
            (datos_material["Año"] == anio)
            & (datos_material["Moneda"] == moneda)
            & (
                datos_material["Numero mes"].isin(
                    meses_seleccionados
                )
            )
        ].copy()

        mensual = (
            datos_anio.groupby("Numero mes")["Precio unitario"]
            .mean().to_dict()
        )

        precios_por_anio[anio] = mensual

        for mes in meses_seleccionados:

            precio = mensual.get(mes)

            if precio is None or pd.isna(precio):
                fila[MESES[mes]] = "Sin compras"
            else:
                fila[MESES[mes]] = formato_numero(precio)

        registros.append(fila)

    tabla_precios = pd.DataFrame(registros)

    # Comparación entre los dos años seleccionados.
    if len(anios_seleccionados) == 2:

        anio_base = anios_seleccionados[0]
        anio_comparar = anios_seleccionados[1]

        fila_diferencia = {"Año": "Diferencia"}
        fila_variacion = {"Año": "Variación %"}

        for mes in meses_seleccionados:

            precio_base = precios_por_anio[anio_base].get(mes)
            precio_comparar = precios_por_anio[anio_comparar].get(mes)

            if (
                precio_base is not None
                and precio_comparar is not None
                and pd.notna(precio_base)
                and pd.notna(precio_comparar)
            ):

                diferencia = precio_comparar - precio_base

                fila_diferencia[MESES[mes]] = formato_numero(
                    diferencia
                )

                if precio_base != 0:

                    variacion = (
                        diferencia / abs(precio_base)
                    ) * 100

                    fila_variacion[MESES[mes]] = (
                        formato_numero(variacion) + "%"
                    )

                else:

                    fila_variacion[MESES[mes]] = "N/A"

            else:

                fila_diferencia[MESES[mes]] = "Sin comparación"
                fila_variacion[MESES[mes]] = "Sin comparación"

        tabla_precios = pd.concat(
            [
                tabla_precios,
                pd.DataFrame([
                    fila_diferencia,
                    fila_variacion
                ])
            ],
            ignore_index=True
        )

    tabla_precios.insert(
        0,
        "Materia prima",
        f"{codigo} | {descripcion}"
    )

    st.dataframe(
        tabla_precios,
        use_container_width=True,
        hide_index=True
    )

    st.caption(
        "Los valores corresponden al promedio simple de los precios "
        "unitarios registrados en cada mes. Los meses sin compras "
        "se muestran como «Sin compras»."
    )

    # --------------------------------------------------------
    # RESUMEN DE PRECIOS POR AÑO
    # --------------------------------------------------------

    st.divider()
    st.markdown("## Promedio de precios del período")

    columnas_metricas = st.columns(len(anios_seleccionados))

    for i, anio in enumerate(anios_seleccionados):

        precios_mensuales = [
            precios_por_anio[anio][mes]
            for mes in meses_seleccionados
            if mes in precios_por_anio[anio]
            and pd.notna(precios_por_anio[anio][mes])
        ]

        promedio = (
            float(np.mean(precios_mensuales))
            if precios_mensuales
            else np.nan
        )

        minimo = (
            float(np.min(precios_mensuales))
            if precios_mensuales
            else np.nan
        )

        maximo = (
            float(np.max(precios_mensuales))
            if precios_mensuales
            else np.nan
        )

        with columnas_metricas[i]:

            st.markdown(f"### {anio}")

            st.metric(
                "Precio promedio mensual",
                f"{formato_numero(promedio)} {moneda}"
            )

            st.metric(
                "Precio mínimo mensual",
                f"{formato_numero(minimo)} {moneda}"
            )

            st.metric(
                "Precio máximo mensual",
                f"{formato_numero(maximo)} {moneda}"
            )

            st.caption(
                f"Meses con compras: {len(precios_mensuales)}"
            )

    # --------------------------------------------------------
    # DETALLE DE COMPRAS
    # --------------------------------------------------------

    st.divider()
    st.markdown("## Detalle de compras")

    detalle_compras = datos_material[
        (datos_material["Año"].isin(anios_seleccionados))
        & (
            datos_material["Numero mes"].isin(
                meses_seleccionados
            )
        )
        & (datos_material["Moneda"] == moneda)
    ].copy()

    if not detalle_compras.empty:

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

        columnas_detalle = [
            c for c in columnas_detalle
            if c in detalle_compras.columns
        ]

        detalle = detalle_compras[
            columnas_detalle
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

    else:

        st.info(
            "No existen compras registradas para los años y meses seleccionados."
        )

    if moneda == "USD":

        st.info(
            "Los precios USD son estimaciones convertidas desde el "
            "importe contable en CLP utilizando el dólar observado "
            "de la fecha de contabilización."
        )


# ============================================================
# 20. SELECTORES DE PERÍODO
# ============================================================

st.markdown("### Período de análisis")

col1, col2, col3 = st.columns(3)

with col1:

    anio = st.selectbox(
        "Año",
        anios_disponibles,
        index=len(anios_disponibles) - 1,
        key=f"anio_{vista}_{centro}_{codigo}"
    )

with col2:

    mes_inicio = st.selectbox(
        "Mes inicial",
        options=ORDEN_MESES,
        format_func=lambda x: MESES[x],
        index=0,
        key=f"mes_inicio_{vista}_{centro}_{codigo}"
    )

with col3:

    mes_fin = st.selectbox(
        "Mes final",
        options=ORDEN_MESES,
        format_func=lambda x: MESES[x],
        index=11,
        key=f"mes_fin_{vista}_{centro}_{codigo}"
    )


if mes_inicio > mes_fin:

    st.error(
        "El mes inicial no puede ser posterior al mes final."
    )

    st.stop()


# ============================================================
# 21. TABLA MENSUAL DE CONSUMO
# ============================================================

if vista == "Consumo":

    st.divider()

    st.markdown("## Consumo mensual")

    tabla_consumo = construir_tabla_consumo(
        consumo_planta,
        codigo,
        descripcion,
        unidad,
        int(anio)
    )

    st.dataframe(
        tabla_consumo.style.format({
            mes: lambda x: formato_numero(x)
            for mes in MESES.values()
        }),
        use_container_width=True,
        hide_index=True
    )

    st.caption(
        "Los meses sin movimientos SAP se consideran como cero."
    )

    # --------------------------------------------------------
    # PROMEDIO DEL PERÍODO
    # --------------------------------------------------------

    st.divider()

    st.markdown("## Promedio de consumo del período")

    total, promedio, cantidad_meses = calcular_periodo_consumo(
        consumo_planta,
        codigo,
        unidad,
        int(anio),
        mes_inicio,
        mes_fin
    )

    c1, c2, c3 = st.columns(3)

    c1.metric(
        "Consumo total del período",
        f"{formato_numero(total)} {unidad}"
    )

    c2.metric(
        "Promedio mensual",
        f"{formato_numero(promedio)} {unidad}"
    )

    c3.metric(
        "Meses considerados",
        str(cantidad_meses)
    )

    st.caption(
        f"Período: {MESES[mes_inicio]} a {MESES[mes_fin]} de {anio}. "
        "El promedio considera todos los meses del período, "
        "incluyendo aquellos sin movimientos."
    )


# ============================================================
# 22. TABLA MENSUAL DE PRECIOS
# ============================================================

else:

    st.divider()

    st.markdown("## Evolución mensual de precios")

    tabla_precios = construir_tabla_precios(
        precios_planta,
        codigo,
        int(anio),
        moneda
    )

    tabla_precios.insert(
        0,
        "Materia prima",
        f"{codigo} | {descripcion}"
    )

    st.dataframe(
        tabla_precios,
        use_container_width=True,
        hide_index=True
    )

    st.caption(
        "Se presenta el precio unitario promedio de las compras "
        "registradas en cada mes. Los meses sin compras se identifican "
        "como «Sin compras»."
    )

    # --------------------------------------------------------
    # PROMEDIO DEL PERÍODO
    # --------------------------------------------------------

    st.divider()

    st.markdown("## Promedio de precios del período")

    promedio, minimo, maximo, meses_con_compras = (
        calcular_periodo_precios(
            precios_planta,
            codigo,
            int(anio),
            mes_inicio,
            mes_fin,
            moneda
        )
    )

    c1, c2, c3 = st.columns(3)

    c1.metric(
        "Precio promedio mensual",
        f"{formato_numero(promedio)} {moneda}"
    )

    c2.metric(
        "Precio mínimo mensual",
        f"{formato_numero(minimo)} {moneda}"
    )

    c3.metric(
        "Precio máximo mensual",
        f"{formato_numero(maximo)} {moneda}"
    )

    st.caption(
        f"Período: {MESES[mes_inicio]} a {MESES[mes_fin]} de {anio}. "
        f"Se consideran {meses_con_compras} meses con compras registradas. "
        "Los meses sin compras no se consideran como precio cero."
    )

    # --------------------------------------------------------
    # DETALLE DE COMPRAS
    # --------------------------------------------------------

    st.divider()

    st.markdown("## Detalle de compras")

    detalle_compras = precios_planta[
        (precios_planta["Material"] == codigo)
        & (precios_planta["Año"] == int(anio))
        & (precios_planta["Numero mes"].between(
            mes_inicio,
            mes_fin
        ))
        & (precios_planta["Moneda"] == moneda)
    ].copy()

    if not detalle_compras.empty:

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

        columnas_detalle = [
            c for c in columnas_detalle
            if c in detalle_compras.columns
        ]

        detalle = detalle_compras[
            columnas_detalle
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

    else:

        st.info(
            "No existen compras registradas para el período seleccionado."
        )

    if moneda == "USD":

        st.info(
            "Los precios USD son estimaciones convertidas desde el "
            "importe contable en CLP utilizando el dólar observado "
            "de la fecha de contabilización. No representan "
            "necesariamente el precio original pactado en USD."
        )


# ============================================================
# 23. PIE DE PÁGINA
# ============================================================

st.divider()

st.caption(
    "ENAEX CHILE | ANÁLISIS DE PROMEDIOS DE MATERIAS PRIMAS"
)
