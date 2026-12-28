import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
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

COLORES_PLANTA = {
    "Río Loa": "#239B56",
    "Prillex": "#E3B323",
    "Punta Teatinos": "#2471A3"
}

MESES = {
    1: "Enero", 2: "Febrero", 3: "Marzo",
    4: "Abril", 5: "Mayo", 6: "Junio",
    7: "Julio", 8: "Agosto", 9: "Septiembre",
    10: "Octubre", 11: "Noviembre", 12: "Diciembre"
}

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
# 2. DISEÑO
# ============================================================

st.markdown("""
<style>

.stApp {
    background-color: #F4F7FB;
}

.main .block-container {
    padding-top: 2rem;
    padding-bottom: 3rem;
    max-width: 1600px;
}

h1, h2, h3 {
    color: #173C5B;
}

.descripcion {
    color: #64748B;
    font-size: 15px;
}

div[data-testid="stMetric"] {
    background: white;
    padding: 18px;
    border-radius: 10px;
    border: 1px solid #DCE5EF;
}

div[data-testid="stDataFrame"] {
    background-color: white;
    border-radius: 10px;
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
# 5. OBTENER DÓLAR OBSERVADO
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
                errors="coerce"
            )

            valor = pd.to_numeric(
                item.get("valor"),
                errors="coerce"
            )

            if pd.notna(fecha) and pd.notna(valor):

                registros.append({
                    "Fecha_TC": fecha.normalize(),
                    "USD_CLP": float(valor)
                })

    if not registros:
        raise ValueError(
            "No fue posible obtener el dólar observado."
        )

    return (
        pd.DataFrame(registros)
        .drop_duplicates("Fecha_TC")
        .sort_values("Fecha_TC")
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

    faltantes = [
        nombre
        for nombre in ["Material", "Centro", "Movimiento", "Cantidad", "Fecha"]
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

    resultado["Mes"] = (
        resultado["Fecha"].dt.to_period("M").dt.to_timestamp()
    )

    resultado["Año"] = resultado["Fecha"].dt.year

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
        dayfirst=True
    )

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

    tc = tc.sort_values("Fecha_TC")

    agrupado = pd.merge_asof(
        agrupado.sort_values("Fecha"),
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

    return agrupado


# ============================================================
# 8. ENCABEZADO
# ============================================================

st.title("Promedios de consumo y precios")

st.markdown(
    '<div class="descripcion">'
    'Consulta los promedios históricos de consumo y precios '
    'de compra por materia prima y período seleccionado.'
    '</div>',
    unsafe_allow_html=True
)

if st.button("🔄 Actualizar datos"):
    st.cache_data.clear()
    st.rerun()


# ============================================================
# 9. CARGAR INFORMACIÓN
# ============================================================

try:

    with st.spinner("Cargando archivos desde GitHub..."):

        consumo_raw = cargar_excel_github(RUTA_CONSUMO)
        precios_raw = cargar_excel_github(RUTA_PRECIOS)

        consumo = preparar_consumo(consumo_raw)

        fechas_precios = pd.to_datetime(
            precios_raw["Fecha contabiliz."],
            errors="coerce",
            dayfirst=True
        )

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
# 10. SELECCIÓN DE PLANTA
# ============================================================

st.divider()

st.subheader("Seleccionar planta")

planta = st.selectbox(
    "Planta",
    list(CENTROS.keys())
)

centro = CENTROS[planta]
color_planta = COLORES_PLANTA[planta]

st.markdown(
    f"""
    <div style="
        background-color:{color_planta};
        padding:10px 16px;
        border-radius:8px;
        color:white;
        font-weight:600;
        margin-bottom:15px;
    ">
        Planta seleccionada: {planta}
    </div>
    """,
    unsafe_allow_html=True
)

consumo_planta = consumo[
    consumo["Centro"] == centro
].copy()

precios_planta = precios[
    precios["Centro"] == centro
].copy()

if consumo_planta.empty and precios_planta.empty:

    st.warning(
        f"No existen registros para {planta}."
    )

    st.stop()


# ============================================================
# 11. CATÁLOGO DE MATERIAS PRIMAS
# ============================================================

catalogos = []

for df in [consumo_planta, precios_planta]:

    if not df.empty:

        catalogo_temp = df[
            ["Material", "Descripcion"]
        ].copy()

        catalogos.append(catalogo_temp)

if not catalogos:

    st.warning("No existen registros para esta planta.")
    st.stop()

catalogo = pd.concat(
    catalogos,
    ignore_index=True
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
# 12. BUSCADOR DE MATERIA PRIMA
# ============================================================

st.divider()

st.subheader("Seleccionar materia prima")

busqueda = st.text_input(
    "Buscar por código SAP o descripción",
    placeholder="Ejemplo: 50002390 o nitrato de amonio"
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

    st.warning(
        "No se encontraron materias primas con esa búsqueda."
    )

    st.stop()

seleccion = st.selectbox(
    "Materia prima",
    catalogo_filtrado["Opcion"].tolist()
)

codigo = seleccion.split(" -- ", 1)[0]
descripcion = seleccion.split(" -- ", 1)[1]


# ============================================================
# 13. FILTRAR MATERIAL
# ============================================================

consumo_material = consumo_planta[
    consumo_planta["Material"] == codigo
].copy()

precios_material = precios_planta[
    precios_planta["Material"] == codigo
].copy()

st.divider()

st.subheader(f"{codigo} | {descripcion}")

st.caption(f"Planta: {planta}")


# ============================================================
# 14. ANÁLISIS DE CONSUMO MENSUAL
# ============================================================

st.markdown("## 📊 Consumo mensual real")

if not consumo_material.empty:

    unidades = sorted(
        consumo_material["Unidad"].dropna().unique().tolist()
    )

    if len(unidades) > 1:

        st.warning(
            "Esta materia prima presenta más de una unidad de medida. "
            "Selecciona una para evitar mezclar cantidades incompatibles."
        )

        unidad = st.selectbox(
            "Unidad de medida del consumo",
            unidades,
            key="unidad_consumo_promedios"
        )

    else:

        unidad = unidades[0] if unidades else "Sin unidad"

    consumo_material = consumo_material[
        consumo_material["Unidad"] == unidad
    ].copy()

    # El consumo se obtiene invirtiendo el signo neto SAP.
    # Así, los movimientos 261 y 262 se compensan correctamente.

    consumo_material["Consumo"] = (
        -consumo_material["Cantidad SAP"]
    )

    anios_disponibles = sorted(
        consumo_material["Año"].dropna().astype(int).unique().tolist()
    )

    if not anios_disponibles:

        st.info("No existen años disponibles para esta materia prima.")

    else:

        anio_seleccionado = st.selectbox(
            "Seleccionar año",
            anios_disponibles,
            index=len(anios_disponibles) - 1,
            key="anio_consumo_real"
        )

        consumo_anio = consumo_material[
            consumo_material["Año"] == anio_seleccionado
        ].copy()

        # Agrupar consumo real por mes.

        consumo_mensual = (
            consumo_anio
            .groupby(consumo_anio["Fecha"].dt.month)
            ["Consumo"]
            .sum()
        )

        # Crear los doce meses del año.
        # Los meses sin movimientos se muestran como cero.

        tabla_anual = pd.DataFrame({
            "Mes número": range(1, 13)
        })

        tabla_anual["Mes"] = (
            tabla_anual["Mes número"].map(MESES)
        )

        tabla_anual["Consumo real"] = (
            tabla_anual["Mes número"]
            .map(consumo_mensual)
            .fillna(0)
            .values
        )

        tabla_anual["Consumo real"] = (
            tabla_anual["Consumo real"].round(2)
        )

        total_anual = tabla_anual["Consumo real"].sum()

        promedio_anual = tabla_anual["Consumo real"].mean()

        c1, c2, c3 = st.columns(3)

        c1.metric(
            "Consumo total del año",
            f"{formato_numero(total_anual)} {unidad}"
        )

        c2.metric(
            "Promedio mensual del año",
            f"{formato_numero(promedio_anual)} {unidad}"
        )

        c3.metric(
            "Año seleccionado",
            str(anio_seleccionado)
        )

        st.dataframe(
            tabla_anual[["Mes", "Consumo real"]].style.format({
                "Consumo real": lambda x: formato_numero(x)
            }),
            use_container_width=True,
            hide_index=True
        )

        st.caption(
            "La tabla muestra el consumo real registrado en SAP. "
            "Los meses sin movimientos se consideran con valor cero."
        )

        # ----------------------------------------------------
        # ANÁLISIS POR PERÍODO
        # ----------------------------------------------------

        st.divider()

        st.markdown("### Análisis de un período")

        col1, col2 = st.columns(2)

        meses_opciones = list(MESES.values())

        with col1:

            mes_inicio = st.selectbox(
                "Mes inicial",
                meses_opciones,
                index=0,
                key="mes_inicio_consumo"
            )

        with col2:

            mes_fin = st.selectbox(
                "Mes final",
                meses_opciones,
                index=11,
                key="mes_fin_consumo"
            )

        numero_inicio = meses_opciones.index(mes_inicio) + 1
        numero_fin = meses_opciones.index(mes_fin) + 1

        if numero_inicio > numero_fin:

            st.error(
                "El mes inicial no puede ser posterior al mes final."
            )

        else:

            tabla_periodo = tabla_anual[
                (tabla_anual["Mes número"] >= numero_inicio)
                & (tabla_anual["Mes número"] <= numero_fin)
            ].copy()

            promedio_periodo = (
                tabla_periodo["Consumo real"].mean()
            )

            total_periodo = (
                tabla_periodo["Consumo real"].sum()
            )

            cantidad_meses = len(tabla_periodo)

            st.dataframe(
                tabla_periodo[["Mes", "Consumo real"]].style.format({
                    "Consumo real": lambda x: formato_numero(x)
                }),
                use_container_width=True,
                hide_index=True
            )

            c1, c2, c3 = st.columns(3)

            c1.metric(
                "Consumo total del período",
                f"{formato_numero(total_periodo)} {unidad}"
            )

            c2.metric(
                "Promedio mensual del período",
                f"{formato_numero(promedio_periodo)} {unidad}"
            )

            c3.metric(
                "Meses considerados",
                str(cantidad_meses)
            )

            st.caption(
                f"Promedio calculado entre {mes_inicio} y {mes_fin} "
                f"de {anio_seleccionado}. Se consideran todos los meses "
                "del período, incluso aquellos sin movimientos SAP."
            )

else:

    st.info(
        "No existen movimientos de consumo para esta materia prima."
    )


# ============================================================
# 15. ANÁLISIS DE PRECIOS
# ============================================================

st.divider()

st.markdown("## 💰 Promedio de precios")

if not precios_material.empty:

    monedas = sorted(
        precios_material["Moneda"].dropna().unique().tolist()
    )

    if len(monedas) > 1:

        st.warning(
            "Se encontraron registros con más de una moneda. "
            "Se mostrarán los resultados por separado."
        )

    for moneda in monedas:

        datos_moneda = precios_material[
            precios_material["Moneda"] == moneda
        ].copy()

        promedio_precio = datos_moneda[
            "Precio unitario"
        ].mean()

        precio_minimo = datos_moneda[
            "Precio unitario"
        ].min()

        precio_maximo = datos_moneda[
            "Precio unitario"
        ].max()

        unidad_precio = (
            "USD/unidad"
            if moneda == "USD"
            else "CLP/unidad"
        )

        st.markdown(f"### Promedio en {moneda}")

        c1, c2, c3 = st.columns(3)

        c1.metric(
            "Precio unitario promedio",
            f"{formato_numero(promedio_precio)} {moneda}"
        )

        c2.metric(
            "Precio mínimo",
            f"{formato_numero(precio_minimo)} {moneda}"
        )

        c3.metric(
            "Precio máximo",
            f"{formato_numero(precio_maximo)} {moneda}"
        )

        st.caption(
            f"Promedio simple de {len(datos_moneda):,} registros "
            "de compra válidos. Cada compra tiene el mismo peso."
        )

        datos_moneda["Mes"] = (
            datos_moneda["Fecha"]
            .dt.to_period("M")
            .dt.to_timestamp()
        )

        promedio_mensual = (
            datos_moneda
            .groupby("Mes", as_index=False)
            .agg(
                Precio_promedio=("Precio unitario", "mean"),
                Compras=("Precio unitario", "count")
            )
            .sort_values("Mes")
        )

        fig_precios = px.line(
            promedio_mensual,
            x="Mes",
            y="Precio_promedio",
            markers=True,
            labels={
                "Mes": "Mes",
                "Precio_promedio": unidad_precio
            },
            title=f"Evolución mensual del precio promedio ({moneda})"
        )

        fig_precios.update_traces(
            line=dict(color=color_planta, width=3),
            marker=dict(size=9)
        )

        fig_precios.update_layout(
            height=400,
            paper_bgcolor="white",
            plot_bgcolor="white",
            xaxis_title="Mes",
            yaxis_title=unidad_precio,
            xaxis=dict(
                tickformat="%b %Y",
                showgrid=False
            ),
            yaxis=dict(
                gridcolor="#E2E8F0"
            )
        )

        st.plotly_chart(
            fig_precios,
            use_container_width=True
        )

        with st.expander(f"Ver detalle de compras en {moneda}"):

            columnas = [
                "Fecha",
                "OC",
                "Proveedor",
                "Cantidad",
                "Precio_CLP",
                "USD_CLP",
                "Precio unitario",
                "Moneda"
            ]

            detalle = datos_moneda[
                [c for c in columnas if c in datos_moneda.columns]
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

            st.dataframe(
                detalle.sort_values(
                    "Fecha de contabilización",
                    ascending=False
                ),
                use_container_width=True,
                hide_index=True
            )

    if "USD" in monedas:

        st.info(
            "Los precios USD son estimaciones convertidas desde el "
            "importe contable en CLP utilizando el dólar observado "
            "de la fecha de contabilización, siguiendo el criterio "
            "de la página Evolución de precios. No representan "
            "necesariamente el precio original pactado en USD."
        )

else:

    st.info(
        "No existen compras válidas de esta materia prima."
    )


# ============================================================
# 16. PIE DE PÁGINA
# ============================================================

st.divider()

st.caption(
    "ENAEX CHILE | ANÁLISIS DE PROMEDIOS DE MATERIAS PRIMAS"
)
