import base64
import io
import requests
import pandas as pd
import streamlit as st
import plotly.express as px
from datetime import date

# ============================================================
# CONFIGURACIÓN GENERAL
# ============================================================

st.set_page_config(
    page_title="Evolución de precios",
    page_icon="💲",
    layout="wide"
)

CENTROS = {
    "Río Loa": "E024",
    "Prillex": "E002",
    "Punta Teatinos": "E026",
}

# Materiales clasificados como USD según las listas entregadas.
# Revisar estos códigos contra las listas originales antes
# de considerar definitiva la clasificación.

MATERIALES_USD = {
    "E002": {
        "20012178", "20013593", "40002791", "40003233", "40003251",
        "50002887", "50004243", "50004257", "50004563", "50004673",
        "50006074",
    },

    "E024": {
        "40003253", "40003267", "40003276", "40003290", "40003309",
        "40003393", "40003395", "40003397", "40003398", "50002390",
        "50002396", "50002409", "50003973", "50006075", "50006112",
        "50006114", "50006115", "50006124", "50006126", "50006128",
        "50006129", "50006131", "50006132", "50006133", "50006135",
        "50006210", "50006216", "50006217", "50006219", "50006230",
        "50006231", "50006232",
    },

    "E026": {
        "40000499", "40000510", "40000559", "50002390", "50002396",
        "50002406", "50002449", "50002661", "50002716", "50004243",
        "50006016", "50006252", "50006253",
    },
}

URL_MINDICADOR = "https://mindicador.cl/api/dolar/{year}"


# ============================================================
# CONEXIÓN CON GITHUB
# ============================================================

def secret_value(key, default=None):
    try:
        return st.secrets[key]
    except Exception:
        return default


@st.cache_data(ttl=900, show_spinner=False)
def descargar_archivo_github(path):

    token = secret_value("GITHUB_TOKEN")

    repo = secret_value(
        "GITHUB_REPO",
        "patriciaandreamarileo-lab/CONTROL-INTERNO-"
    )

    branch = secret_value("GITHUB_BRANCH", "main")

    if not token:
        raise RuntimeError(
            "No se encontró GITHUB_TOKEN en los Secrets."
        )

    url = (
        f"https://api.github.com/repos/"
        f"{repo}/contents/{path}"
    )

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }

    response = requests.get(
        url,
        headers=headers,
        params={"ref": branch},
        timeout=60
    )

    response.raise_for_status()

    archivo = response.json()

    # Archivos pequeños: contenido Base64
    contenido = archivo.get("content")
    encoding = archivo.get("encoding")

    if contenido and encoding == "base64":
        return base64.b64decode(contenido)

    # Archivos grandes: descarga mediante download_url
    download_url = archivo.get("download_url")

    if download_url:

        descarga = requests.get(
            download_url,
            headers={
                "Authorization": f"Bearer {token}",
                "Accept": "application/vnd.github.raw",
            },
            timeout=120
        )

        descarga.raise_for_status()

        if descarga.content:
            return descarga.content

    raise ValueError(
        f"No fue posible descargar el archivo {path} desde GitHub."
    )


@st.cache_data(ttl=900, show_spinner=False)
def cargar_excel_github(path, sheet_name="Data"):

    contenido = descargar_archivo_github(path)

    return pd.read_excel(
        io.BytesIO(contenido),
        sheet_name=sheet_name
    )


# ============================================================
# TIPO DE CAMBIO HISTÓRICO
# ============================================================

@st.cache_data(ttl=86400, show_spinner=False)
def obtener_dolar_observado(anios):

    filas = []

    for anio in sorted(set(anios)):

        url = URL_MINDICADOR.format(year=int(anio))

        response = requests.get(
            url,
            timeout=30
        )

        response.raise_for_status()

        datos = response.json().get("serie", [])

        for item in datos:

            # Convertimos primero a UTC y después eliminamos
            # la zona horaria para trabajar con fechas simples.
            fecha = pd.to_datetime(
                item.get("fecha"),
                errors="coerce",
                utc=True
            )

            valor = pd.to_numeric(
                item.get("valor"),
                errors="coerce"
            )

            if pd.notna(fecha) and pd.notna(valor):

                fecha = fecha.tz_convert(None).normalize()

                filas.append({
                    "Fecha_TC": fecha,
                    "USD_CLP": float(valor)
                })

    if not filas:
        raise ValueError(
            "No se pudieron obtener datos históricos del dólar."
        )

    tc = pd.DataFrame(filas)

    tc["Fecha_TC"] = pd.to_datetime(
        tc["Fecha_TC"],
        errors="coerce"
    )

    # Eliminar zona horaria si estuviera presente.
    if tc["Fecha_TC"].dt.tz is not None:
        tc["Fecha_TC"] = tc["Fecha_TC"].dt.tz_localize(None)

    tc = tc.dropna(subset=["Fecha_TC", "USD_CLP"])

    tc = tc.drop_duplicates(
        subset=["Fecha_TC"]
    )

    tc = tc.sort_values("Fecha_TC")

    return tc


# ============================================================
# NORMALIZACIÓN
# ============================================================

def normalizar_codigo(serie):

    return (
        serie.astype("string")
        .str.replace(r"\.0$", "", regex=True)
        .str.strip()
        .str.replace(r"\s+", "", regex=True)
    )


def normalizar_columnas(df):

    df = df.copy()

    df.columns = [
        str(c).strip()
        for c in df.columns
    ]

    return df


def normalizar_fecha_sin_zona(serie):

    fechas = pd.to_datetime(
        serie,
        errors="coerce",
        dayfirst=True,
        utc=True
    )

    return fechas.dt.tz_convert(None)


# ============================================================
# CARGA DE PROVEEDORES DESDE MRP
# ============================================================

def cargar_proveedores():

    contenido = descargar_archivo_github(
        "data/MRP/Planificacion_MRP.xlsm"
    )

    libro = pd.ExcelFile(
        io.BytesIO(contenido),
        engine="openpyxl"
    )

    hoja = next(
        (
            s for s in libro.sheet_names
            if "prov" in s.lower()
            and "valid" in s.lower()
        ),
        None
    )

    if hoja is None:
        raise ValueError(
            "No se encontró la hoja PROV. VALID en el MRP."
        )

    raw = pd.read_excel(
        io.BytesIO(contenido),
        sheet_name=hoja,
        header=None,
        engine="openpyxl"
    )

    encabezado_idx = None

    for i in range(min(20, len(raw))):

        valores = (
            raw.iloc[i]
            .astype(str)
            .str.strip()
            .str.lower()
            .tolist()
        )

        if (
            "acreedor" in valores
            and "proveedor" in valores
        ):
            encabezado_idx = i
            break

    if encabezado_idx is None:
        raise ValueError(
            "No se encontraron las columnas Acreedor y Proveedor "
            "en la hoja PROV. VALID."
        )

    prov = pd.read_excel(
        io.BytesIO(contenido),
        sheet_name=hoja,
        header=encabezado_idx,
        engine="openpyxl"
    )

    prov = normalizar_columnas(prov)

    if not {"Acreedor", "Proveedor"}.issubset(prov.columns):
        raise ValueError(
            "La hoja PROV. VALID debe contener las columnas "
            "Acreedor y Proveedor."
        )

    prov = prov[
        ["Acreedor", "Proveedor"]
    ].dropna(subset=["Acreedor"])

    prov["Acreedor"] = normalizar_codigo(
        prov["Acreedor"]
    )

    prov["Proveedor"] = (
        prov["Proveedor"]
        .astype(str)
        .str.strip()
    )

    prov = prov.drop_duplicates(
        subset=["Acreedor"],
        keep="first"
    )

    return dict(
        zip(
            prov["Acreedor"],
            prov["Proveedor"]
        )
    )


# ============================================================
# PREPARACIÓN DE PRECIOS
# ============================================================

def preparar_precios(df, mapa_proveedores, tc):

    df = normalizar_columnas(df)

    requeridas = [
        "Material",
        "Centro",
        "Ctd.en UM entrada",
        "Descripción material",
        "Pedido",
        "Fecha contabiliz.",
        "Impte.mon.local",
        "Proveedor",
    ]

    faltantes = [
        c for c in requeridas
        if c not in df.columns
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas en el Excel de precios: "
            + ", ".join(faltantes)
        )

    df["Material"] = normalizar_codigo(
        df["Material"]
    )

    df["Centro"] = (
        df["Centro"]
        .astype(str)
        .str.strip()
        .str.upper()
    )

    df["Cantidad"] = pd.to_numeric(
        df["Ctd.en UM entrada"],
        errors="coerce"
    )

    df["Importe_CLP"] = pd.to_numeric(
        df["Impte.mon.local"],
        errors="coerce"
    )

    df["Fecha"] = normalizar_fecha_sin_zona(
        df["Fecha contabiliz."]
    )

    df["Proveedor"] = normalizar_codigo(
        df["Proveedor"]
    )

    df["OC"] = (
        df["Pedido"]
        .astype("string")
        .str.replace(r"\.0$", "", regex=True)
        .str.strip()
    )

    # Si existe clase de movimiento, filtrar entradas 101
    # y anulaciones 102.
    if "Clase de movimiento" in df.columns:

        df["Clase de movimiento"] = pd.to_numeric(
            df["Clase de movimiento"],
            errors="coerce"
        )

        df = df[
            df["Clase de movimiento"].isin([101, 102])
        ].copy()

    df = df.dropna(
        subset=[
            "Material",
            "Centro",
            "Fecha",
            "Cantidad",
            "Importe_CLP"
        ]
    )

    df = df[
        (df["Cantidad"] != 0)
        & (df["Centro"].isin(CENTROS.values()))
    ].copy()

    # Agrupación por compra, material, fecha y proveedor.
    llaves = [
        "Material",
        "Centro",
        "Descripción material",
        "OC",
        "Fecha",
        "Proveedor"
    ]

    agrupado = (
        df.groupby(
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

    # ========================================================
    # COMBINACIÓN CON DÓLAR HISTÓRICO
    # ========================================================

    agrupado["Fecha"] = pd.to_datetime(
        agrupado["Fecha"],
        errors="coerce"
    )

    tc = tc.copy()

    tc["Fecha_TC"] = pd.to_datetime(
        tc["Fecha_TC"],
        errors="coerce"
    )

    # Eliminar zona horaria si existe.
    if agrupado["Fecha"].dt.tz is not None:
        agrupado["Fecha"] = (
            agrupado["Fecha"].dt.tz_localize(None)
        )

    if tc["Fecha_TC"].dt.tz is not None:
        tc["Fecha_TC"] = (
            tc["Fecha_TC"].dt.tz_localize(None)
        )

    agrupado = agrupado.dropna(
        subset=["Fecha"]
    )

    tc = tc.dropna(
        subset=["Fecha_TC", "USD_CLP"]
    )

    agrupado = agrupado.sort_values("Fecha")

    tc = tc.sort_values("Fecha_TC")

    # Buscar el último dólar observado disponible
    # en la fecha de contabilización o antes de ella.
    agrupado = pd.merge_asof(
        agrupado,
        tc,
        left_on="Fecha",
        right_on="Fecha_TC",
        direction="backward"
    )

    # Precio unitario estimado en USD.
    agrupado["Precio_USD_estimado"] = (
        agrupado["Precio_CLP"]
        / agrupado["USD_CLP"]
    )

    # ========================================================
    # CONEXIÓN CON PROVEEDORES
    # ========================================================

    agrupado["Nombre proveedor"] = (
        agrupado["Proveedor"].map(mapa_proveedores)
    )

    agrupado["Nombre proveedor"] = (
        agrupado["Nombre proveedor"].fillna(
            "Proveedor no encontrado en MRP"
        )
    )

    # ========================================================
    # CLASIFICACIÓN DE MONEDA
    # ========================================================

    agrupado["Moneda análisis"] = agrupado.apply(
        lambda r: (
            "USD"
            if r["Material"] in MATERIALES_USD.get(
                r["Centro"], set()
            )
            else "CLP"
        ),
        axis=1
    )

    agrupado["Precio análisis"] = agrupado.apply(
        lambda r: (
            r["Precio_USD_estimado"]
            if r["Moneda análisis"] == "USD"
            else r["Precio_CLP"]
        ),
        axis=1
    )

    agrupado["Planta"] = agrupado["Centro"].map(
        {v: k for k, v in CENTROS.items()}
    )

    agrupado["Fecha mes"] = (
        agrupado["Fecha"]
        .dt.to_period("M")
        .dt.to_timestamp()
    )

    return agrupado


# ============================================================
# CÁLCULO DE VARIACIONES
# ============================================================

def variacion_por_material(df):

    filas = []

    for material, grupo in df.groupby(
        [
            "Material",
            "Descripción material",
            "Moneda análisis"
        ]
    ):

        grupo = grupo.sort_values("Fecha")

        primero = grupo.iloc[0]["Precio análisis"]
        ultimo = grupo.iloc[-1]["Precio análisis"]

        if (
            pd.notna(primero)
            and primero != 0
            and pd.notna(ultimo)
        ):

            variacion = (
                (ultimo / primero - 1) * 100
            )

            filas.append({
                "Material": material[0],
                "Descripción material": material[1],
                "Moneda": material[2],
                "Precio inicial": primero,
                "Precio reciente": ultimo,
                "Variación %": variacion,
                "Registros": len(grupo)
            })

    return pd.DataFrame(filas)


# ============================================================
# INTERFAZ PRINCIPAL
# ============================================================

st.title("💲 Evolución de precios de materias primas")

st.caption(
    "Análisis de precios por planta, material, orden de compra y proveedor."
)


# ============================================================
# CARGA DE INFORMACIÓN
# ============================================================

try:

    with st.spinner(
        "Cargando precios, proveedores y tipo de cambio histórico..."
    ):

        precios_raw = cargar_excel_github(
            "data/Precios/precios.xlsx",
            "Data"
        )

        proveedores = cargar_proveedores()

        if "Fecha contabiliz." not in precios_raw.columns:
            raise ValueError(
                "No se encontró la columna Fecha contabiliz. "
                "en el Excel de precios."
            )

        fechas = normalizar_fecha_sin_zona(
            precios_raw["Fecha contabiliz."]
        )

        fechas_validas = fechas.dropna()

        if fechas_validas.empty:
            raise ValueError(
                "No existen fechas válidas en Fecha contabiliz."
            )

        anios = range(
            int(fechas_validas.min().year),
            int(
                max(
                    date.today().year,
                    fechas_validas.max().year
                )
            ) + 1
        )

        dolar = obtener_dolar_observado(
            list(anios)
        )

        precios = preparar_precios(
            precios_raw,
            proveedores,
            dolar
        )

except Exception as e:

    st.error(
        f"No fue posible cargar la información: {e}"
    )

    st.info(
        "Verifica que existan data/Precios/precios.xlsx y "
        "data/MRP/Planificacion_MRP.xlsm en GitHub, y que "
        "GITHUB_TOKEN, GITHUB_REPO y GITHUB_BRANCH estén "
        "configurados en los Secrets."
    )

    st.stop()


if precios.empty:

    st.warning(
        "No existen registros válidos para analizar."
    )

    st.stop()


# ============================================================
# SELECCIÓN DE PLANTA
# ============================================================

planta = st.selectbox(
    "Selecciona la planta",
    list(CENTROS.keys())
)

centro = CENTROS[planta]

datos_planta = precios[
    precios["Centro"] == centro
].copy()

if datos_planta.empty:

    st.warning(
        f"No hay registros para {planta}."
    )

    st.stop()


# ============================================================
# INDICADORES GENERALES
# ============================================================

materiales = datos_planta[
    "Material"
].dropna().unique()

materiales_usd_presentes = (
    set(materiales)
    & MATERIALES_USD.get(centro, set())
)

m1, m2, m3 = st.columns(3)

m1.metric(
    "Materias primas",
    f"{datos_planta['Material'].nunique():,}"
)

m2.metric(
    "Materiales clasificados USD",
    f"{len(materiales_usd_presentes):,}"
)

m3.metric(
    "Registros analizados",
    f"{len(datos_planta):,}"
)


# ============================================================
# TOP 5 MATERIAS PRIMAS CON MAYOR VARIACIÓN
# ============================================================

st.divider()

st.subheader(
    "Top 5 materias primas con mayor variación de precios"
)

variaciones = variacion_por_material(datos_planta)

if not variaciones.empty:

    top5 = variaciones.reindex(
        variaciones["Variación %"]
        .abs()
        .sort_values(ascending=False)
        .index
    ).head(5)

    top5 = top5.sort_values("Variación %")

    fig_top = px.bar(
        top5,
        x="Variación %",
        y="Material",
        color="Variación %",
        orientation="h",
        hover_data=[
            "Descripción material",
            "Moneda",
            "Precio inicial",
            "Precio reciente",
            "Registros"
        ],
        title="Variación porcentual del período"
    )

    fig_top.update_layout(
        yaxis_title="Código de material",
        xaxis_title="Variación (%)"
    )

    st.plotly_chart(
        fig_top,
        use_container_width=True
    )

    st.dataframe(
        top5,
        use_container_width=True,
        hide_index=True
    )

else:

    st.info(
        "No hay suficientes registros para calcular variaciones."
    )


# ============================================================
# BUSCADOR DE MATERIAS PRIMAS
# ============================================================

st.divider()

st.subheader("Consulta de una materia prima")

opciones = (
    datos_planta[
        ["Material", "Descripción material"]
    ]
    .drop_duplicates()
    .sort_values(
        ["Material", "Descripción material"]
    )
)

opciones["Opción"] = (
    opciones["Material"]
    + " -- "
    + opciones["Descripción material"].astype(str)
)

busqueda = st.text_input(
    "Buscar por código o nombre de materia prima",
    placeholder="Ej.: 50002390 o nombre del material"
)

if busqueda.strip():

    opciones = opciones[
        opciones["Material"].str.contains(
            busqueda.strip(),
            case=False,
            na=False
        )
        |
        opciones["Descripción material"].astype(str).str.contains(
            busqueda.strip(),
            case=False,
            na=False
        )
    ]

if opciones.empty:

    st.warning(
        "No se encontraron materias primas."
    )

    st.stop()


seleccion = st.selectbox(
    "Materia prima",
    opciones["Opción"].tolist()
)

codigo = seleccion.split(" -- ", 1)[0]

detalle = datos_planta[
    datos_planta["Material"] == codigo
].copy()

detalle = detalle.sort_values("Fecha")

moneda = detalle["Moneda análisis"].iloc[0]

es_usd = moneda == "USD"

ultimo = detalle.iloc[-1]
primero = detalle.iloc[0]

variacion = (
    (ultimo["Precio análisis"] / primero["Precio análisis"] - 1) * 100
    if primero["Precio análisis"] != 0
    else 0
)


# ============================================================
# INDICADORES DEL MATERIAL
# ============================================================

a, b, c, d = st.columns(4)

a.metric(
    "Código",
    codigo
)

b.metric(
    "Moneda de análisis",
    moneda
)

c.metric(
    "Último precio",
    f"{ultimo['Precio análisis']:,.2f} {moneda}"
)

d.metric(
    "Variación del período",
    f"{variacion:+.1f}%"
)


if es_usd:

    st.info(
        "Este material está clasificado para compras en USD. "
        "El precio mostrado en dólares es una estimación reconstruida "
        "a partir del importe contable en CLP y del dólar observado "
        "correspondiente a la fecha de contabilización. "
        "No representa necesariamente el precio original pactado "
        "con el proveedor."
    )


# ============================================================
# GRÁFICO DE EVOLUCIÓN
# ============================================================

etiqueta_precio = (
    "Precio unitario estimado (USD)"
    if es_usd
    else "Precio unitario (CLP)"
)

fig = px.line(
    detalle,
    x="Fecha",
    y="Precio análisis",
    markers=True,
    hover_data=[
        "OC",
        "Nombre proveedor",
        "USD_CLP",
        "Fecha_TC"
    ],
    title=(
        f"Evolución de precios: {codigo} -- "
        f"{detalle['Descripción material'].iloc[0]}"
    ),
    labels={
        "Fecha": "Fecha de contabilización",
        "Precio análisis": etiqueta_precio
    }
)

fig.update_layout(
    xaxis_title="Fecha de contabilización",
    yaxis_title=etiqueta_precio
)

st.plotly_chart(
    fig,
    use_container_width=True
)


# ============================================================
# DETALLE DE ÓRDENES DE COMPRA
# ============================================================

st.subheader("Detalle de órdenes de compra")

columnas = [
    "Fecha",
    "OC",
    "Material",
    "Descripción material",
    "Nombre proveedor",
    "Proveedor",
    "Cantidad",
    "Precio_CLP",
    "USD_CLP",
    "Precio_USD_estimado",
    "Moneda análisis",
    "Precio análisis",
    "Fecha_TC"
]

detalle_tabla = detalle[
    [c for c in columnas if c in detalle.columns]
].copy()

detalle_tabla = detalle_tabla.rename(
    columns={
        "Fecha": "Fecha contabilización",
        "OC": "Orden de compra",
        "Nombre proveedor": "Proveedor (nombre)",
        "Proveedor": "Código proveedor",
        "Precio_CLP": "Precio unitario CLP",
        "USD_CLP": "Tipo de cambio CLP/USD",
        "Precio_USD_estimado": "Precio unitario USD estimado",
        "Fecha_TC": "Fecha del tipo de cambio",
        "Precio análisis": "Precio mostrado"
    }
)

st.dataframe(
    detalle_tabla.sort_values(
        "Fecha contabilización",
        ascending=False
    ),
    use_container_width=True,
    hide_index=True
)


# ============================================================
# DESCARGA DE DETALLE
# ============================================================

csv = detalle_tabla.to_csv(
    index=False
).encode("utf-8-sig")

st.download_button(
    "Descargar detalle en CSV",
    data=csv,
    file_name=f"evolucion_precios_{centro}_{codigo}.csv",
    mime="text/csv"
)


# ============================================================
# NOTA FINAL
# ============================================================

st.caption(
    "Los precios en USD son estimaciones obtenidas mediante "
    "conversión del importe contable en CLP usando el dólar "
    "observado histórico. La fecha del tipo de cambio se indica "
    "en el detalle."
)
