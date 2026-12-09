
import streamlit as st
import pandas as pd
import plotly.express as px
import io


# ============================================================
# CONFIGURACIÓN
# ============================================================

st.set_page_config(
    page_title="Evolución de precios",
    page_icon="📈",
    layout="wide"
)

CENTROS = {
    "Río Loa": "E024",
    "Prillex": "E002",
    "Punta Teatinos": "E026"
}

COLORES = {
    "Río Loa": "#26834A",
    "Prillex": "#E5B923",
    "Punta Teatinos": "#2675B8"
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


# ============================================================
# ESTILOS
# ============================================================

st.markdown("""
<style>
    .titulo {
        font-size: 30px;
        font-weight: 700;
        margin-bottom: 4px;
    }

    .subtitulo {
        color: #777;
        font-size: 15px;
        margin-bottom: 25px;
    }

    .franja-planta {
        padding: 14px;
        border-radius: 8px;
        color: white;
        text-align: center;
        font-size: 21px;
        font-weight: bold;
        margin-top: 12px;
        margin-bottom: 25px;
    }

    .material-titulo {
        font-size: 20px;
        font-weight: 700;
        margin-top: 15px;
        margin-bottom: 5px;
    }

    div.stButton > button {
        width: 100%;
        min-height: 45px;
        font-weight: 700;
        border-radius: 8px;
    }
</style>
""", unsafe_allow_html=True)


# ============================================================
# FUNCIONES
# ============================================================

def formato_clp(valor):
    if pd.isna(valor):
        return "-"

    return "$" + f"{valor:,.0f}".replace(",", ".")


def formato_numero(valor, decimales=2):
    if pd.isna(valor):
        return "-"

    return f"{valor:,.{decimales}f}".replace(
        ",", "X"
    ).replace(
        ".", ","
    ).replace(
        "X", "."
    )


def normalizar_codigo(serie):
    return (
        serie.astype("string")
        .str.strip()
        .str.replace(r"\.0$", "", regex=True)
    )


def preparar_datos(archivo):
    """
    Lee la hoja Data del archivo SAP y prepara
    los movimientos de entrada 101.
    """

    df = pd.read_excel(
        archivo,
        sheet_name="Data"
    )

    df.columns = [
        str(col).strip()
        for col in df.columns
    ]

    columnas_requeridas = [
        "Material",
        "Centro",
        "Clase de movimiento",
        "Ctd.en UM entrada",
        "Descripción material",
        "Pedido",
        "Fecha contabiliz.",
        "Moneda",
        "Impte.mon.local",
        "Proveedor"
    ]

    faltantes = [
        col for col in columnas_requeridas
        if col not in df.columns
    ]

    if faltantes:
        raise ValueError(
            "El archivo no contiene las siguientes columnas: "
            + ", ".join(faltantes)
        )

    # Normalización de datos
    df["Material"] = normalizar_codigo(df["Material"])

    df["Centro"] = (
        df["Centro"]
        .astype("string")
        .str.strip()
        .str.upper()
    )

    df["Movimiento"] = pd.to_numeric(
        df["Clase de movimiento"],
        errors="coerce"
    )

    df["Cantidad"] = pd.to_numeric(
        df["Ctd.en UM entrada"],
        errors="coerce"
    )

    df["Importe"] = pd.to_numeric(
        df["Impte.mon.local"],
        errors="coerce"
    )

    df["Fecha"] = pd.to_datetime(
        df["Fecha contabiliz."],
        errors="coerce"
    )

    df["OC"] = normalizar_codigo(df["Pedido"])

    df["Proveedor"] = normalizar_codigo(df["Proveedor"])

    df["Moneda"] = (
        df["Moneda"]
        .astype("string")
        .str.strip()
        .str.upper()
    )

    df["Descripción"] = (
        df["Descripción material"]
        .astype("string")
        .str.strip()
    )

    # Mantener solamente movimientos de entrada 101
    df = df[df["Movimiento"] == 101].copy()

    # Eliminar filas sin datos fundamentales
    df = df.dropna(
        subset=[
            "Material",
            "Centro",
            "Fecha",
            "Cantidad",
            "OC"
        ]
    )

    # Eliminar cantidades iguales a cero
    df = df[df["Cantidad"] != 0].copy()

    # Precio unitario en moneda local
    df["Precio unitario"] = (
        df["Importe"].abs()
        / df["Cantidad"].abs()
    )

    # Solo CLP puede participar en la comparación
    # No se inventan tipos de cambio para otras monedas.
    df["Precio CLP"] = df["Precio unitario"].where(
        (df["Moneda"] == "CLP")
        & (df["Importe"] > 0)
        & (df["Cantidad"] > 0)
    )

    # Periodo mensual
    df["Periodo"] = df["Fecha"].dt.to_period("M")

    df["Mes"] = (
        df["Fecha"].dt.month.map(MESES)
        + " "
        + df["Fecha"].dt.year.astype(str)
    )

    df["Orden mes"] = (
        df["Fecha"].dt.year * 100
        + df["Fecha"].dt.month
    )

    return df


# ============================================================
# CÁLCULO DE VARIACIÓN DE PRECIOS
# ============================================================

def calcular_top5(datos):
    """
    Calcula la variación porcentual entre el precio mínimo
    y máximo de cada materia prima.

    Variación (%) = ((Máximo - Mínimo) / Mínimo) * 100
    """

    validos = datos.dropna(
        subset=["Precio CLP"]
    ).copy()

    validos = validos[
        validos["Precio CLP"] > 0
    ]

    resultados = []

    for codigo, grupo in validos.groupby("Material"):

        precio_minimo = grupo["Precio CLP"].min()
        precio_maximo = grupo["Precio CLP"].max()

        if precio_minimo <= 0:
            continue

        variacion = (
            (precio_maximo - precio_minimo)
            / precio_minimo
        ) * 100

        resultados.append({
            "Material": codigo,
            "Descripción": grupo["Descripción"].iloc[0],
            "Precio mínimo": precio_minimo,
            "Precio máximo": precio_maximo,
            "Variación (%)": variacion,
            "Número de compras": len(grupo)
        })

    if not resultados:
        return pd.DataFrame()

    resultado = pd.DataFrame(resultados)

    return (
        resultado
        .sort_values(
            "Variación (%)",
            ascending=False
        )
        .head(5)
        .reset_index(drop=True)
    )


# ============================================================
# GRÁFICO MENSUAL
# ============================================================

def crear_grafico(datos, codigo, descripcion):

    datos = datos.dropna(
        subset=["Precio CLP"]
    ).copy()

    datos = datos[
        datos["Precio CLP"] > 0
    ]

    if datos.empty:
        return None

    # Precio promedio ponderado mensual:
    # suma de importes / suma de cantidades.
    mensual = (
        datos.groupby(
            ["Periodo", "Mes", "Orden mes"],
            as_index=False
        )
        .agg(
            Importe=("Importe", "sum"),
            Cantidad=("Cantidad", "sum"),
            Compras=("OC", "count")
        )
    )

    mensual["Precio mensual"] = (
        mensual["Importe"] / mensual["Cantidad"]
    )

    mensual = mensual.sort_values("Orden mes")

    fig = px.line(
        mensual,
        x="Mes",
        y="Precio mensual",
        markers=True,
        custom_data=["Compras", "Cantidad"],
        title="Evolución mensual del precio",
        labels={
            "Mes": "Mes",
            "Precio mensual": "Precio unitario promedio (CLP)"
        }
    )

    fig.update_traces(
        mode="lines+markers",
        line=dict(width=3),
        marker=dict(size=9),
        hovertemplate=(
            "<b>%{x}</b><br>"
            "Precio promedio: $%{y:,.0f}<br>"
            "Compras: %{customdata[0]}<br>"
            "Cantidad: %{customdata[1]:,.2f}"
            "<extra></extra>"
        )
    )

    fig.update_layout(
        height=390,
        hovermode="x unified",
        xaxis_title="Mes",
        yaxis_title="Precio unitario (CLP)",
        margin=dict(
            l=20,
            r=20,
            t=65,
            b=25
        )
    )

    fig.update_yaxes(
        tickformat="$,.0f"
    )

    return fig


# ============================================================
# TABLA DE ÓRDENES DE COMPRA
# ============================================================

def crear_tabla_compras(datos):

    columnas = [
        "Fecha",
        "OC",
        "Proveedor",
        "Moneda",
        "Cantidad",
        "Importe",
        "Precio unitario"
    ]

    tabla = datos[columnas].copy()

    tabla = tabla.rename(
        columns={
            "Fecha": "Fecha de contabilización",
            "OC": "Orden de compra",
            "Proveedor": "Código proveedor",
            "Importe": "Importe en moneda local",
            "Precio unitario": "Precio unitario en moneda local"
        }
    )

    tabla["Fecha de contabilización"] = (
        tabla["Fecha de contabilización"]
        .dt.strftime("%d-%m-%Y")
    )

    tabla["Cantidad"] = tabla["Cantidad"].apply(
        formato_numero
    )

    tabla["Importe en moneda local"] = (
        tabla["Importe en moneda local"]
        .apply(formato_clp)
    )

    tabla["Precio unitario en moneda local"] = (
        tabla["Precio unitario en moneda local"]
        .apply(formato_clp)
    )

    tabla = tabla.sort_values(
        "Fecha de contabilización",
        ascending=False
    )

    return tabla


# ============================================================
# ENCABEZADO
# ============================================================

st.markdown(
    '<div class="titulo">📈 Evolución de precios</div>',
    unsafe_allow_html=True
)

st.markdown(
    '<div class="subtitulo">'
    'Análisis de variaciones y evolución mensual '
    'de precios de materias primas por planta.'
    '</div>',
    unsafe_allow_html=True
)


# ============================================================
# CARGA DEL ARCHIVO
# ============================================================

st.subheader("Carga de archivo SAP")

archivo = st.file_uploader(
    "Sube el Excel de movimientos SAP",
    type=["xlsx", "xls"],
    help="El archivo debe contener una hoja llamada Data."
)

if archivo is None:

    st.info(
        "Para comenzar, carga el archivo Excel de movimientos SAP."
    )

    st.stop()


try:
    with st.spinner("Procesando archivo..."):
        datos = preparar_datos(archivo)

except Exception as error:

    st.error(
        f"No fue posible procesar el archivo: {error}"
    )

    st.stop()


if datos.empty:

    st.warning(
        "El archivo no contiene movimientos 101 válidos."
    )

    st.stop()


st.success(
    f"Archivo cargado correctamente. "
    f"Se encontraron {len(datos):,} registros de entrada."
)


# ============================================================
# SELECTOR DE PLANTA
# ============================================================

st.divider()

st.subheader("Seleccionar planta")

if "planta_evolucion" not in st.session_state:
    st.session_state["planta_evolucion"] = "Río Loa"

col1, col2, col3 = st.columns(3)

with col1:
    if st.button("RÍO LOA", key="planta_rio"):
        st.session_state["planta_evolucion"] = "Río Loa"

with col2:
    if st.button("PRILLEX", key="planta_prillex"):
        st.session_state["planta_evolucion"] = "Prillex"

with col3:
    if st.button("PUNTA TEATINOS", key="planta_punta"):
        st.session_state["planta_evolucion"] = "Punta Teatinos"


planta = st.session_state["planta_evolucion"]
centro = CENTROS[planta]
color = COLORES[planta]

st.markdown(
    f"""
    <div class="franja-planta"
         style="background-color:{color};">
        {planta.upper()}
    </div>
    """,
    unsafe_allow_html=True
)


# ============================================================
# FILTRAR DATOS POR PLANTA
# ============================================================

datos_planta = datos[
    datos["Centro"] == centro
].copy()


if datos_planta.empty:

    st.warning(
        f"No se encontraron movimientos para {planta}."
    )

    st.stop()


# ============================================================
# INDICADORES
# ============================================================

total_materiales = datos_planta["Material"].nunique()

total_ordenes = datos_planta["OC"].nunique()

total_registros = len(datos_planta)

k1, k2, k3 = st.columns(3)

k1.metric(
    "Materias primas",
    f"{total_materiales:,}".replace(",", ".")
)

k2.metric(
    "Órdenes de compra",
    f"{total_ordenes:,}".replace(",", ".")
)

k3.metric(
    "Registros de entrada",
    f"{total_registros:,}".replace(",", ".")
)


# ============================================================
# TOP 5
# ============================================================

st.divider()

st.subheader(
    "Top 5 materias primas con mayor variación de precios"
)

top5 = calcular_top5(datos_planta)

if top5.empty:

    st.warning(
        "No existen precios válidos en CLP para calcular "
        "la variación de precios de esta planta."
    )

    st.stop()


tabla_top = top5.copy()

tabla_top.insert(
    0,
    "N°",
    range(1, len(tabla_top) + 1)
)

tabla_top["Precio mínimo"] = (
    tabla_top["Precio mínimo"].apply(formato_clp)
)

tabla_top["Precio máximo"] = (
    tabla_top["Precio máximo"].apply(formato_clp)
)

tabla_top["Variación (%)"] = (
    tabla_top["Variación (%)"].apply(
        lambda x: f"{x:.2f}%"
    )
)

tabla_top = tabla_top.rename(
    columns={
        "Material": "Código",
        "Descripción": "Materia prima",
        "Número de compras": "N° de compras"
    }
)

st.dataframe(
    tabla_top,
    use_container_width=True,
    hide_index=True
)


# ============================================================
# GRÁFICOS Y TABLAS INDIVIDUALES
# ============================================================

st.divider()

st.subheader(
    "Evolución mensual de las materias primas"
)

st.caption(
    "Cada gráfico muestra el precio promedio ponderado mensual "
    "de las compras registradas. Los puntos representan cada mes "
    "con información disponible."
)


for indice, fila in top5.iterrows():

    codigo = fila["Material"]
    descripcion = fila["Descripción"]

    datos_material = datos_planta[
        datos_planta["Material"] == codigo
    ].copy()

    datos_material = datos_material.sort_values("Fecha")

    st.markdown(
        f"""
        <div class="material-titulo">
            {indice + 1}. {descripcion}
        </div>
        """,
        unsafe_allow_html=True
    )

    st.caption(f"Código de material: {codigo}")

    precio_minimo = fila["Precio mínimo"]
    precio_maximo = fila["Precio máximo"]
    variacion = fila["Variación (%)"]

    a, b, c = st.columns(3)

    a.metric(
        "Precio mínimo",
        formato_clp(precio_minimo)
    )

    b.metric(
        "Precio máximo",
        formato_clp(precio_maximo)
    )

    c.metric(
        "Variación",
        f"{variacion:.2f}%"
    )

    grafico = crear_grafico(
        datos_material,
        codigo,
        descripcion
    )

    if grafico is not None:

        st.plotly_chart(
            grafico,
            use_container_width=True
        )

    else:

        st.info(
            "No hay precios válidos para construir el gráfico."
        )

    st.markdown("**Detalle de órdenes de compra**")

    tabla = crear_tabla_compras(
        datos_material
    )

    st.dataframe(
        tabla,
        use_container_width=True,
        hide_index=True
    )

    csv = tabla.to_csv(
        index=False
    ).encode("utf-8-sig")

    st.download_button(
        label=f"Descargar compras - {codigo}",
        data=csv,
        file_name=f"compras_{centro}_{codigo}.csv",
        mime="text/csv",
        key=f"descargar_{centro}_{codigo}"
    )

    st.divider()


# ============================================================
# NOTA FINAL
# ============================================================

st.caption(
    "Fuente: archivo Excel de movimientos SAP cargado por el usuario. "
    "Se consideran movimientos 101 y se excluyen movimientos 102. "
    "La variación se calcula entre el precio unitario mínimo y máximo "
    "registrado en CLP. El gráfico utiliza el promedio ponderado "
    "mensual de los precios."
)
