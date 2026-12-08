import pandas as pd
from io import BytesIO
from openpyxl import load_workbook


# =====================================================
# 1. CONFIGURACIÓN GENERAL
# =====================================================

CENTROS = {
    "E002": "Prillex",
    "E024": "Río Loa",
    "E026": "Punta Teatinos"
}

HOJAS_MRP = {
    "NS": {
        "header": 10
    },
    "MRP": {
        "header": 8
    },
    "Prov  Valid": {
        "header": 5
    }
}


# =====================================================
# 2. NORMALIZACIÓN DE DATOS
# =====================================================

def normalizar_centro(valor):

    if pd.isna(valor):
        return None

    centro = str(valor).strip().upper()

    if centro.endswith(".0"):
        centro = centro[:-2]

    return centro


def normalizar_material(valor):

    if pd.isna(valor):
        return None

    material = str(valor).strip()

    if material.endswith(".0"):
        material = material[:-2]

    return material


def limpiar_dataframe(df):

    df = df.copy()

    df.columns = [
        str(col).strip().replace("\n", " ")
        for col in df.columns
    ]

    if "Centro" in df.columns:
        df["Centro"] = df["Centro"].apply(
            normalizar_centro
        )

    if "Material" in df.columns:
        df["Material"] = df["Material"].apply(
            normalizar_material
        )

    if "Centro" in df.columns and "Material" in df.columns:

        df["Concat"] = (
            df["Centro"].fillna("")
            + df["Material"].fillna("")
        )

    return df


# =====================================================
# 3. LECTURA DE HOJAS EXCEL
# =====================================================

def leer_hoja(workbook, nombre_hoja, fila_encabezado):

    if nombre_hoja not in workbook.sheetnames:

        raise ValueError(
            f"No se encontró la hoja: {nombre_hoja}"
        )

    ws = workbook[nombre_hoja]

    encabezados = [
        cell.value
        for cell in ws[fila_encabezado]
    ]

    ultima_columna = max(
        (
            i + 1
            for i, valor in enumerate(encabezados)
            if valor is not None
        ),
        default=0
    )

    encabezados = encabezados[:ultima_columna]

    datos = []

    for fila in ws.iter_rows(
        min_row=fila_encabezado + 1,
        max_col=ultima_columna,
        values_only=True
    ):

        datos.append(fila)

    df = pd.DataFrame(
        datos,
        columns=encabezados
    )

    df = df.loc[
        :,
        [col is not None for col in df.columns]
    ]

    df = df.dropna(how="all")

    return df


# =====================================================
# 4. FILTRAR CENTROS
# =====================================================

def filtrar_centros(df):

    if "Centro" not in df.columns:
        return df.copy()

    return df[
        df["Centro"].isin(CENTROS.keys())
    ].copy()


# =====================================================
# 5. LECTURA PRINCIPAL DEL ARCHIVO MRP
# =====================================================

def leer_mrp(archivo):

    """
    Lee las hojas NS, MRP y Prov Valid.
    Reconoce los tres centros SAP.
    """

    try:

        if hasattr(archivo, "getvalue"):

            contenido = archivo.getvalue()

        elif isinstance(archivo, bytes):

            contenido = archivo

        else:

            with open(archivo, "rb") as f:
                contenido = f.read()

        workbook = load_workbook(
            BytesIO(contenido),
            data_only=True,
            read_only=True
        )

        # Leer hojas
        ns = leer_hoja(
            workbook,
            "NS",
            HOJAS_MRP["NS"]["header"]
        )

        mrp = leer_hoja(
            workbook,
            "MRP",
            HOJAS_MRP["MRP"]["header"]
        )

        proveedores = leer_hoja(
            workbook,
            "Prov  Valid",
            HOJAS_MRP["Prov  Valid"]["header"]
        )

        workbook.close()

        # Limpiar
        ns = limpiar_dataframe(ns)
        mrp = limpiar_dataframe(mrp)
        proveedores = limpiar_dataframe(proveedores)

        # Filtrar centros
        ns = filtrar_centros(ns)
        mrp = filtrar_centros(mrp)
        proveedores = filtrar_centros(proveedores)

        # Eliminar materiales vacíos
        if "Material" in ns.columns:
            ns = ns.dropna(subset=["Material"])

        if "Material" in mrp.columns:
            mrp = mrp.dropna(subset=["Material"])

        if "Material" in proveedores.columns:
            proveedores = proveedores.dropna(
                subset=["Material"]
            )

        # Fecha del archivo
        fecha_actualizacion = None

        wb_fecha = load_workbook(
            BytesIO(contenido),
            data_only=True,
            read_only=True
        )

        if "MRP" in wb_fecha.sheetnames:
            fecha_actualizacion = wb_fecha["MRP"]["B6"].value

        wb_fecha.close()

        return {
            "NS": ns.reset_index(drop=True),
            "MRP": mrp.reset_index(drop=True),
            "Prov Valid": proveedores.reset_index(drop=True),
            "fecha_actualizacion": fecha_actualizacion
        }

    except Exception as e:

        raise RuntimeError(
            f"Error procesando archivo MRP: {e}"
        )


# =====================================================
# 6. OBTENER INFORMACIÓN POR PLANTA
# =====================================================

def obtener_datos_planta(datos, centro):

    if centro not in CENTROS:

        raise ValueError(
            f"Centro no reconocido: {centro}"
        )

    resultado = {}

    for hoja in ["NS", "MRP", "Prov Valid"]:

        resultado[hoja] = datos[hoja][
            datos[hoja]["Centro"] == centro
        ].copy().reset_index(drop=True)

    return resultado


# =====================================================
# 7. CÁLCULO DEL NIVEL DE SERVICIO
# =====================================================

def calcular_nivel_servicio(ns, centro):

    """
    Aplica la fórmula original de Excel:

    (EB + 0.5 * SB) / (BB + EB + SB)

    Considera:
    - Centro seleccionado
    - MMPP Activa = Si
    - NS Corregido
    - Riesgo MMPP
    """

    datos = ns.copy()

    # Filtrar centro
    datos["Centro"] = datos["Centro"].apply(
        normalizar_centro
    )

    # Filtrar materias primas activas
    datos = datos[
        (datos["Centro"] == centro)
        &
        (
            datos["MMPP Activa"]
            .astype(str)
            .str.strip()
            .str.upper()
            == "SI"
        )
    ].copy()

    if datos.empty:
        return None

    # Clasificación NS
    datos["NS Corregido"] = (
        datos["NS Corregido"]
        .astype(str)
        .str.strip()
        .str.upper()
    )

    # Riesgo MMPP
    datos["Riesgo MMPP"] = pd.to_numeric(
        datos["Riesgo MMPP"],
        errors="coerce"
    ).fillna(0)

    # Ponderaciones
    eb = datos.loc[
        datos["NS Corregido"] == "EB",
        "Riesgo MMPP"
    ].sum()

    sb = datos.loc[
        datos["NS Corregido"] == "SB",
        "Riesgo MMPP"
    ].sum()

    bb = datos.loc[
        datos["NS Corregido"] == "BB",
        "Riesgo MMPP"
    ].sum()

    # Fórmula original
    numerador = eb + (0.5 * sb)

    denominador = bb + eb + sb

    if denominador == 0:
        return None

    return numerador / denominador


# =====================================================
# 8. RESUMEN DE INDICADORES POR PLANTA
# =====================================================

def resumen_planta(datos, centro):

    planta = obtener_datos_planta(
        datos,
        centro
    )

    ns = planta["NS"]

    if ns.empty:

        return {
            "planta": CENTROS[centro],
            "centro": centro,
            "cantidad_materiales": 0,
            "nivel_servicio": None,
            "stock_negativo": 0,
            "SS": 0,
            "EB": 0,
            "BB": 0
        }

    # Clasificación NS
    clasificacion = (
        ns["NS Corregido"]
        .astype(str)
        .str.strip()
        .str.upper()
    )

    # Cobertura
    cobertura = pd.to_numeric(
        ns["Cobertura [Días]"],
        errors="coerce"
    )

    # Cantidad de materiales
    cantidad_materiales = ns[
        "Material"
    ].nunique()

    # Nivel de servicio
    nivel_servicio = calcular_nivel_servicio(
        datos["NS"],
        centro
    )

    return {
        "planta": CENTROS[centro],
        "centro": centro,
        "cantidad_materiales": cantidad_materiales,
        "nivel_servicio": nivel_servicio,
        "stock_negativo": int(
            (cobertura < 0).sum()
        ),
        "SS": int(
            (clasificacion == "SB").sum()
        ),
        "EB": int(
            (clasificacion == "EB").sum()
        ),
        "BB": int(
            (clasificacion == "BB").sum()
        )
    }


# =====================================================
# 9. BUSCAR MATERIA PRIMA
# =====================================================

def buscar_material(datos, centro, material):

    ns = datos["NS"]

    material = normalizar_material(material)

    resultado = ns[
        (ns["Centro"] == centro)
        &
        (ns["Material"] == material)
    ]

    if resultado.empty:
        return None

    return resultado.iloc[0].to_dict()


# =====================================================
# 10. OBTENER PROVEEDORES VALIDADOS
# =====================================================

def obtener_proveedores(datos, centro, material):

    proveedores = datos["Prov Valid"]

    material = normalizar_material(material)

    resultado = proveedores[
        (proveedores["Centro"] == centro)
        &
        (proveedores["Material"] == material)
    ]

    return resultado.reset_index(drop=True)


# =====================================================
# 11. NOMBRE DE PLANTA
# =====================================================

def obtener_nombre_planta(centro):

    return CENTROS.get(
        centro,
        "Centro no reconocido"
    )

