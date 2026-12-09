import streamlit as st
import pandas as pd

from modules.github_storage import (
    github_upload_file,
    github_file_exists,
    github_file_info,
    github_check_connection
)

from io import BytesIO
from openpyxl import load_workbook
import re
import unicodedata


# =====================================================
# 1. RUTAS DE ALMACENAMIENTO
# =====================================================

ARCHIVOS = {
    "MRP": "data/MRP/Planificacion_MRP.xlsm",
    "Consumo SAP": "data/Consumo_SAP/consumo_sap.xlsx",
    "Precios": "data/Precios/precios.xlsx",
    "Órdenes de compra": "data/Ordenes_Compra/ordenes_compra.xlsx"
}


# =====================================================
# 2. ESTILOS
# =====================================================

st.markdown("""
<style>

.admin-title {
    color: #173B59;
    font-size: 29px;
    font-weight: 800;
}

.admin-description {
    color: #718096;
    font-size: 14px;
    margin-bottom: 25px;
}

.upload-card {
    background: white;
    border: 1px solid #DFE6ED;
    border-radius: 12px;
    padding: 18px;
    margin-bottom: 12px;
}

.upload-card h3 {
    color: #173B59;
    font-size: 19px;
}

.upload-card p {
    color: #718096;
    font-size: 13px;
}

</style>
""", unsafe_allow_html=True)


# =====================================================
# 3. ENCABEZADO
# =====================================================

st.markdown(
    '<div class="admin-title">ADMINISTRACIÓN</div>',
    unsafe_allow_html=True
)

st.markdown("""
<div class="admin-description">
Panel exclusivo para administradoras. Desde aquí podrás
cargar, actualizar y verificar los archivos que alimentan
el Dashboard de Control Interno de MMPP.
</div>
""", unsafe_allow_html=True)


# =====================================================
# 4. AUTENTICACIÓN
# =====================================================

if "admin_autorizada" not in st.session_state:
    st.session_state["admin_autorizada"] = False


if not st.session_state["admin_autorizada"]:

    st.markdown("### 🔐 Acceso de administradoras")

    clave = st.text_input(
        "Ingresa tu contraseña",
        type="password",
        key="clave_administracion"
    )

    if st.button(
        "Ingresar",
        use_container_width=True
    ):

        clave_correcta = st.secrets.get(
            "CLAVE_SUBIDA",
            ""
        )

        if clave and clave == clave_correcta:

            st.session_state["admin_autorizada"] = True

            st.rerun()

        else:

            st.error(
                "La contraseña ingresada es incorrecta."
            )

    st.stop()


# =====================================================
# 5. SESIÓN ADMINISTRADORA
# =====================================================

col1, col2 = st.columns([4, 1])

with col1:

    st.success(
        "Acceso autorizado. Puedes actualizar los archivos."
    )

with col2:

    if st.button(
        "Cerrar sesión",
        use_container_width=True
    ):

        st.session_state["admin_autorizada"] = False

        st.rerun()


st.divider()


# =====================================================
# 6. VERIFICAR CONEXIÓN GITHUB
# =====================================================

st.markdown("### ☁️ Conexión con GitHub")

try:

    conexion = github_check_connection()

    st.success(
        f"Conectado correctamente a "
        f"{conexion['repository']} | "
        f"Rama: {conexion['branch']}"
    )

except Exception as e:

    st.error(
        f"No se pudo verificar GitHub: {e}"
    )

    st.warning(
        "Comprueba que GITHUB_TOKEN tenga permisos "
        "de lectura y escritura de Contents en el repositorio."
    )

    st.stop()


# =====================================================
# 7. FUNCIONES DE CARGA
# =====================================================

def guardar_archivo(archivo, ruta, mensaje):

    try:

        contenido = archivo.getvalue()

        if not contenido:

            return False, "El archivo está vacío."

        resultado = github_upload_file(
            file_path=ruta,
            file_content=contenido,
            commit_message=mensaje
        )

        return True, resultado

    except Exception as e:

        return False, str(e)


def normalizar_nombre_hoja(nombre):

    texto = unicodedata.normalize(
        "NFKD",
        str(nombre)
    ).encode(
        "ascii",
        "ignore"
    ).decode("ascii")

    return re.sub(
        r"[^A-Z0-9]",
        "",
        texto.upper()
    )


# =====================================================
# 8. VALIDAR ARCHIVO MRP
# =====================================================

def validar_archivo_mrp(archivo):

    try:

        contenido = archivo.getvalue()

        workbook = load_workbook(
            BytesIO(contenido),
            read_only=True,
            data_only=True
        )

        hojas = {
            normalizar_nombre_hoja(nombre)
            for nombre in workbook.sheetnames
        }

        # Hojas obligatorias.

        if "NS" not in hojas:

            workbook.close()

            return False, "No se encontró la hoja NS."

        if "MRP" not in hojas:

            workbook.close()

            return False, "No se encontró la hoja MRP."

        # Aceptar variaciones del nombre de proveedores.

        proveedores_validos = {
            "PROVVALID",
            "PROVEEDORESVALIDADOS",
            "PROVVALIDADOS"
        }

        if not hojas.intersection(proveedores_validos):

            workbook.close()

            return False, (
                "No se encontró la hoja de proveedores validados. "
                "Se esperaba PROV. VALID o PROVEEDORES VALIDADOS."
            )

        workbook.close()

        return True, (
            "MRP validado: hojas NS, MRP y proveedores validados."
        )

    except Exception as e:

        return False, str(e)


# =====================================================
# 9. FUNCIÓN PARA MOSTRAR CARGAS
# =====================================================

def mostrar_carga(
    titulo,
    descripcion,
    ruta,
    extensiones,
    clave,
    mensaje
):

    st.markdown(f"""
    <div class="upload-card">
        <h3>{titulo}</h3>
        <p>{descripcion}</p>
        <p><b>Destino GitHub:</b> {ruta}</p>
    </div>
    """, unsafe_allow_html=True)

    with st.form(f"form_{clave}"):

        archivo = st.file_uploader(
            f"Seleccionar archivo: {titulo}",
            type=extensiones,
            key=f"uploader_{clave}"
        )

        enviar = st.form_submit_button(
            f"Guardar {titulo} en GitHub",
            use_container_width=True
        )

    if enviar:

        if archivo is None:

            st.warning(
                "Primero debes seleccionar un archivo."
            )

        else:

            # Validación especial del MRP.

            if clave == "mrp":

                valido, detalle = validar_archivo_mrp(
                    archivo
                )

                if not valido:

                    st.error(
                        f"Archivo MRP no válido: {detalle}"
                    )

                    return

                st.success(detalle)

            with st.spinner(
                f"Guardando {titulo} en GitHub..."
            ):

                exito, resultado = guardar_archivo(
                    archivo,
                    ruta,
                    mensaje
                )

            if exito:

                st.success(
                    f"{titulo} guardado y verificado correctamente."
                )

                st.cache_data.clear()

                st.rerun()

            else:

                st.error(
                    f"No se pudo guardar {titulo}: {resultado}"
                )


# =====================================================
# 10. CARGA DEL MRP
# =====================================================

st.divider()

st.markdown("### 📊 Actualización del archivo MRP")

mostrar_carga(
    titulo="Planificación MRP",
    descripcion=(
        "Archivo de planificación con las hojas NS, MRP "
        "y proveedores validados de las tres plantas."
    ),
    ruta=ARCHIVOS["MRP"],
    extensiones=["xlsm", "xlsx"],
    clave="mrp",
    mensaje="Actualización de archivo MRP"
)


# =====================================================
# 11. CARGA DE CONSUMO SAP
# =====================================================

st.divider()

st.markdown("### 📈 Actualización del consumo SAP")

mostrar_carga(
    titulo="Consumo SAP",
    descripcion=(
        "Exportación de movimientos SAP de las tres plantas. "
        "Se identificarán los centros E002, E024 y E026."
    ),
    ruta=ARCHIVOS["Consumo SAP"],
    extensiones=["xlsx", "xlsm"],
    clave="consumo",
    mensaje="Actualización de movimientos SAP"
)


# =====================================================
# 12. CARGA DE PRECIOS
# =====================================================

st.divider()

st.markdown("### 💰 Actualización de precios")

mostrar_carga(
    titulo="Precios de compra",
    descripcion=(
        "Archivo Excel con el historial de precios y órdenes "
        "de compra. Se utilizará para analizar CLP y USD."
    ),
    ruta=ARCHIVOS["Precios"],
    extensiones=["xlsx", "xlsm"],
    clave="precios",
    mensaje="Actualización de historial de precios"
)


# =====================================================
# 13. CARGA DE ÓRDENES DE COMPRA
# =====================================================

st.divider()

st.markdown("### 🧾 Actualización de órdenes de compra")

mostrar_carga(
    titulo="Órdenes de compra",
    descripcion=(
        "Archivo con el detalle de las órdenes de compra, "
        "materiales, fechas, posiciones, proveedores y monedas."
    ),
    ruta=ARCHIVOS["Órdenes de compra"],
    extensiones=["xlsx", "xlsm"],
    clave="ordenes",
    mensaje="Actualización de órdenes de compra"
)


# =====================================================
# 14. ESTADO REAL DE ARCHIVOS EN GITHUB
# =====================================================

st.divider()

st.markdown("### 📁 Estado de almacenamiento en GitHub")

st.caption(
    "Esta sección consulta directamente el repositorio "
    "y muestra los archivos que realmente existen."
)

for nombre, ruta in ARCHIVOS.items():

    try:

        info = github_file_info(ruta)

        if info is None:

            st.markdown(
                f"🔴 **{nombre}:** No cargado"
            )

        else:

            tamano_mb = info["size"] / (1024 * 1024)

            st.markdown(
                f"🟢 **{nombre}:** Guardado correctamente"
            )

            st.caption(
                f"Ruta: {info['path']} | "
                f"Tamaño: {tamano_mb:.2f} MB"
            )

    except Exception as e:

        st.error(
            f"No se pudo verificar {nombre}: {e}"
        )


# =====================================================
# 15. INFORMACIÓN FINAL
# =====================================================

st.divider()

st.info("""
**Almacenamiento permanente**

Los archivos se guardan directamente en el repositorio
de GitHub. Cada actualización reemplaza el archivo anterior
en la misma ruta.

Las personas que ingresen al dashboard podrán consultar
la última versión guardada.

Las carpetas data/MRP, data/Consumo_SAP, data/Precios
y data/Ordenes_Compra se crean automáticamente al guardar
sus respectivos archivos.
""")

st.caption(
    "Dashboard de Control Interno de MMPP | Administración"
)
