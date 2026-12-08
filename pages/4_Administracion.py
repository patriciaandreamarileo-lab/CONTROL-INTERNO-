import streamlit as st
from modules.github_storage import github_upload_file
from modules.mrp_reader import leer_mrp
from io import BytesIO
from openpyxl import load_workbook


# =====================================================
# 1. CONFIGURACIÓN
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
    padding: 20px;
    margin-bottom: 15px;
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
# 2. ENCABEZADO
# =====================================================

st.markdown(
    '<div class="admin-title">ADMINISTRACIÓN</div>',
    unsafe_allow_html=True
)

st.markdown("""
<div class="admin-description">
Panel exclusivo para administradoras. Desde aquí podrás
cargar y actualizar los archivos que alimentan el dashboard.
</div>
""", unsafe_allow_html=True)


# =====================================================
# 3. AUTENTICACIÓN
# =====================================================

if "admin_autorizada" not in st.session_state:
    st.session_state.admin_autorizada = False


if not st.session_state.admin_autorizada:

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

            st.session_state.admin_autorizada = True

            st.rerun()

        else:

            st.error("La contraseña ingresada es incorrecta.")

    st.stop()


# =====================================================
# 4. SESIÓN ADMINISTRADORA
# =====================================================

col1, col2 = st.columns([4, 1])

with col1:
    st.success("Acceso autorizado. Puedes actualizar los archivos.")

with col2:

    if st.button("Cerrar sesión", use_container_width=True):

        st.session_state.admin_autorizada = False

        st.rerun()


st.divider()


# =====================================================
# 5. FUNCIÓN DE CARGA
# =====================================================

def guardar_archivo(archivo, ruta, mensaje):

    try:

        contenido = archivo.getvalue()

        resultado = github_upload_file(
            file_path=ruta,
            file_content=contenido,
            commit_message=mensaje
        )

        return True, resultado

    except Exception as e:

        return False, str(e)


# =====================================================
# 6. VALIDAR ARCHIVO MRP
# =====================================================

def validar_archivo_mrp(archivo):

    try:

        contenido = archivo.getvalue()

        workbook = load_workbook(
            BytesIO(contenido),
            read_only=True,
            data_only=True
        )

        hojas_requeridas = [
            "NS",
            "MRP",
            "Prov  Valid"
        ]

        faltantes = [
            hoja for hoja in hojas_requeridas
            if hoja not in workbook.sheetnames
        ]

        workbook.close()

        if faltantes:

            return False, (
                "Faltan las siguientes hojas: "
                + ", ".join(faltantes)
            )

        # Validar que el lector pueda procesarlo
        leer_mrp(contenido)

        return True, "Archivo MRP validado correctamente."

    except Exception as e:

        return False, str(e)


# =====================================================
# 7. CARGA DEL ARCHIVO MRP
# =====================================================

st.markdown("### 📊 Actualización del archivo MRP")

st.markdown("""
<div class="upload-card">
    <h3>Planificación MRP</h3>
    <p>
        Archivo Excel que contiene las hojas NS, MRP y
        Prov Valid de las tres plantas.
    </p>
    <p><b>Destino:</b> data/MRP/Planificacion_MRP.xlsm</p>
</div>
""", unsafe_allow_html=True)


with st.form("form_mrp"):

    archivo_mrp = st.file_uploader(
        "Seleccionar archivo MRP",
        type=["xlsm", "xlsx"],
        key="archivo_mrp"
    )

    actualizar_mrp = st.form_submit_button(
        "Actualizar MRP",
        use_container_width=True
    )


if actualizar_mrp:

    if archivo_mrp is None:

        st.warning("Debes seleccionar un archivo MRP.")

    else:

        with st.spinner("Validando archivo MRP..."):

            valido, mensaje = validar_archivo_mrp(
                archivo_mrp
            )

        if not valido:

            st.error(f"Archivo no válido: {mensaje}")

        else:

            archivo_mrp.seek(0)

            exito, resultado = guardar_archivo(
                archivo_mrp,
                "data/MRP/Planificacion_MRP.xlsm",
                "Actualización del archivo MRP"
            )

            if exito:

                st.success(
                    "Archivo MRP actualizado correctamente en GitHub."
                )

                st.cache_data.clear()

            else:

                st.error(
                    f"No se pudo actualizar el MRP: {resultado}"
                )


st.divider()


# =====================================================
# 8. CARGA DEL CONSUMO SAP
# =====================================================

st.markdown("### 📈 Actualización del consumo SAP")

st.markdown("""
<div class="upload-card">
    <h3>Exportación de movimientos SAP</h3>
    <p>
        Archivo con los movimientos de consumo de las tres plantas.
        El sistema identificará los centros E002, E024 y E026.
    </p>
    <p><b>Destino:</b> data/Consumo_SAP/consumo_sap.xlsx</p>
</div>
""", unsafe_allow_html=True)


with st.form("form_consumo"):

    archivo_consumo = st.file_uploader(
        "Seleccionar archivo de consumo SAP",
        type=["xlsx", "xlsm"],
        key="archivo_consumo"
    )

    actualizar_consumo = st.form_submit_button(
        "Actualizar consumo SAP",
        use_container_width=True
    )


if actualizar_consumo:

    if archivo_consumo is None:

        st.warning("Debes seleccionar el archivo de consumo SAP.")

    else:

        exito, resultado = guardar_archivo(
            archivo_consumo,
            "data/Consumo_SAP/consumo_sap.xlsx",
            "Actualización de movimientos de consumo SAP"
        )

        if exito:

            st.success(
                "Archivo de consumo SAP guardado correctamente."
            )

        else:

            st.error(
                f"Error al guardar consumo SAP: {resultado}"
            )


st.divider()


# =====================================================
# 9. CARGA DE ÓRDENES DE COMPRA
# =====================================================

st.markdown("### 💰 Actualización de órdenes de compra")

st.markdown("""
<div class="upload-card">
    <h3>Exportación de órdenes de compra</h3>
    <p>
        Archivo con el detalle de las órdenes de compra,
        fechas, materiales, proveedores, moneda e importes.
    </p>
    <p><b>Destino:</b> data/Ordenes_Compra/ordenes_compra.xlsx</p>
</div>
""", unsafe_allow_html=True)


with st.form("form_ordenes"):

    archivo_ordenes = st.file_uploader(
        "Seleccionar archivo de órdenes de compra",
        type=["xlsx", "xlsm"],
        key="archivo_ordenes"
    )

    actualizar_ordenes = st.form_submit_button(
        "Actualizar órdenes de compra",
        use_container_width=True
    )


if actualizar_ordenes:

    if archivo_ordenes is None:

        st.warning("Debes seleccionar el archivo de órdenes de compra.")

    else:

        exito, resultado = guardar_archivo(
            archivo_ordenes,
            "data/Ordenes_Compra/ordenes_compra.xlsx",
            "Actualización de órdenes de compra"
        )

        if exito:

            st.success(
                "Archivo de órdenes de compra guardado correctamente."
            )

        else:

            st.error(
                f"Error al guardar órdenes de compra: {resultado}"
            )


# =====================================================
# 10. INFORMACIÓN FINAL
# =====================================================

st.divider()

st.markdown("### Información del almacenamiento")

st.info("""
Los archivos se almacenan en el repositorio de GitHub.

Cada actualización reemplaza la versión anterior del archivo
correspondiente. Las demás personas que utilicen el dashboard
podrán consultar la última versión disponible.
""")

st.caption(
    "Dashboard de Control Interno de MMPP | Administración"
)

