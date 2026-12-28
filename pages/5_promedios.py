# ============================================================
# 18. ANÁLISIS DE CONSUMO
# ============================================================

st.markdown("## 📊 Consumo mensual")

if not consumo_material.empty:

    unidades = sorted(
        consumo_material["Unidad"].dropna().unique().tolist()
    )

    if len(unidades) > 1:

        unidad = st.selectbox(
            "Unidad de medida",
            unidades,
            key="unidad_consumo_promedios"
        )

    else:
        unidad = unidades[0] if unidades else "Sin unidad"

    consumo_material = consumo_material[
        consumo_material["Unidad"] == unidad
    ].copy()

    # Selección de año
    anios_disponibles = sorted(
        consumo_material["Fecha"].dt.year.unique().tolist()
    )

    anio = st.selectbox(
        "Seleccionar año",
        anios_disponibles,
        index=len(anios_disponibles) - 1,
        key="anio_consumo_promedios"
    )

    # Filtrar año seleccionado
    consumo_anio = consumo_material[
        consumo_material["Fecha"].dt.year == anio
    ].copy()

    # Agrupar consumo real por mes
    consumo_mensual = (
        consumo_anio
        .groupby(consumo_anio["Fecha"].dt.month)["Cantidad SAP"]
        .sum()
        .reindex(range(1, 13), fill_value=0)
    )

    # Convertir signo SAP a consumo positivo
    consumo_mensual = -consumo_mensual

    # Tabla anual
    tabla_anual = pd.DataFrame({
        "Mes": [MESES[m] for m in range(1, 13)],
        "Consumo real": [
            consumo_mensual.loc[m]
            for m in range(1, 13)
        ]
    })

    st.markdown(f"### Consumo mensual real - {anio}")

    tabla_mostrar = tabla_anual.copy()

    tabla_mostrar["Consumo real"] = (
        tabla_mostrar["Consumo real"].apply(
            lambda x: formato_numero(x) + f" {unidad}"
        )
    )

    st.dataframe(
        tabla_mostrar,
        use_container_width=True,
        hide_index=True
    )

    # Selección de período
    st.markdown("### Análisis de período")

    col1, col2 = st.columns(2)

    meses_opciones = list(MESES.values())

    with col1:
        mes_inicio = st.selectbox(
            "Mes inicial",
            meses_opciones,
            index=0,
            key="mes_inicio_promedios"
        )

    with col2:
        mes_fin = st.selectbox(
            "Mes final",
            meses_opciones,
            index=11,
            key="mes_fin_promedios"
        )

    numero_inicio = meses_opciones.index(mes_inicio) + 1
    numero_fin = meses_opciones.index(mes_fin) + 1

    if numero_inicio > numero_fin:

        st.error(
            "El mes inicial no puede ser posterior al mes final."
        )

    else:

        meses_periodo = list(
            range(numero_inicio, numero_fin + 1)
        )

        consumo_periodo = consumo_mensual.loc[
            meses_periodo
        ]

        total_periodo = consumo_periodo.sum()

        promedio_periodo = (
            total_periodo / len(meses_periodo)
        )

        # Tabla del período
        tabla_periodo = pd.DataFrame({
            "Mes": [MESES[m] for m in meses_periodo],
            "Consumo real": [
                consumo_periodo.loc[m]
                for m in meses_periodo
            ]
        })

        tabla_periodo["Consumo real"] = (
            tabla_periodo["Consumo real"].apply(
                lambda x: formato_numero(x) + f" {unidad}"
            )
        )

        st.dataframe(
            tabla_periodo,
            use_container_width=True,
            hide_index=True
        )

        # Indicadores
        c1, c2, c3 = st.columns(3)

        c1.metric(
            "Consumo total del período",
            f"{formato_numero(total_periodo)} {unidad}"
        )

        c2.metric(
            "Promedio mensual",
            f"{formato_numero(promedio_periodo)} {unidad}"
        )

        c3.metric(
            "Meses considerados",
            len(meses_periodo)
        )

        st.caption(
            "El promedio considera todos los meses del período "
            "seleccionado, incluyendo los meses sin movimientos "
            "SAP, cuyo consumo se contabiliza como cero."
        )

else:

    st.info(
        "No existen movimientos de consumo para esta materia prima."
    )
    
