import streamlit as st
import pandas as pd
from datetime import datetime

# Importar funciones de los módulos
from data_manager import init_db, load_data, save_retention_record, get_historial, get_record_by_id, delete_all_history 
from calculator import get_proveedor_data, calculate_retention_amount, add_predefined_tax 

# --- 1. CONFIGURACIÓN INICIAL Y DE CONEXIÓN ---
st.set_page_config(
    page_title="Calculadora de Retenciones 📊💰",
    layout="centered",
    initial_sidebar_state="auto"
)

# Inicializar la DB (la conexión global se maneja dentro de data_manager)
conn = init_db()

# Cargar los datos de Excel una sola vez
df_tasas, df_asignacion, df_completo = load_data()

# Inicializar estados de sesión
if 'manual_tasas' not in st.session_state:
    st.session_state['manual_tasas'] = []
if 'extra_tasas' not in st.session_state:
    st.session_state['extra_tasas'] = pd.DataFrame(columns=df_tasas.columns.tolist())
if 'selected_record_id' not in st.session_state:
    st.session_state['selected_record_id'] = None

# 🔽 BARRA LATERAL (SIDEBAR) PARA MENÚ Y DATOS CARGADOS 🔽
with st.sidebar:
    st.header("Menú Principal 🧭")
    
    # SELECCIÓN DEL MODO DE CÁLCULO
    modo_seleccionado = st.selectbox(
        "Seleccione la Sección:",
        ("Cálculo Simple", "Historial de Registros", "Cálculo Desglosado", "Configuración")
    )

    st.markdown("---")
    st.header("Datos Cargados 📚")

    with st.expander("Tabla de Tasas (`tasas.xlsx`)", expanded=False):
        st.caption("Detalle de las alícuotas y MNI.")
        st.dataframe(df_tasas, use_container_width=True)
    
    with st.expander("Tabla de Asignación (`asignacion.xlsx`)", expanded=False):
        st.caption("Mapeo CUIT ➡️ ID_Tasa.")
        st.dataframe(df_asignacion, use_container_width=True)

    st.markdown("---")
    st.info("Estos datos se cargan desde los archivos Excel al iniciar la aplicación.")

# 🔼 FIN BARRA LATERAL 🔼

st.title("Calculadora de Retenciones 📊💰")
st.markdown("---")

# Mostrar el título de la sección actual
st.header(modo_seleccionado)
st.markdown("---")

# --- LÓGICA CONDICIONAL PRINCIPAL (Cálculo Simple) ---

if modo_seleccionado == "Cálculo Simple":
    
    # --- 1. LÓGICA DE SELECCIÓN DE PROVEEDOR (MOVIMIENTO AL INICIO) ---

    df_proveedores_unicos = df_completo[['CUIT', 'Razón Social']].drop_duplicates()
    df_proveedores_unicos['Proveedor'] = df_proveedores_unicos['CUIT'] + ' - ' + df_proveedores_unicos['Razón Social']
    opciones_cuit_rs = ["Seleccione un Proveedor (CUIT o Razón Social)"] + df_proveedores_unicos['Proveedor'].sort_values().tolist()
    cuit_rs_selected = st.selectbox(
        "1. Seleccione o Busque el Proveedor por CUIT o Razón Social:",
        options=opciones_cuit_rs,
        index=0
    )
    cuit_input = None
    razon_social = None
    if cuit_rs_selected != "Seleccione un Proveedor (CUIT o Razón Social)":
        cuit_input = cuit_rs_selected.split(' - ')[0].strip()

    if cuit_input and len(cuit_input) == 11 and cuit_input.isdigit():
        razon_social, tasas_aplicables_raw = get_proveedor_data(cuit_input, df_completo)
        
        if razon_social:
            st.subheader(f"2. Proveedor Encontrado ✅")
            st.info(f"**CUIT:** **{cuit_input}** | **Razón Social:** **{razon_social}**")
            st.markdown("---")
            
            # --- 3. SECCIÓN DE DATOS DE LA FACTURA (MOVIMIENTO AL SEGUNDO LUGAR) --- 
            st.subheader("3. Datos de la Factura y Montos 🧾")
            
            col_exp, col_date = st.columns(2)
            expediente_input = col_exp.text_input("Número de Expediente:", key="expediente_input_calc_simple")
            fecha_input = col_date.date_input("Fecha del Registro:", value=datetime.today().date(), key="fecha_input_calc_simple")

            is_first_payment = st.checkbox(
                "¿Es el **Primer Pago** del Periodo Fiscal? (Aplica MNI)", 
                value=True, 
                key="is_first_payment_check"
            )
            
            col1, col2 = st.columns(2)
            with col1:
                total_factura = st.number_input(
                    "Monto TOTAL de la Factura (Neto + IVA):", 
                    min_value=0.0, 
                    value=0.00, 
                    format="%.2f",
                    step=100.00,
                    key="total_factura_input"
                )
            with col2:
                iva_porcentaje = st.selectbox(
                    "Porcentaje de IVA Aplicable:",
                    options=[21.0, 10.5, 0.0], 
                    index=0,
                    format_func=lambda x: f"{x}%",
                    key="iva_porcentaje_input"
                )
            
            # Lógica para desdoblar Neto e IVA
            if iva_porcentaje > 0:
                base_gravada = total_factura / (1 + (iva_porcentaje / 100))
                iva_monto = total_factura - base_gravada
            else:
                base_gravada = total_factura
                iva_monto = 0.0
            
            # Mostrar métricas clave *si hay un monto cargado*
            if total_factura > 0:
                st.metric(label="Monto Neto Gravado (Base Imponible)", value=f"$ {base_gravada:,.2f}")
                st.metric(label="Monto del IVA Desglosado", value=f"$ {iva_monto:,.2f}")
            
            st.markdown("---")

            # Inicializar variables
            tasas_seleccionadas_indices = []
            monto_total_retenido = 0.0
            monto_a_pagar = 0.0
            df_calculo = pd.DataFrame()
            
            # --- FUNCIÓN AUXILIAR PARA CALCULAR Y MOSTRAR RESULTADOS (SIN CAMBIOS) ---
            def calcular_retencion_y_mostrar(df_tasas_input, base_gravada, iva_monto, is_first_payment):
                """Calcula la retención para un DataFrame de tasas y devuelve los resultados."""
                resultados_calc = []
                monto_retenido_parcial = 0.0
                
                if base_gravada + iva_monto > 0:
                    for index, row in df_tasas_input.iterrows():
                        monto_retenido, estado_mni, base_imponible_inicial, base_sujeta_a_retencion = calculate_retention_amount(
                            row, base_gravada, iva_monto, is_first_payment
                        )
                        
                        resultados_calc.append({
                            'Índice': index, # Índice original para referencia
                            'Código': row['Codigo'],
                            'Concepto': row['Concepto'],
                            'Alícuota': f"{row['Porcentaje']*100:.3f}%",
                            'Base_Calculo': row['Base_Calculo'], 
                            'MNI_Configurado': row['MNI'], 
                            'Base_Sujeta_Retencion': base_sujeta_a_retencion, 
                            'Estado_MNI': estado_mni,
                            'Monto Retenido': monto_retenido
                        })
                        monto_retenido_parcial += monto_retenido
                
                return pd.DataFrame(resultados_calc), monto_retenido_parcial


            # --- BLOQUE DE TASAS APLICABLES CON CHECKBOXES (Punto 4) ---
            st.subheader("4. Tasas Aplicables al Proveedor y Cálculo Previo")
            
            # Si el monto de la factura es 0, mostramos una advertencia
            if total_factura <= 0:
                 st.warning("⚠️ Ingrese un **Monto TOTAL de la Factura** mayor a $0 en el punto 3 para ver el cálculo previo de retenciones.")


            with st.expander("Listado de Tasas Predefinidas 📑 (Tildar las que correspondan)", expanded=True):
                
                if tasas_aplicables_raw.empty:
                    st.info(f"El CUIT **{cuit_input}** no tiene tasas predefinidas asignadas en `asignacion.xlsx`.")
                    tasas_aplicables = pd.DataFrame()
                else:
                    # 1. Realizar el cálculo previo para todas las tasas asignadas
                    df_calculo_previo_raw, _ = calcular_retencion_y_mostrar(
                        tasas_aplicables_raw, base_gravada, iva_monto, is_first_payment
                    )
                    
                    # 2. Merge de la info de las tasas con el cálculo previo
                    df_tasas_visual = tasas_aplicables_raw.copy()
                    # Mapear 'ID_Tasas' a 'Índice' para el merge
                    df_calculo_previo_raw['ID_Tasas_Match'] = tasas_aplicables_raw.loc[df_calculo_previo_raw['Índice']]['ID_Tasas'].values
                    df_tasas_visual = pd.merge(
                        df_tasas_visual,
                        df_calculo_previo_raw[['ID_Tasas_Match', 'Monto Retenido', 'Estado_MNI']],
                        left_on='ID_Tasas',
                        right_on='ID_Tasas_Match',
                        how='left'
                    ).drop(columns=['ID_Tasas_Match']).fillna({'Monto Retenido': 0.0})
                    
                    # Crear las columnas de la tabla para las tasas
                    cols_tasas = st.columns([1, 3, 1.5, 2, 2, 2])
                    cols_tasas[0].markdown("**Aplicar**")
                    cols_tasas[1].markdown("**Concepto**")
                    cols_tasas[2].markdown("**Alícuota**")
                    cols_tasas[3].markdown("**Base Cálculo**")
                    cols_tasas[4].markdown("**MNI (Estado)**")
                    cols_tasas[5].markdown("**Monto Retenido**") # Columna de cálculo previo
                    st.markdown("---")
                    
                    checkbox_prefix = f"tasa_check_{cuit_input}_"

                    for i, row in df_tasas_visual.iterrows():
                        
                        concepto_display = f"**{row['Codigo']}** - {row['Concepto']}"
                        alicuota_display = f"{row['Porcentaje']*100:.3f}%"
                        mni_info = f"${row['MNI']:,.2f}" if row['MNI'] > 0 else "N/A"
                        monto_retenido_display = f"${row['Monto Retenido']:,.2f}"
                        
                        checkbox_key = f"{checkbox_prefix}{row['ID_Tasas']}_{i}" 
                        default_value = st.session_state.get(checkbox_key, True) 
                        
                        col_i = st.columns([1, 3, 1.5, 2, 2, 2])
                        
                        is_checked = col_i[0].checkbox(
                            label="",
                            value=default_value, 
                            key=checkbox_key
                        )
                        
                        col_i[1].markdown(concepto_display)
                        col_i[2].markdown(alicuota_display)
                        col_i[3].markdown(row['Base_Calculo'])
                        
                        # Mostrar el estado del MNI
                        estado_mni = row['Estado_MNI']
                        if estado_mni == "MNI no superado (Retención 0)":
                             col_i[4].markdown(f"~~{mni_info}~~ (❌ {estado_mni})")
                             col_i[5].markdown(f"**{monto_retenido_display}**")
                        elif row['MNI'] > 0:
                             col_i[4].markdown(f"{mni_info} ({estado_mni})")
                             col_i[5].markdown(f"**{monto_retenido_display}**")
                        else:
                             col_i[4].markdown(mni_info)
                             col_i[5].markdown(f"**{monto_retenido_display}**")
                        
                        
                        if is_checked:
                            tasas_seleccionadas_indices.append(i)
                    
                    tasas_aplicables = tasas_aplicables_raw.loc[tasas_seleccionadas_indices].reset_index(drop=True)
                    
                    if tasas_aplicables.empty:
                        st.warning("⚠️ No hay tasas predefinidas seleccionadas para el cálculo del proveedor.")

            # --- BLOQUE DE TASAS ADICIONALES (Punto 4.1) ---
            st.markdown("---")
            st.subheader("4.1. ➕ Añadir Tasas Adicionales")
            
            # --- Lógica de Tasas Adicionales (Sin cambios, se mantiene la posición) ---
            
            with st.expander("Añadir Tasa de la Base de Datos (Otras Tasas)", expanded=False):
                st.caption("Seleccione una tasa de la tabla general (`tasas.xlsx`) para añadirla al cálculo.")
                
                tasas_options = ["Seleccione una Tasa..."]
                tasas_map = {}
                for idx, row in df_tasas.iterrows():
                    display_name = f"[{row['Codigo']}] {row['Concepto']} ({row['Porcentaje']*100:.2f}%) - Base: {row['Base_Calculo']}"
                    tasas_options.append(display_name)
                    tasas_map[display_name] = row['ID_Tasas']
                
                col_sel, col_btn = st.columns([4, 1])

                selected_display = col_sel.selectbox(
                    "Tasa a Añadir:",
                    options=tasas_options,
                    index=0,
                    key="select_extra_predefined_tax"
                )
                
                selected_id_to_add = tasas_map.get(selected_display)
                
                if col_btn.button("Añadir Seleccionada", key="add_predefined_tax_button", disabled=(selected_id_to_add is None)):
                    add_predefined_tax(selected_id_to_add, df_tasas)
                    st.rerun()

            with st.expander("Ingresar Tasa Manual (Concepto y Alícuota)", expanded=False):
                with st.form("form_add_manual_tax", clear_on_submit=True):
                    
                    st.caption("Ingrese los datos de la retención adicional. El MNI actúa por descuento.")
                    
                    col_m1, col_m2, col_m3 = st.columns([4, 2, 2])
                    
                    with col_m1:
                        manual_concepto = st.text_input("Concepto / Descripción:", key="manual_concepto_input")
                    with col_m2:
                        manual_porcentaje_raw = st.number_input("Alícuota (%)", min_value=0.0, max_value=100.0, value=2.0, format="%.2f", key="manual_porcentaje_input")
                    with col_m3:
                        manual_base = st.selectbox("Base de Cálculo", options=['NETO_IVA', 'TOTAL_FACTURA', 'SOLO_IVA'], key="manual_base_input")
                    
                    manual_mni = st.number_input("MNI (Mínimo No Imponible) $", min_value=0.0, value=0.0, format="%.2f", step=100.0, key="manual_mni_input")
                    
                    submitted = st.form_submit_button("Añadir Tasa ➕")

                    if submitted:
                        if manual_concepto:
                            new_row = {
                                'Codigo': 'MANUAL',
                                'Concepto': manual_concepto,
                                'Porcentaje': manual_porcentaje_raw / 100,
                                'Base_Calculo': manual_base,
                                'Porcentaje_IVA': 0.0, 
                                'MNI': manual_mni,
                                'ID_Tasas': f"MANUAL_{len(st.session_state['manual_tasas'])}" 
                            }
                            st.session_state['manual_tasas'].append(new_row)
                            st.success(f"Tasa '{manual_concepto}' añadida correctamente. 🎉")
                        else:
                            st.error("Debe ingresar un Concepto.")

            # --- MOSTRAR Y COMBINAR TODAS LAS TASAS ADICIONALES ---
            
            cols_calc_adicionales = ['Codigo', 'Concepto', 'Porcentaje', 'Base_Calculo', 'Porcentaje_IVA', 'MNI']
            
            if st.session_state['manual_tasas']:
                df_adicionales_manual = pd.DataFrame(st.session_state['manual_tasas'])
            else:
                df_adicionales_manual = pd.DataFrame(columns=cols_calc_adicionales)

            df_adicionales_extra_view = st.session_state['extra_tasas'][['Codigo', 'Concepto', 'Porcentaje', 'Base_Calculo', 'MNI']].copy()
            
            df_adicionales_view = pd.concat([df_adicionales_manual[['Codigo', 'Concepto', 'Porcentaje', 'Base_Calculo', 'MNI']], df_adicionales_extra_view], ignore_index=True)
            
            # --- CÁLCULO PREVIO DE LAS TASAS ADICIONALES PARA LA VISUALIZACIÓN ---
            
            df_manual_calc_full = pd.DataFrame(st.session_state['manual_tasas'])
            df_manual_calc_final = df_manual_calc_full.reindex(columns=cols_calc_adicionales).fillna({'Porcentaje_IVA': 0.0})
            
            df_extra_calc_final = st.session_state['extra_tasas'].reindex(columns=cols_calc_adicionales).fillna({'Porcentaje_IVA': 0.0})
            
            # Combinar tasas adicionales (manuales + extra) para el cálculo
            df_adicionales_para_calc = pd.concat([df_manual_calc_final, df_extra_calc_final], ignore_index=True)
            
            if not df_adicionales_para_calc.empty:
                df_adicionales_calc_result, monto_retenido_adicional = calcular_retencion_y_mostrar(
                    df_adicionales_para_calc, base_gravada, iva_monto, is_first_payment
                )
                
                st.markdown("##### 📝 Tasas Adicionales Añadidas:")
                
                # Mergear para mostrar el monto retenido en la tabla de adicionales
                df_adicionales_display = df_adicionales_view.copy()
                df_adicionales_display = df_adicionales_display.reset_index().rename(columns={'index': 'Índice'})
                df_adicionales_calc_result = df_adicionales_calc_result.rename(columns={'Monto Retenido': 'Monto Retenido Adicional'})
                
                df_adicionales_display = pd.merge(
                    df_adicionales_display,
                    df_adicionales_calc_result[['Índice', 'Monto Retenido Adicional', 'Estado_MNI']],
                    on='Índice',
                    how='left'
                ).drop(columns=['Índice']).fillna({'Monto Retenido Adicional': 0.0})
                
                df_adicionales_display['Porcentaje'] = (df_adicionales_display['Porcentaje'] * 100).map('{:.3f}%'.format)
                df_adicionales_display['MNI'] = df_adicionales_display['MNI'].map(lambda x: f"${x:,.2f}")
                df_adicionales_display['Monto Retenido Adicional'] = df_adicionales_display['Monto Retenido Adicional'].map('${:,.2f}'.format)

                st.dataframe(
                    df_adicionales_display[['Codigo', 'Concepto', 'Porcentaje', 'Base_Calculo', 'MNI', 'Monto Retenido Adicional', 'Estado_MNI']], 
                    hide_index=True, 
                    use_container_width=True
                )

                col_clean_man, col_clean_extra = st.columns(2)
                
                if col_clean_man.button("Limpiar Tasas Manuales (Concepto, %)", key="clean_manual_btn"):
                    st.session_state['manual_tasas'] = []
                    st.rerun()
                
                if col_clean_extra.button("Limpiar Tasas Predef. Adicionales", key="clean_extra_btn"):
                    st.session_state['extra_tasas'] = pd.DataFrame(columns=df_tasas.columns.tolist()) 
                    st.rerun()
            
            # --- CONCATENACIÓN FINAL PARA EL CÁLCULO COMPLETO (Punto 5) ---
            
            # Preparar la lista de DataFrames no vacíos para la concatenación
            dataframes_to_concat = []
            if not tasas_aplicables.empty:
                dataframes_to_concat.append(tasas_aplicables)
            if not df_manual_calc_final.empty:
                dataframes_to_concat.append(df_manual_calc_final)
            if not df_extra_calc_final.empty:
                dataframes_to_concat.append(df_extra_calc_final)
                
            # Realizar la concatenación de forma segura
            if dataframes_to_concat:
                tasas_a_calcular = pd.concat(dataframes_to_concat, ignore_index=True)
            else:
                tasas_a_calcular = pd.DataFrame(columns=cols_calc_adicionales)
            
            st.markdown("---")

            # --- CÁLCULO FINAL Y RESULTADOS (Punto 5) ---
            st.subheader("5. Resumen del Cálculo y Montos Finales 🎯")
            
            if not tasas_a_calcular.empty and total_factura > 0:
                
                df_calculo_final_completo, monto_total_retenido = calcular_retencion_y_mostrar(
                    tasas_a_calcular, base_gravada, iva_monto, is_first_payment
                )
                
                df_calculo = df_calculo_final_completo.drop(columns=['Índice']).copy() # DataFrame final para guardar
                monto_a_pagar = total_factura - monto_total_retenido
                
                # 2. ADICIONAR LAS FILAS DE RESUMEN PARA LA VISUALIZACIÓN
                df_calculo_display = df_calculo[['Código', 'Concepto', 'Monto Retenido']].copy()
                
                # Adicionar totales
                df_calculo_display.loc[len(df_calculo_display)] = {
                    'Código': 'TOTAL',
                    'Concepto': '**MONTO TOTAL DE RETENCIONES** 💰',
                    'Monto Retenido': monto_total_retenido
                }
                df_calculo_display.loc[len(df_calculo_display)] = {
                    'Código': 'NETO',
                    'Concepto': '**MONTO NETO A PAGAR** ✅',
                    'Monto Retenido': monto_a_pagar
                }
                
                # 3. MOSTRAR LA TABLA CON FORMATO
                st.success("Resultados del Cálculo:")
                
                def highlight_totals(s):
                    if s['Código'] in ['TOTAL', 'NETO']:
                        return ['background-color: #d1e7dd; font-weight: bold'] * len(s)
                    return [''] * len(s)

                cols_a_mostrar = ['Código', 'Concepto', 'Monto Retenido']
                
                st.dataframe(
                    df_calculo_display[cols_a_mostrar]
                        .style.apply(highlight_totals, axis=1)
                        .format({
                            'Monto Retenido': '$ {:,.2f}'
                        }),
                    hide_index=True,
                    use_container_width=True
                )
                
            else:
                 st.warning("Ingrese un monto de factura mayor a $0 y/o seleccione al menos una tasa para ver el resultado final. 👆")
            
            
            # --- BLOQUE DE GUARDADO (Punto 6) ---
            st.markdown("---")
            st.subheader("6. Guardar Registro en Historial 💾")
            
            if total_factura > 0 and monto_total_retenido >= 0 and not df_calculo.empty:
                # El botón ya no está en un st.form
                if st.button("GUARDAR EN HISTORIAL ✅", type="primary", use_container_width=True):
                    if expediente_input:
                        success = save_retention_record(
                            expediente=expediente_input,
                            fecha=fecha_input.strftime('%Y-%m-%d'),
                            cuit=cuit_input,
                            razon_social=razon_social,
                            total_factura=total_factura,
                            total_retenido=monto_total_retenido,
                            monto_pagar=monto_a_pagar,
                            detalle_df=df_calculo 
                        )
                        
                        if success:
                            st.success(f"Registro del Expediente **{expediente_input}** guardado con éxito. 🎉")
                        else:
                            st.error("Fallo al guardar el registro en la base de datos.")
                    else:
                        st.error("El número de Expediente es obligatorio para guardar el registro. (Ver punto 3) 👆")
            else:
                st.warning("Debe realizar un cálculo válido (Monto > $0) para poder guardar el registro en el historial.")

        else:
            st.warning(f"⚠️ El CUIT **{cuit_input}** no fue encontrado en la base de datos de asignación.")

    elif cuit_rs_selected != "Seleccione un Proveedor (CUIT o Razón Social)":
        pass 
        
# ----------------------------------------------------------------------
# --- SECCIÓN: HISTORIAL DE REGISTROS (DETALLE POR ID) ---
# ----------------------------------------------------------------------

elif modo_seleccionado == "Historial de Registros":
    st.subheader("Historial de Cargas Guardadas 📚")
    
    # 💡 Sugerencia: Limpiar la selección previa
    st.session_state['selected_record_id'] = None 
    
    # Llamada a la función de consulta del módulo data_manager.py
    df_historial = get_historial()
    
    if df_historial.empty:
        st.info("Aún no hay registros guardados en el historial. 😔")
    else:
        st.info("Utilice el campo de búsqueda o el ID para encontrar registros rápidamente. 👇")
        
        # Preparar el DataFrame para la visualización con formato
        df_historial_display = df_historial.copy()
        df_historial_display['fecha'] = pd.to_datetime(df_historial_display['fecha']).dt.strftime('%d/%m/%Y')
        df_historial_display['total_factura'] = df_historial_display['total_factura'].map('${:,.2f}'.format)
        df_historial_display['total_retenido'] = df_historial_display['total_retenido'].map('${:,.2f}'.format)
        df_historial_display['monto_pagar'] = df_historial_display['monto_pagar'].map('${:,.2f}'.format)
        
        # Renombrar columnas para la visualización
        df_historial_display = df_historial_display.rename(columns={
            'id': 'ID',
            'expediente': 'Expediente',
            'fecha': 'Fecha',
            'razon_social': 'Razón Social',
            'cuit': 'CUIT',
            'total_factura': 'Monto Factura',
            'total_retenido': 'Total Retenido',
            'monto_pagar': 'Monto Neto Pagar'
        })
        
        # Columnas a mostrar en la tabla interactiva
        cols_to_show = ['ID', 'Expediente', 'Fecha', 'Razón Social', 'CUIT', 'Monto Factura', 'Total Retenido', 'Monto Neto Pagar']
        
        # 1. BÚSQUEDA GLOBAL EXPLÍCITA (Nuevo)
        search_term = st.text_input("Buscar por CUIT, Razón Social, o Expediente:", key="historial_search_input")

        if search_term:
            search_term_lower = search_term.lower()
            df_historial_filtered = df_historial_display[
                df_historial_display['CUIT'].str.lower().str.contains(search_term_lower) |
                df_historial_display['Razón Social'].str.lower().str.contains(search_term_lower) |
                df_historial_display['Expediente'].str.lower().str.contains(search_term_lower)
            ]
        else:
            df_historial_filtered = df_historial_display
            
        st.markdown("---")

        # 2. MOSTRAR LA TABLA FILTRADA
        st.dataframe(
            df_historial_filtered[cols_to_show],
            hide_index=True,
            use_container_width=True,
            column_order=cols_to_show,
            # Asegurar que el filtrado nativo sigue disponible
            column_config={
                "ID": st.column_config.Column(width="small"),
                "Fecha": st.column_config.Column(width="medium"),
                "Expediente": st.column_config.Column(width="medium"),
                "Razón Social": st.column_config.Column(width="large"),
            }
        )
        
        st.markdown("---")

        # 3. BLOQUE PARA BUSCAR DETALLE POR ID
        st.subheader("Búsqueda de Detalle por ID 🔎")
        
        col_id, col_btn = st.columns([1, 4])
        
        max_id = df_historial['id'].max()
        min_id = df_historial['id'].min() if not df_historial.empty else 1 

        selected_id = col_id.number_input(
            "Ingrese el ID del Registro:", 
            min_value=min_id, 
            max_value=max_id, 
            value=max_id, 
            step=1,
            key='detail_search_id'
        )
        
        if selected_id:
            record = get_record_by_id(selected_id)

            if record is not None:
                st.markdown("---")
                st.subheader(f"Detalle Expediente **{record['expediente']}** (ID: {record['id']})")
                st.markdown(f"**Fecha:** {pd.to_datetime(record['fecha']).strftime('%d/%m/%Y')} | **CUIT:** {record['cuit']} | **Razón Social:** {record['razon_social']}")
                
                detalle_json = record['detalle_json']
                
                try:
                    # Carga del detalle
                    df_detalle = pd.read_json(detalle_json, orient='records')
                    
                    detalle_cols = [
                        'Código', 'Concepto', 'Alícuota', 
                        'Base_Calculo', 'MNI_Configurado', 
                        'Base_Imponible_Inicial', 'Base_Sujeta_Retencion', 
                        'Estado_MNI', 'Monto Retenido'
                    ]
                    
                    available_cols = [col for col in detalle_cols if col in df_detalle.columns]
                    
                    if not available_cols:
                          st.error("No se encontraron columnas de detalle para este registro.")
                    else:
                          df_detalle_display = df_detalle[available_cols].copy() 

                          format_dict = {}
                          # Aplicar formato de moneda a las columnas numéricas relevantes
                          for col_name in ['MNI_Configurado', 'Base_Imponible_Inicial', 'Base_Sujeta_Retencion', 'Monto Retenido']:
                              if col_name in df_detalle_display.columns:
                                  format_dict[col_name] = '$ {:,.2f}'

                          st.markdown(f"**Monto Factura:** **$ {record['total_factura']:,.2f}** | **Total Retenido:** **$ {record['total_retenido']:,.2f}** | **Neto a Pagar:** **$ {record['monto_pagar']:,.2f}**")
                          st.caption("Desglose por Tasa:")
                        
                          st.dataframe(
                              df_detalle_display.style.format(format_dict),
                              hide_index=True,
                              use_container_width=True
                          )
                        
                except Exception as e:
                    st.error(f"❌ Error al cargar el detalle del expediente {record['expediente']}: {e}")
                    st.warning("El registro puede estar dañado o ser de una versión antigua.")
            else:
                st.error(f"Registro con ID **{selected_id}** no encontrado. El ID puede ser inválido o el registro fue eliminado.")

        else:
            st.warning("Ingrese un ID válido para ver el detalle del cálculo.")


# ----------------------------------------------------------------------
# --- SECCIÓN: CÁLCULO DESGLOSADO ---
# ----------------------------------------------------------------------

elif modo_seleccionado == "Cálculo Desglosado":
    st.info("🚧 Sección en proceso de desarrollo. Vuelva pronto para utilizar el Cálculo Desglosado. 🛠️")


# ----------------------------------------------------------------------
# --- SECCIÓN: CONFIGURACIÓN (NUEVA) ---
# ----------------------------------------------------------------------

elif modo_seleccionado == "Configuración": 
    st.subheader("Ajustes y Mantenimiento de la Aplicación 🛠️")
    st.markdown("---")

    st.warning("⚠️ **Zona de Peligro:** Las acciones aquí son permanentes y no se pueden deshacer.")

    with st.expander("Vaciar Historial de Registros", expanded=True):
        st.subheader("Vaciar Historial Guardado")
        st.caption("Esta acción eliminará permanentemente **TODOS** los registros guardados en la base de datos `retenciones_historial.db`.")
        
        # Campo de contraseña
        password_input = st.text_input(
            "Ingrese la Contraseña para Confirmar el Borrado:", 
            type="password", 
            key="delete_history_password"
        )
        
        BORRAR_PASSWORD = "frd" # Contraseña definida: frd
        
        # Botón condicional
        delete_button = st.button(
            "VACÍAR HISTORIAL PERMANENTEMENTE 🗑️",
            type="primary", 
            use_container_width=True,
            # El botón solo se habilita si la contraseña es correcta
            disabled=(password_input != BORRAR_PASSWORD) 
        )

        if delete_button:
            # Llamada a la nueva función de borrado
            if delete_all_history():
                st.success("🎉 ¡Historial vaciado con éxito! Todos los registros han sido eliminados.")
                # Forzar un re-run para limpiar la UI y recargar el historial si el usuario vuelve
                st.rerun() 
            else:
                st.error("Fallo al ejecutar el vaciado. Revise los logs de la base de datos.")