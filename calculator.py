import streamlit as st
import pandas as pd

def get_proveedor_data(cuit: str, df_completo: pd.DataFrame):
    """
    Busca la Razón Social y las tasas asociadas a un CUIT dentro del DataFrame
    completo que resulta del merge de asignación y tasas.
    """
    
    data_proveedor = df_completo[df_completo['CUIT'] == cuit]
    
    if data_proveedor.empty:
        return None, None
        
    razon_social = data_proveedor['Razón Social'].iloc[0]
    
    # Devolver TODAS las columnas necesarias para el cálculo, eliminando duplicados
    tasas_aplicables = data_proveedor[['ID_Tasas', 'Codigo', 'Concepto', 'Porcentaje', 'Base_Calculo', 'Porcentaje_IVA', 'MNI']]
    tasas_aplicables = tasas_aplicables.drop_duplicates().reset_index(drop=True)
    
    return razon_social, tasas_aplicables


def calculate_retention_amount(row, base_gravada, iva_monto, is_first_payment):
    """
    Calcula el monto de la retención aplicando la lógica de MNI
    (Mínimo No Imponible), la cual solo se aplica si es el primer pago del periodo fiscal.
    """
    
    porcentaje = row['Porcentaje']
    base_calculo = row['Base_Calculo']
    mni = row['MNI']
    
    base_imponible_inicial = 0.0
    
    # 1. Determinar la base imponible inicial para esta retención según Base_Calculo
    if base_calculo == 'TOTAL_FACTURA':
        base_imponible_inicial = base_gravada + iva_monto
    elif base_calculo == 'NETO_IVA':
        base_imponible_inicial = base_gravada
    elif base_calculo == 'SOLO_IVA':
        base_imponible_inicial = iva_monto
    else:
        # En caso de Base_Calculo desconocida
        return 0.0, "Base de cálculo desconocida", 0.0, 0.0

    # 2. Aplicar Mínimo No Imponible (MNI) - Lógica de DESCUENTO
    base_sujeta_a_retencion = base_imponible_inicial 
    estado = "Cálculo normal (Sin MNI o MNI no aplica)"

    if is_first_payment and mni > 0:
        if base_imponible_inicial > mni:
            base_sujeta_a_retencion = base_imponible_inicial - mni
            estado = f"MNI (${mni:,.2f}) descontado"
        else:
            return 0.0, "MNI no superado (Retención 0)", base_imponible_inicial, 0.0
    elif not is_first_payment and mni > 0:
        base_sujeta_a_retencion = base_imponible_inicial
        estado = "MNI Omitido (No es Primer Pago)"
        
    # 3. Calcular el monto de la retención sobre la base sujeta a retención
    monto_retenido = base_sujeta_a_retencion * porcentaje
    
    return monto_retenido, estado, base_imponible_inicial, base_sujeta_a_retencion 


def add_predefined_tax(selected_id, df_tasas_full):
    """
    Añade una tasa predefinida completa a la lista de 'extra_tasas' en st.session_state.
    """
    # Verificar si el estado de sesión existe (necesario cuando se usa fuera de app.py)
    if 'extra_tasas' not in st.session_state:
        st.session_state['extra_tasas'] = pd.DataFrame(columns=df_tasas_full.columns.tolist())

    if selected_id:
        new_tax_data = df_tasas_full[df_tasas_full['ID_Tasas'] == selected_id].copy()
        if not new_tax_data.empty:
            new_tax_data = new_tax_data.iloc[0]
            # Usar un ID único temporal para las tasas extra añadidas
            unique_id = f"EXTRA_{new_tax_data['ID_Tasas']}_{len(st.session_state['extra_tasas'])}"
            new_tax_data['ID_Tasas'] = unique_id
            new_row_df = pd.DataFrame([new_tax_data])
            # Concatenar a la lista de tasas extra en session_state
            st.session_state['extra_tasas'] = pd.concat([st.session_state['extra_tasas'], new_row_df], ignore_index=True)
            st.success(f"Tasa '{new_tax_data['Concepto']}' añadida correctamente. 🎉")