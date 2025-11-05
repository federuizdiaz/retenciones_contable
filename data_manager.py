import streamlit as st
import pandas as pd
import sqlite3
import json
from io import BytesIO

DB_NAME = 'retenciones_historial.db'

# Conexión global a la DB
conn = None

def init_db():
    """Inicializa la conexión y crea la tabla de historial si no existe."""
    global conn
    try:
        conn = sqlite3.connect(DB_NAME)
        cursor = conn.cursor()
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS historial (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                expediente TEXT NOT NULL,
                fecha DATE NOT NULL,
                cuit TEXT NOT NULL,
                razon_social TEXT NOT NULL,
                total_factura REAL,
                total_retenido REAL,
                monto_pagar REAL,
                detalle_json TEXT
            )
        ''')
        conn.commit()
        return conn
    except Exception as e:
        st.error(f"❌ Error al inicializar la base de datos: {e}")
        return None

@st.cache_data
def load_data():
    """Carga los datos de las tablas 'tasas' y 'asignacion' desde archivos Excel."""
    try:
        df_tasas = pd.read_excel("tasas.xlsx")
        df_asignacion = pd.read_excel("asignacion.xlsx", dtype={'CUIT': str})
        
        df_completo = pd.merge(
            df_asignacion, 
            df_tasas, 
            left_on='ID_Tasa', 
            right_on='ID_Tasas', 
            how='left'
        )
        df_completo['CUIT'] = df_completo['CUIT'].str.strip()
        df_completo['Razón Social'] = df_completo['Razón Social'].str.strip()
        
        return df_tasas, df_asignacion, df_completo
        
    except FileNotFoundError as e:
        st.error(f"❌ Error al cargar los archivos: Uno o ambos archivos Excel ('tasas.xlsx', 'asignacion.xlsx') no se encuentran. Por favor, verifica la ubicación.")
        st.stop()
    except Exception as e:
        st.error(f"❌ Ocurrió un error al procesar los datos: {e}")
        st.stop()

def save_retention_record(expediente, fecha, cuit, razon_social, total_factura, total_retenido, monto_pagar, detalle_df):
    """Guarda un registro de retención en la base de datos."""
    if conn is None:
        return False
        
    detalle_json = detalle_df.to_json(orient='records')
    
    try:
        cursor = conn.cursor()
        cursor.execute('''
            INSERT INTO historial (expediente, fecha, cuit, razon_social, total_factura, total_retenido, monto_pagar, detalle_json)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        ''', (expediente, fecha, cuit, razon_social, total_factura, total_retenido, monto_pagar, detalle_json))
        conn.commit()
        return True
    except Exception as e:
        st.error(f"❌ Error al guardar el registro: {e}")
        return False

def get_historial():
    """Consulta y devuelve todos los registros del historial, incluyendo el detalle_json."""
    if conn is None:
        return pd.DataFrame()
    
    try:
        query = "SELECT id, expediente, fecha, razon_social, cuit, total_factura, total_retenido, monto_pagar, detalle_json FROM historial ORDER BY fecha DESC, id DESC"
        df = pd.read_sql_query(query, conn)
        return df
    except Exception as e:
        st.error(f"❌ Error al consultar el historial: {e}")
        return pd.DataFrame()

def get_record_by_id(record_id):
    """Obtiene un registro específico por su ID."""
    if conn is None:
        return None
    try:
        query = f"SELECT * FROM historial WHERE id = {record_id}"
        df = pd.read_sql_query(query, conn)
        return df.iloc[0] if not df.empty else None
    except Exception as e:
        st.error(f"❌ Error al buscar el registro: {e}")
        return None

def delete_all_history():
    """Elimina todos los registros de la tabla historial."""
    global conn
    if conn is None:
        return False
    
    try:
        cursor = conn.cursor()
        # Usamos DELETE FROM sin WHERE para vaciar toda la tabla.
        cursor.execute("DELETE FROM historial")
        # Reiniciar el contador AUTOINCREMENT para que el ID vuelva a empezar en 1
        cursor.execute("UPDATE sqlite_sequence SET seq = 0 WHERE name = 'historial'")
        conn.commit()
        return True
    except Exception as e:
        st.error(f"❌ Error al vaciar el historial: {e}")
        return False