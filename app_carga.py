import streamlit as st
import pandas as pd
import gspread
import os

# ==========================================
# CONFIGURACIÓN DE PÁGINA Y ESTILOS
# ==========================================
st.set_page_config(
    page_title="Carga Masiva a Google Sheets",
    page_icon="📤",
    layout="centered",
    initial_sidebar_state="collapsed"
)

# Estilos personalizados (Fondo negro, texto alto contraste, rojo corporativo)
st.markdown("""
    <style>
    .stApp {
        background-color: #000000;
        color: #FFFFFF;
    }
    h1, h2, h3, p, label, .stMarkdown {
        color: #FFFFFF !important;
    }
    .stButton>button {
        background-color: #D32F2F;
        color: #FFFFFF;
        border: none;
        border-radius: 6px;
        font-weight: bold;
        width: 100%;
        padding: 0.6rem;
    }
    .stButton>button:hover {
        background-color: #B71C1C;
        color: #FFFFFF;
    }
    .stFileUploader>div>div {
        background-color: #121212;
        border: 1px dashed #D32F2F;
    }
    </style>
""", unsafe_allow_html=True)

# ==========================================
# CONFIGURACIÓN DE GOOGLE SHEETS
# ==========================================
SPREADSHEET_ID = "15e-h9tVYYb58n8rj0uVgbGBs2Xdt6RgoX_M70KBa7Sw"
NOMBRE_PESTANA = "Hoja 1"  # Cambia esto si tu pestaña tiene otro nombre

def conectar_google_sheets():
    # Si está en Streamlit Cloud, usa los Secrets; si está en tu PC, usa el archivo local
    if "gcp_service_account" in st.secrets:
        credenciales_dict = dict(st.secrets["gcp_service_account"])
        cliente = gspread.service_account_from_dict(credenciales_dict)
    elif os.path.exists("credenciales.json"):
        cliente = gspread.service_account(filename="credenciales.json")
    else:
        st.error("❌ No se encontraron las credenciales de Google.")
        st.stop()
    return cliente.open_by_key(SPREADSHEET_ID)

# ==========================================
# INTERFAZ DE USUARIO
# ==========================================
st.title("📤 Carga Masiva de Archivos Excel")
st.markdown("Selecciona uno o varios archivos `.xlsx` para consolidarlos y subirlos a la base de datos.")

archivos_subidos = st.file_uploader(
    "Arrastra aquí tus archivos Excel",
    type=["xlsx"],
    accept_multiple_files=True
)

modo_carga = st.radio(
    "¿Cómo deseas guardar los datos en Google Sheets?",
    options=[
        "Añadir debajo de los registros existentes (Recomendado)",
        "Sobrescribir y reemplazar toda la hoja"
    ],
    index=0
)

if archivos_subidos:
    st.info(f"📁 Archivos seleccionados: **{len(archivos_subidos)}**")
    
    lista_df = []
    for archivo in archivos_subidos:
        df_temp = pd.read_excel(archivo, dtype=str)
        lista_df.append(df_temp)
    
    df_consolidado = pd.concat(lista_df, ignore_index=True).fillna("")
    
    st.write(f"📊 **Total de registros listos para subir:** `{len(df_consolidado)}` filas")
    
    with st.expander("👁️ Ver vista previa de los primeros 10 registros"):
        st.dataframe(df_consolidado.head(10), use_container_width=True)

    if st.button("🚀 Subir datos a Google Sheets"):
        with st.spinner("Conectando y subiendo registros a Google Sheets..."):
            try:
                hoja_calculo = conectar_google_sheets()
                
                try:
                    pestana = hoja_calculo.worksheet(NOMBRE_PESTANA)
                except gspread.WorksheetNotFound:
                    pestana = hoja_calculo.add_worksheet(
                        title=NOMBRE_PESTANA,
                        rows=len(df_consolidado) + 100,
                        cols=len(df_consolidado.columns)
                    )

                if "Sobrescribir" in modo_carga:
                    datos_completos = [df_consolidado.columns.values.tolist()] + df_consolidado.values.tolist()
                    pestana.clear()
                    pestana.update(range_name="A1", values=datos_completos)
                    st.success(f"✅ ¡Hoja reemplazada con éxito! Se cargaron {len(df_consolidado)} registros.")
                else:
                    valores_actuales = pestana.get_all_values()
                    if not valores_actuales:
                        datos_completos = [df_consolidado.columns.values.tolist()] + df_consolidado.values.tolist()
                        pestana.update(range_name="A1", values=datos_completos)
                    else:
                        filas_nuevas = df_consolidado.values.tolist()
                        pestana.append_rows(filas_nuevas, value_input_option="USER_ENTERED")
                    
                    st.success(f"✅ ¡Se añadieron {len(df_consolidado)} registros nuevos al final de la hoja!")

            except Exception as e:
                st.error(f"❌ Ocurrió un error al subir los datos: {e}")

