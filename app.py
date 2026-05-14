import streamlit as st
import pandas as pd
import estilos 
import procesador 
from io import BytesIO

# Configuración de la página
st.set_page_config(page_title="Sistema CARGO PESCA", layout="wide")

# 1. Estética e Inicialización
estilos.aplicar_estilos()
estilos.mostrar_cabecera()

if "df_editada" not in st.session_state:
    st.session_state.df_editada = None
if "columnas_confirmadas" not in st.session_state:
    st.session_state.columnas_confirmadas = False
if "modo" not in st.session_state:
    st.session_state.modo = None

st.write("---")

# 2. Carga de Archivo
archivo = st.file_uploader("Seleccione el archivo de Excel de CARGO PESCA", type=["xlsx"])

if archivo:
    if not st.session_state.columnas_confirmadas:
        st.subheader("🛠️ Paso 1: Configurar Estructura")
        df_ref = pd.read_excel(archivo, header=None, nrows=15)
        fila_idx = st.number_input("Fila de títulos:", 0, 14, 0)
        
        if st.button("✅ Confirmar Estructura", type="primary"):
            df_cargado = pd.read_excel(archivo, skiprows=fila_idx)
            df_cargado.columns = [str(c).replace('.', '').strip().upper() for c in df_cargado.columns]
            
            # Limpieza de fecha: Solo Día/Mes/Año
            c_fecha = next((c for c in df_cargado.columns if 'FECHA' in c), None)
            if c_fecha:
                df_cargado.rename(columns={c_fecha: 'FECHA'}, inplace=True)
                df_cargado['FECHA'] = pd.to_datetime(df_cargado['FECHA'], errors='coerce')
            
            st.session_state.df_editada = df_cargado.reset_index(drop=True)
            st.session_state.columnas_confirmadas = True
            st.rerun() # Corrección de experimental_rerun
        
        st.dataframe(df_ref.style.apply(lambda x: ['background-color: #d1e7dd' if x.name == fila_idx else '' for i in x], axis=1))

# 3. Interfaz de Gestión y Reportes
if st.session_state.columnas_confirmadas and st.session_state.df_editada is not None:
    df = st.session_state.df_editada

    # --- SECCIÓN: GESTIÓN (EDITAR/ELIMINAR) ---
    st.subheader("🔍 Paso 2: Gestión y Edición")
    # ... [Mantenemos tu lógica de st.data_editor y botones de edición aquí] ...

    # --- SECCIÓN: REPORTES (MEJORADA) ---
    st.write("---")
    st.subheader("📊 Paso 3: Generar Reportes")
    
    t_data, t_stats = st.tabs(["📄 Reporte de Datos", "📉 Reporte Estadístico (Totales)"])

    with t_data:
        m_reporte = st.radio("Alcance:", ["Completo", "Filtrado por columna"], horizontal=True)
        df_final_data = df.copy()
        
        if m_reporte == "Filtrado por columna":
            c_filtro = st.selectbox("Filtrar por:", [c for c in df.columns if c != 'FECHA'])
            v_filtro = st.selectbox("Seleccione Valor:", sorted(df[c_filtro].dropna().unique().astype(str)))
            # Mostrar todas las columnas relacionadas a ese filtro
            df_final_data = df[df[c_filtro].astype(str) == v_filtro].copy()
        
        # Formatear fecha para la vista previa y descarga (Sin Hora)
        if 'FECHA' in df_final_data.columns:
            df_final_data['FECHA'] = df_final_data['FECHA'].dt.strftime('%d/%m/%Y')

        st.dataframe(df_final_data, use_container_width=True) # Mostrar tabla completa

        if st.button("🚀 Descargar Reporte de Datos"):
            buf = procesador.generar_excel_formateado(df_final_data)
            st.download_button("⬇️ Guardar Excel", buf, "reporte_pesca.xlsx")

    with t_stats:
        st.write("Cuadro de totales por fecha con formato profesional.")
        col_f1, col_f2 = st.columns(2)
        f_inicio = col_f1.date_input("Desde", df['FECHA'].min().date())
        f_fin = col_f2.date_input("Hasta", df['FECHA'].max().date())
        
        df_r = df[(df['FECHA'].dt.date >= f_inicio) & (df['FECHA'].dt.date <= f_fin)].copy()
        
        if not df_r.empty:
            df_r['FECHA_STR'] = df_r['FECHA'].dt.strftime('%d/%m/%Y')
            agg_map = {c: ('sum' if pd.api.types.is_numeric_dtype(df_r[c]) else 'count') 
                      for c in df_r.columns if c not in ['FECHA', 'FECHA_STR']}
            
            df_resumen = df_r.groupby('FECHA_STR').agg(agg_map).reset_index()
            df_resumen.rename(columns={'FECHA_STR': 'FECHA'}, inplace=True)
            
            # Fila de Total General
            f_total = {"FECHA": "TOTAL GENERAL"}
            for c in agg_map: f_total[c] = df_resumen[c].sum()
            df_completo = pd.concat([df_resumen, pd.DataFrame([f_total])], ignore_index=True)
            
            # Vista previa bonita
            st.table(df_completo) # Usamos st.table para que se vea fijo y con celdas

            if st.button("🚀 Descargar Cuadro Estadístico"):
                output = BytesIO()
                # Aplicar formato de celdas y bordes al Excel
                with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                    df_completo.to_excel(writer, index=False, sheet_name='Totales')
                    workbook = writer.book
                    worksheet = writer.sheets['Totales']
                    
                    # Formato: Bordes y Alineación
                    formato_celda = workbook.add_format({'border': 1, 'align': 'center'})
                    for idx, col in enumerate(df_completo.columns):
                        series = df_completo[col]
                        max_len = max(series.astype(str).map(len).max(), len(col)) + 2
                        worksheet.set_column(idx, idx, max_len, formato_celda)
                
                st.download_button("⬇️ Descargar Totales", output.getvalue(), "totales_pesca.xlsx")