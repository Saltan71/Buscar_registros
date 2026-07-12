import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO, StringIO
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Alignment, Font, PatternFill
import warnings
warnings.filterwarnings('ignore')

# Configuración de la página
st.set_page_config(
    page_title="Buscador de Registros",
    page_icon="🔍",
    layout="wide"
)

def create_excel_with_autofit(df):
    """
    Crea un archivo Excel con autoajuste de columnas y formato mejorado
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Resultados"
    
    # Añadir datos
    for r in dataframe_to_rows(df, index=False, header=True):
        ws.append(r)
    
    # Formato encabezados
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')
    
    # Autoajuste
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        adjusted_width = max(adjusted_width, 8)
        ws.column_dimensions[column_letter].width = adjusted_width
    
    # Alineación general
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(horizontal='left', vertical='center')
    
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output

def load_file(uploaded_file):
    """Carga diferentes formatos de archivo (sin ODS)"""
    try:
        file_extension = uploaded_file.name.split('.')[-1].lower()
        st.sidebar.info(f"Cargando archivo: {uploaded_file.name} ({file_extension})")
        
        if file_extension == 'csv':
            return load_csv_file(uploaded_file)
        elif file_extension in ['xls', 'xlsx']:
            return load_excel_file(uploaded_file)
        elif file_extension == 'txt':
            return load_txt_file(uploaded_file)
        elif file_extension == 'ods':
            st.warning("""
            ⚠️ **Formato ODS no soportado directamente**
            
            Por favor, convierte el archivo a uno de estos formatos:
            - **Excel (.xlsx)** - Recomendado
            - **CSV (.csv)** 
            - **Texto (.txt)**
            
            Puedes hacerlo fácilmente:
            1. Abre el archivo en LibreOffice o Excel
            2. Archivo → Guardar como
            3. Selecciona "Libro de Excel (.xlsx)" o "CSV"
            4. Vuelve a cargar el archivo convertido
            """)
            return None
        else:
            st.error(f"Formato de archivo no soportado: {file_extension}")
            return None
    except Exception as e:
        st.error(f"Error al cargar el archivo: {str(e)}")
        return None

def load_csv_file(uploaded_file):
    """Carga archivos CSV correctamente"""
    try:
        uploaded_file.seek(0)
        content = uploaded_file.read().decode('utf-8', errors='ignore')
        delimiters = [',', ';', '\t', '|', ' ']
        for delimiter in delimiters:
            try:
                string_data = StringIO(content)
                df = pd.read_csv(string_data, delimiter=delimiter, engine='python')
                if len(df.columns) >= 1 and len(df) > 0:
                    df.columns = [str(col).strip().replace('"', '').replace("'", "") for col in df.columns]
                    st.sidebar.success(f"✓ CSV cargado: {len(df.columns)} columnas, {len(df)} filas")
                    st.sidebar.info(f"Columnas: {', '.join(df.columns.tolist())}")
                    return df
            except:
                continue
        uploaded_file.seek(0)
        df = pd.read_csv(uploaded_file, encoding='utf-8', sep=None, engine='python')
        st.sidebar.success("✓ CSV cargado con detección automática")
        return df
    except Exception as e:
        st.error(f"Error al cargar CSV: {str(e)}")
        return None

def load_excel_file(uploaded_file):
    """Carga archivos Excel"""
    try:
        df = pd.read_excel(uploaded_file, engine='openpyxl')
        st.sidebar.success(f"✓ Excel cargado: {len(df.columns)} columnas, {len(df)} filas")
        st.sidebar.info(f"Columnas: {', '.join(df.columns.tolist())}")
        return df
    except:
        try:
            df = pd.read_excel(uploaded_file, engine='xlrd')
            st.sidebar.success(f"✓ Excel antiguo cargado: {len(df.columns)} columnas, {len(df)} filas")
            return df
        except Exception as e:
            st.error(f"Error al cargar Excel: {str(e)}")
            return None

def load_txt_file(uploaded_file):
    """Carga archivos TXT correctamente"""
    try:
        uploaded_file.seek(0)
        content = uploaded_file.read().decode('utf-8', errors='ignore')
        lines = [line.strip() for line in content.split('\n') if line.strip()]
        if not lines:
            st.error("El archivo TXT está vacío")
            return None
        first_line = lines[0]
        delimiters = ['\t', ',', ';', '|']
        for delimiter in delimiters:
            if delimiter in first_line:
                try:
                    string_data = StringIO(content)
                    df = pd.read_csv(string_data, delimiter=delimiter, engine='python')
                    if len(df.columns) > 1:
                        st.sidebar.success(f"✓ TXT cargado: {len(df.columns)} columnas, delimitador '{delimiter}'")
                        return df
                except:
                    continue
        df = pd.DataFrame({'Valores': lines})
        st.sidebar.success(f"✓ TXT cargado: 1 columna, {len(df)} valores")
        return df
    except Exception as e:
        st.error(f"Error al cargar TXT: {str(e)}")
        return None

def safe_str_convert(value):
    """Convierte cualquier valor a string de manera segura"""
    try:
        if pd.isna(value):
            return ""
        return str(value).strip()
    except:
        return ""

def main():
    st.title("🔍 Buscador de Registros por Columnas")
    st.markdown("---")
    
    with st.sidebar:
        st.header("ℹ️ Instrucciones")
        st.markdown("""
        ### Pasos:
        1. **Carga archivo principal** (CSV)
        2. **Selecciona columna** de búsqueda
        3. **Elige las columnas** que quieres en el resultado (con orden)
        4. **Carga archivo con datos** a buscar
        5. **Ejecuta búsqueda**
        
        ### Formatos soportados:
        - **Principal:** CSV
        - **Búsqueda:** CSV, Excel, TXT
        
        ### Características:
        - ✅ Autoajuste de columnas en Excel
        - ✅ Formato mejorado para encabezados
        - ✅ Selección flexible de campos de salida con control de orden
        - ✅ Múltiples formatos de descarga
        """)
        st.markdown("---")
        st.header("💡 Consejos")
        st.markdown("""
        **CSV:**
        - La primera fila debe ser encabezados
        - Usa comas (,) como separador
        - Codificación UTF-8 recomendada
        
        **Si tienes ODS:**
        - Abre en LibreOffice/Excel
        - Guardar como → Excel (.xlsx)
        - Vuelve a cargar
        """)
    
    # Sección 1: Cargar archivo principal
    st.header("📁 Paso 1: Cargar archivo principal de registros")
    st.info("⚠️ El archivo principal debe ser CSV")
    
    main_file = st.file_uploader(
        "Selecciona el archivo CSV principal",
        type=['csv'],
        key="main_file"
    )
    
    if main_file is not None:
        with st.spinner("Cargando archivo principal..."):
            df_principal = load_file(main_file)
            
            if df_principal is not None and len(df_principal) > 0:
                # Mostrar información del archivo
                col_info1, col_info2, col_info3 = st.columns(3)
                with col_info1:
                    st.metric("Filas", len(df_principal))
                with col_info2:
                    st.metric("Columnas", len(df_principal.columns))
                with col_info3:
                    st.metric("Memoria", f"{df_principal.memory_usage(deep=True).sum() / 1024:.1f} KB")
                
                # Buscar columna ID
                id_column = None
                possible_names = [
                    "ID NOTIFICACIÓN ELECTRÓNICA", 
                    "ID NOTIFICACION ELECTRONICA",
                    "ID_NOTIFICACION_ELECTRONICA",
                    "IDNOTIFICACIONELECTRONICA",
                    "ID NOTIFICACIÓN",
                    "ID_NOTIFICACION",
                    "ID"
                ]
                for col in df_principal.columns:
                    col_upper = str(col).upper().replace(' ', '').replace('_', '').replace('Ó', 'O').replace('Á', 'A')
                    for possible in possible_names:
                        possible_upper = possible.upper().replace(' ', '').replace('_', '').replace('Ó', 'O').replace('Á', 'A')
                        if possible_upper in col_upper or col_upper in possible_upper:
                            id_column = col
                            break
                    if id_column:
                        break
                
                if id_column:
                    try:
                        df_principal[id_column] = pd.to_numeric(df_principal[id_column], errors='coerce')
                        df_principal = df_principal.sort_values(by=id_column, ascending=False, na_position='last')
                        st.success(f"✅ Archivo ordenado por: **{id_column}** (numérico)")
                    except:
                        df_principal = df_principal.sort_values(by=id_column, ascending=False)
                        st.success(f"✅ Archivo ordenado por: **{id_column}** (texto)")
                else:
                    st.warning("⚠️ No se encontró columna 'ID NOTIFICACIÓN ELECTRÓNICA'")
                    order_col = st.selectbox("Selecciona columna para ordenar:", df_principal.columns.tolist())
                    if order_col:
                        df_principal = df_principal.sort_values(by=order_col, ascending=False)
                        st.success(f"✅ Archivo ordenado por: {order_col}")
                
                with st.expander("👁️ Ver vista previa del archivo principal"):
                    st.dataframe(df_principal.head(10), use_container_width=True)
                
                # Configurar búsqueda
                st.markdown("---")
                st.header("🎯 Paso 2: Configurar búsqueda y seleccionar campos de salida")
                
                col1, col2 = st.columns([1, 2])  # más espacio para el selector
                
                with col1:
                    search_column = st.selectbox(
                        "🔍 **Columna para buscar:**",
                        options=df_principal.columns.tolist(),
                        help="Selecciona la columna que contiene los datos que quieres buscar"
                    )
                
                with col2:
                    st.subheader("📋 Columnas de salida (orden)")
                    st.markdown("Usa los botones para mover columnas entre disponibles y seleccionadas. El orden de la lista de la derecha es el orden final.")
                    
                    # Obtener todas las columnas
                    all_cols = df_principal.columns.tolist()
                    
                    # Inicializar estado si no existe
                    if 'available_cols' not in st.session_state:
                        # Inicialmente todas las columnas están disponibles excepto la de búsqueda que va seleccionada por defecto
                        if search_column:
                            st.session_state.available_cols = [c for c in all_cols if c != search_column]
                            st.session_state.selected_cols = [search_column]
                        else:
                            st.session_state.available_cols = all_cols.copy()
                            st.session_state.selected_cols = []
                    
                    # Función para mover elementos
                    def move_items(from_list, to_list, items):
                        for item in items:
                            if item in from_list:
                                from_list.remove(item)
                                if item not in to_list:
                                    to_list.append(item)
                        return from_list, to_list
                    
                    # Interfaz de dos columnas con botones
                    col_avail, col_buttons, col_sel = st.columns([2, 1, 2])
                    
                    with col_avail:
                        st.write("**Disponibles**")
                        # Mostrar lista de disponibles con multiselect
                        available_selection = st.multiselect(
                            "Selecciona columnas disponibles",
                            options=st.session_state.available_cols,
                            default=[],
                            key="avail_sel",
                            label_visibility="collapsed"
                        )
                    
                    with col_buttons:
                        st.write("")
                        # Botones de movimiento
                        if st.button(">", use_container_width=True):
                            if available_selection:
                                st.session_state.available_cols, st.session_state.selected_cols = move_items(
                                    st.session_state.available_cols, st.session_state.selected_cols, available_selection
                                )
                        if st.button(">>", use_container_width=True):
                            # Mover todos los disponibles a seleccionados
                            if st.session_state.available_cols:
                                items_to_move = st.session_state.available_cols.copy()
                                st.session_state.available_cols, st.session_state.selected_cols = move_items(
                                    st.session_state.available_cols, st.session_state.selected_cols, items_to_move
                                )
                        if st.button("<", use_container_width=True):
                            # Mover seleccionados a disponibles (los seleccionados en la lista de la derecha)
                            # Necesitamos obtener la selección de la derecha
                            # Usamos session_state para guardar la selección de la derecha
                            pass  # Lo manejamos con otro multiselect abajo
                        if st.button("<<", use_container_width=True):
                            # Mover todos los seleccionados a disponibles
                            if st.session_state.selected_cols:
                                items_to_move = st.session_state.selected_cols.copy()
                                st.session_state.available_cols, st.session_state.selected_cols = move_items(
                                    st.session_state.selected_cols, st.session_state.available_cols, items_to_move
                                )
                    
                    with col_sel:
                        st.write("**Seleccionadas (orden)**")
                        # Mostrar lista de seleccionadas con multiselect
                        selected_selection = st.multiselect(
                            "Selecciona columnas seleccionadas",
                            options=st.session_state.selected_cols,
                            default=[],
                            key="sel_sel",
                            label_visibility="collapsed"
                        )
                        # Botón para mover de seleccionadas a disponibles
                        if st.button("←", key="move_left", use_container_width=True):
                            if selected_selection:
                                st.session_state.selected_cols, st.session_state.available_cols = move_items(
                                    st.session_state.selected_cols, st.session_state.available_cols, selected_selection
                                )
                    
                    # Botones rápidos adicionales
                    col_btn1, col_btn2, col_btn3 = st.columns(3)
                    with col_btn1:
                        if st.button("📌 Seleccionar todas", use_container_width=True):
                            # Mover todas las disponibles a seleccionadas
                            if st.session_state.available_cols:
                                items_to_move = st.session_state.available_cols.copy()
                                st.session_state.available_cols, st.session_state.selected_cols = move_items(
                                    st.session_state.available_cols, st.session_state.selected_cols, items_to_move
                                )
                    with col_btn2:
                        if st.button("🗑️ Limpiar", use_container_width=True):
                            # Mover todas las seleccionadas a disponibles
                            if st.session_state.selected_cols:
                                items_to_move = st.session_state.selected_cols.copy()
                                st.session_state.selected_cols, st.session_state.available_cols = move_items(
                                    st.session_state.selected_cols, st.session_state.available_cols, items_to_move
                                )
                    with col_btn3:
                        if st.button("🔄 Solo búsqueda", use_container_width=True):
                            # Dejar solo la columna de búsqueda
                            if search_column:
                                # Mover todas las demás a disponibles
                                current_selected = st.session_state.selected_cols.copy()
                                for col in current_selected:
                                    if col != search_column:
                                        st.session_state.selected_cols.remove(col)
                                        if col not in st.session_state.available_cols:
                                            st.session_state.available_cols.append(col)
                                # Si la columna de búsqueda no está en seleccionadas, agregarla
                                if search_column not in st.session_state.selected_cols:
                                    if search_column in st.session_state.available_cols:
                                        st.session_state.available_cols.remove(search_column)
                                    st.session_state.selected_cols.append(search_column)
                            else:
                                st.warning("No hay columna de búsqueda definida")
                    
                    # Mostrar el orden actual de las columnas seleccionadas
                    if st.session_state.selected_cols:
                        st.success(f"**Orden actual:** {', '.join(st.session_state.selected_cols)}")
                    else:
                        st.warning("⚠️ No has seleccionado ninguna columna. Se usará la columna de búsqueda.")
                        # Asegurar al menos una columna
                        if search_column and search_column not in st.session_state.selected_cols:
                            if search_column in st.session_state.available_cols:
                                st.session_state.available_cols.remove(search_column)
                            st.session_state.selected_cols.append(search_column)
                
                # Ahora columns_to_get es st.session_state.selected_cols (ordenado)
                columns_to_get = st.session_state.selected_cols.copy()
                # Si está vacío, forzar la columna de búsqueda
                if not columns_to_get and search_column:
                    columns_to_get = [search_column]
                    st.session_state.selected_cols = columns_to_get
                    # Ajustar disponibles
                    if search_column in st.session_state.available_cols:
                        st.session_state.available_cols.remove(search_column)
                
                # Cargar archivo de búsqueda
                st.markdown("---")
                st.header("📂 Paso 3: Datos a buscar")
                
                input_method = st.radio(
                    "**Método de entrada:**",
                    ["📁 Cargar archivo", "✏️ Entrada manual"],
                    horizontal=True
                )
                
                df_search = None
                
                if input_method == "✏️ Entrada manual":
                    st.subheader("✏️ Introduce los valores a buscar")
                    manual_text = st.text_area(
                        "Escribe un valor por línea:",
                        height=150,
                        placeholder="Ejemplo:\n12345\n67890\n54321",
                        help="Cada línea será un valor a buscar"
                    )
                    if manual_text:
                        valores = [v.strip() for v in manual_text.split('\n') if v.strip()]
                        if valores:
                            df_search = pd.DataFrame({'Valores': valores})
                            st.success(f"✅ {len(valores)} valores cargados manualmente")
                else:
                    search_file = st.file_uploader(
                        "Selecciona archivo con los datos a buscar",
                        type=['csv', 'xls', 'xlsx', 'txt'],
                        key="search_file",
                        help="Formatos aceptados: CSV, Excel, TXT"
                    )
                    if search_file is not None:
                        with st.spinner("Cargando archivo..."):
                            df_search = load_file(search_file)
                
                if df_search is not None and len(df_search) > 0:
                    st.success(f"✅ Datos listos: {len(df_search)} registros")
                    
                    with st.expander("👁️ Ver vista previa datos búsqueda"):
                        st.dataframe(df_search.head(10), use_container_width=True)
                    
                    if len(df_search.columns) > 1:
                        search_col = st.selectbox(
                            "**Columna con valores a buscar:**",
                            options=df_search.columns.tolist(),
                            help="Selecciona qué columna del archivo contiene los valores a buscar"
                        )
                    else:
                        search_col = df_search.columns[0]
                        st.info(f"📍 Usando columna: **{search_col}**")
                    
                    if st.button("🔍 **REALIZAR BÚSQUEDA**", type="primary", use_container_width=True):
                        with st.spinner("Buscando coincidencias..."):
                            valores_buscar = df_search[search_col].dropna().tolist()
                            
                            if not valores_buscar:
                                st.error("No hay valores para buscar")
                            else:
                                df_principal['_temp_key'] = df_principal[search_column].apply(safe_str_convert)
                                valores_str = [safe_str_convert(v) for v in valores_buscar]
                                
                                mask = df_principal['_temp_key'].isin(valores_str)
                                resultados = df_principal[mask].copy()
                                resultados = resultados.drop(columns=['_temp_key'])
                                
                                # Aplicar columnas seleccionadas (ordenadas)
                                if columns_to_get:
                                    # Filtrar solo columnas existentes
                                    existing_cols = [col for col in columns_to_get if col in resultados.columns]
                                    if existing_cols:
                                        resultados = resultados[existing_cols]
                                    else:
                                        # Si no hay columnas válidas, usar todas
                                        resultados = resultados[df_principal.columns.tolist()]
                                else:
                                    resultados = resultados[df_principal.columns.tolist()]
                                
                                # Mostrar resultados
                                st.markdown("---")
                                st.header("📊 Resultados de la búsqueda")
                                
                                if len(resultados) > 0:
                                    col_m1, col_m2, col_m3 = st.columns(3)
                                    with col_m1:
                                        st.metric("Coincidencias", len(resultados))
                                    with col_m2:
                                        st.metric("Valores buscados", len(valores_buscar))
                                    with col_m3:
                                        porcentaje = (len(resultados) / len(valores_buscar)) * 100 if len(valores_buscar) > 0 else 0
                                        st.metric("Efectividad", f"{porcentaje:.1f}%")
                                    
                                    st.dataframe(resultados, use_container_width=True)
                                    
                                    st.markdown("### 💾 Descargar resultados")
                                    
                                    col_d1, col_d2 = st.columns(2)
                                    
                                    with col_d1:
                                        csv = resultados.to_csv(index=False).encode('utf-8')
                                        st.download_button(
                                            label="📥 Descargar como CSV",
                                            data=csv,
                                            file_name="resultados_busqueda.csv",
                                            mime="text/csv",
                                            use_container_width=True
                                        )
                                    
                                    with col_d2:
                                        try:
                                            excel_data = create_excel_with_autofit(resultados)
                                            st.download_button(
                                                label="📥 Descargar como Excel (autoajuste)",
                                                data=excel_data,
                                                file_name="resultados_busqueda.xlsx",
                                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                                use_container_width=True
                                            )
                                        except Exception as e:
                                            st.error(f"Error al crear Excel: {e}")
                                            output = BytesIO()
                                            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                                                resultados.to_excel(writer, index=False, sheet_name='Resultados')
                                            st.download_button(
                                                label="📥 Descargar como Excel (estándar)",
                                                data=output.getvalue(),
                                                file_name="resultados_busqueda.xlsx",
                                                use_container_width=True
                                            )
                                    
                                    # Valores no encontrados
                                    encontrados = resultados[search_column].astype(str).tolist() if search_column in resultados.columns else []
                                    no_encontrados = [v for v in valores_buscar 
                                                     if safe_str_convert(v) not in [safe_str_convert(e) for e in encontrados]]
                                    
                                    if no_encontrados:
                                        with st.expander(f"❌ **{len(no_encontrados)} valores no encontrados**"):
                                            df_no_encontrados = pd.DataFrame({
                                                'Valores no encontrados': no_encontrados
                                            })
                                            st.dataframe(df_no_encontrados, use_container_width=True)
                                            csv_no = df_no_encontrados.to_csv(index=False).encode('utf-8')
                                            st.download_button(
                                                "📥 Descargar lista de no encontrados",
                                                csv_no,
                                                "valores_no_encontrados.csv",
                                                "text/csv"
                                            )
                                else:
                                    st.warning("⚠️ No se encontraron coincidencias con los valores proporcionados")
                                    with st.expander("🔍 Ver valores buscados"):
                                        st.dataframe(pd.DataFrame({'Valores buscados': valores_buscar[:50]}))
                                        if len(valores_buscar) > 50:
                                            st.info(f"... y {len(valores_buscar) - 50} valores más")
            else:
                st.error("No se pudo cargar el archivo o está vacío")

if __name__ == "__main__":
    main()