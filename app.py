import streamlit as st
import pandas as pd
import io
import re
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
from openpyxl.utils.dataframe import dataframe_to_rows

st.set_page_config(page_title="Convertidor de resultados CAST", layout="wide")

def clean_column_names(df):
    """
    Limpia los nombres de las columnas:
    - Convierte a string
    - Elimina espacios al inicio y final
    - Reemplaza saltos de línea y múltiples espacios por un solo espacio
    """
    df.columns = [re.sub(r'\s+', ' ', str(col).strip()) for col in df.columns]
    return df

def process_data(df):
    # 1. Limpiar los nombres de las columnas primero
    df = clean_column_names(df)
    
    # 2. Columnas obligatorias de entrada
    required_columns = [
        "Element ID", "Force (kN)", 
        "Stress (MPa)", "Stress Ratio", "f'c Ratio", "Beta Ratio"
    ]
    
    missing_columns = [col for col in required_columns if col not in df.columns]
    
    # 7. Mensaje de error detallado si faltan columnas
    if missing_columns:
        st.error("❌ Faltan columnas obligatorias en el archivo subido.")
        st.write(f"**Columnas encontradas en el archivo:** {', '.join(df.columns)}")
        st.write(f"**Columnas obligatorias que faltan:** {', '.join(missing_columns)}")
        st.info("💡 **Recomendación:** Revisa los nombres de las columnas en el Excel original para asegurar que no falten y no tengan diferencias de escritura (ej. f'c Ratio).")
        return None, None
    
    # Trabajar con una copia para no modificar el original directamente
    processed_df = df.copy()
    
    # 3 y 4. Eliminar "Row #" y "As (cm2)" si existen
    cols_to_drop = ["Row #", "As (cm2)"]
    for col in cols_to_drop:
        if col in processed_df.columns:
            processed_df = processed_df.drop(columns=[col])
            
    # Manejar nulos/vacíos en las columnas específicas, rellenando con 'NA'
    na_columns = ["Stress (MPa)", "Stress Ratio", "f'c Ratio", "Beta Ratio"]
    for col in na_columns:
        processed_df[col] = processed_df[col].fillna("NA")
        processed_df[col] = processed_df[col].replace("", "NA")
    
    # 5. Recalcular "As (cm2)"
    def calculate_as(force):
        try:
            force_val = float(force)
            if force_val > 0:
                return round(force_val / 40, 2)
            else:
                return "NA"
        except (ValueError, TypeError):
            return "NA"

    processed_df["As (cm2)"] = processed_df["Force (kN)"].apply(calculate_as)
    
    # 6. Reordenar columnas a su estructura final
    final_columns = [
        "Element ID", "Force (kN)", "As (cm2)", 
        "Stress (MPa)", "Stress Ratio", "f'c Ratio", "Beta Ratio"
    ]
    processed_df = processed_df[final_columns]
    
    # Generar resumen estadístico
    try:
        # Asegurar que Force (kN) es numérico para los cálculos
        forces = pd.to_numeric(processed_df["Force (kN)"], errors='coerce')
        
        # Elementos numéricos para As (cm2) ignorando "NA"
        as_numeric = pd.to_numeric(processed_df["As (cm2)"], errors='coerce')
        
        total_elements = len(processed_df)
        ties = (forces > 0).sum()
        struts = (forces <= 0).sum()
        
        if not as_numeric.isna().all():
            max_as_val = as_numeric.max()
            max_as_idx = as_numeric.idxmax()
            max_as_element = processed_df.loc[max_as_idx, "Element ID"]
        else:
            max_as_val = 0
            max_as_element = "N/A"
            
        stress_ratio_numeric = pd.to_numeric(processed_df["Stress Ratio"], errors='coerce')
        
        if not stress_ratio_numeric.isna().all():
            max_stress_ratio_val = stress_ratio_numeric.max()
            max_stress_ratio_str = f"{max_stress_ratio_val * 100:.2f}%"
        else:
            max_stress_ratio_str = "N/A"
            
        summary = {
            "Total de elementos": total_elements,
            "Número de tirantes (Force > 0)": ties,
            "Número de bielas (Force <= 0)": struts,
            "Valor máximo de As (cm2)": max_as_val,
            "Elemento con mayor As": max_as_element,
            "Mayor Stress Ratio": max_stress_ratio_str
        }
    except Exception as e:
        summary = {"Error al generar el resumen": str(e)}
        
    return processed_df, summary

def generate_excel(df):
    wb = Workbook()
    ws = wb.active
    ws.title = "Resultados_CAST"
    
    # Estilos
    header_fill = PatternFill(start_color="002060", end_color="002060", fill_type="solid") # Azul oscuro
    header_font = Font(name="Hind Madurai", size=11, color="FFFFFF", bold=True) # Texto blanco, negrita
    body_font = Font(name="Hind Madurai", size=11)
    first_col_font = Font(name="Hind Madurai", size=11, bold=True)
    
    thin_border = Border(
        left=Side(style='thin'), 
        right=Side(style='thin'), 
        top=Side(style='thin'), 
        bottom=Side(style='thin')
    )
    
    center_alignment = Alignment(horizontal='center', vertical='center')
    
    # Escribir dataframe a la hoja
    for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), 1):
        for c_idx, value in enumerate(row, 1):
            cell = ws.cell(row=r_idx, column=c_idx, value=value)
            
            # Aplicar bordes y centrado a todas las celdas
            cell.border = thin_border
            cell.alignment = center_alignment
            
            # Estilos de fuente y encabezado
            if r_idx == 1:
                cell.fill = header_fill
                cell.font = header_font
            else:
                if c_idx == 1:
                    cell.font = first_col_font
                else:
                    cell.font = body_font
                
    # Auto-ajustar el ancho de las columnas
    for col_idx, column_cells in enumerate(ws.columns, 1):
        max_length = 0
        column = ws.cell(row=1, column=col_idx).column_letter
        for cell in column_cells:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = (max_length + 2)
        ws.column_dimensions[column].width = adjusted_width
        
    # Guardar en memoria
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    return output

def process_cst_file(file_bytes):
    from collections import Counter
    # Busca patrones de E seguido de números en los bytes
    pattern = re.compile(rb'E\d+')
    matches = pattern.findall(file_bytes)
    
    if not matches:
        return None, "No se detectaron labels tipo E+número en el archivo."
        
    str_matches = [m.decode('utf-8', errors='ignore') for m in matches]
    unique_labels = list(set(str_matches))
    
    # 4. Extraer longitud de cada label
    lengths = [len(label) for label in unique_labels]
    
    # 8. Identificar la longitud dominante (la más frecuente)
    most_common_length = Counter(lengths).most_common(1)[0][0]
    
    warning_msg = None
    if len(set(lengths)) > 1:
        warning_msg = "⚠️ Se han detectado labels con longitudes diferentes. Para mantener el modo seguro, se procesará únicamente la longitud dominante."
        
    # 5. Ordenar por el número original de menor a mayor
    unique_labels.sort(key=lambda x: int(x[1:]))
    
    mapping = {}
    preview_data = []
    new_counter = 1
    
    # 9. Crear el mapa solo con los labels de la longitud dominante
    for label in unique_labels:
        label_len = len(label)
        orig_num = int(label[1:])
        
        if label_len == most_common_length:
            num_digits = most_common_length - 1
            num_str = str(new_counter).zfill(num_digits)
            new_label = f"E{num_str}"
            mapping[label] = new_label
            status = "Procesado"
            new_counter += 1
        else:
            new_label = "N/A"
            status = "Ignorado"
            
        preview_data.append({
            "Label Original": label,
            "Número Original": orig_num,
            "Label Nuevo": new_label,
            "Longitud": label_len,
            "Estado": status
        })
        
    # 10. Reemplazar en todo el archivo (inclusive dentro de otras cadenas largas)
    new_bytes = file_bytes
    for old_label, new_label in mapping.items():
        old_b = old_label.encode('utf-8')
        new_b = new_label.encode('utf-8')
        # Buscamos exactamente la coincidencia E+número sin que le siga otro número
        replace_pattern = re.compile(re.escape(old_b) + b'(?!\d)')
        new_bytes = replace_pattern.sub(new_b, new_bytes)
        
    summary = {
        "Total_labels": len(unique_labels),
        "Primer_label": unique_labels[0] if unique_labels else None,
        "Ultimo_label": unique_labels[-1] if unique_labels else None,
        "PreviewData": preview_data,
        "Warning": warning_msg
    }
    
    return new_bytes, summary

def main():
    st.title("Convertidor de resultados CAST")
    
    tab_cst, tab_excel = st.tabs(["Renumerar labels CST", "Convertir resultados"])
    
    with tab_excel:
        st.write("Sube un archivo Excel exportado desde CAST/CATS para formatearlo y generar la tabla estandarizada.")
        
        uploaded_file = st.file_uploader("Elige un archivo Excel (.xls o .xlsx)", type=["xls", "xlsx"], key="excel")
        
        if uploaded_file is not None:
            try:
                # Leer el archivo excel subido
                df = pd.read_excel(uploaded_file)
                
                st.write("### Datos Originales (Vista Previa)")
                st.dataframe(df.head())
                
                processed_df, summary = process_data(df)
                
                if processed_df is not None:
                    st.write("---")
                    st.write("### Resumen")
                    # Mostrar el resumen en columnas
                    col1, col2 = st.columns(2)
                    
                    with col1:
                        st.info(f"**Total de elementos:** {summary.get('Total de elementos', 'N/A')}")
                        st.success(f"**Número de tirantes (Force > 0):** {summary.get('Número de tirantes (Force > 0)', 'N/A')}")
                        st.error(f"**Número de bielas (Force <= 0):** {summary.get('Número de bielas (Force <= 0)', 'N/A')}")
                        
                    with col2:
                        st.warning(f"**Valor máximo de As (cm2):** {summary.get('Valor máximo de As (cm2)', 'N/A')}")
                        st.warning(f"**Elemento con mayor As:** {summary.get('Elemento con mayor As', 'N/A')}")
                        st.error(f"**Mayor Stress Ratio:** {summary.get('Mayor Stress Ratio', 'N/A')}")
                    
                    st.write("---")
                    st.write("### Vista Previa de Tabla Transformada")
                    st.dataframe(processed_df)
                    
                    # Generar el archivo Excel en memoria
                    excel_file = generate_excel(processed_df)
                    
                    st.write("---")
                    st.download_button(
                        label="📥 Descargar Excel formateado",
                        data=excel_file,
                        file_name="resultados_CAST_formateados.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
                    
            except Exception as e:
                st.error(f"Error al procesar el archivo: {str(e)}")

    with tab_cst:
        st.write("Sube un archivo .CST para renumerar de forma segura los labels de elementos.")
        st.info("ℹ️ El mapa de equivalencias se genera automáticamente para cada archivo, ordenando los labels por su número original. No se utilizan IDs fijos.")
        st.warning("⚠️ Esta versión mantiene la longitud de los labels para reducir el riesgo de dañar el archivo. Se recomienda abrir el archivo renumerado en CAST y verificar que el modelo carga correctamente antes de sustituir el archivo original.")
        
        cst_file = st.file_uploader("Elige un archivo .CST", type=["cst"], key="cst")
        
        if cst_file is not None:
            try:
                file_bytes = cst_file.read()
                new_bytes, summary = process_cst_file(file_bytes)
                
                if new_bytes is None:
                    st.error(summary)
                else:
                    if summary["Warning"]:
                        st.warning(summary["Warning"])
                        
                    st.write("### Resumen de Detección")
                    col1, col2, col3 = st.columns(3)
                    col1.info(f"**Total labels detectados:** {summary['Total_labels']}")
                    col2.success(f"**Primer label original:** {summary['Primer_label']}")
                    col3.error(f"**Último label original:** {summary['Ultimo_label']}")
                    
                    st.write("### Vista Previa de Equivalencias")
                    mapping_df = pd.DataFrame(summary["PreviewData"])
                    st.dataframe(mapping_df, use_container_width=True)
                    
                    st.write("---")
                    st.download_button(
                        label="📥 Descargar CST renumerado",
                        data=new_bytes,
                        file_name="modelo_CAST_renumerado_seguro.CST",
                        mime="application/octet-stream"
                    )
            except Exception as e:
                st.error(f"Error al procesar el archivo CST: {str(e)}")

if __name__ == "__main__":
    main()
