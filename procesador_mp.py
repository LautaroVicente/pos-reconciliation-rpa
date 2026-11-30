import os
import glob
import pandas as pd
pd.set_option('future.no_silent_downcasting', True)
import sys
from openpyxl.styles import PatternFill, Font, Alignment, numbers
from openpyxl.utils import get_column_letter

INPUT_DIR = 'sample_data'
OUTPUT_DIR = 'output'

TERMINALES_POINT = [
    "POS_TERM_B01",
    "POS_TERM_B02",
    "POS_TERM_B03",
    "POS_TERM_B04",
    "POS_TERM_B05",
    "POS_TERM_B06"
]

def find_column(df, keyword):
    for col in df.columns:
        if isinstance(col, str) and keyword.lower() in col.lower():
            return col
    return None

def apply_formatting(writer, sheet_name):
    worksheet = writer.sheets[sheet_name]
    
    # 1. Congelar la primera fila
    worksheet.freeze_panes = 'A2'
    
    # 2. Formato del encabezado (Fondo azul oscuro, texto blanco y negrita)
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
        
    # 3. Ajustar el ancho de las columnas automáticamente y formato de moneda
    for col_idx, column_cells in enumerate(worksheet.columns, start=1):
        max_length = 0
        col_letter = get_column_letter(col_idx)
        
        for cell in column_cells:
            # Identificar si es una columna de montos para darle formato
            # En la hoja Operaciones, buscamos palabras clave en la cabecera
            if cell.row == 1:
                header_val = str(cell.value).lower()
                is_currency = ('monto' in header_val or 'amount' in header_val or 
                               'tarifa' in header_val or 'fee' in header_val or
                               'costo' in header_val or 'cost' in header_val or
                               'total' in header_val or 'point' in header_val or
                               'qr' in header_val)
            
            if cell.row > 1 and hasattr(cell, 'value') and cell.value is not None:
                # Si es moneda y es numérico, aplicar formato contable/moneda
                if is_currency and isinstance(cell.value, (int, float)):
                    cell.number_format = numbers.FORMAT_CURRENCY_USD_SIMPLE
                    
            # Calcular ancho máximo
            try:
                if cell.value:
                    length = len(str(cell.value))
                    if length > max_length:
                        max_length = length
            except:
                pass
                
        # Establecer ancho de columna con un poco de padding
        adjusted_width = (max_length + 2)
        if adjusted_width > 50:
            adjusted_width = 50 # tope máximo
        worksheet.column_dimensions[col_letter].width = adjusted_width

def main():
    if not os.path.exists(INPUT_DIR):
        print(f"Carpeta '{INPUT_DIR}' no encontrada. Creándola...")
        os.makedirs(INPUT_DIR)
        
    if not os.path.exists(OUTPUT_DIR):
        print(f"Carpeta '{OUTPUT_DIR}' no encontrada. Creándola...")
        os.makedirs(OUTPUT_DIR)

    excel_files = glob.glob(os.path.join(INPUT_DIR, '*.xlsx'))
    
    if not excel_files:
        print(f"No se encontraron archivos Excel en la carpeta '{INPUT_DIR}'.")
        return

    for file_path in excel_files:
        filename = os.path.basename(file_path)
        print(f"\n{'='*50}\nProcesando archivo: {filename}\n{'='*50}")
        
        try:
            df = pd.read_excel(file_path)
        except Exception as e:
            print(f"Error al leer el archivo {filename}: {e}")
            continue

        # Identificar columnas principales
        col_date = find_column(df, 'date_created')
        col_status = find_column(df, 'status')
        col_amount = find_column(df, 'transaction_amount')
        col_fee = find_column(df, 'mercadopago_fee')
        col_point_id = find_column(df, 'Mercado Pago Point (id)')
        col_external_id = find_column(df, 'external_id')
        
        if not all([col_status, col_amount, col_point_id, col_external_id]):
            print(f"Error: No se pudieron encontrar todas las columnas necesarias en {filename}.")
            continue

        # Totales originales
        original_qr_total = 0.0
        original_point_total = 0.0
        
        df_summary = df[df[col_status].astype(str).str.contains('Branch B QR pared|Branch B Point', case=False, na=False)]
        for _, row in df_summary.iterrows():
            val_to_use = row[col_fee] if pd.notna(row[col_fee]) else row[col_amount]
            
            if 'Branch B QR pared' in str(row[col_status]):
                original_qr_total = float(val_to_use)
            elif 'Branch B Point' in str(row[col_status]):
                original_point_total = float(val_to_use)

        print(f"Totales reportados en el archivo original (extraídos del resumen final):")
        print(f"  - Branch B QR pared: ${original_qr_total:,.2f}")
        print(f"  - Branch B Point:    ${original_point_total:,.2f}")
        
        # Filtrar solo "approved"
        df_approved = df[df[col_status].astype(str).str.lower() == 'approved'].copy()
        
        # Filtro Point
        mask_point = df_approved[col_point_id].astype(str).str.strip().isin(TERMINALES_POINT)
        df_point = df_approved[mask_point].copy()
        df_point.insert(0, 'Tipo de Venta', 'Point') # Agregamos la columna de helper al inicio
        
        # Filtro QR
        def is_branch_b_qr(val):
            val_str = str(val).strip()
            return "BR" in val_str and val_str.endswith("102")

        mask_qr = df_approved[col_external_id].apply(is_branch_b_qr)
        df_qr = df_approved[mask_qr].copy()
        df_qr.insert(0, 'Tipo de Venta', 'QR Pared') # Agregamos la columna de helper al inicio
        
        calc_point_total = df_point[col_amount].astype(float).sum()
        calc_qr_total = df_qr[col_amount].astype(float).sum()
        
        print("\nTotales calculados a partir de las operaciones 'approved':")
        print(f"  - Branch B QR pared: ${calc_qr_total:,.2f} (Diferencia: ${calc_qr_total - original_qr_total:,.2f})")
        print(f"  - Branch B Point:    ${calc_point_total:,.2f} (Diferencia: ${calc_point_total - original_point_total:,.2f})")
        
        total_reportado = original_qr_total + original_point_total
        total_calculado = calc_qr_total + calc_point_total
        
        if round(total_calculado - total_reportado, 2) == 0:
            print("  [OK] EXCELENTE: Los totales cuadran perfectamente.")
        else:
            print("  [!] ADVERTENCIA: Los totales no cuadran. Verifica las operaciones.")

        # Unir DataFrames
        df_branch_b_final = pd.concat([df_point, df_qr]).sort_index()
        
        # ELIMINAR COLUMNAS INNECESARIAS (B, C, M, N, O)
        cols_to_drop_keywords = ['reason', 'external_reference', 'issuer_name', 'business_unit', 'franchise']
        cols_to_drop = []
        for kw in cols_to_drop_keywords:
            c = find_column(df_branch_b_final, kw)
            if c:
                cols_to_drop.append(c)
        df_branch_b_final.drop(columns=cols_to_drop, inplace=True, errors='ignore')

        # CREAR TABLA DINÁMICA (RESUMEN DIARIO)
        # Extraer solo la fecha de 'Fecha de compra (date_created)'
        if col_date:
            df_branch_b_final['Dia'] = pd.to_datetime(df_branch_b_final[col_date], format='%d/%m/%Y %H:%M:%S', errors='coerce').dt.date
            
            # Pivot table agrupando por Dia y Tipo de Venta
            df_pivot = df_branch_b_final.pivot_table(
                index='Dia',
                columns='Tipo de Venta',
                values=col_amount,
                aggfunc='sum',
                fill_value=0,
                margins=True,
                margins_name='Total'
            )
            # Reorganizamos para quitar la columna extraída y que quede limpia para el reporte principal
            df_branch_b_final.drop(columns=['Dia'], inplace=True)
        else:
            df_pivot = pd.DataFrame()

        # GUARDAR CON FORMATO
        output_filename = f"sucursal_filtrada_{filename}"
        output_path = os.path.join(OUTPUT_DIR, output_filename)
        
        try:
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                # Escribir pestaña principal
                df_branch_b_final.to_excel(writer, sheet_name='Operaciones Sucursal', index=False)
                apply_formatting(writer, 'Operaciones Sucursal')
                
                # Escribir pestaña de resumen
                if not df_pivot.empty:
                    df_pivot.to_excel(writer, sheet_name='Resumen Diario')
                    apply_formatting(writer, 'Resumen Diario')

            print(f"\n-> Archivo generado con éxito: {output_path}")
            print(f"-> Total de operaciones extraídas: {len(df_branch_b_final)}")
        except Exception as e:
            print(f"Error al guardar el archivo resultante {output_filename}: {e}")

if __name__ == "__main__":
    main()
