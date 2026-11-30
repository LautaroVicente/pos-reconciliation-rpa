import os
import glob
from datetime import datetime
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
import sys

INPUT_SISTEMA = 'Sistema todo liquidado.xlsx'
OUTPUT_DIR = 'output'
OUTPUT_SISTEMA = os.path.join(OUTPUT_DIR, 'Sistema_todo_liquidado_marcado.xlsx')

GREEN_FILL = PatternFill(fill_type="solid", fgColor="C6EFCE")
YELLOW_FILL = PatternFill(fill_type="solid", fgColor="FFF2CC")
ORANGE_FILL = PatternFill(fill_type="solid", fgColor="FCE4D6")
RED_FILL = PatternFill(fill_type="solid", fgColor="F4CCCC")

TOLERANCE = 0.05
MAX_DAYS_DIFF = 15

def parse_excel_datetime(value):
    if value in (None, ""):
        return None
    if hasattr(value, "date"):
        return value
    if isinstance(value, str):
        try:
            return pd.to_datetime(value, dayfirst=True)
        except:
            return None
    return None

def parse_excel_date(value):
    dt = parse_excel_datetime(value)
    return dt.date() if dt else None

def normalize_header(value):
    if value is None:
        return ""
    return str(value).strip().lower()

def find_sistema_layout(ws):
    for r in range(1, min(ws.max_row, 30) + 1):
        headers = [normalize_header(ws.cell(r, c).value) for c in range(1, min(ws.max_column, 20) + 1)]
        columns = {}
        for idx, header in enumerate(headers, start=1):
            if "tarjeta" in header:
                columns["tarjeta"] = idx
            elif "nombre" in header:
                columns["nombre"] = idx
            elif "fecha" in header:
                columns["fecha"] = idx
            elif "importe" in header:
                columns["importe"] = idx
        
        if "fecha" in columns and "importe" in columns:
            return r, columns
            
    raise ValueError("No se encontro una hoja de Sistema con columnas Tarjeta/Nombre/Fecha/Importe.")

def main():
    if not os.path.exists(INPUT_SISTEMA):
        print(f"No se encontro el archivo del sistema: {INPUT_SISTEMA}")
        return

    mp_files = glob.glob(os.path.join(OUTPUT_DIR, 'sucursal_filtrada_*.xlsx'))
    if not mp_files:
        print("No se encontraron archivos sucursal_filtrada_*.xlsx en la carpeta output/.")
        return
    
    mp_file = mp_files[0]
    print(f"Cargando operaciones de Mercado Pago desde: {mp_file}")
    
    try:
        df_mp = pd.read_excel(mp_file, sheet_name='Operaciones Sucursal')
    except Exception as e:
        print(f"Error leyendo {mp_file}: {e}")
        return
        
    col_fecha = [c for c in df_mp.columns if 'fecha' in str(c).lower()]
    col_monto = [c for c in df_mp.columns if 'transaction_amount' in str(c).lower() or 'valor' in str(c).lower()]
    
    if not col_fecha or not col_monto:
        print("No se encontraron las columnas de fecha o monto en el archivo de Mercado Pago.")
        return
        
    mp_operations = []
    for idx, row in df_mp.iterrows():
        fecha = parse_excel_date(row[col_fecha[0]])
        dt_val = parse_excel_datetime(row[col_fecha[0]])
        try:
            monto = float(row[col_monto[0]])
            if fecha is not None:
                mp_operations.append({'idx': idx, 'fecha': fecha, 'dt': dt_val, 'monto': monto, 'matched': False})
        except:
            pass
            
    print(f"Operaciones de MP cargadas para cruzar: {len(mp_operations)}")

    print(f"\nCargando {INPUT_SISTEMA}...")
    wb = load_workbook(INPUT_SISTEMA)
    ws = wb['Hoja1'] if 'Hoja1' in wb.sheetnames else wb.active
    
    try:
        header_row, cols = find_sistema_layout(ws)
    except Exception as e:
        print(f"Error: {e}")
        return
        
    status_col = ws.max_column + 1
    ws.cell(header_row, status_col).value = "Estado Conciliación"
    
    print("Iniciando conciliación (Tercera Pasada Activa)...")
    
    sistema_rows_pass1 = []
    sistema_rows_pass2 = []
    
    for r in range(header_row + 1, ws.max_row + 1):
        cell_color = ws.cell(r, 1).fill.fgColor.rgb
        # Evitamos re-conciliar las filas que ya esten en verde, amarillo o naranja de scripts previos
        if cell_color in ["00C6EFCE", "FFC6EFCE", "00FFF2CC", "FFFFF2CC", "00FCE4D6", "FFFCE4D6"]:
            continue
            
        tarjeta_val = str(ws.cell(r, cols.get('tarjeta', -1)).value).strip()
        nombre_val = str(ws.cell(r, cols.get('nombre', -1)).value).strip().upper()
        fecha_val = ws.cell(r, cols['fecha']).value
        monto_val = ws.cell(r, cols['importe']).value
        
        fecha = parse_excel_date(fecha_val)
        dt = parse_excel_datetime(fecha_val)
        try:
            monto = float(monto_val) if monto_val is not None else None
        except:
            monto = None
            
        if fecha is not None and monto is not None:
            row_data = {'row': r, 'fecha': fecha, 'dt': dt, 'monto': monto, 'locked': False}
            is_mp = (tarjeta_val == '10' or 'MERCADOPAGO' in nombre_val)
            is_cashout = ('CASHOUT' in nombre_val)
            
            if is_mp and not is_cashout:
                sistema_rows_pass1.append(row_data) # Ahora es estrictamente el pool de MP
            else:
                sistema_rows_pass2.append(row_data) # Ahora es estrictamente el pool de Otras Tarjetas/CASHOUT
                
    print(f"Filas disponibles Tarjeta 10 (Pasada 1): {len(sistema_rows_pass1)}")
    print(f"Filas disponibles Otras Tarjetas (Pasada 2): {len(sistema_rows_pass2)}")

    matched_pass1 = 0
    matched_pass2 = 0
    matched_pass3 = 0
    
    # PASADA 1: Busqueda estricta en MERCADOPAGO (Fecha y Monto, usando hora mas cercana)
    candidates_pass1 = []
    for i, mp in enumerate(mp_operations):
        for j, sys_row in enumerate(sistema_rows_pass1):
            if mp['fecha'] == sys_row['fecha'] and abs(mp['monto'] - sys_row['monto']) <= TOLERANCE:
                diff_sec = float('inf')
                if mp.get('dt') and sys_row.get('dt'):
                    diff_sec = abs((mp['dt'] - sys_row['dt']).total_seconds())
                candidates_pass1.append((diff_sec, i, j))
                
    candidates_pass1.sort(key=lambda x: x[0])
    for diff_sec, i, j in candidates_pass1:
        mp = mp_operations[i]
        sys_row = sistema_rows_pass1[j]
        if not mp['matched'] and not sys_row['locked']:
            sys_row['locked'] = True
            mp['matched'] = True
            r = sys_row['row']
            for c in range(1, ws.max_column):
                ws.cell(r, c).fill = GREEN_FILL
            ws.cell(r, status_col).value = "OK - MP"
            matched_pass1 += 1

    # PASADA 2: Busqueda por proximidad de Fecha en MERCADOPAGO (Solo Monto, usando hora mas cercana)
    candidates_pass2_naranja = []
    for i, mp in enumerate(mp_operations):
        if mp['matched']:
            continue
        for j, sys_row in enumerate(sistema_rows_pass1): # Usamos solo el pool de MP!
            if sys_row['locked']:
                continue
            if abs(mp['monto'] - sys_row['monto']) <= TOLERANCE:
                days_diff = abs((mp['fecha'] - sys_row['fecha']).days)
                if days_diff <= MAX_DAYS_DIFF:
                    diff_sec = float('inf')
                    if mp.get('dt') and sys_row.get('dt'):
                        diff_sec = abs((mp['dt'] - sys_row['dt']).total_seconds())
                        
                    if mp['fecha'].month != sys_row['fecha'].month:
                        dt = sys_row.get('dt')
                        if dt and dt.day == 1 and dt.hour < 2:
                            candidates_pass2_naranja.append((days_diff, diff_sec, i, j))
                    else:
                        candidates_pass2_naranja.append((days_diff, diff_sec, i, j))
                        
    candidates_pass2_naranja.sort(key=lambda x: (x[0], x[1]))
    for days_diff, diff_sec, i, j in candidates_pass2_naranja:
        mp = mp_operations[i]
        sys_row = sistema_rows_pass1[j]
        if not mp['matched'] and not sys_row['locked']:
            sys_row['locked'] = True
            mp['matched'] = True
            r = sys_row['row']
            for c in range(1, ws.max_column):
                ws.cell(r, c).fill = ORANGE_FILL
            ws.cell(r, status_col).value = "OK - MP (Fecha Diferente)"
            matched_pass3 += 1

    # PASADA 3: Rescate en OTRAS TARJETAS (Fecha y Monto, sin greedy temporal)
    for mp in mp_operations:
        if mp['matched']:
            continue
        for sys_row in sistema_rows_pass2:
            if sys_row['locked']:
                continue
            if mp['fecha'] == sys_row['fecha'] and abs(mp['monto'] - sys_row['monto']) <= TOLERANCE:
                sys_row['locked'] = True
                mp['matched'] = True
                r = sys_row['row']
                for c in range(1, ws.max_column):
                    ws.cell(r, c).fill = YELLOW_FILL
                ws.cell(r, status_col).value = "OK - MP (Otra Tarjeta)"
                matched_pass2 += 1
                break

    print(f"\nResultados de la conciliación:")
    print(f"  - Operaciones MP totales: {len(mp_operations)}")
    print(f"  - [VERDE] Marcadas en Tarjeta correcta (10): {matched_pass1}")
    print(f"  - [AMARILLO] Rescatadas en Otras Tarjetas: {matched_pass2}")
    print(f"  - [NARANJA] Rescatadas por Fecha Cercana: {matched_pass3}")
    
    unmatched_mp = [mp for mp in mp_operations if not mp['matched']]
    print(f"  - Operaciones MP no encontradas definitivamente: {len(unmatched_mp)}")
    
    if unmatched_mp:
        print("\nResumen de fechas de los que todavía quedaron pendientes:")
        fechas_pendientes = pd.Series([mp['fecha'] for mp in unmatched_mp]).value_counts().sort_index()
        for fecha, count in fechas_pendientes.items():
            print(f"  * {fecha.strftime('%d/%m/%Y')}: {count} cupones")
            
    print(f"\nGuardando el archivo de Mercado Pago con los no encontrados marcados...")
    try:
        wb_mp = load_workbook(mp_file)
        ws_mp = wb_mp.active
        
        for mp in unmatched_mp:
            excel_row = mp['idx'] + 2
            for col in range(1, ws_mp.max_column + 1):
                ws_mp.cell(row=excel_row, column=col).fill = RED_FILL
                
        wb_mp.save(mp_file)
        print(f"¡Se actualizó {mp_file} marcando los pendientes finales en ROJO!")
    except Exception as e:
        print(f"Error al guardar {mp_file}: {e}")
    
    print(f"\nGuardando el archivo marcado como {OUTPUT_SISTEMA}...")
    try:
        if unmatched_mp:
            if "Pendientes MP" in wb.sheetnames:
                del wb["Pendientes MP"]
                
            ws_pendientes = wb.create_sheet("Pendientes MP")
            ws_pendientes.append(["Fecha", "Monto"])
            for cell in ws_pendientes[1]:
                cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                cell.font = Font(color="FFFFFF", bold=True)
            for mp in unmatched_mp:
                ws_pendientes.append([mp['fecha'].strftime('%d/%m/%Y'), mp['monto']])
            for cell in ws_pendientes['B'][1:]:
                cell.number_format = '"$"#,##0.00'
                
        wb.save(OUTPUT_SISTEMA)
        print("¡Guardado exitoso!")
    except Exception as e:
        print(f"Error al guardar el archivo: {e}")

    print("\n--- DETALLE EXACTO DE CUPONES NO ENCONTRADOS ---")
    col_id_idx = [i for i, c in enumerate(df_mp.columns) if 'id' in str(c).lower() or 'operation' in str(c).lower()][0]
    for mp in mp_operations:
        if not mp['matched']:
            id_op = df_mp.iloc[mp['idx'], col_id_idx]
            print(f"Fecha: {mp['fecha'].strftime('%d/%m/%Y')} | Monto: ${mp['monto']:,.2f} | ID Operacion: {id_op}")

if __name__ == "__main__":
    main()
