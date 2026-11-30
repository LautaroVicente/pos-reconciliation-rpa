import os
from datetime import datetime
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font

INPUT_DIR = 'sample_data'
INPUT_MP = os.path.join(INPUT_DIR, 'mp_sample.xlsx')

# Priorizar 'Sistema 1.xlsx' si existe (sistema ya liquidado), sino 'Sistema.xlsx'
SYS_FILE_NEW = os.path.join(INPUT_DIR, 'Sistema 1.xlsx')
SYS_FILE_OLD = os.path.join(INPUT_DIR, 'Sistema.xlsx')
INPUT_SISTEMA = SYS_FILE_NEW if os.path.exists(SYS_FILE_NEW) else SYS_FILE_OLD

OUTPUT_DIR = 'output'
OUTPUT_SISTEMA = os.path.join(OUTPUT_DIR, 'Sistema_marcado_Branch_A.xlsx')
OUTPUT_MP = os.path.join(OUTPUT_DIR, 'mp_sample_marcado.xlsx')

GREEN_FILL = PatternFill(fill_type="solid", fgColor="C6EFCE")
YELLOW_FILL = PatternFill(fill_type="solid", fgColor="FFF2CC")
ORANGE_FILL = PatternFill(fill_type="solid", fgColor="FCE4D6")
RED_FILL = PatternFill(fill_type="solid", fgColor="F4CCCC")

TOLERANCE = 0.05
MAX_DAYS_DIFF = 15

# Terminales Point de Branch A
BRANCH_POINT_SERIALS = ['POS_TERM_A01', 'POS_TERM_A02']

def parse_excel_datetime(value):
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value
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
            if "tarjeta" in header and "tarjeta" not in columns:
                columns["tarjeta"] = idx
            elif "nombre" in header and "nombre" not in columns:
                columns["nombre"] = idx
            elif "fecha" in header and "fecha" not in columns:
                columns["fecha"] = idx
            elif "importe" in header and "importe" not in columns:
                columns["importe"] = idx
        
        if "fecha" in columns and "importe" in columns:
            return r, columns
            
    raise ValueError("No se encontro una hoja de Sistema con columnas Tarjeta/Nombre/Fecha/Importe.")

def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    if not os.path.exists(INPUT_SISTEMA):
        print(f"Error: No se encontro {INPUT_SISTEMA}")
        return

    if not os.path.exists(INPUT_MP):
        print(f"Error: No se encontro {INPUT_MP}")
        return

    print(f"=== INICIANDO CONCILIACION ESTACION BRANCH A ===")
    print(f"Archivo Mercado Pago: {INPUT_MP}")
    print(f"Archivo Sistema Local: {INPUT_SISTEMA}")
    print(f"Carpeta de salida: {OUTPUT_DIR}\n")

    # 1. Cargar Mercado Pago y Filtrar solo BRANCH A APPROVED (Point Branch A + QR 904)
    try:
        xl_mp = pd.ExcelFile(INPUT_MP)
        sheet_mp = 'Export collection' if 'Export collection' in xl_mp.sheet_names else xl_mp.sheet_names[0]
        df_mp = pd.read_excel(INPUT_MP, sheet_name=sheet_mp)
    except Exception as e:
        print(f"Error leyendo {INPUT_MP}: {e}")
        return

    # Limitar a las filas de operaciones (excluyendo resumenes finales)
    df_ops_all = df_mp.iloc[:7793].copy()

    col_status = 'Estado de la operación (status)'
    col_fecha = [c for c in df_ops_all.columns if 'fecha' in str(c).lower()][0]
    col_monto = [c for c in df_ops_all.columns if 'transaction_amount' in str(c).lower() or 'valor' in str(c).lower()][0]
    col_id = [c for c in df_ops_all.columns if 'operation' in str(c).lower() or 'número de operación' in str(c).lower()][0]
    col_point = [c for c in df_ops_all.columns if 'point' in str(c).lower()][0]
    col_caja = 'Número de caja externo (external_id)'

    # Criterio de filtrado Branch A:
    # 1. Dispositivo: Point de Branch A O bien QR terminado en 904
    # 2. Estado: EXCLUSIVAMENTE 'approved' (descartar cancelled, rejected, refunded)
    is_branch_a_point = df_ops_all[col_point].astype(str).str.strip().isin(BRANCH_POINT_SERIALS)
    is_branch_a_qr = df_ops_all[col_caja].astype(str).str.strip().str.endswith('904')
    is_approved = df_ops_all[col_status].astype(str).str.strip().str.lower() == 'approved'

    df_branch_a_mp = df_ops_all[(is_branch_a_point | is_branch_a_qr) & is_approved].copy()

    mp_operations = []
    for idx, row in df_branch_a_mp.iterrows():
        dt_val = parse_excel_datetime(row[col_fecha])
        fecha = dt_val.date() if dt_val is not None else None
        try:
            monto = float(row[col_monto])
            if fecha is not None and not pd.isna(monto):
                mp_operations.append({
                    'idx': idx, 
                    'fecha': fecha, 
                    'dt': dt_val, 
                    'monto': monto, 
                    'matched': False,
                    'point_id': row[col_point],
                    'ext_id': row[col_caja]
                })
        except:
            pass

    monto_total_bruto = sum(mp['monto'] for mp in mp_operations)
    print(f"Operaciones de MP totales en archivo: {len(df_ops_all)}")
    print(f"Operaciones de MP válidas APPROVED para BRANCH A: {len(mp_operations)} (Puntos: {is_branch_a_point.sum()}, QR 904: {is_branch_a_qr.sum()})")
    print(f"Monto Total Bruto MP Approved Branch A: ${monto_total_bruto:,.2f}\n")

    # 2. Cargar Sistema
    wb_sys = load_workbook(INPUT_SISTEMA)
    ws_sys = wb_sys['Hoja1'] if 'Hoja1' in wb_sys.sheetnames else wb_sys.active
    
    header_row, cols = find_sistema_layout(ws_sys)
    status_col = ws_sys.max_column + 1
    ws_sys.cell(header_row, status_col).value = "Estado Conciliación"
    ws_sys.cell(header_row, status_col).font = Font(bold=True)

    sistema_rows_pass1 = [] # Pool Mercado Pago
    sistema_rows_pass2 = [] # Pool Otras Tarjetas / CASHOUT

    for r in range(header_row + 1, ws_sys.max_row + 1):
        cell_fill = ws_sys.cell(r, 1).fill
        cell_color = cell_fill.fgColor.rgb if cell_fill and cell_fill.fgColor else None
        if cell_color in ["00C6EFCE", "FFC6EFCE", "00FFF2CC", "FFFFF2CC", "00FCE4D6", "FFFCE4D6"]:
            continue

        tarjeta_val = str(ws_sys.cell(r, cols.get('tarjeta', 1)).value or '').strip()
        nombre_val = str(ws_sys.cell(r, cols.get('nombre', 2)).value or '').strip().upper()
        fecha_val = ws_sys.cell(r, cols['fecha']).value
        monto_val = ws_sys.cell(r, cols['importe']).value

        dt = parse_excel_datetime(fecha_val)
        fecha = dt.date() if dt else None
        try:
            monto = float(monto_val) if monto_val is not None else None
        except:
            monto = None

        if fecha is not None and monto is not None:
            row_data = {'row': r, 'fecha': fecha, 'dt': dt, 'monto': monto, 'locked': False}
            is_mp = (tarjeta_val == '10' or 'MERCADOPAGO' in nombre_val)
            is_cashout = ('CASHOUT' in nombre_val)

            if is_mp and not is_cashout:
                sistema_rows_pass1.append(row_data)
            else:
                sistema_rows_pass2.append(row_data)

    print(f"Filas sistema Pool MP (Pasada 1 y 2): {len(sistema_rows_pass1)}")
    print(f"Filas sistema Pool Otras Tarjetas/CASHOUT (Pasada 3): {len(sistema_rows_pass2)}")

    matched_pass1 = 0
    matched_pass2 = 0
    matched_pass3 = 0

    # PASADA 1 (VERDE): MercadoPago Exacto (Fecha & Monto, Greedy por hora/segundos)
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
            for c in range(1, ws_sys.max_column):
                ws_sys.cell(r, c).fill = GREEN_FILL
            ws_sys.cell(r, status_col).value = "OK - MP (Branch A)"
            matched_pass1 += 1

    # PASADA 2 (NARANJA): MercadoPago Cercano (Monto Exacto, Fecha Cercana hasta 15 dias, Greedy)
    candidates_pass2 = []
    for i, mp in enumerate(mp_operations):
        if mp['matched']:
            continue
        for j, sys_row in enumerate(sistema_rows_pass1):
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
                            candidates_pass2.append((days_diff, diff_sec, i, j))
                    else:
                        candidates_pass2.append((days_diff, diff_sec, i, j))

    candidates_pass2.sort(key=lambda x: (x[0], x[1]))
    for days_diff, diff_sec, i, j in candidates_pass2:
        mp = mp_operations[i]
        sys_row = sistema_rows_pass1[j]
        if not mp['matched'] and not sys_row['locked']:
            sys_row['locked'] = True
            mp['matched'] = True
            r = sys_row['row']
            for c in range(1, ws_sys.max_column):
                ws_sys.cell(r, c).fill = ORANGE_FILL
            ws_sys.cell(r, status_col).value = "OK - MP (Fecha Diferente Branch A)"
            matched_pass2 += 1

    # PASADA 3 (AMARILLO): Rescate en Otras Tarjetas/CASHOUT (Fecha & Monto Exacto, No-Greedy)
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
                for c in range(1, ws_sys.max_column):
                    ws_sys.cell(r, c).fill = YELLOW_FILL
                ws_sys.cell(r, status_col).value = "OK - MP (Otra Tarjeta Branch A)"
                matched_pass3 += 1
                break

    unmatched_mp = [mp for mp in mp_operations if not mp['matched']]

    print("\n================ RESUMEN DE CONCILIACION BRANCH A ================")
    print(f"Total operaciones MP evaluadas (BRANCH A APPROVED): {len(mp_operations)}")
    print(f"  - [VERDE] Pasada 1 (MP Exacto): {matched_pass1}")
    print(f"  - [NARANJA] Pasada 2 (MP Fecha Cercana): {matched_pass2}")
    print(f"  - [AMARILLO] Pasada 3 (Otras Tarjetas Exacto): {matched_pass3}")
    print(f"  - TOTAL CONCILIADO: {matched_pass1 + matched_pass2 + matched_pass3} ({((matched_pass1 + matched_pass2 + matched_pass3)/len(mp_operations))*100:.2f}%)")
    print(f"  - [ROJO] Cupones MP Approved No Encontrados (Huérfanos): {len(unmatched_mp)}")
    print("=================================================================\n")

    if unmatched_mp:
        print("Desglose de cupones no encontrados por fecha:")
        fechas_pendientes = pd.Series([mp['fecha'] for mp in unmatched_mp]).value_counts().sort_index()
        for fecha, count in fechas_pendientes.items():
            print(f"  * {fecha.strftime('%d/%m/%Y')}: {count} cupones")

    # Guardar Excel MP Marcado
    print(f"\nGuardando Excel de Mercado Pago marcado en: {OUTPUT_MP}")
    wb_mp = load_workbook(INPUT_MP)
    ws_mp = wb_mp[sheet_mp] if sheet_mp in wb_mp.sheetnames else wb_mp.active

    for mp in unmatched_mp:
        excel_row = mp['idx'] + 2 # +2 por header en pandas dataframe
        for col in range(1, ws_mp.max_column + 1):
            ws_mp.cell(row=excel_row, column=col).fill = RED_FILL

    wb_mp.save(OUTPUT_MP)
    print("¡Archivo de Mercado Pago guardado exitosamente!")

    # Guardar Excel Sistema Marcado
    print(f"Guardando Excel del Sistema marcado en: {OUTPUT_SISTEMA}")
    if unmatched_mp:
        if "Pendientes MP Branch A" in wb_sys.sheetnames:
            del wb_sys["Pendientes MP Branch A"]

        ws_pendientes = wb_sys.create_sheet("Pendientes MP Branch A")
        ws_pendientes.append(["Fecha", "Monto", "ID Operacion", "Punto/Caja"])
        for cell in ws_pendientes[1]:
            cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            cell.font = Font(color="FFFFFF", bold=True)
        for mp in unmatched_mp:
            id_op = df_mp.iloc[mp['idx']][col_id]
            device = mp['point_id'] if pd.notna(mp['point_id']) else mp['ext_id']
            ws_pendientes.append([mp['fecha'].strftime('%d/%m/%Y'), mp['monto'], str(id_op), str(device)])
        for cell in ws_pendientes['B'][1:]:
            cell.number_format = '"$"#,##0.00'

    wb_sys.save(OUTPUT_SISTEMA)
    print("¡Archivo del Sistema guardado exitosamente!")

    print("\n--- DETALLE DE OPERACIONES BRANCH A HUERFANAS REALES (ROJAS) ---")
    for mp in unmatched_mp:
        id_op = df_mp.iloc[mp['idx']][col_id]
        print(f"Fecha: {mp['fecha'].strftime('%d/%m/%Y')} | Monto: ${mp['monto']:,.2f} | ID Operacion: {id_op}")

if __name__ == "__main__":
    main()
