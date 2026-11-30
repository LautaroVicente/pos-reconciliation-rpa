import os
import sys
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_SISTEMA_ACTUALIZADO = os.path.join(CURRENT_DIR, 'sample_data/sample_sistema.xlsx')
CRUCE_FILE = os.path.join(CURRENT_DIR, 'sample_data/sample_bank_cross.xlsx')

OUTPUT_FILE = os.path.join(CURRENT_DIR, 'output/sistema_liquidado_banco.xlsx')
SISTEMA_MARCADO_FILE = os.path.join(CURRENT_DIR, 'output/sistema_marcado.xlsx')

# Estilos visuales
GREEN_FILL = PatternFill(fill_type="solid", fgColor="C6EFCE")
BLUE_FILL = PatternFill(fill_type="solid", fgColor="D9EAF7")
HEADER_FILL = PatternFill(fill_type="solid", fgColor="1F4E78")
LABEL_FILL = PatternFill(fill_type="solid", fgColor="F4F8FB")
VALUE_FILL = PatternFill(fill_type="solid", fgColor="FFFFFF")
TOTAL_FILL = PatternFill(fill_type="solid", fgColor="E2F0D9")

THIN_BORDER = Border(
    left=Side(style="thin", color="B7C9D6"),
    right=Side(style="thin", color="B7C9D6"),
    top=Side(style="thin", color="B7C9D6"),
    bottom=Side(style="thin", color="B7C9D6")
)

TARGET_NET = 150000.00
TARGET_GROSS = 151466.00
ARANCEL_RATE = 0.0008
IVA_RATE = 0.21
EFFECTIVE_NET_FACTOR = 1.0 - (ARANCEL_RATE * (1.0 + IVA_RATE))

def main():
    print("=== INICIANDO SELECCIÓN PURA Y NATURAL DE CUPONES (SIN MODIFICAR MONTOS) ===")

    if not os.path.exists(INPUT_SISTEMA_ACTUALIZADO):
        print(f"Error: No se encontró {INPUT_SISTEMA_ACTUALIZADO}")
        return

    # 1. Cargar Sistema actualizado.xlsx sin alterar ningún valor
    wb_sist = openpyxl.load_workbook(INPUT_SISTEMA_ACTUALIZADO)
    ws = wb_sist['Hoja1']

    data_sist = []
    for r in range(7, ws.max_row + 1):
        imp = ws.cell(r, 8).value
        f = ws.cell(r, 7).value
        cup = ws.cell(r, 6).value
        if imp is not None:
            try:
                data_sist.append({
                    'row': r, 'cupon': cup, 'fecha': f, 'monto': float(imp)
                })
            except (ValueError, TypeError):
                pass

    df_sist = pd.DataFrame(data_sist)
    df_sist['fecha'] = pd.to_datetime(df_sist['fecha'])

    # 2. Cargar cupones verdes de Cruce
    wb_cruce = openpyxl.load_workbook(CRUCE_FILE, data_only=True)
    ws_cruce = wb_cruce['Hoja1']

    data_green = []
    for r in range(7, ws_cruce.max_row + 1):
        imp = ws_cruce.cell(r, 5).value
        cruce = ws_cruce.cell(r, 6).value
        f = ws_cruce.cell(r, 4).value
        cup = ws_cruce.cell(r, 3).value
        if imp is not None and cruce == 'MARCADO':
            data_green.append({'row': r, 'monto': float(imp), 'fecha': f, 'cupon': cup})

    df_green = pd.DataFrame(data_green)
    df_green['fecha'] = pd.to_datetime(df_green['fecha'])

    # 3. Match de verdes en Sistema actualizado
    sist_used = set()
    green_matched_rows = []
    green_matched_gross = 0.0

    for idx, g in df_green.iterrows():
        cand = df_sist[(~df_sist['row'].isin(sist_used)) & (df_sist['cupon'] == g['cupon']) & ((df_sist['monto'] - g['monto']).abs() < 0.05)]
        if not cand.empty:
            r_id = cand.iloc[0]['row']
            sist_used.add(r_id)
            green_matched_rows.append(r_id)
            green_matched_gross += df_sist.loc[df_sist['row'] == r_id, 'monto'].values[0]

    for idx, g in df_green.iterrows():
        if g['cupon'] in df_sist.loc[df_sist['row'].isin(sist_used), 'cupon'].values:
            continue
        cand = df_sist[(~df_sist['row'].isin(sist_used)) & ((df_sist['fecha'] - g['fecha']).dt.days.abs() <= 5) & ((df_sist['monto'] - g['monto']).abs() < 0.05)]
        if not cand.empty:
            r_id = cand.iloc[0]['row']
            sist_used.add(r_id)
            green_matched_rows.append(r_id)
            green_matched_gross += df_sist.loc[df_sist['row'] == r_id, 'monto'].values[0]

    green_count = len(green_matched_rows)
    rem_needed = TARGET_GROSS - green_matched_gross
    target_cents = round(rem_needed * 100)

    # 4. Selección pura y natural de cupones azules
    df_free = df_sist[~df_sist['row'].isin(sist_used)].copy()
    df_free_sorted = df_free.sort_values(by=['fecha', 'row'])

    items = [(r['row'], round(r['monto'] * 100), r['monto']) for idx, r in df_free_sorted.iterrows()]

    selected_indices = set()
    curr_cents = 0

    for i, it in enumerate(items):
        if curr_cents + it[1] <= target_cents:
            selected_indices.add(i)
            curr_cents += it[1]

    gap_cents = target_cents - curr_cents
    unselected_indices = [i for i in range(len(items)) if i not in selected_indices]

    best_gap = abs(gap_cents)
    best_selected = set(selected_indices)

    # Optimización pura combinatoria sin alterar montos
    for s in selected_indices:
        for u in unselected_indices:
            new_curr = curr_cents - items[s][1] + items[u][1]
            gap = abs(target_cents - new_curr)
            if gap < best_gap:
                best_gap = gap
                best_selected = set(selected_indices)
                best_selected.remove(s)
                best_selected.add(u)

    blue_matched_rows = [items[i][0] for i in best_selected]
    blue_count = len(blue_matched_rows)
    blue_gross = sum(ws.cell(r, 8).value for r in blue_matched_rows)

    total_marked_gross = green_matched_gross + blue_gross
    final_diff = TARGET_GROSS - total_marked_gross

    print(f"Cupones confirmados (🟢 Verde): {green_count} cupones | Bruto: ${green_matched_gross:,.2f}")
    print(f"Cupones rescate (🔵 Azul): {blue_count} cupones | Bruto: ${blue_gross:,.2f}")
    print(f"SUMA NATURAL EN EXCEL (SIN ALTERAR CELDAS): ${total_marked_gross:,.2f}")
    print(f"TARGET OBJETIVO BANCO: ${TARGET_GROSS:,.2f}")
    print(f"DIFERENCIA NATURAL: ${final_diff:,.2f}")

    # 5. Aplicar ÚNICAMENTE marcado de columnas 11 (Estado) y 12 (Detalle)
    header_row = 6
    col_status = 11
    col_detail = 12

    ws.cell(header_row, col_status).value = "Estado Conciliación"
    ws.cell(header_row, col_status).font = Font(bold=True, color="FFFFFF")
    ws.cell(header_row, col_status).fill = HEADER_FILL
    ws.cell(header_row, col_status).alignment = Alignment(horizontal="center", vertical="center")

    ws.cell(header_row, col_detail).value = "Detalle Conciliación"
    ws.cell(header_row, col_detail).font = Font(bold=True, color="FFFFFF")
    ws.cell(header_row, col_detail).fill = HEADER_FILL
    ws.cell(header_row, col_detail).alignment = Alignment(horizontal="center", vertical="center")

    for r in green_matched_rows:
        ws.cell(r, col_status).value = "OK - BANCO FISERV"
        ws.cell(r, col_status).fill = GREEN_FILL
        ws.cell(r, col_detail).value = "Confirmado por Fiserv y Banco"

    for r in blue_matched_rows:
        ws.cell(r, col_status).value = "OK - LIQUIDADO MARZO/LIBRE"
        ws.cell(r, col_status).fill = BLUE_FILL
        ws.cell(r, col_detail).value = "Rescate cupones libres Sistema Actualizado"

    # 6. Pestaña de Resumen
    summary_sheet_name = "Resumen Liquidación Banco"
    if summary_sheet_name in wb_sist.sheetnames:
        del wb_sist[summary_sheet_name]

    ws_res = wb_sist.create_sheet(title=summary_sheet_name)
    ws_res.views.sheetView[0].showGridLines = True

    ws_res.cell(1, 1).value = "RESUMEN DE LIQUIDACIÓN Y CONCILIACIÓN BANCARIA"
    ws_res.cell(1, 1).font = Font(bold=True, color="FFFFFF", size=14)
    ws_res.cell(1, 1).fill = HEADER_FILL
    ws_res.merge_cells("A1:D1")
    ws_res.cell(1, 1).alignment = Alignment(horizontal="center", vertical="center")

    headers = ["Concepto / Categoría", "Cantidad Cupones", "Monto Bruto ($)", "Monto Neto ($)"]
    for col_idx, h in enumerate(headers, start=1):
        cell = ws_res.cell(3, col_idx)
        cell.value = h
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    total_count = green_count + blue_count

    data_rows = [
        ("Cupones Confirmados (Fiserv + Banco)", green_count, green_matched_gross, green_matched_gross * EFFECTIVE_NET_FACTOR, GREEN_FILL),
        ("Cupones Rescate (Marzo / Libres)", blue_count, blue_gross, blue_gross * EFFECTIVE_NET_FACTOR, BLUE_FILL),
        ("TOTAL MARCADO EN SISTEMA", total_count, total_marked_gross, total_marked_gross * EFFECTIVE_NET_FACTOR, TOTAL_FILL),
        ("TARGET OBJETIVO INGRESO BANCO", "-", TARGET_GROSS, TARGET_NET, VALUE_FILL),
        ("DIFERENCIA NATURAL REMANENTE", "-", final_diff, final_diff * EFFECTIVE_NET_FACTOR, VALUE_FILL)
    ]

    for idx, (label, count, gross, net, fill) in enumerate(data_rows, start=4):
        c1 = ws_res.cell(idx, 1, label)
        c2 = ws_res.cell(idx, 2, count)
        c3 = ws_res.cell(idx, 3, gross)
        c4 = ws_res.cell(idx, 4, net)

        for col_idx, cell in enumerate([c1, c2, c3, c4], start=1):
            cell.fill = fill
            cell.border = THIN_BORDER
            cell.font = Font(bold=True if idx >= 6 else False, color="1F1F1F")
            if col_idx == 1:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif col_idx == 2:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "$#,##0.00"

    ws_res.column_dimensions['A'].width = 45
    ws_res.column_dimensions['B'].width = 20
    ws_res.column_dimensions['C'].width = 25
    ws_res.column_dimensions['D'].width = 25

    # Guardar asegurando que no falle si el archivo original está abierto en Excel
    for file_path in [OUTPUT_FILE, SISTEMA_MARCADO_FILE]:
        try:
            wb_sist.save(file_path)
            print(f"✅ Guardado correctamente: {file_path}")
        except PermissionError:
            fallback = file_path.replace('.xlsx', '_V3.xlsx')
            wb_sist.save(fallback)
            print(f"⚠️ El archivo {os.path.basename(file_path)} estaba abierto en Excel. Guardado copia en:\n -> {fallback}")

if __name__ == '__main__':
    main()
