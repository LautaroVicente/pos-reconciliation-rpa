from datetime import datetime, timedelta
from pathlib import Path
import openpyxl
import pandas as pd

OUT = Path(__file__).resolve().parent


def main():
    base_dt = datetime(2026, 8, 10, 10, 15, 0)

    # 1. Synthetic Mercado Pago settlement export (Argentine DD/MM/YYYY format)
    mp_rows = [
        {
            "Fecha de creación (date_created)": base_dt.strftime("%d/%m/%Y %H:%M:%S"),
            "Número de operación de Mercado Pago (operation_id)": "169648005553",
            "Estado de la operación (status)": "approved",
            "Valor de la compra (transaction_amount)": 15250.00,
            "Mercado Pago Point (id)": "POS_TERM_A01",
            "Número de caja externo (external_reference)": "BR-101",
            "Tipo de operación (operation_type)": "regular_payment",
        },
        {
            "Fecha de creación (date_created)": (base_dt + timedelta(hours=2)).strftime("%d/%m/%Y %H:%M:%S"),
            "Número de operación de Mercado Pago (operation_id)": "169648009911",
            "Estado de la operación (status)": "approved",
            "Valor de la compra (transaction_amount)": 8400.50,
            "Mercado Pago Point (id)": "",
            "Número de caja externo (external_reference)": "BR-POS-101",
            "Tipo de operación (operation_type)": "pos_payment",
        },
        {
            "Fecha de creación (date_created)": (base_dt + timedelta(days=1)).strftime("%d/%m/%Y %H:%M:%S"),
            "Número de operación de Mercado Pago (operation_id)": "169648007722",
            "Estado de la operación (status)": "approved",
            "Valor de la compra (transaction_amount)": 22100.00,
            "Mercado Pago Point (id)": "POS_TERM_A02",
            "Número de caja externo (external_reference)": "BR-101",
            "Tipo de operación (operation_type)": "regular_payment",
        },
    ]
    pd.DataFrame(mp_rows).to_excel(OUT / "mp_sample.xlsx", index=False)

    # 2. Synthetic Local ERP export (Sistema) - headers on row 6
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Hoja1"
    for _ in range(5):
        ws.append([""] * 10)
    headers = ["Tarjeta", "Nombre", "Autom", "Terminal", "Lote", "Cupon", "Fecha", "Importe", "Cuota", "Planilla"]
    ws.append(headers)
    ws.append([10, "MERCADOPAGO", "S", 1, "1696", "16965553", base_dt + timedelta(minutes=2), 15250.00, 1, "7401"])
    ws.append([10, "MERCADOPAGO", "S", 1, "1696", "16969911", base_dt + timedelta(hours=2, minutes=1), 8400.50, 1, "7401"])
    ws.append([10, "MERCADOPAGO", "S", 1, "1696", "16967722", base_dt + timedelta(days=1, minutes=3), 22100.00, 1, "7402"])
    wb.save(OUT / "sample_sistema.xlsx")

    # 3. Pre-marked queue for liquidar_debo.py --modo ANALISIS
    ws.cell(6, 11, "Estado Conciliación")
    ws.cell(7, 11, "OK - MP (Pasada 0)")
    ws.cell(8, 11, "OK - MP (Pasada 1)")
    ws.cell(9, 11, "OK - MP (Pasada 1)")
    wb.save(OUT / "sample_sistema_marcado.xlsx")

    print("Generated sample_data for pos-reconciliation-rpa.")


if __name__ == "__main__":
    main()
