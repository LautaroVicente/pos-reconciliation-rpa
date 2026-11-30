"""
Suite de Pruebas de Aceptación para la Conciliación de Mercado Pago vs Debo
Valida los 11 casos de prueba críticos requeridos por la especificación:
1. Pasada 0: Coincidencia explícita de primeros 3/4 y últimos 4 dígitos (+-2 días, +- $2.05).
2. Dos cupones con el mismo importe: Desempate Greedy por menor diferencia de tiempo.
3. Pasada 1: Coincidencia exacta de fecha y monto (+- $0.05).
4. Pasada 2: Coincidencia de fecha cercana (hasta 15 días, mismo monto).
5. Barrera dinámica de fin de mes: Día 01 del mes siguiente antes de las 01:59 AM (Aceptado) vs 02:00 AM en adelante (Rechazado).
6. Rescate en Otras Tarjetas con coincidencia de cupón (+-1 día).
7. Rescate en Otras Tarjetas sin coincidencia de cupón dentro de ventana posterior de 2 horas (t_MP <= t_Sis <= t_MP + 2h).
8. Rechazo estricto de causalidad temporal: venta en sistema anterior al cobro MP (t_Sis < t_MP - 60s).
9. Cupón faltante en sistema (debe quedar huérfano / Rojo).
10. Diferencia de importe mayor a $0.05 (debe quedar huérfano / Rojo).
11. Cuadre al centavo: Total Conciliado + Total Faltantes = Total Bruto Mercado Pago.
"""

import unittest
from datetime import datetime, timedelta
import pandas as pd

# Importaremos las funciones del motor desde automatizar_debo
import sys
import os
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from automatizar_debo import MotorConciliacion, CuponMP, VentaSistema


class TestConciliacionCascada(unittest.TestCase):

    def setUp(self):
        self.motor = MotorConciliacion()

    def test_01_pasada_0_cupon_explicito_tolerancia(self):
        """1. Pasada 0: primeros 3/4 + últimos 4 dígitos con tolerancia +- $2.05 y +- 2 días"""
        # MP ID: 169648005553 -> primeros 4: 1696, ultimos 4: 5553 -> cupon en sistema: 16965553
        mp = CuponMP(
            op_id="169648005553",
            fecha=datetime(2026, 8, 10, 14, 0, 0),
            monto=10000.00,
            status="approved"
        )
        # Sistema con diferencia de $2.00 y 1 día de diferencia
        sys_venta = VentaSistema(
            id_fila=1,
            tarjeta="10",
            nombre_tarjeta="MERCADOPAGO",
            cupon="16965553",
            lote="16965553",
            fecha=datetime(2026, 8, 11, 15, 0, 0),
            monto=10002.00,
            planilla="7400"
        )

        res = self.motor.ejecutar_cascada([mp], [sys_venta])
        self.assertEqual(len(res["conciliados"]), 1)
        self.assertEqual(res["conciliados"][0]["pasada"], 0)
        self.assertEqual(res["conciliados"][0]["sys_id"], 1)

    def test_02_dos_cupones_mismo_importe_greedy(self):
        """2. Dos cupones con el mismo importe: Greedy empareja por menor diferencia de tiempo"""
        # Dos cupones MP a las 10:00 y a las 12:00 de $5.000
        mp1 = CuponMP(op_id="101", fecha=datetime(2026, 8, 5, 10, 0, 0), monto=5000.00, status="approved")
        mp2 = CuponMP(op_id="102", fecha=datetime(2026, 8, 5, 12, 0, 0), monto=5000.00, status="approved")

        # Dos ventas en sistema: a las 10:05 y a las 12:02
        sys1 = VentaSistema(id_fila=1, tarjeta="10", nombre_tarjeta="MERCADOPAGO", cupon="001", lote="001",
                            fecha=datetime(2026, 8, 5, 10, 5, 0), monto=5000.00, planilla="7401")
        sys2 = VentaSistema(id_fila=2, tarjeta="10", nombre_tarjeta="MERCADOPAGO", cupon="002", lote="002",
                            fecha=datetime(2026, 8, 5, 12, 2, 0), monto=5000.00, planilla="7401")

        res = self.motor.ejecutar_cascada([mp1, mp2], [sys1, sys2])
        self.assertEqual(len(res["conciliados"]), 2)
        # mp1 debe emparejarse con sys1 (dif 5 min vs dif 122 min)
        match_mp1 = next(m for m in res["conciliados"] if m["op_id"] == "101")
        match_mp2 = next(m for m in res["conciliados"] if m["op_id"] == "102")
        self.assertEqual(match_mp1["sys_id"], 1)
        self.assertEqual(match_mp2["sys_id"], 2)

    def test_03_pasada_1_exacto(self):
        """3. Pasada 1: Exacto en fecha y monto +- $0.05"""
        mp = CuponMP(op_id="201", fecha=datetime(2026, 8, 15, 9, 30, 0), monto=1234.50, status="approved")
        sys = VentaSistema(id_fila=10, tarjeta="10", nombre_tarjeta="MERCADOPAGO", cupon="999", lote="999",
                           fecha=datetime(2026, 8, 15, 9, 31, 0), monto=1234.54, planilla="7402")

        res = self.motor.ejecutar_cascada([mp], [sys])
        self.assertEqual(len(res["conciliados"]), 1)
        self.assertEqual(res["conciliados"][0]["pasada"], 1)

    def test_04_pasada_2_fecha_cercana_hasta_15_dias(self):
        """4. Pasada 2: Misma tarjeta 10, monto exacto, fecha hasta 15 días"""
        mp = CuponMP(op_id="301", fecha=datetime(2026, 8, 5, 10, 0, 0), monto=8500.00, status="approved")
        # En sistema fue cargado 7 días después por cierre de planilla diferido
        sys = VentaSistema(id_fila=20, tarjeta="10", nombre_tarjeta="MERCADOPAGO", cupon="888", lote="888",
                           fecha=datetime(2026, 8, 12, 10, 0, 0), monto=8500.00, planilla="7410")

        res = self.motor.ejecutar_cascada([mp], [sys])
        self.assertEqual(len(res["conciliados"]), 1)
        self.assertEqual(res["conciliados"][0]["pasada"], 2)

    def test_05_barrera_fin_de_mes(self):
        """5. Barrera fin de mes: Día 01 mes M+1 antes de 01:59 AM (OK) vs 02:00 AM (Excluido)"""
        mp_fin_mes = CuponMP(op_id="401", fecha=datetime(2026, 8, 31, 23, 45, 0), monto=7000.00, status="approved")

        # Caso A: Sistema 01/09 a la 01:30 AM -> Válido (turno noche 31 de agosto)
        sys_valido = VentaSistema(id_fila=30, tarjeta="10", nombre_tarjeta="MERCADOPAGO", cupon="777", lote="777",
                                  fecha=datetime(2026, 9, 1, 1, 30, 0), monto=7000.00, planilla="7420")
        res_a = self.motor.ejecutar_cascada([mp_fin_mes], [sys_valido])
        self.assertEqual(len(res_a["conciliados"]), 1)

        # Caso B: Sistema 01/09 a las 02:01 AM -> Inválido (pertenece a septiembre)
        sys_invalido = VentaSistema(id_fila=31, tarjeta="10", nombre_tarjeta="MERCADOPAGO", cupon="778", lote="778",
                                    fecha=datetime(2026, 9, 1, 2, 1, 0), monto=7000.00, planilla="7421")
        res_b = self.motor.ejecutar_cascada([mp_fin_mes], [sys_invalido])
        self.assertEqual(len(res_b["conciliados"]), 0)
        self.assertEqual(len(res_b["pendientes"]), 1)

    def test_06_pasada_3_rescate_otra_tarjeta_con_cupon(self):
        """6. Rescate en Otra Tarjeta (Visa/Cashout) con coincidencia de cupón (+- 1 día)"""
        mp = CuponMP(op_id="17581097", fecha=datetime(2026, 8, 20, 15, 0, 0), monto=15000.00, status="approved")
        # El playero cobró por MP pero en Debo seleccionó Tarjeta 1 (VISA DEBITO) y tipeó el cupón
        sys_visa = VentaSistema(id_fila=40, tarjeta="1", nombre_tarjeta="VISA DEBITO", cupon="17581097", lote="17581097",
                                fecha=datetime(2026, 8, 20, 15, 2, 0), monto=15000.00, planilla="7430")

        res = self.motor.ejecutar_cascada([mp], [sys_visa])
        self.assertEqual(len(res["conciliados"]), 1)
        self.assertEqual(res["conciliados"][0]["pasada"], 3)
        self.assertIn("VISA DEBITO", res["conciliados"][0]["motivo"])

    def test_07_pasada_3_rescate_sin_cupon_ventana_2_horas(self):
        """7. Rescate en Otra Tarjeta sin cupón: t_MP - 60s <= t_Sis <= t_MP + 2h en el mismo día civil"""
        mp = CuponMP(op_id="501", fecha=datetime(2026, 8, 22, 18, 0, 0), monto=9200.00, status="approved")
        # Sistema cargado 45 minutos después bajo Tarjeta 5 (MASTERCARD)
        sys_mc = VentaSistema(id_fila=50, tarjeta="5", nombre_tarjeta="MASTERCARD", cupon="000", lote="000",
                              fecha=datetime(2026, 8, 22, 18, 45, 0), monto=9200.00, planilla="7440")

        res = self.motor.ejecutar_cascada([mp], [sys_mc])
        self.assertEqual(len(res["conciliados"]), 1)
        self.assertEqual(res["conciliados"][0]["pasada"], 3)

    def test_08_rechazo_causalidad_temporal(self):
        """8. Rechazo estricto: venta en sistema cargada ANTES de MP sin cupón (t_Sis < t_MP - 60s)"""
        mp = CuponMP(op_id="601", fecha=datetime(2026, 8, 25, 20, 0, 0), monto=3000.00, status="approved")
        # Venta cargada 10 minutos antes en VISA (imposible que el cliente haya pagado después)
        sys_antes = VentaSistema(id_fila=60, tarjeta="1", nombre_tarjeta="VISA", cupon="123", lote="123",
                                 fecha=datetime(2026, 8, 25, 19, 50, 0), monto=3000.00, planilla="7450")

        res = self.motor.ejecutar_cascada([mp], [sys_antes])
        self.assertEqual(len(res["conciliados"]), 0)
        self.assertEqual(len(res["pendientes"]), 1)

    def test_09_cupon_faltante_rojo(self):
        """9. Cupón de Mercado Pago sin contraparte en sistema queda huérfano (Rojo)"""
        mp_huerfano = CuponMP(op_id="701", fecha=datetime(2026, 8, 10, 11, 0, 0), monto=4444.00, status="approved")

        res = self.motor.ejecutar_cascada([mp_huerfano], [])
        self.assertEqual(len(res["conciliados"]), 0)
        self.assertEqual(len(res["pendientes"]), 1)
        self.assertEqual(res["pendientes"][0]["op_id"], "701")

    def test_10_diferencia_de_importe_mayor_a_5_centavos(self):
        """10. Diferencia de importe mayor a $0.05 no debe forzarse en pasadas 1-3"""
        mp = CuponMP(op_id="801", fecha=datetime(2026, 8, 12, 10, 0, 0), monto=5000.00, status="approved")
        # En sistema difiere por 10 centavos y no coincide cupón
        sys_diff = VentaSistema(id_fila=70, tarjeta="10", nombre_tarjeta="MERCADOPAGO", cupon="000", lote="000",
                                fecha=datetime(2026, 8, 12, 10, 0, 0), monto=5000.10, planilla="7460")

        res = self.motor.ejecutar_cascada([mp], [sys_diff])
        self.assertEqual(len(res["conciliados"]), 0)
        self.assertEqual(len(res["pendientes"]), 1)

    def test_11_cuadre_al_centavo(self):
        """11. Cuadre estricto al centavo: Total Conciliado + Total Pendientes == Total Bruto MP"""
        mps = [
            CuponMP(op_id="1", fecha=datetime(2026, 8, 1, 10, 0, 0), monto=1000.00, status="approved"),
            CuponMP(op_id="2", fecha=datetime(2026, 8, 2, 10, 0, 0), monto=2500.50, status="approved"),
            CuponMP(op_id="3", fecha=datetime(2026, 8, 3, 10, 0, 0), monto=7300.25, status="approved")
        ]
        # Solo concilian mp1 y mp2
        syss = [
            VentaSistema(id_fila=1, tarjeta="10", nombre_tarjeta="MERCADOPAGO", cupon="01", lote="01",
                         fecha=datetime(2026, 8, 1, 10, 0, 0), monto=1000.00, planilla="1"),
            VentaSistema(id_fila=2, tarjeta="10", nombre_tarjeta="MERCADOPAGO", cupon="02", lote="02",
                         fecha=datetime(2026, 8, 2, 10, 0, 0), monto=2500.50, planilla="1")
        ]
        res = self.motor.ejecutar_cascada(mps, syss)
        total_bruto_mp = sum(m.monto for m in mps)
        total_conciliado = sum(c["monto"] for c in res["conciliados"])
        total_pendientes = sum(p["monto"] for p in res["pendientes"])

        self.assertAlmostEqual(total_conciliado + total_pendientes, total_bruto_mp, places=2)
        self.assertAlmostEqual(res["subtotal_seleccion_debo"], 3500.50, places=2)


if __name__ == '__main__':
    unittest.main()
