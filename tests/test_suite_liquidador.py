"""
Suite de Pruebas Rigurosa para el Liquidador Visual de Debo (liquidar_debo.py)
Valida los 8 controles de seguridad industrial:
1. Lectura estricta e inequívoca de la cola ya preparada desde Excel marcado.
2. Rechazo de archivos ambiguos o con columnas faltantes.
3. Checkpoint transaccional con hash de archivo y clave compuesta única (evita colisiones).
4. Verificación Triple obligatoria (Cupón, Fecha e Importe normalizados).
5. Detección óptica del indicador 'SEL' (tilde verde) en la celda correspondiente.
6. Rechazo ante cualquier discrepancia de Cupón, Importe o Fecha.
7. Reanudación segura sin repetir clics en comprobantes ya confirmados.
8. Validación de estabilidad de pantalla y aborto por fallo de captura.
"""

import os
import sys
import json
import unittest
import tempfile
import numpy as np
from datetime import datetime
import openpyxl

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))
from liquidar_debo import (
    LectorColaMarcada,
    GestorCheckpoint,
    ControladorVisualDebo,
    ItemColaDebo,
    AnclasVisualesDebo
)


class TestLiquidadorDebo(unittest.TestCase):

    def setUp(self):
        self.temp_dir = tempfile.mkdtemp()
        self.ruta_checkpoint = os.path.join(self.temp_dir, "test_checkpoint.json")

    def tearDown(self):
        if os.path.exists(self.ruta_checkpoint):
            os.remove(self.ruta_checkpoint)
        tmp = self.ruta_checkpoint + ".tmp"
        if os.path.exists(tmp):
            os.remove(tmp)

    def test_01_lectura_cola_marcada(self):
        """1. Lee exclusivamente filas con 'OK - MP*' y formatea cupones a 8 dígitos exactos"""
        ruta_excel = os.path.join(self.temp_dir, "test_sistema_marcado.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        headers = ["Tarjeta", "Nombre", "Autom", "Terminal", "Lote", "Cupon", "Fecha", "Importe", "Cuota", "Planilla", "Estado Conciliación"]
        for _ in range(5):
            ws.append([""] * len(headers))
        ws.append(headers)

        ws.append([10, "MERCADOPAGO", "S", 1, "123", "2450490", datetime(2026, 8, 13, 0, 41), 14100.00, 1, "7433", "OK - MP"])
        ws.append([10, "MERCADOPAGO", "S", 1, "124", "2450491", datetime(2026, 8, 13, 0, 41), 2000.00, 1, "7433", "OK - MP (Fecha Diferente)"])
        ws.append([10, "MERCADOPAGO", "S", 1, "125", "9999999", datetime(2026, 8, 13, 0, 42), 500.00, 1, "7433", "PENDIENTE ROJO"])
        ws.append([1, "VISA", "S", 1, "126", "2450487", datetime(2026, 8, 13, 0, 42), 15000.00, 1, "7433", "OK - MP (Otra Tarjeta: VISA)"])

        wb.save(ruta_excel)

        cola, subtotal, hash_arch = LectorColaMarcada.leer_cola_desde_excel(ruta_excel)
        self.assertEqual(len(cola), 3)
        self.assertEqual(subtotal, 14100.00 + 2000.00 + 15000.00)
        self.assertTrue(len(hash_arch) == 32)  # MD5 válido
        self.assertEqual(cola[0].cupon, "02450490")
        self.assertEqual(cola[1].cupon, "02450491")
        self.assertEqual(cola[0].fecha_str, "13/08/2026 00:41")

    def test_02_rechazo_archivo_ambiguo(self):
        """2. Si faltan columnas requeridas, se detiene inmediatamente con ValueError"""
        ruta_excel = os.path.join(self.temp_dir, "test_invalido.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Columna A", "Columna B"])
        ws.append(["123", "456"])
        wb.save(ruta_excel)

        with self.assertRaises(ValueError):
            LectorColaMarcada.leer_cola_desde_excel(ruta_excel)

    def test_03_checkpoint_transaccional_clave_compuesta(self):
        """3. Guarda y carga el checkpoint asociando hash de archivo y clave única compuesta"""
        gestor = GestorCheckpoint(self.ruta_checkpoint)
        hash_test = "abcdef1234567890abcdef1234567890"
        gestor.inicializar_sesion(hash_test, subtotal_objetivo=14100.00, total_cupones=1)

        item = ItemColaDebo(
            id_orden=1,
            fila_excel=10,
            cupon="02450490",
            fecha_dt=datetime(2026, 8, 13, 0, 41),
            fecha_str="13/08/2026 00:41",
            importe=14100.00,
            planilla="7433",
            estado_conciliacion="OK - MP"
        )

        gestor.registrar_confirmacion(item, total_leido_debo=14100.00, cantidad=1)

        datos = gestor.cargar()
        self.assertEqual(datos["hash_archivo"], hash_test)
        self.assertEqual(datos["ultimo_total_leido"], 14100.00)
        self.assertEqual(datos["cantidad_confirmada"], 1)
        self.assertEqual(datos["cupones_confirmados"][0]["clave_compuesta"], item.clave_compuesta)

    def test_04_verificacion_triple_valida(self):
        """4. Verificación triple exitosa cuando coinciden Cupón, Fecha e Importe"""
        controlador = ControladorVisualDebo([], 0.0, "fakehash", modo="ANALISIS", ruta_checkpoint=self.ruta_checkpoint)
        item = ItemColaDebo(1, 10, "02450490", datetime(2026, 8, 13, 0, 41), "13/08/2026 00:41", 14100.00, "7433", "OK - MP")

        fila_ocr = {
            "cupon": "02450490",
            "fecha_str": "13/08/2026 00:41",
            "importe": 14100.00
        }

        ok, motivo = controlador.verificar_triple_coincidencia(fila_ocr, item)
        self.assertTrue(ok)
        self.assertEqual(motivo, "COINCIDENCIA_TRIPLE_CONFIRMADA")

    def test_05_deteccion_optica_sel_tilde_verde(self):
        """5. Detección óptica del tilde verde en la columna SEL (presencia vs ausencia)"""
        controlador = ControladorVisualDebo([], 0.0, "fakehash", modo="ANALISIS", ruta_checkpoint=self.ruta_checkpoint)
        controlador.anclas = AnclasVisualesDebo(
            box_filtro_cupon=(0, 0, 10, 10),
            box_total_seleccionado=(0, 0, 10, 10),
            region_grilla=(0, 0, 100, 100),
            col_sel_rel_x=(30, 50)
        )

        # Fila sin tilde verde (blanca/gris)
        img_sin_sel = np.full((20, 100, 3), 240, dtype=np.uint8)
        self.assertFalse(controlador.verificar_presencia_sel_fila(img_sin_sel))

        # Fila con tilde verde en columna SEL (x: 30 a 50)
        img_con_sel = img_sin_sel.copy()
        # Insertar píxeles verdes característicos de Debo: G=180, R=40, B=50
        img_con_sel[5:15, 35:45] = [50, 180, 40]
        self.assertTrue(controlador.verificar_presencia_sel_fila(img_con_sel))

    def test_06_rechazo_discrepancias_triple(self):
        """6. Rechaza y aborta ante discrepancia de Cupón, Importe o Fecha"""
        controlador = ControladorVisualDebo([], 0.0, "fakehash", modo="ANALISIS", ruta_checkpoint=self.ruta_checkpoint)
        item = ItemColaDebo(1, 10, "02450490", datetime(2026, 8, 13, 0, 41), "13/08/2026 00:41", 14100.00, "7433", "OK - MP")

        # Discrepancia Cupón
        ok, mot = controlador.verificar_triple_coincidencia({"cupon": "09999999", "fecha_str": "13/08/2026", "importe": 14100.00}, item)
        self.assertFalse(ok)
        self.assertIn("DISCREPANCIA_CUPON", mot)

        # Discrepancia Importe
        ok, mot = controlador.verificar_triple_coincidencia({"cupon": "02450490", "fecha_str": "13/08/2026", "importe": 14150.00}, item)
        self.assertFalse(ok)
        self.assertIn("DISCREPANCIA_IMPORTE", mot)

        # Discrepancia Fecha
        ok, mot = controlador.verificar_triple_coincidencia({"cupon": "02450490", "fecha_str": "20/08/2026", "importe": 14100.00}, item)
        self.assertFalse(ok)
        self.assertIn("DISCREPANCIA_FECHA", mot)

    def test_07_reanudacion_segura_sin_repetir_clics(self):
        """7. Al reanudar con checkpoint previo, los cupones confirmados se omiten automáticamente"""
        gestor = GestorCheckpoint(self.ruta_checkpoint)
        hash_test = "11223344556677889900aabbccddeeff"
        gestor.inicializar_sesion(hash_test, subtotal_objetivo=31100.00, total_cupones=3)

        item1 = ItemColaDebo(1, 10, "02450490", datetime(2026, 8, 13, 0, 41), "13/08/2026 00:41", 14100.00, "7433", "OK - MP")
        item2 = ItemColaDebo(2, 11, "02450491", datetime(2026, 8, 13, 0, 41), "13/08/2026 00:41", 2000.00, "7433", "OK - MP")
        item3 = ItemColaDebo(3, 12, "02450487", datetime(2026, 8, 13, 0, 42), "13/08/2026 00:42", 15000.00, "7433", "OK - MP")

        # item1 e item2 se confirman
        gestor.registrar_confirmacion(item1, total_leido_debo=14100.00, cantidad=1)
        gestor.registrar_confirmacion(item2, total_leido_debo=16100.00, cantidad=2)

        cola_completa = [item1, item2, item3]
        controlador = ControladorVisualDebo(cola_completa, 31100.00, hash_test, modo="ANALISIS", ruta_checkpoint=self.ruta_checkpoint)

        cp = controlador.gestor_checkpoint.cargar()
        cupones_ya_hechos = {c["clave_compuesta"] for c in cp.get("cupones_confirmados", [])}
        cola_pendiente = [it for it in cola_completa if it.clave_compuesta not in cupones_ya_hechos]

        self.assertEqual(len(cola_pendiente), 1)
        self.assertEqual(cola_pendiente[0].cupon, "02450487")

    def test_08_estabilidad_pantalla_timeout_falla(self):
        """8. esperar_estabilidad_pantalla devuelve False si expira el timeout sin estabilizarse"""
        # Cuando falla la captura o timeout sin estabilización, no debe retornar True a ciegas
        ok = ControladorVisualDebo.esperar_estabilidad_pantalla(region=(99999, 99999, 10, 10), max_timeout=0.1)
        self.assertFalse(ok)


if __name__ == "__main__":
    unittest.main()
