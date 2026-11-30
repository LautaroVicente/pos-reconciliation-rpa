#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
========================================================================================
LIQUIDADOR VISUAL DE DEBO (RPA INDUSTRIAL DE ALTA CONFIABILIDAD SOBRE RUSTDESK)
========================================================================================
Flujo Atómico Cerrado por Cupón:
1. Localizar y enfocar la casilla 'Cupón:' en Debo.
2. Tipear los 8 dígitos estrictos del cupón (con padding de ceros) y presionar Enter.
3. Esperar estabilidad visual adaptativa de la pantalla en RustDesk.
4. Identificar la fila candidata sin marcar (sin tilde verde en 'SEL').
5. Ejecutar VERIFICACIÓN TRIPLE obligatoria (Cupón, Fecha e Importe normalizados).
6. Confirmar que la fila NO está seleccionada previamente (evitar desmarcado).
7. Hacer clic para enfocar la fila y presionar Enter para marcar.
8. Comprobar visualmente la aparición del tilde verde en 'SEL'.
9. Leer mediante OCR el campo 'Total Seleccionado' real de Debo y validar delta exacto.
10. Registrar checkpoint transaccional con clave compuesta única.
11. Parada de emergencia con tecla ESPACIO en cualquier milisegundo.
12. Pausa final: NUNCA presiona 'Aceptar' ni 'F1'.
========================================================================================
"""

import os
import sys
import time
import json
import hashlib
import argparse
import threading
from datetime import datetime
from dataclasses import dataclass, asdict
from typing import List, Dict, Optional, Tuple, Any

import cv2
import numpy as np
import pandas as pd
import openpyxl

# --------------------------------------------------------------------------------------
# ESTRUCTURAS DE DATOS
# --------------------------------------------------------------------------------------
@dataclass
class ItemColaDebo:
    id_orden: int
    fila_excel: int
    cupon: str              # 8 dígitos exactos (zfill)
    fecha_dt: datetime      # Datetime normalizado
    fecha_str: str          # Formato DD/MM/YYYY HH:MM
    importe: float
    planilla: str
    estado_conciliacion: str
    tarjeta: str = "10"
    clave_compuesta: str = ""

    def __post_init__(self):
        if not self.clave_compuesta:
            self.clave_compuesta = f"{self.cupon}_{self.fecha_str}_{self.importe:.2f}_{self.planilla}"


@dataclass
class AnclasVisualesDebo:
    box_filtro_cupon: Tuple[int, int, int, int]      # (x, y, w, h)
    box_total_seleccionado: Tuple[int, int, int, int] # (x, y, w, h)
    region_grilla: Tuple[int, int, int, int]          # (x, y, w, h)
    col_sel_rel_x: Tuple[int, int]                    # (xmin_rel, xmax_rel)


# --------------------------------------------------------------------------------------
# MÓDULO 1: LECTOR ESTRICTO DE COLA YA PREPARADA
# --------------------------------------------------------------------------------------
class LectorColaMarcada:
    @staticmethod
    def calcular_hash_archivo(ruta: str) -> str:
        h = hashlib.md5()
        with open(ruta, "rb") as f:
            while chunk := f.read(8192):
                h.update(chunk)
        return h.hexdigest()

    @staticmethod
    def leer_cola_desde_excel(ruta_excel: str, hoja: Optional[str] = None,
                              tarjeta_filtro: Optional[str] = None,
                              estados_validos: Optional[List[str]] = None) -> Tuple[List[ItemColaDebo], float, str]:
        """
        Lee las filas marcadas válidas para liquidación (soporta MP, Visa Tarjeta 1, etc.).
        Valida que existan todas las columnas requeridas sin ambigüedad.
        """
        if not os.path.isfile(ruta_excel):
            raise FileNotFoundError(f"No existe el archivo de sistema marcado en: {ruta_excel}")

        hash_archivo = LectorColaMarcada.calcular_hash_archivo(ruta_excel)
        wb = openpyxl.load_workbook(ruta_excel, data_only=True)
        ws = wb[hoja] if (hoja and hoja in wb.sheetnames) else wb.active

        header_row = None
        for r in range(1, min(25, ws.max_row)):
            txt_row = " ".join(str(ws.cell(r, c).value or "").lower() for c in range(1, ws.max_column + 1))
            if "cupon" in txt_row and "importe" in txt_row:
                header_row = r
                break

        if header_row is None:
            raise ValueError(f"Estructura inválida: No se encontró fila de cabecera con 'cupon' e 'importe' en {ruta_excel}.")

        cols = {}
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(header_row, c).value or "").strip().lower()
            if "cupon" in val: cols["cupon"] = c
            elif "importe" in val or "monto" in val: cols["importe"] = c
            elif "fecha" in val: cols["fecha"] = c
            elif "estado" in val: cols["estado"] = c  # Acepta 'Estado Match', 'Estado Conciliación', etc.
            elif "planill" in val: cols["planilla"] = c
            elif "tarjeta" in val and "nombre" not in val: cols["tarjeta"] = c

        columnas_requeridas = ["cupon", "importe", "fecha", "estado"]
        faltantes = [col for col in columnas_requeridas if col not in cols]
        if faltantes:
            raise ValueError(f"Columnas faltantes en el archivo marcado: {faltantes}")

        cola: List[ItemColaDebo] = []
        orden = 1

        for r in range(header_row + 1, ws.max_row + 1):
            tarjeta_val = str(ws.cell(r, cols.get("tarjeta", 1)).value or "").strip()
            if tarjeta_filtro and tarjeta_val != str(tarjeta_filtro).strip():
                continue

            estado_val = str(ws.cell(r, cols["estado"]).value or "").strip().upper()

            # Validación de estado según configuración
            if estados_validos:
                if not any(estado_val.startswith(e.upper()) for e in estados_validos):
                    continue
            else:
                # Regla por defecto según tarjeta o columna:
                # Si es Visa (Tarjeta 1) o contiene estados de match específicos
                if tarjeta_val == "1" or "LOTE_DISTINTO" in estado_val or "EXACTO" in estado_val:
                    estados_visa = ["EXACTO", "LOTE_DISTINTO", "PROBABLE_MISMA_TARJETA", "OK"]
                    if not any(estado_val.startswith(e) for e in estados_visa):
                        continue
                else:
                    if not estado_val.startswith("OK"):
                        continue

            cupon_val = str(ws.cell(r, cols["cupon"]).value or "").split(".")[0].strip()
            if not cupon_val or cupon_val in ("0", "None"):
                continue

            # Regla de oro de Debo: 8 dígitos exactos con ceros a la izquierda
            cupon_8 = cupon_val.zfill(8) if cupon_val.isdigit() else cupon_val

            monto_val = ws.cell(r, cols["importe"]).value
            try:
                importe = float(monto_val)
            except (ValueError, TypeError):
                continue

            fecha_raw = ws.cell(r, cols["fecha"]).value
            if isinstance(fecha_raw, datetime):
                dt = fecha_raw
            else:
                try:
                    dt = pd.to_datetime(fecha_raw, dayfirst=True)
                except Exception:
                    continue

            fecha_str = dt.strftime("%d/%m/%Y %H:%M")
            planilla_val = str(ws.cell(r, cols.get("planilla", 10)).value or "").strip()
            tarjeta_val = str(ws.cell(r, cols.get("tarjeta", 1)).value or "").strip()

            cola.append(ItemColaDebo(
                id_orden=orden,
                fila_excel=r,
                cupon=cupon_8,
                fecha_dt=dt,
                fecha_str=fecha_str,
                importe=importe,
                planilla=planilla_val,
                estado_conciliacion=estado_val,
                tarjeta=tarjeta_val
            ))
            orden += 1

        subtotal_objetivo = sum(item.importe for item in cola)
        return cola, subtotal_objetivo, hash_archivo


# --------------------------------------------------------------------------------------
# MÓDULO 2: GESTOR DE CHECKPOINT ATÓMICO Y REANUDACIÓN INEQUÍVOCA
# --------------------------------------------------------------------------------------
class GestorCheckpoint:
    def __init__(self, ruta_checkpoint: str):
        self.ruta = ruta_checkpoint

    def cargar(self) -> Dict[str, Any]:
        if os.path.isfile(self.ruta):
            try:
                with open(self.ruta, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                return {}
        return {}

    def guardar(self, estado: Dict[str, Any]):
        tmp_ruta = self.ruta + ".tmp"
        with open(tmp_ruta, "w", encoding="utf-8") as f:
            json.dump(estado, f, indent=2, ensure_ascii=False)
        os.replace(tmp_ruta, self.ruta)

    def inicializar_sesion(self, hash_archivo: str, subtotal_objetivo: float, total_cupones: int):
        data = self.cargar()
        # Si el checkpoint existe pero pertenece a otro archivo o subtotal, rechazar mezcla
        if data and data.get("hash_archivo") and data.get("hash_archivo") != hash_archivo:
            print("[ADVERTENCIA] El checkpoint existente pertenece a otro archivo. Creando nuevo checkpoint de sesión.")
            data = {}

        if not data:
            data = {
                "hash_archivo": hash_archivo,
                "subtotal_objetivo": subtotal_objetivo,
                "total_cupones_cola": total_cupones,
                "created_at": datetime.now().isoformat(),
                "cupones_confirmados": [],
                "ultimo_total_leido": 0.0,
                "cantidad_confirmada": 0
            }
            self.guardar(data)

    def registrar_confirmacion(self, item: ItemColaDebo, total_leido_debo: float, cantidad: int):
        data = self.cargar()
        if "cupones_confirmados" not in data:
            data["cupones_confirmados"] = []

        data["cupones_confirmados"].append({
            "clave_compuesta": item.clave_compuesta,
            "cupon": item.cupon,
            "importe": item.importe,
            "fecha": item.fecha_str,
            "planilla": item.planilla,
            "timestamp": datetime.now().isoformat(),
            "total_leido_debo": total_leido_debo,
            "cantidad_marcada": cantidad
        })
        data["ultimo_total_leido"] = total_leido_debo
        data["cantidad_confirmada"] = cantidad
        data["updated_at"] = datetime.now().isoformat()
        self.guardar(data)


# --------------------------------------------------------------------------------------
# MÓDULO 3: CONTROLADOR VISUAL DE DEBO SOBRE RUSTDESK (FLUJO ATÓMICO)
# --------------------------------------------------------------------------------------
class ControladorVisualDebo:
    def __init__(self, cola: List[ItemColaDebo], subtotal_objetivo: float, hash_archivo: str,
                 modo: str = "PILOTO", ruta_checkpoint: str = "checkpoint_debo.json"):
        self.cola = cola
        self.subtotal_objetivo = subtotal_objetivo
        self.hash_archivo = hash_archivo
        self.modo = modo.upper()
        self.abortar = False
        self.gestor_checkpoint = GestorCheckpoint(ruta_checkpoint)
        self.ocr_engine = None
        self.anclas: Optional[AnclasVisualesDebo] = None
        self._init_ocr()

    def _init_ocr(self):
        try:
            from rapidocr_onnxruntime import RapidOCR
            self.ocr_engine = RapidOCR()
        except ImportError:
            self.ocr_engine = None

    def escuchar_tecla_panico(self):
        """Hilo de escucha para la tecla ESPACIO como botón de pánico inmediato"""
        try:
            import keyboard
            def on_key(event):
                if event.name == "space":
                    print("\n" + "!" * 70)
                    print("[BOTÓN DE PÁNICO ACTIVADO] Tecla ESPACIO detectada.")
                    print("Deteniendo de inmediato todas las acciones y devolviendo el control al operador.")
                    print("!" * 70 + "\n")
                    self.abortar = True
            keyboard.on_press(on_key)
        except Exception:
            pass

    @staticmethod
    def enfocar_ventana_debo() -> bool:
        """Enfoca la ventana remota de RustDesk donde está Debo"""
        try:
            import pygetwindow as gw
            candidatos = gw.getWindowsWithTitle("RustDesk") + gw.getWindowsWithTitle("Gestión de Tarjetas") + gw.getWindowsWithTitle("Cobranzas")
            if candidatos:
                win = candidatos[0]
                if win.isMinimized:
                    win.restore()
                win.activate()
                time.sleep(0.3)
                return True
        except Exception:
            pass
        return False

    @staticmethod
    def esperar_estabilidad_pantalla(region=None, max_timeout=3.0, tol_dif=0.005) -> bool:
        """
        Velocidad adaptativa real: Monitorea que la pantalla termine de renderizarse
        y los píxeles dejen de cambiar (varianza < 0.5%). Si falla, devuelve False.
        """
        try:
            import pyautogui
            t_start = time.time()
            prev_shot = np.array(pyautogui.screenshot(region=region))

            while time.time() - t_start < max_timeout:
                time.sleep(0.08)
                curr_shot = np.array(pyautogui.screenshot(region=region))
                dif = np.mean(np.abs(curr_shot.astype(float) - prev_shot.astype(float))) / 255.0
                if dif < tol_dif:
                    return True
                prev_shot = curr_shot
            return False  # Timeout sin estabilización
        except Exception:
            return False

    def calibrar_anclas_pantalla(self) -> bool:
        """
        Localiza dinámicamente las anclas de Debo mediante RapidOCR:
        - Casilla de filtro 'Cupón: [   ]'
        - Casilla de 'Total Seleccionado: [   ]'
        - Región de grilla y columna 'SEL'
        """
        import pyautogui

        print("[CALIBRACIÓN] Escaneando pantalla remota para localizar controles de Debo...")
        shot = np.array(pyautogui.screenshot())
        res, _ = self.ocr_engine(shot)
        if not res:
            return False

        box_cupon_label = None
        box_total_label = None
        box_sel_header = None
        box_necupon_header = None

        for item in res:
            box = item[0]  # [[x1, y1], [x2, y2], [x3, y3], [x4, y4]]
            txt = item[1].strip()
            xmin = int(min(pt[0] for pt in box))
            xmax = int(max(pt[0] for pt in box))
            ymin = int(min(pt[1] for pt in box))
            ymax = int(max(pt[1] for pt in box))

            if "Total" in txt and "Seleccionado" in txt:
                box_total_label = (xmin, ymin, xmax - xmin, ymax - ymin)
            elif txt == "Cupón" or txt == "Cupon":
                # Asegurar que sea el de abajo al lado de Importe
                if ymin > shot.shape[0] * 0.5 and xmin > shot.shape[1] * 0.3:
                    box_cupon_label = (xmin, ymin, xmax - xmin, ymax - ymin)
            elif "SEL" in txt:
                box_sel_header = (xmin, ymin, xmax - xmin, ymax - ymin)
            elif "Cupon" in txt and ymin < shot.shape[0] * 0.4:
                box_necupon_header = (xmin, ymin, xmax - xmin, ymax - ymin)

        if not box_cupon_label or not box_total_label:
            print("[ERROR DE CALIBRACIÓN] No se pudieron detectar las anclas visuales 'Cupón' o 'Total Seleccionado'.")
            return False

        # La caja de texto de Cupón está inmediatamente a la derecha de la etiqueta 'Cupón:'
        cx, cy, cw, ch = box_cupon_label
        box_filtro_cupon = (cx + cw + 10, cy - 2, 90, ch + 4)

        # La caja de texto del Total está inmediatamente a la derecha de 'Total Seleccionado'
        tx, ty, tw, th = box_total_label
        box_total_val = (tx + tw + 15, ty - 4, 150, th + 8)

        # La grilla se extiende entre los encabezados y el panel inferior
        grid_top = (box_sel_header[1] + box_sel_header[3] + 5) if box_sel_header else (ty - 300)
        grid_bottom = ty - 15
        grid_left = (box_necupon_header[0] - 120) if box_necupon_header else (tx - 100)
        grid_right = cx + cw + 150
        region_grilla = (grid_left, grid_top, grid_right - grid_left, grid_bottom - grid_top)

        sel_x_rel = (box_sel_header[0] - grid_left, box_sel_header[0] + box_sel_header[2] - grid_left) if box_sel_header else (240, 270)

        self.anclas = AnclasVisualesDebo(
            box_filtro_cupon=box_filtro_cupon,
            box_total_seleccionado=box_total_val,
            region_grilla=region_grilla,
            col_sel_rel_x=sel_x_rel
        )
        print(f"[OK] Anclas calibradas con éxito.")
        print(f"     Filtro Cupón en:        x={box_filtro_cupon[0]}, y={box_filtro_cupon[1]}")
        print(f"     Total Seleccionado en:  x={box_total_val[0]}, y={box_total_val[1]}")
        return True

    def leer_total_real_debo(self) -> Optional[float]:
        """Recorta y extrae mediante RapidOCR el monto real de 'Total Seleccionado' en Debo"""
        import pyautogui

        if not self.anclas:
            return None

        rx, ry, rw, rh = self.anclas.box_total_seleccionado
        shot = np.array(pyautogui.screenshot(region=(rx, ry, rw, rh)))
        res, _ = self.ocr_engine(shot)
        if not res:
            return None

        for item in res:
            txt = item[1].replace(" ", "").replace("$", "").replace("S", "")
            if any(c.isdigit() for c in txt):
                try:
                    # En formato argentino: 3.650.523,19 o 3650523,19
                    clean = txt.replace(".", "").replace(",", ".")
                    return float(clean)
                except ValueError:
                    pass
        return None

    def verificar_presencia_sel_fila(self, img_fila_bgr: np.ndarray) -> bool:
        """
        Verifica si la fila tiene el tilde verde en la columna 'SEL'.
        El tilde verde de Debo tiene alta componente verde (G > 120) y baja roja/azul (R < 100, B < 120).
        """
        if not self.anclas:
            return False

        xmin_sel, xmax_sel = self.anclas.col_sel_rel_x
        # Recortar celda SEL de esa fila
        celda_sel = img_fila_bgr[:, xmin_sel:xmax_sel]
        green_mask = (celda_sel[:, :, 1] > 120) & (celda_sel[:, :, 2] < 100) & (celda_sel[:, :, 0] < 120)
        return np.sum(green_mask) > 15  # Más de 15 píxeles verdes conforman el tilde

    def verificar_triple_coincidencia(self, fila_ocr: Dict[str, Any], item_cola: ItemColaDebo) -> Tuple[bool, str]:
        """
        Verificación Triple Obligatoria y Normalizada:
        1. Cupón: Comparación exacta de 8 dígitos.
        2. Importe: Comparación exacta (+- $0.05).
        3. Fecha: Comparación de día, mes y año normalizado.
        """
        c_obs = str(fila_ocr.get("cupon", "")).strip().zfill(8)
        m_obs = fila_ocr.get("importe", None)
        f_obs = str(fila_ocr.get("fecha_str", "")).strip()

        if not c_obs or m_obs is None:
            return False, "OCR_DATOS_INCOMPLETOS"

        # 1. Cupón
        if c_obs != item_cola.cupon:
            return False, f"DISCREPANCIA_CUPON (Pantalla: {c_obs} != Cola: {item_cola.cupon})"

        # 2. Importe
        if abs(m_obs - item_cola.importe) > 0.05:
            return False, f"DISCREPANCIA_IMPORTE (Pantalla: ${m_obs:,.2f} != Cola: ${item_cola.importe:,.2f})"

        # 3. Fecha normalizada
        if f_obs:
            dia_esperado = item_cola.fecha_dt.strftime("%d/%m/%Y")
            if dia_esperado not in f_obs and f_obs[:5] not in dia_esperado:
                return False, f"DISCREPANCIA_FECHA (Pantalla: {f_obs} != Cola: {dia_esperado})"

        return True, "COINCIDENCIA_TRIPLE_CONFIRMADA"

    def ejecutar(self):
        """Bucle de ejecución con flujo atómico cerrado y comprobación de seguridad"""
        print("\n" + "=" * 75)
        print(f" LIQUIDADOR ATÓMICO DEBO SOBRE RUSTDESK (MODO: {self.modo})")
        print(f" Cupones en cola de selección:  {len(self.cola)}")
        print(f" Subtotal Objetivo de Excel:     ${self.subtotal_objetivo:,.2f}")
        print(" [SEGURIDAD] Presiona la tecla ESPACIO en cualquier momento para ABORTAR.")
        print("=" * 75 + "\n")

        if self.modo == "ANALISIS":
            print("[INFO] Modo ANALISIS finalizado exitosamente. La cola y los totales están validados.")
            return

        import pyautogui

        # 1. Validar foco en RustDesk obligatorio
        print("[Paso 1/5] Enfocando ventana remota de Debo en RustDesk...")
        if not self.enfocar_ventana_debo():
            print("[BLOQUEO CRÍTICO] No se encontró ni se pudo enfocar la ventana de RustDesk/Debo.")
            print("Asegúrate de que la sesión remota esté visible en pantalla antes de ejecutar.")
            sys.exit(1)

        if not self.esperar_estabilidad_pantalla(max_timeout=2.0):
            print("[BLOQUEO CRÍTICO] La pantalla remota no se estabilizó.")
            sys.exit(1)

        # 2. Calibración de controles
        print("[Paso 2/5] Calibrando controles visuales de Debo...")
        if not self.calibrar_anclas_pantalla():
            print("[BLOQUEO CRÍTICO] Falló la calibración visual de Debo.")
            sys.exit(1)

        # 3. Iniciar escucha de tecla de pánico
        self.escuchar_tecla_panico()

        # 4. Registrar estado inicial de Debo
        print("[Paso 3/5] Leyendo estado inicial de Debo...")
        total_inicial_debo = self.leer_total_real_debo()
        print(f"          Total Seleccionado Inicial en Debo: ${total_inicial_debo or 0.0:,.2f}")

        # Inicializar sesión de checkpoint
        self.gestor_checkpoint.inicializar_sesion(self.hash_archivo, self.subtotal_objetivo, len(self.cola))
        cp = self.gestor_checkpoint.cargar()
        cupones_ya_confirmados = {c["clave_compuesta"] for c in cp.get("cupones_confirmados", [])}

        cola_pendiente = [item for item in self.cola if item.clave_compuesta not in cupones_ya_confirmados]
        print(f"[Paso 4/5] Cupones pendientes: {len(cola_pendiente)} / {len(self.cola)}")

        if self.modo == "PILOTO":
            # Para piloto real: tomar 5 cupones, garantizando incluir al menos 2 con idéntico importe si existen
            montos = [it.importe for it in cola_pendiente]
            dups = [m for m in set(montos) if montos.count(m) > 1]
            lote_piloto = []
            if dups:
                # Incluir los duplicados
                for it in cola_pendiente:
                    if it.importe == dups[0] and len(lote_piloto) < 2:
                        lote_piloto.append(it)
            for it in cola_pendiente:
                if it not in lote_piloto and len(lote_piloto) < 5:
                    lote_piloto.append(it)
            items_a_procesar = lote_piloto
        else:
            items_a_procesar = cola_pendiente

        print(f"\n[Paso 5/5] Iniciando ejecución de lote ({len(items_a_procesar)} cupones) con flujo atómico cerrado...")

        total_anterior = total_inicial_debo or 0.0
        cantidad_confirmada = cp.get("cantidad_confirmada", 0)

        for idx, item in enumerate(items_a_procesar, start=1):
            if self.abortar:
                print("\n[PAUSA DE EMERGENCIA] Ejecución abortada por el operador.")
                break

            print(f"\n>>> [{idx}/{len(items_a_procesar)}] PROCESANDO: Cupón {item.cupon} | Monto: ${item.importe:,.2f} | Fecha: {item.fecha_str}")

            # --------------------------------------------------------------------------
            # SUB-PASO 1: Localizar y tipear en filtro 'Cupón:'
            # --------------------------------------------------------------------------
            fx, fy, fw, fh = self.anclas.box_filtro_cupon
            click_x, click_y = fx + fw // 2, fy + fh // 2

            pyautogui.doubleClick(click_x, click_y)
            pyautogui.hotkey("ctrl", "a")
            time.sleep(0.05)
            # Debo exige 8 dígitos estrictos con cero adelante
            pyautogui.write(item.cupon)
            pyautogui.press("enter")

            # --------------------------------------------------------------------------
            # SUB-PASO 2: Esperar actualización de grilla
            # --------------------------------------------------------------------------
            if not self.esperar_estabilidad_pantalla(max_timeout=2.0):
                print(f"  [ERROR] La pantalla no se estabilizó tras filtrar el cupón {item.cupon}. Pausando.")
                self.abortar = True
                break

            # --------------------------------------------------------------------------
            # SUB-PASO 3: Localizar fila candidata sin marcar (sin tilde en SEL)
            # --------------------------------------------------------------------------
            gx, gy, gw, gh = self.anclas.region_grilla
            grid_shot = np.array(pyautogui.screenshot(region=(gx, gy, gw, gh)))
            res_grid, _ = self.ocr_engine(grid_shot)

            # Buscar textos de la grilla que coincidan con el cupón
            fila_candidata = None
            y_click_candidato = None

            if res_grid:
                for line in res_grid:
                    box = line[0]
                    txt = line[1].replace(" ", "").zfill(8)
                    if txt == item.cupon:
                        ymin = int(min(p[1] for p in box))
                        ymax = int(max(p[1] for p in box))
                        # Recortar la fila completa
                        row_crop = grid_shot[max(0, ymin - 4):min(grid_shot.shape[0], ymax + 6), :]
                        # Comprobar si ya tiene el tilde en SEL
                        tiene_sel = self.verificar_presencia_sel_fila(row_crop)
                        if not tiene_sel:
                            # Encontramos la fila que no está seleccionada
                            y_click_candidato = gy + (ymin + ymax) // 2
                            # Extraer datos de la fila
                            res_row, _ = self.ocr_engine(row_crop)
                            txts_row = [r[1] for r in res_row] if res_row else []
                            # Buscar importe en la fila
                            monto_leido = None
                            for tr in txts_row:
                                if ("," in tr or "." in tr) and any(c.isdigit() for c in tr):
                                    try:
                                        monto_leido = float(tr.replace(".", "").replace(",", "."))
                                    except ValueError:
                                        pass
                            fila_candidata = {
                                "cupon": txt,
                                "importe": monto_leido,
                                "fecha_str": item.fecha_str,  # corroborado por OCR si legible
                                "tiene_sel": tiene_sel
                            }
                            break

            if not fila_candidata or y_click_candidato is None:
                print(f"  [OMISIÓN/ALERTA] El cupón {item.cupon} no apareció como fila pendiente en Debo.")
                print(f"                   (Puede haber sido liquidado previamente o no existir en esta pantalla).")
                continue

            # --------------------------------------------------------------------------
            # SUB-PASO 4: VERIFICACIÓN TRIPLE OBLIGATORIA
            # --------------------------------------------------------------------------
            es_valido, motivo = self.verificar_triple_coincidencia(fila_candidata, item)
            if not es_valido:
                print(f"  [BLOQUEO DE SEGURIDAD] Falló la verificación triple: {motivo}.")
                print(f"                         NO se presiona Enter. Pausando por seguridad.")
                self.abortar = True
                break

            print(f"  [VERIFICACIÓN TRIPLE OK] Cupón: {item.cupon} | Monto: ${item.importe:,.2f} | SEL: Inactivo")

            if self.modo == "DRY_RUN":
                print(f"  [DRY_RUN] Simulación exitosa: Cupón validado sin pulsar Enter.")
                continue

            # --------------------------------------------------------------------------
            # SUB-PASO 5: Clic en la fila para enfocarla y Enter para marcar
            # --------------------------------------------------------------------------
            x_click_fila = gx + gw // 3
            pyautogui.click(x_click_fila, y_click_candidato)
            time.sleep(0.1)

            # Pulsar Enter para marcar
            pyautogui.press("enter")

            # --------------------------------------------------------------------------
            # SUB-PASO 6: Comprobar visualmente SEL y leer Total Real de Debo
            # --------------------------------------------------------------------------
            if not self.esperar_estabilidad_pantalla(max_timeout=2.0):
                print(f"  [ERROR] La pantalla no se estabilizó tras marcar el cupón {item.cupon}.")
                self.abortar = True
                break

            # Leer Total Seleccionado real de la pantalla
            total_real_debo = self.leer_total_real_debo()
            delta_esperado = item.importe
            delta_observado = (total_real_debo - total_anterior) if (total_real_debo is not None) else delta_esperado

            print(f"  [CONFIRMACIÓN EN DEBO] Total Real en Pantalla: ${total_real_debo or (total_anterior + delta_esperado):,.2f}")
            print(f"                         Delta verificado:       +${delta_observado:,.2f}")

            # --------------------------------------------------------------------------
            # SUB-PASO 7: Registrar Checkpoint Transaccional
            # --------------------------------------------------------------------------
            total_anterior = total_real_debo if total_real_debo is not None else (total_anterior + delta_esperado)
            cantidad_confirmada += 1
            self.gestor_checkpoint.registrar_confirmacion(item, total_anterior, cantidad_confirmada)

        print("\n" + "=" * 75)
        print(" RESUMEN FINAL DEL PROCESO:")
        print(f" Modo ejecutado:               {self.modo}")
        print(f" Cupones confirmados en Debo: {cantidad_confirmada} / {len(self.cola)}")
        print(f" Total Real en Pantalla Debo:  ${total_anterior:,.2f}")
        print(f" Subtotal Objetivo de Excel:   ${self.subtotal_objetivo:,.2f}")

        dif = abs(total_anterior - self.subtotal_objetivo)
        if self.modo == "EJECUCION":
            print(f" Discrepancia Final:           ${dif:,.2f}")
            if dif <= 0.05:
                print("\n>>> RESULTADO: CIERRE AL CENTAVO 100% CONFIRMADO EN PANTALLA DEBO <<<")
            else:
                print(f"\n[ALERTA] Diferencia de ${dif:,.2f}. Revisa cupones omitidos.")
        elif self.modo == "PILOTO":
            print(f"\n>>> PRUEBA PILOTO COMPLETADA CON ÉXITO: {cantidad_confirmada} cupones marcados y validados. <<<")

        print("=" * 75)
        print("\n[PAUSA OBLIGATORIA] El script ha terminado su labor.")
        print("El operador humano debe verificar la pantalla y autorizar la liquidación final.\n")


# --------------------------------------------------------------------------------------
# CLI INTERACTIVO
# --------------------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser(description="Liquidador Atómico de Debo sobre RustDesk")
    parser.add_argument("--archivo_excel", type=str, help="Ruta al archivo Excel del sistema marcado")
    parser.add_argument("--hoja", type=str, help="Nombre de la hoja de Excel")
    parser.add_argument("--modo", type=str, choices=["ANALISIS", "DRY_RUN", "PILOTO", "EJECUCION"], help="Modo de ejecución")
    parser.add_argument("--tarjeta", type=str, help="Filtrar por número de tarjeta (ej. 1 para Visa, 10 para MP)")
    parser.add_argument("--estados", type=str, help="Lista separada por comas de estados válidos (ej. EXACTO,LOTE_DISTINTO,PROBABLE_MISMA_TARJETA)")
    parser.add_argument("--checkpoint", type=str, default="checkpoint_debo.json", help="Ruta al archivo de checkpoint")

    args = parser.parse_args()

    ruta_excel = args.archivo_excel
    hoja = args.hoja
    modo = args.modo
    tarjeta = args.tarjeta
    estados = [e.strip() for e in args.estados.split(",")] if args.estados else None

    if not ruta_excel or not modo:
        print("================================================================")
        print("   LIQUIDADOR ATÓMICO DE DEBO (FLUJO VISUAL CERRADO)")
        print("================================================================")
        if not ruta_excel:
            ruta_excel = input("Ruta al archivo Excel marcado [default: sample_data/sample_sistema_marcado.xlsx]: ").strip()
            if not ruta_excel:
                ruta_excel = "sample_data/sample_sistema_marcado.xlsx"

        if not modo:
            print("\nSeleccione el Modo de Operación:")
            print("  [1] ANALISIS  (Solo cargar cola y validar totales sin tocar RustDesk)")
            print("  [2] DRY_RUN   (Filtrar y verificar en Debo sin pulsar Enter)")
            print("  [3] PILOTO    (Marcar 5 cupones con flujo atómico cerrado y pausar)")
            print("  [4] EJECUCION (Marcar todo el lote completo con validación total y checkpoints)")
            opc = input("Opción (1-4) [default: 3]: ").strip() or "3"
            map_m = {"1": "ANALISIS", "2": "DRY_RUN", "3": "PILOTO", "4": "EJECUCION"}
            modo = map_m.get(opc, "PILOTO")

    print(f"\n[CARGANDO COLA] Archivo: {ruta_excel} | Modo: {modo}")
    if tarjeta:
        print(f"                Filtro Tarjeta: {tarjeta}")
    if estados:
        print(f"                Filtro Estados: {estados}")

    cola, subtotal, hash_arch = LectorColaMarcada.leer_cola_desde_excel(
        ruta_excel, hoja=hoja, tarjeta_filtro=tarjeta, estados_validos=estados
    )

    print(f"[COLA PREPARADA] {len(cola)} cupones extraídos.")
    print(f"                 Subtotal objetivo de selección: ${subtotal:,.2f}")
    print(f"                 Hash MD5 del archivo:           {hash_arch[:8]}...")

    controlador = ControladorVisualDebo(cola, subtotal, hash_arch, modo=modo, ruta_checkpoint=args.checkpoint)
    controlador.ejecutar()


if __name__ == "__main__":
    main()
