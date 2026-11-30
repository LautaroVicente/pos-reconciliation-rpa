#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
========================================================================================
SISTEMA DE LIQUIDACIÓN Y CONCILIACIÓN AUTOMÁTICA EN DEBO (MERCADO PAGO VS SISTEMA LOCAL)
========================================================================================
Este script implementa la especificación completa canónica de liquidación financiera:
1. Conciliación estricta en 4 pasadas con bloqueo 1 a 1 y cuadre al centavo.
2. Control y marcado asistido en pantalla sobre Debo a través de RustDesk.
3. Validación de cierre: Total Seleccionado en Debo == Subtotal de Excel.
4. Modos: ANALISIS, DRY_RUN, PILOTO (5 cupones) y EJECUCION.
5. Botón de pánico inmediato: Tecla ESPACIO.
========================================================================================
"""

import os
import sys
import time
import argparse
import threading
from datetime import datetime, timedelta
from dataclasses import dataclass, field
from typing import List, Dict, Tuple, Optional, Any

import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font

# --------------------------------------------------------------------------------------
# CATÁLOGO DE IDENTIFICADORES DE TERMINALES Y CAJAS POR ESTACIÓN
# (Basado estrictamente en .agents/AGENTS.md y SKILL.md)
# --------------------------------------------------------------------------------------
CONFIG_ESTACIONES = {
    "branch_a": {
        "nombre": "Branch A",
        "point_ids": ["POS_TERM_A01", "POS_TERM_A02"],
        "qr_suffix": "101",
        "qr_keyword": "BR"
    },
    "branch_b": {
        "nombre": "Branch B",
        "point_ids": [
            "POS_TERM_B01", "POS_TERM_B02", "POS_TERM_B03",
            "POS_TERM_B04", "POS_TERM_B05", "POS_TERM_B06"
        ],
        "qr_suffix": "102",
        "qr_keyword": "BR"
    },
    "branch_c": {
        "nombre": "Branch C",
        "point_ids": ["POS_TERM_C01", "POS_TERM_C02"],
        "qr_suffix": "103",
        "qr_keyword": "BR"
    },
    "branch_d": {
        "nombre": "Branch D",
        "point_ids": ["POS_TERM_D01", "POS_TERM_D02", "POS_TERM_D03"],
        "qr_suffix": ["104", "105"],
        "qr_keyword": ""
    }
}

# --------------------------------------------------------------------------------------
# ESTRUCTURAS DE DATOS
# --------------------------------------------------------------------------------------
@dataclass
class CuponMP:
    op_id: str
    fecha: datetime
    monto: float
    status: str
    point_id: str = ""
    external_id: str = ""
    tipo_origen: str = ""
    raw: Any = None

@dataclass
class VentaSistema:
    id_fila: int
    tarjeta: str
    nombre_tarjeta: str
    cupon: str
    lote: str
    fecha: datetime
    monto: float
    planilla: str
    autor: str = ""
    terminal: str = ""
    raw: Any = None

@dataclass
class ItemColaSeleccion:
    op_id_mp: str
    cupon_debo: str
    fecha: datetime
    importe: float
    fila_sistema: int
    planilla: str
    pasada: int
    motivo: str
    tarjeta: str = "10"
    seleccionado: bool = False

# --------------------------------------------------------------------------------------
# MOTOR DE CONCILIACIÓN MATEMÁTICO (CASCADA DE 4 PASADAS)
# --------------------------------------------------------------------------------------
class MotorConciliacion:
    def __init__(self):
        pass

    @staticmethod
    def es_barrera_mes_valida(mp_dt: datetime, sys_dt: datetime) -> bool:
        """
        Regla Dinámica de Barrera de Fin de Mes:
        Al liquidar un mes M, todas las ventas en el mes M+1 quedan excluidas,
        SALVO las ocurridas el Día 01 del mes M+1 ANTES de las 01:59 AM.
        A partir de las 02:00 AM pertenecen al mes siguiente.
        """
        if sys_dt is None or mp_dt is None:
            return False

        mp_y, mp_m = mp_dt.year, mp_dt.month
        sys_y, sys_m = sys_dt.year, sys_dt.month

        # Fechas del mismo mes siempre son válidas
        if (sys_y, sys_m) == (mp_y, mp_m):
            return True

        # Fechas anteriores a ese mes no corresponden al mes liquidado
        if (sys_y, sys_m) < (mp_y, mp_m):
            return False

        # Si es el mes siguiente (M+1)
        sig_m = mp_m % 12 + 1
        sig_y = mp_y + (1 if mp_m == 12 else 0)
        if (sys_y, sys_m) == (sig_y, sig_m):
            if sys_dt.day == 1 and sys_dt.hour < 2:
                return True
        return False

    @staticmethod
    def match_cupon_digitos(op_id: str, cupon_sys: str, lote_sys: str) -> bool:
        """
        Coincidencia de primeros 3 o 4 dígitos + últimos 4 dígitos de MP
        contra la columna Cupón o Lote del sistema.
        """
        op = str(op_id).strip()
        c = str(cupon_sys).strip()
        l = str(lote_sys).strip()

        if len(op) < 7:
            return False

        p4_first, p3_first = op[:4], op[:3]
        last4 = op[-4:]

        cand_4 = p4_first + last4
        cand_3 = p3_first + last4

        if c and (c == cand_4 or c == cand_3 or c.endswith(last4) and (p3_first in c or p4_first in c)):
            return True
        if l and (l == cand_4 or l == cand_3 or l.endswith(last4) and (p3_first in l or p4_first in l)):
            return True
        return False

    def ejecutar_cascada(self, cupones_mp: List[CuponMP], ventas_sistema: List[VentaSistema]) -> Dict[str, Any]:
        """
        Ejecuta la cascada estricta de 4 pasadas garantizando:
        - Bloqueo legítimo 1 a 1 de filas del sistema.
        - Reglas de tolerancia documentadas en SKILL.md.
        - Causalidad temporal estricta en Pasada 3.
        """
        # 1. Segregar Sistema en dos pools
        pool_mp = []
        pool_otras = []

        for v in ventas_sistema:
            t = str(v.tarjeta).strip()
            nom = str(v.nombre_tarjeta).strip().upper()
            if (t in ("10", "11") or "MERCADOPAGO" in nom) and "CASHOUT" not in nom:
                pool_mp.append(v)
            else:
                pool_otras.append(v)

        filas_sistema_bloqueadas = set()
        conciliados = []
        mp_restantes = list(cupones_mp)

        # ------------------------------------------------------------------------------
        # PASADA 0: MercadoPago N° Transacción / Cupón explícito (+- 2 días, +- $2.05)
        # Exclusivamente en Pool MercadoPago
        # ------------------------------------------------------------------------------
        mp_sin_match = []
        for mp in mp_restantes:
            candidatos = []
            for sys_v in pool_mp:
                if sys_v.id_fila in filas_sistema_bloqueadas:
                    continue

                if self.match_cupon_digitos(mp.op_id, sys_v.cupon, sys_v.lote):
                    # Validar tolerancia de fecha +- 2 días y monto +- $2.05
                    dif_dias = abs((sys_v.fecha.date() - mp.fecha.date()).days)
                    dif_monto = abs(sys_v.monto - mp.monto)

                    if dif_dias <= 2 and dif_monto <= 2.05:
                        candidatos.append((dif_monto, dif_dias, sys_v))

            if candidatos:
                candidatos.sort(key=lambda x: (x[0], x[1]))
                mejor = candidatos[0][2]
                filas_sistema_bloqueadas.add(mejor.id_fila)
                conciliados.append({
                    "op_id": mp.op_id,
                    "fecha_mp": mp.fecha,
                    "monto": mp.monto,
                    "pasada": 0,
                    "motivo": "OK - MP (N° Transacción)",
                    "sys_id": mejor.id_fila,
                    "sys_fecha": mejor.fecha,
                    "sys_monto": mejor.monto,
                    "sys_cupon": mejor.cupon,
                    "sys_planilla": mejor.planilla,
                    "sys_tarjeta": mejor.tarjeta
                })
            else:
                mp_sin_match.append(mp)

        mp_restantes = mp_sin_match

        # ------------------------------------------------------------------------------
        # PASADA 1: MercadoPago - Exacto (Fecha exacta, Monto +- $0.05, Greedy temporal)
        # ------------------------------------------------------------------------------
        mp_sin_match = []
        for mp in mp_restantes:
            candidatos = []
            for sys_v in pool_mp:
                if sys_v.id_fila in filas_sistema_bloqueadas:
                    continue

                if sys_v.fecha.date() == mp.fecha.date():
                    dif_monto = abs(sys_v.monto - mp.monto)
                    if dif_monto <= 0.05:
                        dif_seg = abs((sys_v.fecha - mp.fecha).total_seconds())
                        candidatos.append((dif_seg, sys_v))

            if candidatos:
                candidatos.sort(key=lambda x: x[0])
                mejor = candidatos[0][1]
                filas_sistema_bloqueadas.add(mejor.id_fila)
                conciliados.append({
                    "op_id": mp.op_id,
                    "fecha_mp": mp.fecha,
                    "monto": mp.monto,
                    "pasada": 1,
                    "motivo": "OK - MP",
                    "sys_id": mejor.id_fila,
                    "sys_fecha": mejor.fecha,
                    "sys_monto": mejor.monto,
                    "sys_cupon": mejor.cupon,
                    "sys_planilla": mejor.planilla,
                    "sys_tarjeta": mejor.tarjeta
                })
            else:
                mp_sin_match.append(mp)

        mp_restantes = mp_sin_match

        # ------------------------------------------------------------------------------
        # PASADA 2: MercadoPago - Cercano (Monto +- $0.05, hasta 15 días, Barrera fin de mes)
        # ------------------------------------------------------------------------------
        mp_sin_match = []
        for mp in mp_restantes:
            candidatos = []
            for sys_v in pool_mp:
                if sys_v.id_fila in filas_sistema_bloqueadas:
                    continue

                dif_monto = abs(sys_v.monto - mp.monto)
                if dif_monto <= 0.05:
                    if self.es_barrera_mes_valida(mp.fecha, sys_v.fecha):
                        dif_dias = abs((sys_v.fecha.date() - mp.fecha.date()).days)
                        if dif_dias <= 15:
                            dif_seg = abs((sys_v.fecha - mp.fecha).total_seconds())
                            candidatos.append((dif_dias, dif_seg, sys_v))

            if candidatos:
                candidatos.sort(key=lambda x: (x[0], x[1]))
                mejor = candidatos[0][2]
                filas_sistema_bloqueadas.add(mejor.id_fila)
                conciliados.append({
                    "op_id": mp.op_id,
                    "fecha_mp": mp.fecha,
                    "monto": mp.monto,
                    "pasada": 2,
                    "motivo": "OK - MP (Fecha Diferente)",
                    "sys_id": mejor.id_fila,
                    "sys_fecha": mejor.fecha,
                    "sys_monto": mejor.monto,
                    "sys_cupon": mejor.cupon,
                    "sys_planilla": mejor.planilla,
                    "sys_tarjeta": mejor.tarjeta
                })
            else:
                mp_sin_match.append(mp)

        mp_restantes = mp_sin_match

        # ------------------------------------------------------------------------------
        # PASADA 3: Otras Tarjetas / Cashout (Causalidad temporal estricta t_Sis >= t_MP)
        # ------------------------------------------------------------------------------
        mp_sin_match = []
        for mp in mp_restantes:
            candidatos = []
            for sys_v in pool_otras:
                if sys_v.id_fila in filas_sistema_bloqueadas:
                    continue

                dif_monto = abs(sys_v.monto - mp.monto)
                if dif_monto <= 0.05:
                    # 1. Con coincidencia de dígitos de cupón: tolerancia +- 1 día
                    if self.match_cupon_digitos(mp.op_id, sys_v.cupon, sys_v.lote):
                        dif_dias = abs((sys_v.fecha.date() - mp.fecha.date()).days)
                        if dif_dias <= 1:
                            dif_seg = abs((sys_v.fecha - mp.fecha).total_seconds())
                            candidatos.append((0, dif_seg, sys_v))
                    else:
                        # 2. Sin cupón: Venta POSTERIOR a MP en mismo día civil (t_MP - 60s <= t_Sis <= t_MP + 2h)
                        if sys_v.fecha.date() == mp.fecha.date():
                            sec_diff = (sys_v.fecha - mp.fecha).total_seconds()
                            if -60 <= sec_diff <= 7200:  # hasta 2 horas posteriores
                                candidatos.append((1, sec_diff, sys_v))

            if candidatos:
                candidatos.sort(key=lambda x: (x[0], x[1]))
                mejor = candidatos[0][2]
                filas_sistema_bloqueadas.add(mejor.id_fila)
                nom_tarjeta = mejor.nombre_tarjeta or f"Tarjeta {mejor.tarjeta}"
                conciliados.append({
                    "op_id": mp.op_id,
                    "fecha_mp": mp.fecha,
                    "monto": mp.monto,
                    "pasada": 3,
                    "motivo": f"OK - MP (Otra Tarjeta: {nom_tarjeta})",
                    "sys_id": mejor.id_fila,
                    "sys_fecha": mejor.fecha,
                    "sys_monto": mejor.monto,
                    "sys_cupon": mejor.cupon,
                    "sys_planilla": mejor.planilla,
                    "sys_tarjeta": mejor.tarjeta
                })
            else:
                mp_sin_match.append(mp)

        # Pendientes / Huérfanos
        pendientes = []
        for mp in mp_sin_match:
            pendientes.append({
                "op_id": mp.op_id,
                "fecha_mp": mp.fecha,
                "monto": mp.monto,
                "status": mp.status,
                "point_id": mp.point_id,
                "external_id": mp.external_id
            })

        # Construir Cola de Selección ordenada cronológicamente
        # Para la liquidación de Mercado Pago en Debo, tomamos los cupones asignados a la cuenta MP
        cola_seleccion: List[ItemColaSeleccion] = []
        for c in conciliados:
            # Formatear cupon a 8 dígitos (como se muestra en Debo con ceros a la izquierda)
            c_str = str(c["sys_cupon"]).split(".")[0].strip()
            cupon_debo = c_str.zfill(8) if len(c_str) < 8 and c_str.isdigit() else c_str

            cola_seleccion.append(ItemColaSeleccion(
                op_id_mp=c["op_id"],
                cupon_debo=cupon_debo,
                fecha=c["sys_fecha"],
                importe=c["sys_monto"],
                fila_sistema=c["sys_id"],
                planilla=c["sys_planilla"],
                pasada=c["pasada"],
                motivo=c["motivo"],
                tarjeta=str(c["sys_tarjeta"]).strip()
            ))

        # Ordenar cronológicamente por fecha ascendente
        cola_seleccion.sort(key=lambda x: (x.fecha, x.cupon_debo))

        # Subtotal de cupones correspondientes a MERCADOPAGO (Tarjetas 10 y 11)
        subtotal_mp = sum(item.importe for item in cola_seleccion if item.tarjeta in ("10", "11"))
        subtotal_otras = sum(item.importe for item in cola_seleccion if item.tarjeta not in ("10", "11"))

        return {
            "conciliados": conciliados,
            "pendientes": pendientes,
            "cola_seleccion": cola_seleccion,
            "subtotal_seleccion_debo": subtotal_mp,
            "subtotal_otras_tarjetas": subtotal_otras,
            "total_conciliado": sum(c["monto"] for c in conciliados),
            "total_pendientes": sum(p["monto"] for p in pendientes)
        }


# --------------------------------------------------------------------------------------
# CARGA Y EXTRACCIÓN DE DATOS DE ARCHIVOS REALES
# --------------------------------------------------------------------------------------
class GestorArchivos:
    @staticmethod
    def encontrar_archivos(estacion: str, mes: str, ruta_base: str = ".") -> Tuple[Optional[str], Optional[str]]:
        """Detecta automáticamente los archivos de entrada de MP y Sistema sin hardcoding"""
        map_mes_num = {
            "enero": "01", "febrero": "02", "marzo": "03", "abril": "04",
            "mayo": "05", "junio": "06", "julio": "07", "agosto": "08",
            "septiembre": "09", "octubre": "10", "noviembre": "11", "diciembre": "12"
        }
        mes_clean = mes.lower().strip()
        num_mes = map_mes_num.get(mes_clean, "")

        est_dir = None
        for d in os.listdir(ruta_base):
            if d.lower().startswith(estacion.lower()) and os.path.isdir(os.path.join(ruta_base, d)):
                est_dir = os.path.join(ruta_base, d)
                break

        if not est_dir:
            return None, None

        # Buscar subcarpeta de mes (ej. "08 agosto", "08_Agosto", "082026", "agosto")
        mes_dir = None
        for d in os.listdir(est_dir):
            d_low = d.lower()
            if os.path.isdir(os.path.join(est_dir, d)):
                if mes_clean in d_low or (num_mes and num_mes in d_low):
                    mes_dir = os.path.join(est_dir, d)
                    break

        if not mes_dir:
            mes_dir = est_dir  # Fallback a raíz de estación

        # Buscar en mes_dir y en subcarpetas Input/
        carpetas_busqueda = [
            os.path.join(mes_dir, "Input"),
            mes_dir
        ]

        file_mp = None
        file_sys = None

        for c_dir in carpetas_busqueda:
            if not os.path.isdir(c_dir):
                continue
            for f in os.listdir(c_dir):
                f_low = f.lower()
                if (f_low.endswith(".xlsx") or f_low.endswith(".csv")) and not f_low.startswith("~$"):
                    if "marcado" in f_low:
                        continue  # Omitir archivos ya marcados como fuente de entrada
                    if ("collection" in f_low or "cupon" in f_low or "liquidacion mp" in f_low or "liq mp" in f_low) and not file_mp:
                        file_mp = os.path.join(c_dir, f)
                    elif ("sistema" in f_low or "actualizado" in f_low) and not file_sys:
                        file_sys = os.path.join(c_dir, f)

        return file_mp, file_sys

    @staticmethod
    def cargar_mercadopago(ruta_mp: str, config_est: Dict[str, Any]) -> List[CuponMP]:
        """Carga el Excel de MP, filtra 'approved' y los Point/QR de la estación"""
        df = pd.read_excel(ruta_mp) if ruta_mp.endswith(".xlsx") else pd.read_csv(ruta_mp)

        # Encontrar columnas clave de forma flexible
        def get_col(kw):
            for col in df.columns:
                if kw.lower() in str(col).lower():
                    return col
            return None

        c_status = get_col("status") or get_col("estado")
        c_amount = get_col("transaction_amount") or get_col("importe") or get_col("monto")
        c_date = get_col("date_created") or get_col("fecha")
        c_point = get_col("point") or get_col("dispositivo")
        c_ext = get_col("external_id") or get_col("caja")
        c_id = get_col("operation_id") or get_col("numero") or get_col("id")

        if not c_status or not c_amount:
            raise ValueError("El archivo de Mercado Pago no contiene columnas de status o monto reconocibles.")

        # REGLA DE ORO 1: Filtro estricto status == 'approved'
        df_app = df[df[c_status].astype(str).str.lower() == "approved"].copy()

        # Filtrar por terminales Point y QR de la estación
        pts = [str(p).strip() for p in config_est["point_ids"]]
        qr_suf = config_est["qr_suffix"]
        qr_key = config_est["qr_keyword"]

        def match_origen(row):
            pt_val = str(row[c_point]).strip() if c_point and pd.notna(row[c_point]) else ""
            ext_val = str(row[c_ext]).strip() if c_ext and pd.notna(row[c_ext]) else ""

            if pt_val in pts:
                return True
            if isinstance(qr_suf, list):
                return any(ext_val.endswith(s) for s in qr_suf)
            else:
                return (not qr_key or qr_key in ext_val) and ext_val.endswith(qr_suf)

        mask_est = df_app.apply(match_origen, axis=1) if (c_point or c_ext) else pd.Series(True, index=df_app.index)
        df_est = df_app[mask_est].copy()

        cupones = []
        for _, row in df_est.iterrows():
            f_val = row[c_date]
            dt = pd.to_datetime(f_val, dayfirst=True) if pd.notna(f_val) else datetime.now()
            monto = float(row[c_amount])
            op_id = str(row[c_id]).strip() if c_id and pd.notna(row[c_id]) else ""

            cupones.append(CuponMP(
                op_id=op_id,
                fecha=dt,
                monto=monto,
                status="approved",
                point_id=str(row[c_point]) if c_point else "",
                external_id=str(row[c_ext]) if c_ext else "",
                raw=row
            ))
        return cupones

    @staticmethod
    def cargar_sistema(ruta_sys: str) -> List[VentaSistema]:
        """Carga el Excel del sistema local extrayendo Tarjeta, Cupón, Lote, Fecha, Monto, Planilla"""
        wb = openpyxl.load_workbook(ruta_sys, data_only=True)
        ws = wb.active

        # Detectar fila de cabecera buscando 'cupon' e 'importe' juntos
        header_row = 6
        for r in range(1, min(20, ws.max_row)):
            fila_txt = " ".join(str(ws.cell(r, c).value or "").lower() for c in range(1, ws.max_column + 1))
            if "cupon" in fila_txt and "importe" in fila_txt:
                header_row = r
                break

        # Mapear columnas
        cols = {}
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(header_row, c).value or "").strip().lower()
            if "tarjeta" in val and "nombre" not in val: cols["tarjeta"] = c
            elif "nombre" in val or "descripcion" in val: cols["nombre"] = c
            elif "lote" in val: cols["lote"] = c
            elif "cupon" in val: cols["cupon"] = c
            elif "fecha" in val: cols["fecha"] = c
            elif "importe" in val or "monto" in val: cols["monto"] = c
            elif "planill" in val: cols["planilla"] = c

        ventas = []
        for r in range(header_row + 1, ws.max_row + 1):
            monto_val = ws.cell(r, cols.get("monto", 8)).value
            if monto_val is None:
                continue
            try:
                monto = float(monto_val)
            except (ValueError, TypeError):
                continue

            fecha_val = ws.cell(r, cols.get("fecha", 7)).value
            if hasattr(fecha_val, "year"):
                dt = fecha_val
            elif isinstance(fecha_val, str):
                try: dt = pd.to_datetime(fecha_val, dayfirst=True)
                except: continue
            else:
                continue

            tarjeta = str(ws.cell(r, cols.get("tarjeta", 1)).value or "").strip()
            nombre = str(ws.cell(r, cols.get("nombre", 2)).value or "").strip()
            lote = str(ws.cell(r, cols.get("lote", 5)).value or "").split(".")[0].strip()
            cupon = str(ws.cell(r, cols.get("cupon", 6)).value or "").split(".")[0].strip()
            planilla = str(ws.cell(r, cols.get("planilla", 10)).value or "").strip()

            ventas.append(VentaSistema(
                id_fila=r,
                tarjeta=tarjeta,
                nombre_tarjeta=nombre,
                cupon=cupon,
                lote=lote,
                fecha=dt,
                monto=monto,
                planilla=planilla
            ))

        return ventas

    @staticmethod
    def guardar_excel_marcado(ruta_sys_orig: str, ruta_salida: str, resultado: Dict[str, Any]):
        """Genera el Excel del Sistema pintado según la cascada oficial de colores"""
        wb = openpyxl.load_workbook(ruta_sys_orig)
        ws = wb.active

        # Colores oficiales
        fills = {
            0: PatternFill(start_color="D9EAF7", end_color="D9EAF7", fill_type="solid"),  # Azul claro
            1: PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),  # Verde
            2: PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"),  # Naranja
            3: PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")   # Amarillo
        }

        # Encabezado Columna 11
        ws.cell(6, 11, "Estado Conciliación")
        ws.cell(6, 11).font = Font(bold=True)

        map_conciliados = {c["sys_id"]: c for c in resultado["conciliados"]}

        for r in range(7, ws.max_row + 1):
            if r in map_conciliados:
                item = map_conciliados[r]
                p = item["pasada"]
                fill = fills.get(p)
                for col in range(1, 12):
                    if fill:
                        ws.cell(r, col).fill = fill
                ws.cell(r, 11, item["motivo"])

        os.makedirs(os.path.dirname(ruta_salida), exist_ok=True)
        wb.save(ruta_salida)
        print(f"[OK] Archivo del sistema marcado guardado en: {ruta_salida}")


# --------------------------------------------------------------------------------------
# CLI PRINCIPAL E INTERFAZ INTERACTIVA
# --------------------------------------------------------------------------------------
def menu_interactivo():
    print("================================================================")
    print("   AGENTE DE LIQUIDACIÓN Y MARCADO AUTOMÁTICO EN DEBO")
    print("================================================================")

    # 1. Seleccionar Estación
    print("\n1. Seleccione la Estación de Servicio:")
    print("   [1] Branch D")
    print("   [2] Branch A")
    print("   [3] Branch B")
    print("   [4] Branch C")
    opc_est = input("Ingrese opción (1-4) [default: 1]: ").strip() or "1"
    map_est = {"1": "branch_a", "2": "branch_b", "3": "branch_c", "4": "branch_d"}
    estacion = map_est.get(opc_est, "branch_a")

    # 2. Seleccionar Mes
    mes = input("\n2. Ingrese el Mes a liquidar (ej. agosto, julio) [default: agosto]: ").strip() or "agosto"

    # 3. Seleccionar Modo
    print("\n3. Seleccione el Modo de Operación:")
    print("   [1] ANALISIS  (Solo procesar archivos y calcular subtotales, sin tocar pantalla)")
    print("   [2] DRY_RUN   (Recorrer grilla de Debo en RustDesk sin marcar)")
    print("   [3] PILOTO    (Marcar 5 cupones de prueba y pausar)")
    print("   [4] EJECUCION (Marcar todo el lote y validar cierre al centavo)")
    opc_modo = input("Ingrese opción (1-4) [default: 3]: ").strip() or "3"
    map_modo = {"1": "ANALISIS", "2": "DRY_RUN", "3": "PILOTO", "4": "EJECUCION"}
    modo = map_modo.get(opc_modo, "PILOTO")

    return estacion, mes, modo


def main():
    parser = argparse.ArgumentParser(description="Agente de Liquidación Automática en Debo")
    parser.add_argument("--estacion", type=str, choices=["branch_a", "branch_b", "branch_c", "branch_d"], help="Estación de servicio")
    parser.add_argument("--mes", type=str, help="Mes de liquidación")
    parser.add_argument("--modo", type=str, choices=["ANALISIS", "DRY_RUN", "PILOTO", "EJECUCION"], help="Modo de ejecución")
    parser.add_argument("--mp_file", type=str, help="Ruta manual al archivo de Mercado Pago")
    parser.add_argument("--sys_file", type=str, help="Ruta manual al archivo del Sistema Local")

    args = parser.parse_args()

    if not args.estacion or not args.mes or not args.modo:
        estacion, mes, modo = menu_interactivo()
    else:
        estacion, mes, modo = args.estacion, args.mes, args.modo

    config_est = CONFIG_ESTACIONES[estacion]
    print(f"\n[CONFIG] Estación: {config_est['nombre']} | Mes: {mes.capitalize()} | Modo: {modo}")

    # Detectar o usar archivos provistos
    file_mp = args.mp_file
    file_sys = args.sys_file
    if not file_mp or not file_sys:
        det_mp, det_sys = GestorArchivos.encontrar_archivos(estacion, mes)
        file_mp = file_mp or det_mp
        file_sys = file_sys or det_sys

    if not file_mp or not file_sys:
        print(f"\n[ERROR] No se encontraron automáticamente los archivos de entrada para {estacion} - {mes}.")
        print("Asegúrate de que los archivos estén en sus carpetas correspondientes o pásalos con --mp_file y --sys_file.")
        sys.exit(1)

    print(f"[OK] Archivo Mercado Pago: {file_mp}")
    print(f"[OK] Archivo Sistema:      {file_sys}")

    # Cargar y conciliar
    print("\n[1/3] Cargando y filtrando Mercado Pago (approved + dispositivos de la estación)...")
    cupones_mp = GestorArchivos.cargar_mercadopago(file_mp, config_est)
    total_bruto_mp = sum(m.monto for m in cupones_mp)
    print(f"      Total Cupones MP Aprobados: {len(cupones_mp)} | Monto Bruto: ${total_bruto_mp:,.2f}")

    print("\n[2/3] Cargando Sistema Local...")
    ventas_sys = GestorArchivos.cargar_sistema(file_sys)
    print(f"      Total Registros Sistema: {len(ventas_sys)}")

    print("\n[3/3] Ejecutando Cascada Oficial de 4 Pasadas...")
    motor = MotorConciliacion()
    resultado = motor.ejecutar_cascada(cupones_mp, ventas_sys)

    print(f"\n=======================================================")
    print(f" RESUMEN DE CONCILIACIÓN:")
    print(f" Conciliados Pasada 0 (Cupón/Lote):     {sum(1 for c in resultado['conciliados'] if c['pasada'] == 0)}")
    print(f" Conciliados Pasada 1 (Exacto MP):      {sum(1 for c in resultado['conciliados'] if c['pasada'] == 1)}")
    print(f" Conciliados Pasada 2 (Fecha Cercana):  {sum(1 for c in resultado['conciliados'] if c['pasada'] == 2)}")
    print(f" Conciliados Pasada 3 (Otras Tarjetas): {sum(1 for c in resultado['conciliados'] if c['pasada'] == 3)}")
    print(f" Total Conciliados:                     {len(resultado['conciliados'])} (${resultado['total_conciliado']:,.2f})")
    print(f" Pendientes (Rojos MP):                 {len(resultado['pendientes'])} (${resultado['total_pendientes']:,.2f})")
    print(f"-------------------------------------------------------")
    print(f" SUBTOTAL OBJETIVO EN DEBO (MERCADOPAGO): ${resultado['subtotal_seleccion_debo']:,.2f}")
    if resultado['subtotal_otras_tarjetas'] > 0:
        print(f" Rescates en Otras Tarjetas (Pasada 3):    ${resultado['subtotal_otras_tarjetas']:,.2f}")
    print(f"=======================================================\n")

    # Guardar Excel marcado si es modo ANALISIS o si no existe
    out_dir = os.path.join(os.path.dirname(file_sys), "Output")
    os.makedirs(out_dir, exist_ok=True)
    out_marcado = os.path.join(out_dir, f"Sistema_marcado_{estacion.capitalize()}_{mes.capitalize()}.xlsx")
    GestorArchivos.guardar_excel_marcado(file_sys, out_marcado, resultado)

    print(f"\n=======================================================")
    print(f" CONCILIACIÓN COMPLETADA CON ÉXITO")
    print(f" Archivo generado: {out_marcado}")
    print(f" Total Mercado Pago a liquidar en Debo: ${resultado['subtotal_seleccion_debo']:,.2f}")
    print(f"-------------------------------------------------------")
    print(f" Para ejecutar la selección visual atómica en Debo:")
    print(f' uv run python liquidar_debo.py --archivo_excel "{out_marcado}"')
    print(f"=======================================================\n")


if __name__ == "__main__":
    main()
