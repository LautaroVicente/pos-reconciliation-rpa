[English](README.md) | [Español](README.es.md)

# Conciliación POS y RPA Visual de Ciclo Cerrado (`pos-reconciliation-rpa`)

Motor automatizado de conciliación multi-sucursal y liquidador RPA visual de ciclo cerrado para cruzar cobros de **Mercado Pago** (QR y terminales Point) contra un ERP de escritorio legado (**Debo**) sin API ni importación masiva.

---

## 1. Contexto y Problema
Todos los meses el equipo contable debía conciliar miles de operaciones electrónicas por sucursal (hasta ~3.800 cupones mensuales por sede) contra los registros del ERP local y luego filtrar, verificar y tildar manualmente cada cupón en la ventana remota del sistema.

- **Cuello de botella:** Este proceso manual demandaba entre **3 y 4 días laborales completos (24–32 horas/mes)** y era propenso a errores humanos (importes duplicados en el mismo día, destildado accidental de filas ya marcadas o mezcla de terminales entre sucursales).
- **Restricción técnica:** El ERP corría sobre escritorio remoto (**RustDesk**) sin API REST, sin acceso de escritura directa a base de datos y sin selección masiva.

---

## 2. Solución e Implementación
La arquitectura divide el flujo en dos etapas determinísticas y auditables:

1. **Conciliación en Cascada de 4 Pasadas (`automatizar_debo.py`, `conciliar_sucursal.py`, `procesador_mp.py`):**
   - Filtra operaciones `approved` por **seriales de terminales Point** y **prefijos/sufijos de cajas QR** por sucursal.
   - Ejecuta emparejamiento estricto 1 a 1 (`MotorConciliacion`):
     - **Pasada 0:** Coincidencia explícita por ID de cupón dentro de ±2 días y ±\$2,05.
     - **Pasada 1:** Fecha y monto exactos (±\$0,05) con desempate greedy por menor diferencia horaria.
     - **Pasada 2:** Fecha cercana (hasta 15 días) respetando barrera de fin de mes (`01:59 AM`) y causalidad temporal (`t_sistema >= t_mp - 60s`).
     - **Pasada 3:** Rescate en otras tarjetas cuando el cajero imputó mal el medio de pago.
   - Emite planillas Excel auditadas con código de colores garantizando `Conciliados + Pendientes == Total Bruto`.

2. **RPA Visual de Ciclo Cerrado (`liquidar_debo.py`):**
   - Enfoca la ventana remota de **Debo / RustDesk**, ingresa el cupón de 8 dígitos (`zfill(8)`) y espera estabilidad visual (varianza de píxeles < `0,5%`).
   - Ejecuta **verificación triple** (Cupón, Fecha normalizada e Importe exacto) antes de seleccionar la fila.
   - Verifica ópticamente el tilde verde (`SEL`) antes y después de presionar Enter para evitar destildados accidentales.
   - Recorta la casilla `Total Seleccionado` en pantalla y lee el importe con **RapidOCR** (`rapidocr_onnxruntime` + `opencv-python`) validando el delta exacto.
   - Registra checkpoints JSON anclados al **hash MD5** del Excel para reanudación segura, incluye modos `ANALISIS` / `DRY_RUN` / `PILOTO` / `EJECUCION` y parada de emergencia con `ESPACIO`.

- **Tecnologías:** Python 3.10+, `pandas`, `openpyxl`, `numpy`, `opencv-python`, `rapidocr-onnxruntime`, `pyautogui`, `unittest`.

---

## 3. Impacto y Resultados
- **Tiempo ahorrado:** Redujo un proceso manual de **3 a 4 días laborales (24–32 horas/mes)** a una corrida automática de conciliación + marcado visual desatendido.
- **Escala y precisión:** Validado con **3.792 cupones aprobados** en una corrida mensual de sucursal con **cuadre al centavo (100%)** contra el contador `Total Seleccionado` real del ERP.
- **Confiabilidad:** Respaldado por **19 tests unitarios automatizados** (`11` de reglas de conciliación + `8` de seguridad RPA, checkpoints y detección óptica).

---

## 4. Cómo Usar

```bash
pip install -r requirements.txt

# 1. Generar archivos Excel sintéticos anonimizados
python sample_data/generate_sample_data.py

# 2. Ejecutar los 19 tests unitarios
python -m unittest discover -s tests -p "test_suite_*.py" -v

# 3. Correr conciliación en modo análisis sobre datos de ejemplo
python automatizar_debo.py --estacion branch_a --mes agosto --modo ANALISIS \
  --mp_file sample_data/mp_sample.xlsx --sys_file sample_data/sample_sistema.xlsx

# 4. Validar lectura de cola RPA sin tocar la pantalla
python liquidar_debo.py --archivo_excel sample_data/sample_sistema_marcado.xlsx --modo ANALISIS
```
