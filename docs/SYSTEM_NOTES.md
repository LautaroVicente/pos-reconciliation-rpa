# Sistema Automatizado de Extracción de Ventas (Branch B)

Este sistema permite extraer y validar automáticamente las ventas correspondientes a la estación de servicio de Branch B (QR y Point) a partir de los reportes de liquidación mensuales de Mercado Pago.

## Requisitos Previos
Para utilizar este sistema en tu computadora, debes tener instalado:
1. **Python** (versión 3.6 o superior). Puedes descargarlo desde [python.org](https://www.python.org/downloads/).
2. **Pandas y OpenPyXL** (librerías de Python para leer y escribir Excel). Para instalarlas, abre una terminal (Símbolo del sistema o PowerShell) y ejecuta:
   ```bash
   pip install pandas openpyxl
   ```

## Estructura de Carpetas
El sistema funciona utilizando dos carpetas principales:
- `input/`: Aquí debes colocar los archivos Excel (`.xlsx`) originales descargados de Mercado Pago que desees procesar. Puedes poner más de un archivo si lo necesitas.
- `output/`: En esta carpeta el script guardará automáticamente los archivos Excel resultantes con las ventas de Branch B extraídas y filtradas.

## Cómo Usar el Sistema
1. **Preparar los archivos**: Mueve el archivo Excel mensual de Mercado Pago a la carpeta `input/`.
2. **Ejecutar el script**: Abre una terminal en la misma ubicación donde se encuentra el archivo `procesador_branch_b.py` y ejecuta el siguiente comando:
   ```bash
   python procesador_branch_b.py
   ```
3. **Revisar los resultados**:
   - En la **terminal**, el script imprimirá un reporte mostrando los totales originales informados por Mercado Pago y los totales calculados a partir de las operaciones aprobadas (con sus respectivas diferencias, que deberían ser $0.00).
   - En la carpeta **`output/`**, se generará un nuevo archivo llamado `branch_b_filtrado_nombrearchivooriginal.xlsx` que contendrá únicamente las ventas extraídas, listas para ser usadas en tu liquidación de Branch B.

## Reglas de Filtrado
El script aplica las siguientes reglas automatizadas:
- **Estado**: Solo se toman las operaciones con estado `approved`.
- **Branch B Point**: Se filtran operaciones cuyos `Mercado Pago Point (id)` coincidan con los 6 terminales registrados.
- **Branch B QR Pared**: Se filtran operaciones cuyo `Número de caja externo` contenga "BR" y termine en "102".
