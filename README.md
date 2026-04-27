# Actualizador de Consorcios v4

Script Python que automatiza la carga diaria del extracto bancario en el Excel maestro de una administración de consorcios.

Toma el listado de movimientos del banco (con las 14 cuentas mezcladas) y los distribuye automáticamente en cada hoja del maestro, manteniendo el formato visual y todas las fórmulas.

---

## Qué hace

- Distribuye los movimientos bancarios a la hoja correcta de cada consorcio
- Clasifica cada movimiento en **GASTO / PAGOS / COBROS** según el código de concepto del banco
- Inserta filas antes del **TOTAL ACUMULADO** del mes, respetando el layout existente
- Pinta de amarillo las filas de cobros QR
- Aplica comisiones QR desde un archivo separado (`QR.xlsx`), incluso retroactivamente a días anteriores
- Verifica que los saldos del maestro coincidan con los del banco
- Hace backup automático del Excel maestro antes de modificarlo
- Detecta y omite movimientos duplicados si se ejecuta más de una vez el mismo día

---

## Requisitos

- **Python 3.10+**
- **openpyxl**

```bash
pip install openpyxl
```

- **LibreOffice** instalado en el sistema (necesario solo si el archivo del banco está en formato `.xls`)
  - Windows: `C:\Program Files\LibreOffice\program\soffice.exe`

---

## Archivos esperados en la carpeta de ejecución

| Archivo | Descripción |
|---------|-------------|
| `Listado.xlsx` | Extracto del banco con los movimientos del día (todas las cuentas) |
| `AAA-*.xlsx` | Excel maestro con una hoja por consorcio |
| `QR.xlsx` | *(Opcional)* Comisiones de cobros QR del día |

> Si el archivo del banco está en formato `.xls`, el script lo convierte automáticamente usando LibreOffice.

---

## Uso

```bash
python actualizador_consorcios.py
```

O compilado como ejecutable:

```
actualizador_consorcios.exe
```

Al finalizar muestra un resumen con movimientos insertados, duplicados omitidos, comisiones QR aplicadas y comparación de saldos.

---

## Estructura del Excel maestro

El archivo tiene **una hoja por consorcio**. Cada hoja requiere:

- **Celda A1**: número de cuenta bancaria del consorcio (ej: `004549/5`). El script usa esto para mapear cada movimiento a la hoja correcta.
- **Fila "TOTAL ACUMULADO"**: marca el fin del mes. El script inserta los nuevos movimientos antes de esta fila y actualiza sus fórmulas `SUM`.

Columnas de datos:

| Col | Contenido |
|-----|-----------|
| A | Fecha |
| B | Comprobante |
| C | Concepto bancario |
| D | Descripción |
| E | Importe |
| F | GASTO |
| G | PAGOS |
| H | COBROS |
| I | Saldo acumulado |
| J | Notas (manual) |
| K | Acumulado gastos |
| L | Control (debe dar 0) |

---

## Clasificación de movimientos

```
Importe positivo          → COBROS  (col H)
Importe negativo + código → PAGOS   (col G)  si el concepto está en la lista
Importe negativo + resto  → GASTO   (col F)
```

Conceptos clasificados como PAGOS: `100, 122, 145, 146, 158, 161, 190, 256, 710, 810, 880, F30`

---

## Compilar a .exe

```bash
pip install pyinstaller
pyinstaller actualizador_consorcios.spec
```

---

## Dependencias

| Herramienta | Uso |
|-------------|-----|
| [openpyxl](https://openpyxl.readthedocs.io/) | Lectura y escritura de archivos `.xlsx` |
| [LibreOffice](https://www.libreoffice.org/) | Conversión de `.xls` a `.xlsx` (runtime, no Python) |
| [PyInstaller](https://pyinstaller.org/) | Compilación a `.exe` (solo desarrollo) |
