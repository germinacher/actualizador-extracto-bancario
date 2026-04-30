# Manual del código — `actualizador_consorcios.py`

Explicación línea por línea de todo el script. Está organizado en el mismo orden en que aparece el código.

---

## Índice

1. [Encabezado y documentación interna](#1-encabezado-y-documentación-interna-líneas-1-23)
2. [Imports](#2-imports-líneas-25-30)
3. [Configuración global y constantes](#3-configuración-global-y-constantes-líneas-36-63)
4. [Función `limpiar_cuenta()`](#4-función-limpiar_cuenta-línea-70)
5. [Función `encontrar_libreoffice()`](#5-función-encontrar_libreoffice-líneas-73-78)
6. [Función `convertir_xls()`](#6-función-convertir_xls-líneas-80-93)
7. [Función `leer_banco()`](#7-función-leer_banco-líneas-95-122)
8. [Función `construir_mapa()`](#8-función-construir_mapa-líneas-124-135)
9. [Función `obtener_ultimo_saldo()`](#9-función-obtener_ultimo_saldo-líneas-137-144)
10. [Función `encontrar_fila_total_acumulado()`](#10-función-encontrar_fila_total_acumulado-líneas-146-151)
11. [Función `encontrar_ultima_fila_datos()`](#11-función-encontrar_ultima_fila_datos-líneas-153-158)
12. [Función `contar_espacios_disponibles()`](#12-función-contar_espacios_disponibles-líneas-160-171)
13. [Función `ya_existe()`](#13-función-ya_existe-líneas-173-180)
14. [Función `copiar_formato()`](#14-función-copiar_formato-líneas-182-187)
15. [Función `clasificar()`](#15-función-clasificar-líneas-189-194)
16. [Función `obtener_fila_referencia()`](#16-función-obtener_fila_referencia-líneas-196-215)
17. [Función `insertar_filas_antes_de()`](#17-función-insertar_filas_antes_de-líneas-217-218)
18. [Función `actualizar_total_acumulado()`](#18-función-actualizar_total_acumulado-líneas-220-224)
19. [Función `escribir_movimiento()`](#19-función-escribir_movimiento-líneas-226-273)
20. [Función `comparar_saldo()`](#20-función-comparar_saldo-líneas-275-279)
21. [Función `extraer_cuenta_qr()`](#21-función-extraer_cuenta_qr-líneas-281-285)
22. [Función `leer_comisiones_qr()`](#22-función-leer_comisiones_qr-líneas-287-314)
23. [Función `aplicar_comision_qr()`](#23-función-aplicar_comision_qr-líneas-316-322)
24. [Función `main()` — parte 1: arranque y validaciones](#24-función-main--parte-1-arranque-y-validaciones-líneas-329-367)
25. [Función `main()` — parte 2: verificación saldo inicial](#25-función-main--parte-2-verificación-saldo-inicial-líneas-369-376)
26. [Función `main()` — parte 3: inserción de movimientos](#26-función-main--parte-3-inserción-de-movimientos-líneas-378-472)
27. [Función `main()` — parte 4: comisiones QR retroactivas](#27-función-main--parte-4-comisiones-qr-retroactivas-líneas-474-494)
28. [Función `main()` — parte 5: cierre y resumen](#28-función-main--parte-5-cierre-y-resumen-líneas-496-528)
29. [Punto de entrada del script](#29-punto-de-entrada-del-script-líneas-531-532)

---

## 1. Encabezado y documentación interna (líneas 1–23)

```python
"""
ACTUALIZADOR AUTOMÁTICO DE CONSORCIOS - v4.0
...
"""
```

El texto entre triple comillas `"""..."""` es un **docstring**: una cadena de texto que documenta el módulo. Python lo ignora al ejecutar, pero sirve como documentación interna. Describe qué hace el script, las reglas de clasificación y los requisitos de instalación.

---

## 2. Imports (líneas 25–30)

```python
import subprocess, shutil, re, sys, copy
```

Importa cinco módulos de la biblioteca estándar de Python (no requieren instalación):

| Módulo | Para qué se usa en este script |
|--------|-------------------------------|
| `subprocess` | Llamar a LibreOffice desde Python para convertir `.xls` → `.xlsx` |
| `shutil` | Copiar el archivo maestro para hacer el backup |
| `re` | Expresiones regulares: limpiar números de cuenta, buscar patrones en texto |
| `sys` | Acceder a `sys.exit()` para terminar el programa ante errores |
| `copy` | Copiar objetos de estilo de openpyxl sin que compartan la misma referencia en memoria |

```python
from pathlib import Path
```
`Path` es la forma moderna de manejar rutas de archivos en Python. Permite escribir `Path('Listado.xlsx').exists()` en vez de `os.path.exists('Listado.xlsx')`. Funciona igual en Windows, Mac y Linux sin preocuparse por la barra `/` vs `\`.

```python
from datetime import datetime
```
Solo se usa `datetime.now()` para generar el timestamp del backup y mostrar la hora de inicio.

```python
from openpyxl import load_workbook
```
`load_workbook` abre un archivo `.xlsx` y devuelve un objeto workbook con el que se puede leer y escribir celdas. Es la función más importante de la librería `openpyxl`.

```python
from openpyxl.styles import PatternFill, Font, Alignment, numbers
```
Clases de `openpyxl` para aplicar estilos a las celdas:
- `PatternFill`: relleno de color (se usa para pintar las filas QR de amarillo)
- `Font`, `Alignment`: fuente y alineación (se copian de las filas existentes)
- `numbers`: módulo con constantes de formato numérico (importado pero no usado directamente; los formatos se copian de las celdas existentes)

```python
from openpyxl.utils import get_column_letter
```
Convierte número de columna a letra. Por ejemplo: `get_column_letter(6)` devuelve `'F'`. Se usa al construir las fórmulas `=SUM(F5:F40)` del TOTAL ACUMULADO.

---

## 3. Configuración global y constantes (líneas 36–63)

### El archivo del banco (líneas 36)

```python
EXCEL_BANCO = r"Listado.xlsx"
```

La `r` antes de las comillas indica **raw string**: las barras invertidas `\` se tratan literalmente. Aquí no hay barras, pero es una convención para rutas de archivo. El nombre `Listado.xlsx` es fijo: el usuario debe renombrar el archivo del banco a exactamente ese nombre antes de ejecutar el script.

### Búsqueda del archivo maestro (líneas 38–46)

```python
_maestros = sorted(Path('.').glob('AAA*.xlsx'))
```

- `Path('.')` representa la carpeta actual (donde está el script o el `.exe`).
- `.glob('AAA*.xlsx')` busca todos los archivos que empiezan con `AAA` y terminan en `.xlsx`. El `*` es un comodín que acepta cualquier texto intermedio.
- `sorted()` ordena los resultados alfabéticamente, para que sea predecible cuál se elige si hay más de uno.

```python
if not _maestros:
    print("\n❌ No se encontró ningún archivo...")
    input("\nPresioná Enter para cerrar...")
    sys.exit(1)
```

Si la lista está vacía (no encontró ningún archivo maestro), muestra el error, espera que el usuario presione Enter (para que no se cierre la ventana antes de que pueda leer el mensaje), y termina el programa con código de salida `1` (convención para indicar error).

```python
if len(_maestros) > 1:
    print(f"\n⚠  Se encontraron varios archivos AAA*.xlsx: ...")
    print(f"   Se usará el primero: {_maestros[0].name}")
EXCEL_MAESTRO = str(_maestros[0])
```

Si hay más de un archivo maestro, avisa pero no aborta: usa el primero de la lista (ordenado alfabéticamente). `str()` convierte el objeto `Path` a texto plano porque `load_workbook` espera un string.

### Archivo QR (línea 50)

```python
EXCEL_QR = r"QR.xlsx"
```

Nombre fijo del archivo de comisiones QR. A diferencia de los otros dos, este archivo es **opcional**: el script verifica si existe antes de usarlo.

### Conceptos de pagos (líneas 57–60)

```python
CONCEPTOS_PAGOS = {
    '100', '122', '145', '146', '158', '161',
    '190', '256', '710', '810', '880', 'F30'
}
```

Un **set** (conjunto) de Python. Los sets tienen búsqueda instantánea: `'100' in CONCEPTOS_PAGOS` es O(1) sin importar cuántos elementos tenga. Cada elemento es un string porque los códigos de concepto del banco vienen como texto (y algunos, como `'F30'`, no son números puros). Si el banco agrega un nuevo código que debe clasificarse como PAGO, hay que agregarlo aquí y recompilar el `.exe`.

### Constantes de estilo (líneas 62–63)

```python
FILL_AMARILLO = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
```

Crea el objeto de relleno amarillo **una sola vez** al cargar el módulo. `"FFFF00"` es el color amarillo en hexadecimal RGB. `fill_type="solid"` significa relleno sólido (sin degradado). Al crearlo aquí, se reutiliza el mismo objeto en cada fila QR en vez de crearlo miles de veces.

```python
TOLERANCIA = 0.10
```

Diferencia máxima (en pesos) entre el saldo del banco y el del maestro para considerar que coinciden. Se usa `0.10` porque puede haber pequeñas diferencias por redondeo de centavos.

---

## 4. Función `limpiar_cuenta()` (línea 70)

```python
def limpiar_cuenta(v):
    return re.sub(r'^0+', '', str(v).strip())
```

**Problema que resuelve**: el banco puede representar una cuenta como `004549/5` y el maestro la tiene como `4549/5`, o viceversa. Son la misma cuenta pero como strings son distintas.

- `str(v)` convierte cualquier tipo a texto (por si llega como número).
- `.strip()` elimina espacios al inicio y al final.
- `re.sub(r'^0+', '', ...)` reemplaza con vacío (`''`) cualquier secuencia de ceros (`0+`) al inicio (`^`) del string. Resultado: `"004549/5"` → `"4549/5"`.

---

## 5. Función `encontrar_libreoffice()` (líneas 73–78)

```python
def encontrar_libreoffice():
    for p in [r"C:\Program Files\LibreOffice\program\soffice.exe",
               r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"]:
        if Path(p).exists():
            return p
    return None
```

Busca el ejecutable de LibreOffice en las dos rutas de instalación típicas de Windows (64-bit y 32-bit). Devuelve la ruta si lo encuentra, o `None` si no está instalado. Solo se necesita LibreOffice si el archivo del banco viene en formato `.xls` (el formato viejo de Excel que `openpyxl` no puede leer directamente).

---

## 6. Función `convertir_xls()` (líneas 80–93)

```python
def convertir_xls(ruta_xls):
    soffice = encontrar_libreoffice()
    if not soffice:
        raise FileNotFoundError("LibreOffice no encontrado...")
```

Llama a `encontrar_libreoffice()`. Si devuelve `None`, lanza una excepción `FileNotFoundError` con un mensaje descriptivo. El `raise` interrumpe la función y propaga el error al código que la llamó (en `main()`, donde se captura y muestra al usuario).

```python
    xls = Path(ruta_xls)
    r = subprocess.run(
        [soffice, '--headless', '--convert-to', 'xlsx',
         str(xls), '--outdir', str(xls.parent)],
        capture_output=True, text=True
    )
```

- `subprocess.run(...)` ejecuta un programa externo y espera a que termine.
- `[soffice, '--headless', ...]` es la lista de argumentos: primero el ejecutable, luego los flags.
- `--headless`: abre LibreOffice sin interfaz gráfica (en modo silencioso).
- `--convert-to xlsx`: indica el formato de salida.
- `str(xls)`: el archivo a convertir.
- `--outdir str(xls.parent)`: la carpeta donde guardar el archivo convertido (la misma carpeta que el `.xls`).
- `capture_output=True`: captura lo que imprime LibreOffice en consola (stdout y stderr) para poder mostrarlo si falla.
- `text=True`: hace que stdout y stderr sean strings en vez de bytes.

```python
    out = xls.parent / (xls.stem + '.xlsx')
    if not out.exists():
        raise RuntimeError(f"Falló la conversión:\n{r.stderr}")
    return str(out)
```

- `xls.stem` es el nombre del archivo sin extensión. Ejemplo: `"Listado"`.
- `xls.parent / (xls.stem + '.xlsx')` construye la ruta del archivo convertido. El operador `/` en `pathlib` une rutas.
- Si el archivo no existe después de la conversión, algo falló: lanza `RuntimeError` con el mensaje de error de LibreOffice.
- Si todo salió bien, devuelve la ruta del archivo `.xlsx` generado.

---

## 7. Función `leer_banco()` (líneas 95–122)

Esta función lee el extracto del banco y devuelve tres cosas: la lista de movimientos, un diccionario con saldos iniciales por cuenta, y uno con saldos finales.

```python
def leer_banco(ruta):
    wb = load_workbook(ruta, read_only=True)
    ws = wb.active
```

- `load_workbook(ruta, read_only=True)`: abre el archivo en modo solo lectura, que es más rápido y usa menos memoria.
- `wb.active`: accede a la primera hoja activa del archivo.

```python
    movimientos, saldos_inicio, saldos_final = [], {}, {}
```

Inicializa las tres estructuras de datos vacías que va a llenar:
- `movimientos`: lista de diccionarios, uno por movimiento.
- `saldos_inicio`: diccionario `{cuenta: monto}` con el saldo al inicio del día.
- `saldos_final`: diccionario `{cuenta: monto}` con el saldo al cierre del día.

```python
    for row in ws.iter_rows(min_row=3, max_col=8, values_only=True):
```

Itera fila por fila desde la fila 3 (saltea las dos primeras que son encabezados) hasta la columna 8. `values_only=True` devuelve los valores de las celdas directamente, sin los objetos de celda (más eficiente).

```python
        cuenta_raw, fecha, comp, conc, desc, imp, saldo = \
            row[1], row[2], row[3], row[4], row[5], row[6], row[7]
```

Desempaqueta las columnas relevantes. Los índices son posiciones en la fila (base 0): la columna B es `row[1]`, C es `row[2]`, etc. La columna A (`row[0]`) no se usa en el listado del banco.

```python
        if not cuenta_raw or str(cuenta_raw).strip() in ('', 'Cuenta'):
            continue
```

Saltea filas donde la columna de cuenta está vacía o contiene el encabezado `"Cuenta"` (la primera fila de datos del banco tiene los títulos de columna).

```python
        cuenta = limpiar_cuenta(str(cuenta_raw))
```

Normaliza el número de cuenta llamando a `limpiar_cuenta()`, para poder compararlo con los números en el maestro.

```python
        if isinstance(desc, str) and 'Saldo Al Inicio' in desc:
            if imp is not None and not isinstance(imp, str):
                saldos_inicio[cuenta] = imp
            continue
```

El banco incluye una fila especial con la descripción `"Saldo Al Inicio"` al principio de cada cuenta. Si la encuentra, guarda el importe como saldo inicial y salta al siguiente ciclo (`continue`): esta fila no es un movimiento, no se agrega a la lista.

```python
        if fecha is None or imp is None or isinstance(imp, str):
            continue
```

Saltea filas sin fecha o sin importe numérico. `isinstance(imp, str)` detecta el caso en que el banco pone texto donde debería ir un número (a veces las filas de subtotal tienen texto en la columna de importe).

```python
        if saldo is not None and not isinstance(saldo, str):
            saldos_final[cuenta] = saldo
```

El banco incluye el saldo acumulado en cada fila. Este bloque va actualizando el saldo final por cuenta con cada fila que procesa. Al final del loop, `saldos_final[cuenta]` tendrá el saldo del **último** movimiento de esa cuenta, que es el saldo de cierre del día.

```python
        movimientos.append({
            'cuenta':      cuenta,
            'fecha':       fecha,
            'comprobante': str(comp).strip() if comp else '',
            'concepto':    str(conc).strip() if conc else '',
            'descripcion': str(desc).strip() if desc else '',
            'importe':     imp,
        })
```

Agrega el movimiento a la lista como un diccionario. `str(x).strip() if x else ''` convierte a string y elimina espacios, o pone string vacío si el valor es `None`.

```python
    wb.close()
    return movimientos, saldos_inicio, saldos_final
```

Cierra el archivo (libera recursos) y devuelve las tres estructuras.

---

## 8. Función `construir_mapa()` (líneas 124–135)

Construye el diccionario `{número_de_cuenta: nombre_de_hoja}` que permite saber en qué hoja del maestro cargar cada movimiento.

```python
def construir_mapa(wb):
    mapa = {}
    for nombre in wb.sheetnames:
        ws = wb[nombre]
```

Itera sobre todos los nombres de hojas del workbook. `wb.sheetnames` devuelve una lista de strings. `wb[nombre]` accede a la hoja por nombre.

```python
        a1 = None
        for row in ws.iter_rows(min_row=1, max_row=1, max_col=1, values_only=True):
            a1 = row[0]; break
```

Lee solo la celda A1 de cada hoja. El loop itera sobre una sola fila (min_row=1, max_row=1) y una sola columna (max_col=1), toma el primer (y único) elemento y sale con `break`. Es la forma de leer una celda específica con `iter_rows`.

```python
        if a1 and str(a1).strip() and str(a1).strip() != 'CONSORCIO':
            c = limpiar_cuenta(str(a1).strip())
            if re.search(r'\d', c):
                mapa[c] = nombre
```

- La primera condición descarta celdas vacías (`not a1`).
- `!= 'CONSORCIO'` descarta la hoja índice o portada que tiene ese título en A1.
- `re.search(r'\d', c)` verifica que el contenido tenga al menos un dígito: así se asegura que A1 contiene un número de cuenta y no otra cosa.
- Si pasa todos los filtros, agrega la entrada al mapa.

---

## 9. Función `obtener_ultimo_saldo()` (líneas 137–144)

```python
def obtener_ultimo_saldo(wb_data, hoja):
    ws = wb_data[hoja]
    ultimo = None
    for row in ws.iter_rows(min_col=1, max_col=9, values_only=True):
        if row[0] and hasattr(row[0], 'year') and row[8] is not None:
            try: ultimo = float(row[8])
            except: pass
    return ultimo
```

Recorre toda la hoja buscando la última fila que tenga:
- Una fecha en col A (`hasattr(row[0], 'year')`: los objetos datetime tienen atributo `year`; los strings y números no).
- Un valor en col I (índice 8, que es la novena columna: el saldo acumulado).

El `try/except` descarta el caso en que la celda tenga texto en vez de número. Al final del loop, `ultimo` tiene el saldo de la última fila con datos, que es el saldo actual del consorcio en el maestro.

**Importante**: este workbook se abre con `data_only=True` (línea 370 del main), lo que hace que `openpyxl` devuelva los valores calculados de las fórmulas en vez de las fórmulas mismas. Sin `data_only=True`, la celda de saldo devolvería el string `"=+I39+E40"` en vez del número.

---

## 10. Función `encontrar_fila_total_acumulado()` (líneas 146–151)

```python
def encontrar_fila_total_acumulado(ws):
    ultima = None
    for i, row in enumerate(ws.iter_rows(min_col=4, max_col=4, values_only=True), 1):
        if row[0] and 'TOTAL ACUMULADO' in str(row[0]):
            ultima = i
    return ultima
```

- `enumerate(..., 1)` itera la hoja asignando números de fila comenzando desde 1 (en vez de 0). La variable `i` es el número de fila real en el Excel.
- Solo lee la columna D (`min_col=4, max_col=4`) donde está el texto `"TOTAL ACUMULADO"`.
- Guarda la fila en `ultima` y sigue iterando para llegar hasta el **final** de la hoja, porque puede haber varios `"TOTAL ACUMULADO"` (uno por mes anterior). Al terminar el loop, `ultima` tiene la fila del último TOTAL, que es el del mes actual.

---

## 11. Función `encontrar_ultima_fila_datos()` (líneas 153–158)

```python
def encontrar_ultima_fila_datos(ws):
    ultima = 1
    for i, row in enumerate(ws.iter_rows(min_col=1, max_col=1, values_only=True), 1):
        if row[0] and hasattr(row[0], 'year'):
            ultima = i
    return ultima
```

Similar a la anterior pero busca la última fila con una **fecha** en col A. Recorre toda la hoja y actualiza `ultima` cada vez que encuentra una celda con fecha. Al terminar, devuelve el número de la última fila con datos reales del mes.

Se usa como referencia para dos cosas: saber dónde termina el rango de datos al actualizar el TOTAL, y obtener el formato de la última fila existente para copiarlo a las nuevas filas.

---

## 12. Función `contar_espacios_disponibles()` (líneas 160–171)

```python
def contar_espacios_disponibles(ws, desde_fila, hasta_fila_exclusive):
    disponibles = []
    for i in range(desde_fila, hasta_fila_exclusive):
        a = ws.cell(row=i, column=1).value
        b = ws.cell(row=i, column=2).value
        d = ws.cell(row=i, column=4).value
        e = ws.cell(row=i, column=5).value
        sin_fecha  = a is None or not hasattr(a, 'year')
        sin_datos  = b is None and d is None and e is None
        if sin_fecha and sin_datos:
            disponibles.append(i)
    return disponibles
```

Busca filas "vacías" en el rango entre el último dato y el TOTAL ACUMULADO. Una fila se considera disponible si:
- No tiene fecha en col A (`sin_fecha`).
- No tiene comprobante (col B), descripción (col D) ni importe (col E) (`sin_datos`).

Estas filas vacías existen porque el maestro fue diseñado con espacio de reserva para que el script no tenga que insertar filas físicamente (lo que es más costoso y puede afectar fórmulas de otras partes del archivo).

Devuelve una lista de números de fila disponibles, no un contador.

---

## 13. Función `ya_existe()` (líneas 173–180)

```python
def ya_existe(ws, fecha, comp, imp):
    for row in ws.iter_rows(min_row=5, max_col=5, values_only=True):
        f, c, _, _, i = row
        if (f and hasattr(f, 'year') and f == fecha
                and str(c or '').strip() == str(comp).strip()
                and i == imp):
            return True
    return False
```

Recorre la hoja desde la fila 5 (saltea encabezados) leyendo las primeras 5 columnas (A-E). Para cada fila, desempaqueta en `f` (fecha), `c` (comprobante), y `i` (importe), descartando cols C y D con `_`.

Un movimiento ya existe si los tres valores coinciden exactamente: `fecha == f`, `comprobante == c`, `importe == i`. Si encuentra la coincidencia, devuelve `True` inmediatamente. Si termina el loop sin encontrarla, devuelve `False`.

El `str(c or '').strip()` maneja el caso en que el comprobante sea `None`: `None or ''` devuelve `''`.

---

## 14. Función `copiar_formato()` (líneas 182–187)

```python
def copiar_formato(src_cell, dst_cell):
    dst_cell.number_format = src_cell.number_format
    if src_cell.font:
        dst_cell.font = copy.copy(src_cell.font)
    if src_cell.alignment:
        dst_cell.alignment = copy.copy(src_cell.alignment)
```

Copia tres propiedades de estilo de una celda a otra:
- `number_format`: el formato de número (ej: `"#,##0.00"` para miles con decimales).
- `font`: tipo de letra, tamaño, negrita, etc.
- `alignment`: alineación horizontal y vertical.

**Por qué `copy.copy()`**: los objetos de estilo en `openpyxl` son mutables. Si se hace `dst_cell.font = src_cell.font`, ambas celdas comparten el mismo objeto, y modificar una afecta a la otra. `copy.copy()` crea una copia independiente (copia superficial, que es suficiente para estos objetos simples).

**Qué no se copia**: el relleno de color (`fill`). Ese se aplica solo en las filas QR mediante `FILL_AMARILLO`.

---

## 15. Función `clasificar()` (líneas 189–194)

```python
def clasificar(concepto, importe):
    if importe > 0:
        return False, False, True
    if str(concepto).strip() in CONCEPTOS_PAGOS:
        return False, True, False
    return True, False, False
```

Devuelve una tupla de tres booleanos `(es_gasto, es_pago, es_cobro)`:

| Condición | Resultado | Col en Excel |
|-----------|-----------|--------------|
| Importe positivo | `(False, False, True)` | COBROS (H) |
| Negativo y concepto en la lista | `(False, True, False)` | PAGOS (G) |
| Negativo y concepto no en la lista | `(True, False, False)` | GASTO (F) |

La función evalúa en orden: primero el importe (si es positivo, siempre es COBRO sin importar el concepto), luego el concepto. Esto evita que un concepto de PAGO con importe positivo se clasifique mal.

---

## 16. Función `obtener_fila_referencia()` (líneas 196–215)

Esta función resuelve un problema sutil: para copiar el formato a las nuevas filas, necesitamos una fila existente que tenga el formato correcto. Pero si la última fila de datos del mes es una fila que fue insertada con espacios en blanco, sus celdas F, G, H pueden tener formato vacío (`'General'`).

```python
def obtener_fila_referencia(ws, fila_ref):
    ref = {}
    for col in range(1, 13):
        ref[col] = ws.cell(row=fila_ref, column=col)
```

Construye un diccionario `{número_columna: objeto_celda}` con las celdas de la fila de referencia. Cubre las 12 columnas (A a L).

```python
    for col in (6, 7, 8):
        c = ref[col]
        if c.number_format == 'General' or not c.alignment.horizontal:
```

Para las columnas F, G, H (GASTO, PAGOS, COBROS): verifica si la celda de referencia tiene formato genérico o sin alineación, lo que indica que está "vacía" de estilo.

```python
            for row_back in range(fila_ref - 1, 4, -1):
                candidate = ws.cell(row=row_back, column=col)
                if candidate.number_format != 'General' and candidate.alignment.horizontal:
                    ref[col] = candidate
                    break
            else:
                ref[col] = ws.cell(row=fila_ref, column=5)
```

Si la celda de referencia no tiene buen formato, busca hacia atrás fila por fila hasta encontrar una que sí lo tenga. El `else` del `for` se ejecuta cuando el loop termina **sin** encontrar un `break`: en ese caso, usa la celda E (importe) como fallback, que siempre tiene buen formato numérico.

---

## 17. Función `insertar_filas_antes_de()` (líneas 217–218)

```python
def insertar_filas_antes_de(ws, antes_de_fila, cantidad):
    ws.insert_rows(antes_de_fila, amount=cantidad)
```

Wrapper simple de `ws.insert_rows()`. Inserta `cantidad` filas vacías antes de `antes_de_fila`, desplazando todo lo que estaba desde esa fila hacia abajo. Esto incluye el TOTAL ACUMULADO y cualquier otra fila posterior.

---

## 18. Función `actualizar_total_acumulado()` (líneas 220–224)

```python
def actualizar_total_acumulado(ws, fila_total, primera_fila_mes, ultima_fila_datos):
    for col in [6, 7, 8]:
        letra = get_column_letter(col)
        ws.cell(row=fila_total, column=col).value = \
            f'=SUM({letra}{primera_fila_mes}:{letra}{ultima_fila_datos})'
```

Reescribe las fórmulas de las columnas F, G, H en la fila del TOTAL ACUMULADO para que abarquen el rango correcto.

Ejemplo: si el mes tiene datos desde la fila 6 hasta la 45, escribe:
- F: `=SUM(F6:F45)`
- G: `=SUM(G6:G45)`
- H: `=SUM(H6:H45)`

`get_column_letter(6)` devuelve `'F'`, `get_column_letter(7)` devuelve `'G'`, etc.

---

## 19. Función `escribir_movimiento()` (líneas 226–273)

Es la función central del script. Escribe una fila completa de movimiento bancario en el Excel maestro.

```python
def escribir_movimiento(ws, n, mov, fmt_ref):
    prev    = n - 1
    imp     = mov['importe']
    conc    = mov['concepto']
    es_qr   = 'CREDITO POR COBRO QR' in mov['descripcion'].upper()
    es_g, es_p, es_c = clasificar(conc, imp)
```

- `n`: número de fila donde escribir.
- `prev = n - 1`: fila anterior, necesaria para las fórmulas acumuladas (saldo e ACUM.GTOS que suman al valor de la fila previa).
- `es_qr`: detecta si la descripción contiene `"CREDITO POR COBRO QR"` en mayúsculas (`.upper()` normaliza para que no importe si está en minúsculas).
- `clasificar()` devuelve tres booleanos que indican en qué columna va el importe.

### Escritura de columnas A–E (datos básicos)

```python
    c = ws.cell(row=n, column=1, value=mov['fecha'])
    copiar_formato(fmt_ref[1], c)
```

Escribe el valor en la celda y copia el formato de la celda de referencia. Este patrón se repite para cada columna. `ws.cell(row=n, column=X, value=Y)` crea/sobreescribe la celda y devuelve el objeto celda en `c`.

### Escritura de columnas F, G, H (clasificación)

```python
    c = ws.cell(row=n, column=6)
    c.value = None
    copiar_formato(fmt_ref[6], c)
    if es_g:
        c.value = f'=+E{n}'
```

Primero pone `None` (vacía la celda), luego copia el formato, y **solo si es gasto** asigna la fórmula `=+E{n}`. El `+` antes de `E` es parte del estilo de las fórmulas del maestro (no cambia el resultado). Lo mismo se repite para PAGOS (col G) y COBROS (col H).

### Escritura de columnas I, K, L (fórmulas acumuladas)

```python
    c = ws.cell(row=n, column=9, value=f'=+I{prev}+E{n}')
```

Col I (Saldo): suma el saldo de la fila anterior más el importe de esta fila. `prev = n - 1`.

```python
    c = ws.cell(row=n, column=11, value=f'=+F{n}+K{prev}')
```

Col K (ACUM.GTOS): suma el gasto de esta fila más el acumulado de gastos de la fila anterior.

```python
    c = ws.cell(row=n, column=12, value=f'=SUM(F{n}:H{n})-E{n}')
```

Col L (Control): suma GASTO+PAGOS+COBROS y le resta el importe. Debe dar 0 si la clasificación es correcta (porque exactamente una de las tres columnas tiene el importe, y la suma de las tres es igual al importe). Si da distinto de 0, hay un problema de clasificación.

**Nota**: la columna J (NOTAS) no se toca. Se deja vacía para anotaciones manuales del usuario.

### Pintado amarillo

```python
    if es_qr:
        for col in range(1, 13):
            ws.cell(row=n, column=col).fill = FILL_AMARILLO
```

Si es un cobro QR, recorre las 12 columnas de la fila y aplica el relleno amarillo a cada celda.

```python
    return es_qr
```

Devuelve `True` o `False` para que el código en `main()` sepa si necesita procesar este movimiento en el paso de comisiones QR.

---

## 20. Función `comparar_saldo()` (líneas 275–279)

```python
def comparar_saldo(banco, maestro, hoja, etiqueta):
    if banco is None or maestro is None: return
    diff = abs(banco - maestro)
    ok = "✓" if diff <= TOLERANCIA else "⚠ DIFERENCIA"
    print(f"  {ok}  {hoja:<22}  Banco={banco:>14,.2f}  Maestro={maestro:>14,.2f}")
```

- Si alguno de los dos saldos es `None` (no se pudo obtener), no hace nada.
- `abs(banco - maestro)` calcula la diferencia en valor absoluto.
- Compara con `TOLERANCIA` (0.10 pesos) para mostrar ✓ o ⚠.
- `{hoja:<22}` alinea el nombre de la hoja a la izquierda en 22 caracteres.
- `{banco:>14,.2f}` alinea el número a la derecha en 14 caracteres, con separador de miles y 2 decimales.

---

## 21. Función `extraer_cuenta_qr()` (líneas 281–285)

```python
def extraer_cuenta_qr(titulo):
    m = re.search(r'Nro\.(\d+/\d+)', str(titulo))
    if m:
        return limpiar_cuenta(m.group(1))
    return None
```

El archivo QR tiene filas de título con texto como `"Convenio: ... Nro.004549/5 - ..."`. Esta función extrae el número de cuenta de ese texto.

- `re.search(r'Nro\.(\d+/\d+)', ...)`: busca el patrón `Nro.` seguido de dígitos, `/`, dígitos. El punto en `Nro\.` necesita escaparse con `\` porque en regex el `.` solo significa "cualquier carácter".
- `(\d+/\d+)` es un grupo de captura: lo que matchea dentro del paréntesis se puede recuperar con `m.group(1)`.
- `limpiar_cuenta()` normaliza el resultado quitando los ceros a la izquierda.

---

## 22. Función `leer_comisiones_qr()` (líneas 287–314)

Lee el archivo `QR.xlsx` y construye un diccionario `{comprobante: {comision, bruto, cuenta}}`.

```python
def leer_comisiones_qr(ruta):
    comisiones = {}
    try:
        wb = load_workbook(ruta, read_only=True)
        ws = wb.active
        cuenta_actual = None
```

El `try` envuelve toda la función: si hay cualquier error al leer el QR, no aborta el script sino que imprime una advertencia y devuelve un diccionario vacío.

```python
        for row in ws.iter_rows(min_row=2, values_only=True):
            col_a = row[0]
            if isinstance(col_a, str) and 'Convenio:' in col_a:
                cuenta_actual = extraer_cuenta_qr(col_a)
                continue
```

El archivo QR tiene bloques de filas, uno por consorcio. Cada bloque empieza con una fila de título que contiene `"Convenio:"`. Cuando encuentra esa fila, actualiza `cuenta_actual` con el número de cuenta extraído y pasa a la siguiente fila.

```python
            if not (col_a and hasattr(col_a, 'year')):
                continue
```

Saltea filas sin fecha en col A (filas de encabezado de columna o vacías dentro del bloque).

```python
            imp_bruto = row[3]   # col D
            comision  = row[4]   # col E
            nro_comp  = row[7]   # col H
```

Extrae los tres valores clave de la fila. Los índices son posiciones base 0 en la fila.

```python
            if nro_comp is None or comision is None or imp_bruto is None:
                continue
            comp_str = str(nro_comp).strip()
            comisiones[comp_str] = {
                'comision': float(comision),
                'bruto':    float(imp_bruto),
                'cuenta':   cuenta_actual,
            }
```

Si alguno de los tres valores es `None`, descarta la fila. Convierte el número de comprobante a string (porque en el maestro también es string) y guarda la entrada. La clave del diccionario es el número de comprobante, que es lo que permite vincular la comisión con el movimiento correcto en el maestro.

---

## 23. Función `aplicar_comision_qr()` (líneas 316–322)

```python
def aplicar_comision_qr(ws, fila, comision, bruto, fmt_ref):
    c_f = ws.cell(row=fila, column=6)
    c_f.value = -comision
    copiar_formato(fmt_ref[6], c_f)
    c_h = ws.cell(row=fila, column=8)
    c_h.value = round(bruto, 2)
    copiar_formato(fmt_ref[8], c_h)
```

Modifica dos celdas de una fila QR existente:

- **Col F (GASTO)**: pone `-comision` (negativo, porque es un costo). Es un **valor fijo**, no una fórmula `=+E{n}`, porque la comisión no es derivable del importe (el importe en E es el neto, no el bruto).
- **Col H (COBROS)**: pone `bruto` redondeado a 2 decimales. También valor fijo, porque el bruto = neto + comisión.

`round(bruto, 2)` evita que aparezcan números como `15000.000000001` por errores de punto flotante.

---

## 24. Función `main()` — parte 1: arranque y validaciones (líneas 329–367)

### Encabezado (líneas 330–333)

```python
    print("=" * 65)
    print("  ACTUALIZADOR DE CONSORCIOS  v4.0")
    print(f"  {datetime.now().strftime('%d/%m/%Y  %H:%M:%S')}")
    print("=" * 65)
```

Imprime un encabezado visual en la consola. `"=" * 65` repite el carácter `=` 65 veces. `strftime('%d/%m/%Y %H:%M:%S')` formatea la fecha y hora actual.

### Verificación de archivos obligatorios (líneas 335–339)

```python
    for ruta, desc in [(EXCEL_BANCO, "Banco"), (EXCEL_MAESTRO, "Maestro")]:
        if not Path(ruta).exists():
            print(f"\n❌ Archivo no encontrado ({desc}):\n   {ruta}")
            input("\nPresioná Enter para cerrar...")
            sys.exit(1)
```

Itera sobre los dos archivos obligatorios (banco y maestro). Si alguno no existe, muestra el error y termina.

### Conversión opcional de .xls (líneas 341–350)

```python
    banco_path = EXCEL_BANCO
    if EXCEL_BANCO.lower().endswith('.xls'):
        ...
        banco_path = convertir_xls(EXCEL_BANCO)
```

Si el archivo del banco termina en `.xls` (no `.xlsx`), lo convierte y actualiza `banco_path` con la ruta del archivo convertido. La constante `EXCEL_BANCO` no se modifica; se usa `banco_path` para el resto del script.

### Lectura del banco (líneas 352–354)

```python
    movimientos, saldos_inicio, saldos_final = leer_banco(banco_path)
    print(f"  ✓ {len(movimientos)} movimientos  |  {len(saldos_inicio)} cuentas")
```

Llama a `leer_banco()` y desempaqueta las tres listas/diccionarios que devuelve.

### Lectura del archivo QR (líneas 356–362)

```python
    comisiones_qr = {}
    if Path(EXCEL_QR).exists():
        comisiones_qr = leer_comisiones_qr(EXCEL_QR)
    else:
        print(f"\n  (Sin archivo QR — se omite comisión)")
```

El QR es opcional: si no existe, `comisiones_qr` queda vacío y los bloques de código que lo usan no hacen nada.

### Backup del maestro (líneas 364–367)

```python
    mp = Path(EXCEL_MAESTRO)
    backup = mp.with_name(f"BACKUP_{mp.stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}" + mp.suffix)
    shutil.copy2(EXCEL_MAESTRO, backup)
```

- `mp.stem` es el nombre sin extensión (ej: `"AAA-Consorcios-2024"`).
- `mp.suffix` es la extensión (`.xlsx`).
- `mp.with_name(...)` construye una nueva ruta en la misma carpeta con el nombre modificado.
- El nombre del backup queda algo como `BACKUP_AAA-Consorcios-2024_20240515_143022.xlsx`.
- `shutil.copy2()` copia el archivo preservando los metadatos (fecha de modificación).

---

## 25. Función `main()` — parte 2: verificación saldo inicial (líneas 369–376)

```python
    wb_data = load_workbook(EXCEL_MAESTRO, data_only=True)
    mapa    = construir_mapa(wb_data)
    for cuenta, si in sorted(saldos_inicio.items()):
        if cuenta in mapa:
            sm = obtener_ultimo_saldo(wb_data, mapa[cuenta])
            comparar_saldo(si, sm, mapa[cuenta], "inicio")
    wb_data.close()
```

Abre el maestro con `data_only=True` para leer los valores calculados de las fórmulas (no las fórmulas en sí). Compara el saldo inicial que reporta el banco con el último saldo registrado en cada hoja del maestro. Si hay desfase, muestra una advertencia pero no aborta.

Se usa una apertura separada con `data_only=True` solo para este chequeo, y luego se cierra. La apertura "normal" (sin `data_only`) que viene después en la línea 379 es la que se usa para escribir.

---

## 26. Función `main()` — parte 3: inserción de movimientos (líneas 378–472)

### Apertura del maestro para escritura (líneas 379–384)

```python
    wb   = load_workbook(EXCEL_MAESTRO)
    mapa = construir_mapa(wb)
    resumen  = {}
    sin_hoja = set()
    qr_comis_aplicadas = 0
```

Abre el maestro sin `data_only` (modo lectura/escritura). Reconstruye el mapa con este nuevo workbook. Inicializa los contadores del resumen final.

### Agrupación de movimientos por hoja (líneas 386–391)

```python
    movs_por_hoja = {}
    for mov in movimientos:
        cuenta = mov['cuenta']
        if cuenta not in mapa:
            sin_hoja.add(cuenta); continue
        movs_por_hoja.setdefault(mapa[cuenta], []).append(mov)
```

Agrupa los movimientos por nombre de hoja en vez de procesarlos uno a uno. Esto es más eficiente porque se pueden filtrar duplicados y ordenar todos los movimientos de una hoja de una vez. `setdefault(clave, [])` devuelve la lista existente o crea una vacía si no existe.

Las cuentas que no están en el mapa van a `sin_hoja` para reportarlas al final.

### Procesamiento por hoja (líneas 393–472)

```python
    for nombre_hoja, movs in movs_por_hoja.items():
        ws = wb[nombre_hoja]
```

Para cada hoja que tiene movimientos nuevos...

```python
        movs_nuevos = [m for m in movs
                       if not ya_existe(ws, m['fecha'], m['comprobante'], m['importe'])]
        duplicados  = len(movs) - len(movs_nuevos)
```

List comprehension que filtra los movimientos ya existentes. El resultado en `movs_nuevos` son solo los que hay que insertar.

```python
        movs_nuevos.sort(key=lambda m: m['fecha'])
```

Ordena los nuevos movimientos por fecha antes de insertarlos, para que queden cronológicamente en el Excel.

```python
        fila_ref_fmt = encontrar_ultima_fila_datos(ws)
        fmt_ref      = obtener_fila_referencia(ws, fila_ref_fmt)
        fila_total   = encontrar_fila_total_acumulado(ws)
```

Obtiene los tres puntos de referencia que necesita para insertar:
1. La última fila con datos (para copiar formato).
2. Las celdas de referencia de estilo.
3. La fila del TOTAL ACUMULADO (para insertar antes de ella).

### Ruta A: reutilizar espacios vacíos (líneas 416–418)

```python
            if n_nuevos <= len(espacios):
                filas_a_usar     = espacios[:n_nuevos]
                nueva_fila_total = fila_total
```

Si hay suficientes filas vacías, toma las primeras `n_nuevos` de la lista. El TOTAL no se mueve.

### Ruta B: insertar filas físicamente (líneas 419–424)

```python
            else:
                n_insertar       = n_nuevos - len(espacios)
                ws.insert_rows(fila_total, amount=n_insertar)
                nueva_fila_total = fila_total + n_insertar
                filas_extra      = list(range(fila_total, fila_total + n_insertar))
                filas_a_usar     = espacios + filas_extra
```

Si los espacios no alcanzan, inserta exactamente las filas faltantes (`n_insertar = n_nuevos - len(espacios)`). Las inserta en la posición del TOTAL, empujándolo hacia abajo. `nueva_fila_total` es la nueva posición del TOTAL después del desplazamiento. Las filas a usar son los espacios existentes más las recién insertadas.

### Escritura de movimientos (líneas 428–441)

```python
            for fila_dest, mov in zip(filas_a_usar, movs_nuevos):
                es_qr = escribir_movimiento(ws, fila_dest, mov, fmt_ref)
```

`zip()` empareja cada número de fila con su movimiento correspondiente.

```python
                prev = fila_dest - 1
                ws.cell(row=fila_dest, column=9).value  = f'=+I{prev}+E{fila_dest}'
                ws.cell(row=fila_dest, column=11).value = f'=+F{fila_dest}+K{prev}'
                ws.cell(row=fila_dest, column=12).value = f'=SUM(F{fila_dest}:H{fila_dest})-E{fila_dest}'
```

Reescribe las fórmulas acumuladas después de escribir cada movimiento. Aunque `escribir_movimiento()` ya las escribe, este bloque las recalcula con el `prev` correcto basado en `fila_dest` real, que puede diferir si se usaron filas no consecutivas.

### Actualización del TOTAL ACUMULADO (líneas 443–447)

```python
            totales = [i for i, row in enumerate(
                ws.iter_rows(min_col=4, max_col=4, values_only=True), 1)
                if row[0] and 'TOTAL ACUMULADO' in str(row[0])]
            primera_fila_mes = totales[-2] + 1 if len(totales) >= 2 else 6
            actualizar_total_acumulado(ws, nueva_fila_total, primera_fila_mes, nueva_fila_total - 1)
```

Encuentra todas las filas con TOTAL ACUMULADO (puede haber varias si hay meses anteriores). `totales[-2] + 1` es la fila siguiente al penúltimo TOTAL, que marca el comienzo del mes actual. Si solo hay un TOTAL, la primera fila del mes se asume en fila 6. Luego actualiza el SUM del TOTAL actual.

---

## 27. Función `main()` — parte 4: comisiones QR retroactivas (líneas 474–494)

```python
    if comisiones_qr:
        for nombre_hoja in mapa.values():
            ws = wb[nombre_hoja]
            ...
            for i, row in enumerate(ws.iter_rows(max_col=12, values_only=True), 1):
                desc = row[3]
                comp = str(row[1] or '').strip()
                f_val = row[5]
                if (desc and 'CREDITO POR COBRO QR' in str(desc)
                        and comp in comisiones_qr
                        and (f_val is None or f_val == '' or f_val == 0)):
                    datos = comisiones_qr[comp]
                    aplicar_comision_qr(ws, i, datos['comision'], datos['bruto'], fmt_ref)
```

Solo se ejecuta si había archivo QR. Recorre **todas las hojas** y **todas las filas** de cada hoja buscando cobros QR que:
- Tengan `'CREDITO POR COBRO QR'` en la descripción (col D, índice 3).
- Tengan el comprobante en el diccionario de comisiones.
- **No tengan comisión aplicada**: `f_val is None or f_val == '' or f_val == 0`. La col F vale 0 o está vacía si no se le aplicó la comisión todavía.

Esta es la lógica retroactiva: si hoy se ejecuta el script con el QR del día anterior, aplica las comisiones a filas que fueron cargadas ayer sin comisión.

---

## 28. Función `main()` — parte 5: cierre y resumen (líneas 496–528)

### Guardado (línea 496)

```python
    wb.save(EXCEL_MAESTRO)
```

Guarda todos los cambios en el archivo maestro. Hasta este punto, todos los cambios estaban solo en memoria. Si el script hubiera crasheado antes de esta línea, el backup seguiría siendo la versión original.

### Verificación saldo final (líneas 499–504)

```python
    for cuenta, sf_banco in sorted(saldos_final.items()):
        if cuenta not in mapa: continue
        si    = saldos_inicio.get(cuenta, 0)
        sf_ok = round(si + sum(m['importe'] for m in movimientos if m['cuenta'] == cuenta), 2)
        comparar_saldo(sf_banco, sf_ok, mapa[cuenta], "final")
```

Para verificar el saldo final no usa el Excel (que acabamos de guardar), sino que **recalcula** el saldo esperado a partir de los datos del banco: `saldo_inicio + suma_de_importes`. Luego lo compara con el saldo final que el banco informa. Si coincide, los movimientos del banco están todos cargados correctamente y los importes suman bien.

### Resumen final (líneas 506–528)

```python
    total_n = sum(v[0] for v in resumen.values())
    total_d = sum(v[1] for v in resumen.values())
    total_q = sum(v[2] for v in resumen.values())
```

Suma los contadores de todas las hojas para los totales globales. `resumen` es un diccionario `{cuenta: [nuevos, duplicados, qr]}`.

```python
    input("Presioná Enter para cerrar...")
```

Espera a que el usuario presione Enter antes de cerrar. Esto es fundamental cuando el script corre como `.exe`: sin esta línea, la ventana de consola se cerraría instantáneamente al terminar y el usuario no podría leer el resumen.

---

## 29. Punto de entrada del script (líneas 531–532)

```python
if __name__ == "__main__":
    main()
```

Esta condición es la forma estándar de Python para indicar que el bloque de código solo se ejecuta cuando el archivo se corre directamente (ya sea con `python actualizador_consorcios.py` o como `.exe` compilado).

Si otro script hiciera `import actualizador_consorcios`, las funciones estarían disponibles pero `main()` **no** se ejecutaría automáticamente. Esto permite, por ejemplo, importar funciones individuales en tests sin ejecutar el programa completo.

---

*Fin del manual.*
