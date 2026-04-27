"""
ACTUALIZADOR AUTOMÁTICO DE CONSORCIOS - v4.0
=============================================
  ✓ Copia el formato exacto de las celdas existentes
  ✓ Inserta filas antes del último "TOTAL ACUMULADO" usando espacios en blanco existentes
  ✓ Clasificación GASTO/PAGOS/COBROS basada en el concepto bancario
  ✓ Pinta de amarillo las filas con "CREDITO POR COBRO QR"
  ✓ Comisión QR: si existe el archivo QR, busca la comisión por número de comprobante,
    la pone en GASTO (col F) como negativo, y en COBROS (col H) pone el importe bruto
    (neto + comisión) como valor fijo sin fórmula. También aplica comisiones a filas
    QR ya existentes en el maestro que aún no las tengan.
  ✓ Verificación de saldo al inicio y saldo final
  ✓ Backup automático y detección de duplicados

REGLAS DE CLASIFICACIÓN:
  COBROS  (col H): importes positivos
  PAGOS   (col G): 146, 158, 190, 256, 710, 810, 880, F30, 122, 100, 145, 161
  GASTO   (col F): todo lo demás negativo

REQUISITOS:
  pip install openpyxl
  LibreOffice instalado (para convertir .xls → .xlsx)
"""

import subprocess, shutil, re, sys, copy
from pathlib import Path
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, numbers
from openpyxl.utils import get_column_letter

# ============================================================
#  CONFIGURACIÓN - EDITÁ ESTAS RUTAS
# ============================================================

EXCEL_BANCO   = r"Listado.xlsx"

_maestros = sorted(Path('.').glob('AAA*.xlsx'))
if not _maestros:
    print("\n❌ No se encontró ningún archivo que empiece con 'AAA' y termine en .xlsx")
    input("\nPresioná Enter para cerrar...")
    sys.exit(1)
if len(_maestros) > 1:
    print(f"\n⚠  Se encontraron varios archivos AAA*.xlsx: {[p.name for p in _maestros]}")
    print(f"   Se usará el primero: {_maestros[0].name}")
EXCEL_MAESTRO = str(_maestros[0])

# Archivo QR con las comisiones (opcional: si no existe el día que ejecutás,
# el programa funciona igual sin aplicar comisiones)
EXCEL_QR      = r"QR.xlsx"

# ============================================================
#  CONCEPTOS QUE VAN A "PAGOS" (col G)
#  Todo lo demás negativo va a GASTO (col F)
#  Todo positivo va a COBROS (col H)
# ============================================================
CONCEPTOS_PAGOS = {
    '100', '122', '145', '146', '158', '161',
    '190', '256', '710', '810', '880', 'F30'
}

FILL_AMARILLO = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
TOLERANCIA    = 0.10


# ============================================================
#  HELPERS
# ============================================================

def limpiar_cuenta(v):
    return re.sub(r'^0+', '', str(v).strip())

def encontrar_libreoffice():
    for p in [r"C:\Program Files\LibreOffice\program\soffice.exe",
               r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"]:
        if Path(p).exists():
            return p
    return None

def convertir_xls(ruta_xls):
    soffice = encontrar_libreoffice()
    if not soffice:
        raise FileNotFoundError(
            "LibreOffice no encontrado. Instalalo desde https://www.libreoffice.org/\n"
            "O guardá el archivo del banco manualmente como .xlsx antes de ejecutar.")
    xls = Path(ruta_xls)
    r = subprocess.run([soffice, '--headless', '--convert-to', 'xlsx',
                        str(xls), '--outdir', str(xls.parent)],
                       capture_output=True, text=True)
    out = xls.parent / (xls.stem + '.xlsx')
    if not out.exists():
        raise RuntimeError(f"Falló la conversión:\n{r.stderr}")
    return str(out)

def leer_banco(ruta):
    wb = load_workbook(ruta, read_only=True)
    ws = wb.active
    movimientos, saldos_inicio, saldos_final = [], {}, {}
    for row in ws.iter_rows(min_row=3, max_col=8, values_only=True):
        cuenta_raw, fecha, comp, conc, desc, imp, saldo = \
            row[1], row[2], row[3], row[4], row[5], row[6], row[7]
        if not cuenta_raw or str(cuenta_raw).strip() in ('', 'Cuenta'):
            continue
        cuenta = limpiar_cuenta(str(cuenta_raw))
        if isinstance(desc, str) and 'Saldo Al Inicio' in desc:
            if imp is not None and not isinstance(imp, str):
                saldos_inicio[cuenta] = imp
            continue
        if fecha is None or imp is None or isinstance(imp, str):
            continue
        if saldo is not None and not isinstance(saldo, str):
            saldos_final[cuenta] = saldo
        movimientos.append({
            'cuenta':      cuenta,
            'fecha':       fecha,
            'comprobante': str(comp).strip() if comp else '',
            'concepto':    str(conc).strip() if conc else '',
            'descripcion': str(desc).strip() if desc else '',
            'importe':     imp,
        })
    wb.close()
    return movimientos, saldos_inicio, saldos_final

def construir_mapa(wb):
    mapa = {}
    for nombre in wb.sheetnames:
        ws = wb[nombre]
        a1 = None
        for row in ws.iter_rows(min_row=1, max_row=1, max_col=1, values_only=True):
            a1 = row[0]; break
        if a1 and str(a1).strip() and str(a1).strip() != 'CONSORCIO':
            c = limpiar_cuenta(str(a1).strip())
            if re.search(r'\d', c):
                mapa[c] = nombre
    return mapa

def obtener_ultimo_saldo(wb_data, hoja):
    ws = wb_data[hoja]
    ultimo = None
    for row in ws.iter_rows(min_col=1, max_col=9, values_only=True):
        if row[0] and hasattr(row[0], 'year') and row[8] is not None:
            try: ultimo = float(row[8])
            except: pass
    return ultimo

def encontrar_fila_total_acumulado(ws):
    ultima = None
    for i, row in enumerate(ws.iter_rows(min_col=4, max_col=4, values_only=True), 1):
        if row[0] and 'TOTAL ACUMULADO' in str(row[0]):
            ultima = i
    return ultima

def encontrar_ultima_fila_datos(ws):
    ultima = 1
    for i, row in enumerate(ws.iter_rows(min_col=1, max_col=1, values_only=True), 1):
        if row[0] and hasattr(row[0], 'year'):
            ultima = i
    return ultima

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

def ya_existe(ws, fecha, comp, imp):
    for row in ws.iter_rows(min_row=5, max_col=5, values_only=True):
        f, c, _, _, i = row
        if (f and hasattr(f, 'year') and f == fecha
                and str(c or '').strip() == str(comp).strip()
                and i == imp):
            return True
    return False

def copiar_formato(src_cell, dst_cell):
    dst_cell.number_format = src_cell.number_format
    if src_cell.font:
        dst_cell.font = copy.copy(src_cell.font)
    if src_cell.alignment:
        dst_cell.alignment = copy.copy(src_cell.alignment)

def clasificar(concepto, importe):
    if importe > 0:
        return False, False, True
    if str(concepto).strip() in CONCEPTOS_PAGOS:
        return False, True, False
    return True, False, False

def obtener_fila_referencia(ws, fila_ref):
    ref = {}
    for col in range(1, 13):
        ref[col] = ws.cell(row=fila_ref, column=col)

    # Para cols F, G, H (6-8): si la celda de referencia tiene formato por defecto
    # (number_format='General' o sin alineación), buscar hacia atrás la primera celda
    # que sí tenga estilo numérico correcto. Fallback: col E (importe), siempre bien formateada.
    for col in (6, 7, 8):
        c = ref[col]
        if c.number_format == 'General' or not c.alignment.horizontal:
            for row_back in range(fila_ref - 1, 4, -1):
                candidate = ws.cell(row=row_back, column=col)
                if candidate.number_format != 'General' and candidate.alignment.horizontal:
                    ref[col] = candidate
                    break
            else:
                ref[col] = ws.cell(row=fila_ref, column=5)  # col E como fallback

    return ref

def insertar_filas_antes_de(ws, antes_de_fila, cantidad):
    ws.insert_rows(antes_de_fila, amount=cantidad)

def actualizar_total_acumulado(ws, fila_total, primera_fila_mes, ultima_fila_datos):
    for col in [6, 7, 8]:
        letra = get_column_letter(col)
        ws.cell(row=fila_total, column=col).value = \
            f'=SUM({letra}{primera_fila_mes}:{letra}{ultima_fila_datos})'

def escribir_movimiento(ws, n, mov, fmt_ref):
    prev    = n - 1
    imp     = mov['importe']
    conc    = mov['concepto']
    es_qr   = 'CREDITO POR COBRO QR' in mov['descripcion'].upper()
    es_g, es_p, es_c = clasificar(conc, imp)

    c = ws.cell(row=n, column=1, value=mov['fecha'])
    copiar_formato(fmt_ref[1], c)
    c = ws.cell(row=n, column=2, value=mov['comprobante'])
    copiar_formato(fmt_ref[2], c)
    c = ws.cell(row=n, column=3, value=conc)
    copiar_formato(fmt_ref[3], c)
    c = ws.cell(row=n, column=4, value=mov['descripcion'])
    copiar_formato(fmt_ref[4], c)
    c = ws.cell(row=n, column=5, value=imp)
    copiar_formato(fmt_ref[5], c)

    c = ws.cell(row=n, column=6)
    c.value = None
    copiar_formato(fmt_ref[6], c)
    if es_g:
        c.value = f'=+E{n}'

    c = ws.cell(row=n, column=7)
    c.value = None
    copiar_formato(fmt_ref[7], c)
    if es_p:
        c.value = f'=+E{n}'

    c = ws.cell(row=n, column=8)
    c.value = None
    copiar_formato(fmt_ref[8], c)
    if es_c:
        c.value = f'=+E{n}'

    c = ws.cell(row=n, column=9, value=f'=+I{prev}+E{n}')
    copiar_formato(fmt_ref[9], c)
    c = ws.cell(row=n, column=11, value=f'=+F{n}+K{prev}')
    copiar_formato(fmt_ref[11], c)
    c = ws.cell(row=n, column=12, value=f'=SUM(F{n}:H{n})-E{n}')
    copiar_formato(fmt_ref[12], c)

    if es_qr:
        for col in range(1, 13):
            ws.cell(row=n, column=col).fill = FILL_AMARILLO

    return es_qr

def comparar_saldo(banco, maestro, hoja, etiqueta):
    if banco is None or maestro is None: return
    diff = abs(banco - maestro)
    ok = "✓" if diff <= TOLERANCIA else "⚠ DIFERENCIA"
    print(f"  {ok}  {hoja:<22}  Banco={banco:>14,.2f}  Maestro={maestro:>14,.2f}")

def extraer_cuenta_qr(titulo):
    m = re.search(r'Nro\.(\d+/\d+)', str(titulo))
    if m:
        return limpiar_cuenta(m.group(1))
    return None

def leer_comisiones_qr(ruta):
    comisiones = {}
    try:
        wb = load_workbook(ruta, read_only=True)
        ws = wb.active
        cuenta_actual = None
        for row in ws.iter_rows(min_row=2, values_only=True):
            col_a = row[0]
            if isinstance(col_a, str) and 'Convenio:' in col_a:
                cuenta_actual = extraer_cuenta_qr(col_a)
                continue
            if not (col_a and hasattr(col_a, 'year')):
                continue
            imp_bruto = row[3]
            comision  = row[4]
            nro_comp  = row[7]
            if nro_comp is None or comision is None or imp_bruto is None:
                continue
            comp_str = str(nro_comp).strip()
            comisiones[comp_str] = {
                'comision': float(comision),
                'bruto':    float(imp_bruto),
                'cuenta':   cuenta_actual,
            }
        wb.close()
    except Exception as e:
        print(f"  ⚠  No se pudo leer el archivo QR: {e}")
    return comisiones

def aplicar_comision_qr(ws, fila, comision, bruto, fmt_ref):
    c_f = ws.cell(row=fila, column=6)
    c_f.value = -comision
    copiar_formato(fmt_ref[6], c_f)
    c_h = ws.cell(row=fila, column=8)
    c_h.value = round(bruto, 2)
    copiar_formato(fmt_ref[8], c_h)


# ============================================================
#  MAIN
# ============================================================

def main():
    print("=" * 65)
    print("  ACTUALIZADOR DE CONSORCIOS  v4.0")
    print(f"  {datetime.now().strftime('%d/%m/%Y  %H:%M:%S')}")
    print("=" * 65)

    for ruta, desc in [(EXCEL_BANCO, "Banco"), (EXCEL_MAESTRO, "Maestro")]:
        if not Path(ruta).exists():
            print(f"\n❌ Archivo no encontrado ({desc}):\n   {ruta}")
            input("\nPresioná Enter para cerrar...")
            sys.exit(1)

    banco_path = EXCEL_BANCO
    if EXCEL_BANCO.lower().endswith('.xls'):
        print("\nConvirtiendo .xls → .xlsx ...")
        try:
            banco_path = convertir_xls(EXCEL_BANCO)
            print(f"  ✓ {Path(banco_path).name}")
        except (FileNotFoundError, RuntimeError) as e:
            print(f"\n❌ {e}")
            input("\nPresioná Enter para cerrar...")
            sys.exit(1)

    print("\nLeyendo extracto del banco...")
    movimientos, saldos_inicio, saldos_final = leer_banco(banco_path)
    print(f"  ✓ {len(movimientos)} movimientos  |  {len(saldos_inicio)} cuentas")

    comisiones_qr = {}
    if Path(EXCEL_QR).exists():
        print(f"\nLeyendo archivo QR ({Path(EXCEL_QR).name})...")
        comisiones_qr = leer_comisiones_qr(EXCEL_QR)
        print(f"  ✓ {len(comisiones_qr)} comisiones cargadas")
    else:
        print(f"\n  (Sin archivo QR — se omite comisión)")

    mp = Path(EXCEL_MAESTRO)
    backup = mp.with_name(f"BACKUP_{mp.stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}" + mp.suffix)
    shutil.copy2(EXCEL_MAESTRO, backup)
    print(f"\n  Backup: {backup.name}")

    print("\n── Verificación saldo al inicio ───────────────────────────")
    wb_data = load_workbook(EXCEL_MAESTRO, data_only=True)
    mapa    = construir_mapa(wb_data)
    for cuenta, si in sorted(saldos_inicio.items()):
        if cuenta in mapa:
            sm = obtener_ultimo_saldo(wb_data, mapa[cuenta])
            comparar_saldo(si, sm, mapa[cuenta], "inicio")
    wb_data.close()

    print("\n── Insertando movimientos ─────────────────────────────────")
    wb   = load_workbook(EXCEL_MAESTRO)
    mapa = construir_mapa(wb)

    resumen  = {}
    sin_hoja = set()
    qr_comis_aplicadas = 0

    movs_por_hoja = {}
    for mov in movimientos:
        cuenta = mov['cuenta']
        if cuenta not in mapa:
            sin_hoja.add(cuenta); continue
        movs_por_hoja.setdefault(mapa[cuenta], []).append(mov)

    for nombre_hoja, movs in movs_por_hoja.items():
        ws = wb[nombre_hoja]

        movs_nuevos = [m for m in movs
                       if not ya_existe(ws, m['fecha'], m['comprobante'], m['importe'])]
        duplicados  = len(movs) - len(movs_nuevos)

        cuenta_key = next(k for k, v in mapa.items() if v == nombre_hoja)
        resumen.setdefault(cuenta_key, [0, 0, 0])[1] += duplicados

        if not movs_nuevos:
            continue

        movs_nuevos.sort(key=lambda m: m['fecha'])

        fila_ref_fmt = encontrar_ultima_fila_datos(ws)
        fmt_ref      = obtener_fila_referencia(ws, fila_ref_fmt)
        fila_total   = encontrar_fila_total_acumulado(ws)

        if fila_total is not None:
            espacios = contar_espacios_disponibles(ws, fila_ref_fmt + 1, fila_total)
            n_nuevos = len(movs_nuevos)

            if n_nuevos <= len(espacios):
                filas_a_usar     = espacios[:n_nuevos]
                nueva_fila_total = fila_total
            else:
                n_insertar       = n_nuevos - len(espacios)
                ws.insert_rows(fila_total, amount=n_insertar)
                nueva_fila_total = fila_total + n_insertar
                filas_extra      = list(range(fila_total, fila_total + n_insertar))
                filas_a_usar     = espacios + filas_extra

            qr_count = 0
            qr_comis_nuevas = []
            for fila_dest, mov in zip(filas_a_usar, movs_nuevos):
                es_qr = escribir_movimiento(ws, fila_dest, mov, fmt_ref)
                if es_qr:
                    qr_count += 1
                    comp = mov['comprobante']
                    if comp in comisiones_qr:
                        datos = comisiones_qr[comp]
                        aplicar_comision_qr(ws, fila_dest, datos['comision'], datos['bruto'], fmt_ref)
                        qr_comis_aplicadas += 1
                        qr_comis_nuevas.append((fila_dest, comp, datos['comision'], datos['bruto']))
                prev = fila_dest - 1
                ws.cell(row=fila_dest, column=9).value  = f'=+I{prev}+E{fila_dest}'
                ws.cell(row=fila_dest, column=11).value = f'=+F{fila_dest}+K{prev}'
                ws.cell(row=fila_dest, column=12).value = f'=SUM(F{fila_dest}:H{fila_dest})-E{fila_dest}'

            totales = [i for i, row in enumerate(
                ws.iter_rows(min_col=4, max_col=4, values_only=True), 1)
                if row[0] and 'TOTAL ACUMULADO' in str(row[0])]
            primera_fila_mes = totales[-2] + 1 if len(totales) >= 2 else 6
            actualizar_total_acumulado(ws, nueva_fila_total, primera_fila_mes, nueva_fila_total - 1)

        else:
            qr_count = 0
            qr_comis_nuevas = []
            for mov in movs_nuevos:
                n = encontrar_ultima_fila_datos(ws) + 1
                fila_ref_fmt = n - 1
                fmt_ref      = obtener_fila_referencia(ws, fila_ref_fmt)
                es_qr = escribir_movimiento(ws, n, mov, fmt_ref)
                if es_qr:
                    qr_count += 1
                    comp = mov['comprobante']
                    if comp in comisiones_qr:
                        datos = comisiones_qr[comp]
                        aplicar_comision_qr(ws, n, datos['comision'], datos['bruto'], fmt_ref)
                        qr_comis_aplicadas += 1
                        qr_comis_nuevas.append((n, comp, datos['comision'], datos['bruto']))

        resumen[cuenta_key][0] += len(movs_nuevos)
        resumen[cuenta_key][2] += qr_count

        print(f"  {nombre_hoja:<22}  +{len(movs_nuevos)} nuevos  {duplicados} dupl"
              + (f"  {qr_count} QR 🟡" if qr_count else ""))
        for fila_qr, comp_qr, com_qr, bruto_qr in qr_comis_nuevas:
            print(f"    ↳ fila {fila_qr}  comp {comp_qr}  comisión -{com_qr:,.2f}  bruto {bruto_qr:,.2f}")

    if comisiones_qr:
        print("\n── Comisiones QR en filas existentes ──────────────────────")
        ya_existentes = 0
        for nombre_hoja in mapa.values():
            ws = wb[nombre_hoja]
            fila_ref_fmt = encontrar_ultima_fila_datos(ws)
            fmt_ref      = obtener_fila_referencia(ws, fila_ref_fmt)
            for i, row in enumerate(ws.iter_rows(max_col=12, values_only=True), 1):
                desc = row[3]
                comp = str(row[1] or '').strip()
                f_val = row[5]
                if (desc and 'CREDITO POR COBRO QR' in str(desc)
                        and comp in comisiones_qr
                        and (f_val is None or f_val == '' or f_val == 0)):
                    datos = comisiones_qr[comp]
                    aplicar_comision_qr(ws, i, datos['comision'], datos['bruto'], fmt_ref)
                    ya_existentes += 1
                    qr_comis_aplicadas += 1
                    print(f"  ✓ Comisión aplicada en {nombre_hoja}, fila {i}, comp {comp}")
        if ya_existentes == 0:
            print("  (No hay filas QR existentes pendientes de comisión)")

    wb.save(EXCEL_MAESTRO)
    print("\n  ✓ Guardado")

    print("\n── Verificación saldo final ────────────────────────────────")
    for cuenta, sf_banco in sorted(saldos_final.items()):
        if cuenta not in mapa: continue
        si    = saldos_inicio.get(cuenta, 0)
        sf_ok = round(si + sum(m['importe'] for m in movimientos if m['cuenta'] == cuenta), 2)
        comparar_saldo(sf_banco, sf_ok, mapa[cuenta], "final")

    print("\n" + "=" * 65)
    print("  RESUMEN FINAL")
    print("=" * 65)
    total_n = sum(v[0] for v in resumen.values())
    total_d = sum(v[1] for v in resumen.values())
    total_q = sum(v[2] for v in resumen.values())
    for cuenta, (n, d, q) in sorted(resumen.items()):
        hoja = mapa.get(cuenta, '?')
        partes = [f"+{n} nuevos"]
        if d: partes.append(f"{d} ya existían")
        if q: partes.append(f"{q} QR 🟡")
        print(f"  {hoja:<22}  {',  '.join(partes)}")
    if sin_hoja:
        print(f"\n  ⚠  Sin hoja en maestro: {', '.join(sorted(sin_hoja))}")
    print()
    print(f"  Movimientos nuevos      : {total_n}")
    print(f"  Duplicados omitidos     : {total_d}")
    print(f"  Filas amarillas (QR)    : {total_q}")
    print(f"  Comisiones QR aplicadas : {qr_comis_aplicadas}")
    print("=" * 65)
    print("  ¡Listo!")
    print()
    input("Presioná Enter para cerrar...")


if __name__ == "__main__":
    main()
