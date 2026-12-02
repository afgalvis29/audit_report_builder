"""
Llena la fila del mes en COPIAS de Catastro.xlsx y Facturación.xlsx (nunca toca el original).
Regla del empalme: no se borra el mes anterior; se agrega la fila del mes debajo y se arrastran las fórmulas.
Lo que está en duda se llena igual que en septiembre 2026 y se pinta de AMARILLO con una nota.
"""
import copy
import datetime as dt
import re

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formula.translate import Translator
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

AMARILLO = PatternFill("solid", fgColor="FFFF00")
VERDE = PatternFill("solid", fgColor="C6EFCE")


def _marcar(celda, nota, color=AMARILLO):
    celda.fill = color
    celda.comment = Comment(nota, "herramienta auditoría externa")


def _ultima_fila_fecha(ws, col):
    ult = None
    for r in range(1, ws.max_row + 1):
        if isinstance(ws.cell(r, col).value, (dt.datetime, dt.date)):
            ult = r
    return ult


def _copiar_fila(ws, origen, destino, max_col):
    """Copia formato y traslada fórmulas de la fila origen a la fila destino (como 'arrastrar')."""
    for c in range(1, max_col + 1):
        o, d = ws.cell(origen, c), ws.cell(destino, c)
        if o.has_style:
            d._style = copy.copy(o._style)
        if isinstance(o.value, str) and o.value.startswith("="):
            d.value = Translator(o.value, origin=o.coordinate).translate_formula(d.coordinate)


def _insertar_fila(ws, fila):
    """insert_rows de openpyxl no mueve las celdas combinadas ni las alturas: se hace a mano."""
    debajo = [rg for rg in list(ws.merged_cells.ranges) if rg.min_row >= fila]
    for rg in debajo:
        ws.unmerge_cells(str(rg))
    alturas = {r: ws.row_dimensions[r].height for r in range(fila, ws.max_row + 1)}
    ws.insert_rows(fila)
    for r, h in alturas.items():
        ws.row_dimensions[r + 1].height = h
    ws.row_dimensions[fila].height = None
    for rg in debajo:
        rg.shift(0, 1)
        ws.merge_cells(str(rg))


def _preparar_fila(ws, col_fecha, fecha, max_col, avisos, hoja):
    """Devuelve la fila donde va el mes. Si el mes ya existe, la reutiliza (no duplica)."""
    ult = _ultima_fila_fecha(ws, col_fecha)
    if ult is None:
        raise ValueError(f"Hoja {hoja}: no encuentro filas con fecha en la columna {get_column_letter(col_fecha)}")
    v = ws.cell(ult, col_fecha).value
    if (v.year, v.month) == (fecha.year, fecha.month):
        avisos.append(f"{hoja}: el mes ya estaba (fila {ult}); se reescribe.")
        return ult
    if (v.year, v.month) > (fecha.year, fecha.month):
        raise ValueError(f"Hoja {hoja}: la última fila ({v:%m/%Y}) es posterior al mes pedido")
    nueva = ult + 1
    if any(ws.cell(nueva, c).value not in (None, "") for c in range(1, max_col + 1)) or \
            any(rg.min_row <= nueva <= rg.max_row for rg in ws.merged_cells.ranges):
        _insertar_fila(ws, nueva)   # hay texto debajo: se abre espacio (moviendo también las celdas combinadas)
        avisos.append(f"{hoja}: había texto debajo de la última fila; se bajó una fila.")
    _copiar_fila(ws, ult, nueva, max_col)
    c = ws.cell(nueva, col_fecha)
    c.value = dt.datetime(fecha.year, fecha.month, 1)
    c.number_format = ws.cell(ult, col_fecha).number_format
    return nueva


def _suma(*valores):
    """'=a+b' si hay más de un valor (para que se vea de dónde sale, como lo hacía Facturación)."""
    vals = [int(v) for v in valores if v is not None]
    return vals[0] if len(vals) == 1 else "=" + "+".join(str(v) for v in vals)


# ---------------------------------------------------------------- CATASTRO
def llenar_catastro(ruta_tabla, ruta_salida, fecha, d, avisos):
    wb = openpyxl.load_workbook(ruta_tabla)
    hechas = []

    # 6.1.1 — fechas en la columna B
    ws = wb["6.1.1"]
    f = _preparar_fila(ws, 2, fecha, 10, avisos, "6.1.1")
    tot = d["r1c"]["total"]
    bloques = d["r1c"]["bloques"]
    ws.cell(f, 3).value = tot[0]                                   # C cuentas activas
    ws.cell(f, 5).value = tot[1]                                   # E usuarios residenciales
    ws.cell(f, 6).value = _suma(*[b[2] for b in bloques]) if bloques else tot[2]   # F no residenciales
    hechas.append(f"6.1.1 fila {f}")

    # 6.1.2 — urbano / rural (bloque 1 + bloque 2)
    ws = wb["6.1.2"]
    f = _preparar_fila(ws, 1, fecha, 6, avisos, "6.1.2")
    u, r = d["r1c"]["urbano"], d["r1c"]["rural"]
    ws.cell(f, 2).value = ws.cell(f - 1, 2).value
    ws.cell(f, 3).value = _suma(*[x[0] for x in u])
    ws.cell(f, 4).value = sum(x[1] + x[2] for x in u)
    ws.cell(f, 5).value = _suma(*[x[0] for x in r]) if r else 0
    ws.cell(f, 6).value = sum(x[1] + x[2] for x in r) if r else 0
    hechas.append(f"6.1.2 fila {f}")

    # 6.1.3 — nuevos
    ws = wb["6.1.3"]
    f = _preparar_fila(ws, 1, fecha, 6, avisos, "6.1.3")
    s, ur, unr = d["r2c"]
    ws.cell(f, 2).value = ws.cell(f - 1, 2).value
    pob = d.get("r2c_pob", {})
    if pob.get("rural"):
        uu, rr = pob.get("urbano", (0, 0, 0)), pob["rural"]
        ws.cell(f, 3).value, ws.cell(f, 4).value = uu[0], _suma(uu[1], uu[2])
        ws.cell(f, 5).value, ws.cell(f, 6).value = rr[0], _suma(rr[1], rr[2])
    else:
        ws.cell(f, 3).value, ws.cell(f, 4).value = s, _suma(ur, unr)
    hechas.append(f"6.1.3 fila {f}")

    # 6.1.5 — desocupados: columna nueva (meses en la fila 4)
    hechas.append(_desocupados(wb["6.1.5"], fecha, d["r4c"], avisos))

    # 6.1.12 — cuentas con descuento (tabla de un solo mes: B = mes, C = mes anterior)
    ws = wb["6.1.12"]
    ws["C3"].value = ws["B3"].value
    ws["B3"].value = d["descuento"]
    hechas.append("6.1.12 B3/C3")

    # 6.1.10, 6.1.11 y 6.1.14 — sin coordenadas / sin parámetros / sin barrio-manzana-lote: REGLA DE SIEMPRE
    # (jul, ago, sep y oct sin reclamo de la Auditoría externa): B = cuentas nuevas del mes (R2 "Total General"), C = 0.
    # NO se tocan: lo que la Auditoría externa no reclamó se deja igual (decisión de Analista 02-12-2026).
    nuevos = d["r2c"][0]
    for hoja, filas in [("6.1.10", ["4"]), ("6.1.11", ["3"]), ("6.1.14", ["3", "4", "5"])]:
        if hoja not in wb.sheetnames:
            avisos.append(f"{hoja}: no existe la hoja en Catastro.xlsx.")
            continue
        for f in filas:
            wb[hoja]["B" + f].value = nuevos
            wb[hoja]["C" + f].value = 0
        hechas.append(f"{hoja} = {nuevos} nuevos del mes (R2), periodos anteriores 0")

    # 6.1.13 — CHIP: ÚNICA hoja que cambió, por el requerimiento de la Auditoría externa (observación 13, octubre 2026).
    # Se cuenta con el PLANO DE CATASTRO DEL CIERRE DEL MES, cuentas activas (ESTADO = S), CHIP vacío:
    #   B = ingresadas en el mes (vigencia) · C = ingresadas en periodos anteriores.
    # Octubre: Auditoría externa 1.095 + 16.798 (el informe traía 1.096 y 1.294). Sin plano del cierre → en blanco y amarillo.
    ctrl = d.get("plano_nuevos")
    ws = wb["6.1.13"] if "6.1.13" in wb.sheetnames else None
    if ws is None:
        avisos.append("6.1.13: no existe la hoja en Catastro.xlsx.")
    elif ctrl and not ctrl.get("problema"):
        ws["B4"].value, ws["C4"].value = ctrl["vig_chip"], ctrl["ant_chip"]
        hechas.append(f"6.1.13 CHIP: vigencia {ctrl['vig_chip']} + anteriores {ctrl['ant_chip']} (plano del cierre)")
        if ctrl["vig_chip"] != nuevos:
            avisos.append(f"6.1.13: el R2 dice {nuevos} nuevos y el plano {ctrl['vig_chip']} nuevos sin CHIP "
                          f"(normal si alguna nueva ya trae CHIP; manda el plano).")
    else:
        motivo = ctrl["problema"] if ctrl else "falta el PlanoCatastro*.bz2 en 01. Catastro/07. Planos"
        ws["B4"].value, ws["C4"].value = None, None
        for c in ("B4", "C4"):
            _marcar(ws[c], f"SIN LLENAR: {motivo}. Regla: plano del cierre, activas, CHIP vacío; B = ingresadas en el "
                           f"mes, C = ingresadas antes.")
        avisos.append(f"❌ 6.1.13 SIN LLENAR: {motivo}. Baja el PlanoCatastro del cierre del mes (GES Archivos → "
                      f"Consulta planos → Plano de catastro), ponlo en 01. Catastro/07. Planos y corre otra vez la opción 5.")
        hechas.append(f"6.1.13 CHIP: SIN LLENAR ({motivo})")

    # Textos: se escriben a mano cada mes
    for hoja, celdas, nota in [
        ("6.1.4", ["B5"], "TEXTO: actualizar el mes (¿hubo cambios de ciclo masivos?)."),
        ("6.1.6", ["A3"], "TEXTO: ¿hubo censos u otras actividades masivas en el mes?"),
        ("6.1.1", ["B82"], "TEXTO: actualizar la variación de los últimos 6 meses."),
        ("6.1.5", ["A32"], "TEXTO: actualizar el % de aumento/disminución con la columna nueva."),
    ]:
        if hoja in wb.sheetnames:
            for c in celdas:
                _marcar(wb[hoja][c], nota)
    wb.save(ruta_salida)
    return hechas


def _desocupados(ws, fecha, r4, avisos):
    # columna del último mes = última con fecha en la fila 4 (o fórmula EOMONTH)
    ult = None
    for c in range(2, ws.max_column + 1):
        v = ws.cell(4, c).value
        if isinstance(v, (dt.datetime, dt.date)) or (isinstance(v, str) and "EOMONTH" in v.upper()):
            ult = c
    v = ws.cell(4, ult).value
    if isinstance(v, (dt.datetime, dt.date)) and (v.year, v.month) == (fecha.year, fecha.month):
        nueva = ult
        avisos.append("6.1.5: el mes ya estaba; se reescribe la columna.")
    else:
        nueva = ult + 1
        part = nueva            # la columna de participación (%) estaba aquí → se corre una a la derecha
        L_old, L_new = get_column_letter(ult), get_column_letter(nueva)
        for r in range(1, ws.max_row + 1):
            o = ws.cell(r, part)
            dest = ws.cell(r, part + 1)
            if o.has_style:
                dest._style = copy.copy(o._style)
            if isinstance(o.value, str) and o.value.startswith("="):
                f = Translator(o.value, origin=o.coordinate).translate_formula(dest.coordinate)
                dest.value = f.replace(f"${L_old}$", f"${L_new}$")
            else:
                dest.value = o.value
            # la columna nueva toma formato y fórmulas del último mes
            src = ws.cell(r, ult)
            if src.has_style:
                o._style = copy.copy(src._style)
            o.value = (Translator(src.value, origin=src.coordinate).translate_formula(o.coordinate)
                       if isinstance(src.value, str) and src.value.startswith("=") else None)
        ws.column_dimensions[get_column_letter(part + 1)].width = ws.column_dimensions[L_new].width
    col = nueva
    ws.cell(4, col).value = dt.datetime(fecha.year, fecha.month, 1)
    ws.cell(4, col).number_format = ws.cell(4, ult if ult != col else col).number_format
    ws.cell(18, col).value = dt.datetime(fecha.year, fecha.month, 1)
    ws.cell(18, col).number_format = ws.cell(4, col).number_format

    # Regla verificada con jul-26 y ago-26 (ver lectores.desocupados_tabla): bloques 1+2, multiusuario incluido,
    # usuarios = UR + UNR. Las filas de la tabla se buscan por su nombre en la columna A.
    from modulos.lectores import desocupados_tabla
    vals, control = desocupados_tabla(r4)
    filas_nombre = {}
    for r in range(1, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if isinstance(a, str):
            filas_nombre.setdefault(a.strip().upper(), []).append(r)
    for nombre, (s, u) in vals.items():
        filas = filas_nombre.get(nombre.upper(), [])
        if nombre == "Otros" and s == 0 and u == 0:
            continue
        if len(filas) < 2:
            avisos.append(f"6.1.5: no encontré la fila '{nombre}' (suscriptores y usuarios).")
            continue
        ws.cell(filas[0], col).value = s       # bloque de arriba: suscriptores
        ws.cell(filas[1], col).value = u       # bloque de abajo: usuarios
    if control is None:
        avisos.append("6.1.5: el R4 no trae la fila 'TOTAL COBROS BÁSICOS Y NO COBROS'; no pude hacer el control.")
    elif control[0]:
        avisos.append(f"6.1.5 ✓ control: la columna suma {control[1]} suscriptores y {control[2]} usuarios = total del R4.")
    else:
        avisos.append(f"6.1.5 ❌ la columna suma {control[1]} / {control[2]} pero el R4 dice {control[3]}: REVISAR.")
        _marcar(ws.cell(4, col), "La suma de la columna no cuadra con el total del R4.")
    return f"6.1.5 columna {get_column_letter(col)}"


# ---------------------------------------------------------------- FACTURACIÓN
def llenar_facturacion(ruta_tabla, ruta_salida, fecha, d, avisos):
    wb = openpyxl.load_workbook(ruta_tabla)
    hechas = []
    r1 = d["r1f"]

    ws = wb["6.2"]
    f = _preparar_fila(ws, 1, fecha, 5, avisos, "6.2")
    ws.cell(f, 2).value = r1["general"][1]       # vigencia
    ws.cell(f, 4).value = r1["general"][2]       # total
    hechas.append(f"6.2 fila {f}")
    hechas.append(_dias_facturados(ws, fecha, avisos))
    for c in ("A82",):
        if ws[c].value:
            _marcar(ws[c], "TEXTO: actualizar los meses de la comparación (en sept decía jun→jul).")

    ws = wb["6.2.1"]
    f = _preparar_fila(ws, 1, fecha, 8, avisos, "6.2.1")
    ws.cell(f, 2).value = ws.cell(f - 1, 2).value
    ws.cell(f, 3).value = _suma(*[x[0] for x in r1["urbano"]])
    ws.cell(f, 4).value = round(sum(x[1] for x in r1["urbano"]), 2)
    ws.cell(f, 5).value = _suma(*[x[0] for x in r1["rural"]])
    ws.cell(f, 6).value = round(sum(x[1] for x in r1["rural"]), 2)
    hechas.append(f"6.2.1 fila {f}")
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 2).value
        if isinstance(v, str) and v.upper().startswith("EN CUANTO AL CRONOGRAMA"):
            _marcar(ws.cell(r, 2), "Actualizar los ciclos facturados del mes (ver 'ciclos_facturados' en "
                                   "_herramienta\\validacion).")

    ws = wb["6.2.3"]
    r2 = d["r2f"]
    if all(v == (0, 0) for v in r2.values()):
        _marcar(ws["A6"], "R2 del mes en cero: sin descuentos de calidad (igual que sept).", VERDE)
    else:
        mapa = [("DESCUENTO IC_CRS", 2), ("DESCUENTO IC_IRCF", 4), ("DESCUENTO ICTR_NA", 6), ("TOTAL", 8)]
        ws["A5"].value = "Localidad"
        for k, c in mapa:
            s, v = r2.get(k, (0, 0))
            ws.cell(5, c).value, ws.cell(5, c + 1).value = s, v
            ws.cell(6, c).value, ws.cell(6, c + 1).value = s, v
        _marcar(ws["A5"], "Llenado desde el R2 (primer mes con descuentos: revisar formato).")
    hechas.append("6.2.3")
    wb.save(ruta_salida)
    return hechas


MESES_MAY = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE",
             "NOVIEMBRE", "DICIEMBRE"]


def _dias_facturados(ws, fecha, avisos):
    """6.2, cuadro 'MES | DIAS FACTURADOS': se agrega el mes en ejecución con los días calendario del mes
    (ene-sep 2026 = días calendario exactos; jul-26 dice 31 aunque el plano traiga 30)."""
    import calendar
    cab = None
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.strip().upper() == "DIAS FACTURADOS":
                cab = c
    if cab is None:
        avisos.append("6.2: no encontré el cuadro 'DIAS FACTURADOS'.")
        return "6.2 días facturados: no encontrado"
    col_mes, col_dias = cab.column - 1, cab.column
    ult = cab.row
    while ws.cell(ult + 1, col_mes).value not in (None, ""):
        ult += 1
    nombre = MESES_MAY[fecha.month - 1]
    dias = calendar.monthrange(fecha.year, fecha.month)[1]
    if str(ws.cell(ult, col_mes).value).strip().upper() == nombre:
        ws.cell(ult, col_dias).value = dias
        return f"6.2 días facturados: {nombre} ya estaba (fila {ult}) = {dias}"
    n = ult + 1
    for col in (col_mes, col_dias):
        o, d = ws.cell(ult, col), ws.cell(n, col)
        if o.has_style:
            d._style = copy.copy(o._style)
    ws.cell(n, col_mes).value = nombre
    ws.cell(n, col_dias).value = dias
    return f"6.2 días facturados: + {nombre} = {dias} (fila {n})"
