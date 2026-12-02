"""
Lee los reportes de SISCOM (Excel) de la carpeta del mes y devuelve los números que van a las tablas.
Cada lector busca las filas por su TEXTO (no por posición), así no se daña si SISCOM agrega filas.
"""
import bz2
import re
import unicodedata
from pathlib import Path

import openpyxl
import pandas as pd


class FaltaReporte(Exception):
    pass


def _norm(t):
    t = unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode().upper()
    return re.sub(r"\s+", " ", t).strip()


def _num(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace("$", "").replace(" ", "")
        if re.fullmatch(r"-?[\d.,]+", s or "x"):
            if "," in s and "." in s:
                s = s.replace(".", "").replace(",", ".")
            elif "," in s:
                s = s.replace(",", ".")
            try:
                return float(s)
            except ValueError:
                return None
    return None


def _filas(ruta):
    """[(etiqueta, [números en orden], {columna: valor})] de la primera hoja."""
    ws = openpyxl.load_workbook(ruta, data_only=True).active
    out = []
    for row in ws.iter_rows():
        textos = [c.value for c in row if isinstance(c.value, str) and _num(c.value) is None and c.value.strip()]
        nums = [_num(c.value) for c in row if _num(c.value) is not None]
        celdas = {c.column_letter: c.value for c in row if c.value not in (None, "")}
        out.append((" | ".join(str(t).strip() for t in textos), nums, celdas))
    return out


def buscar(carpeta_mes: Path, sub: str, patron: str):
    archivos = sorted((carpeta_mes / sub).glob(patron), key=lambda p: p.stat().st_mtime, reverse=True)
    archivos = [a for a in archivos if not a.name.startswith("~$")]
    if not archivos:
        raise FaltaReporte(f"Falta {patron} en {sub}")
    return archivos[0]


def _entero(x):
    return int(round(x)) if x is not None else None


# ---------------------------------------------------------------- catastro
def r1_catastro(ruta):
    """Catastroxlocalidad: bloques 1 (activos con cobro) y 2 (activos no cobro).
    Devuelve totales y urbano/rural por bloque: (suscriptores, UR, UNR)."""
    filas = _filas(ruta)
    urb, rur, tot_bloques, total = [], [], [], None
    for et, nums, _ in filas:
        e = _norm(et)
        if len(nums) < 3:
            continue
        trio = tuple(_entero(x) for x in nums[:3])
        if e.startswith("TOTAL URBANO"):
            urb.append(trio)
        elif e.startswith("TOTAL RURAL"):
            rur.append(trio)
        elif e.startswith("TOTAL 1-") or e.startswith("TOTAL 2-"):
            tot_bloques.append(trio)
        elif e.startswith("TOTAL COBROS BASICOS Y NO"):
            total = trio
    if total is None or not urb:
        raise FaltaReporte(f"No reconozco el R1 de catastro: {ruta.name}")
    return {"total": total, "urbano": urb, "rural": rur, "bloques": tot_bloques}


def r2_nuevos(ruta):
    for et, nums, _ in _filas(ruta):
        if _norm(et).startswith("TOTAL GENERAL") and len(nums) >= 3:
            return tuple(_entero(x) for x in nums[:3])          # suscriptores, UR, UNR
    raise FaltaReporte(f"No encuentro 'Total General' en {ruta.name}")


def r2_nuevos_por_poblacion(ruta):
    """Total por tipo de población si el reporte lo trae (urbano / rural)."""
    res, actual = {}, None
    for et, nums, _ in _filas(ruta):
        e = _norm(et)
        if "TIPO POBLACION" in e and "TOTAL" not in e:
            actual = "rural" if "RURAL" in e else "urbano"
        elif e.startswith("TOTAL TIPO POBLACION") and len(nums) >= 3 and actual:
            res[actual] = tuple(_entero(x) for x in nums[:3])
    return res


def r4_desocupados(ruta):
    """CatastroDesocupados (R4 de CATASTRO), bloques '1- Activos con Cobro' Y '2- Activos No Cobro' sumados:
    {tipo productor: (susc, UR, UNR)} + clave especial '__TOTAL__' = fila 'TOTAL COBROS BÁSICOS Y NO COBROS'."""
    res, dentro, total = {}, False, None
    for et, nums, _ in _filas(ruta):
        e = _norm(et)
        if e.startswith("1- ACTIVOS") or e.startswith("2- ACTIVOS"):
            dentro = True
            continue
        if e.startswith("TOTAL COBROS BASICOS Y NO") and len(nums) >= 3:
            total = tuple(_entero(n) for n in nums[:3])
            continue
        if e.startswith("TOTAL") or e.startswith("REPORTE"):
            continue
        if dentro and len(nums) >= 3 and et:
            nombre = et.split(" | ")[-1].strip()
            prev = res.get(nombre, (0, 0, 0))
            res[nombre] = tuple(p + _entero(n) for p, n in zip(prev, nums[:3]))
    if not res:
        raise FaltaReporte(f"No reconozco el R4 de desocupados: {ruta.name}")
    res["__TOTAL__"] = total
    return res


# Regla 6.1.5 verificada con jul-26 y ago-26 (16 de 16 celdas exactas) y con ResumenCatastro sección 2:
#   estrato N = Residencial Estrato N + Multiusuario Residencial Estrato N
#   pequeño productor = Pequ. Prod. (Comercial, Industrial, Oficial) + Multiusuario No Residencial (todos)
#   gran productor = Gran Prod. (Comercial, Industrial, Oficial)
#   suscriptores = columna Suscriptores; usuarios = Usuarios Residenciales + Usuarios No Residenciales
def desocupados_tabla(r4):
    """{'Residencial Estrato 1'...'Gran productor': (suscriptores, usuarios)} + control contra el total."""
    def grupo(nombre):
        n = _norm(nombre)
        m = re.search(r"RESIDENCIAL ESTRATO (\d)", n)
        if m and "NO RESIDENCIAL" not in n:
            return f"Residencial Estrato {m.group(1)}"
        if n.startswith("PEQU") or n.startswith("MULTIUSUARIO NO RESIDENCIAL"):
            return "Pequeño productor"
        if n.startswith("GRAN PROD"):
            return "Gran productor"
        return "Otros"
    out = {f"Residencial Estrato {i}": [0, 0] for i in range(1, 7)}
    out.update({"Pequeño productor": [0, 0], "Gran productor": [0, 0], "Otros": [0, 0]})
    for k, (s, ur, unr) in r4.items():
        if k == "__TOTAL__":
            continue
        g = out[grupo(k)]
        g[0] += s
        g[1] += ur + unr
    tot = r4.get("__TOTAL__")
    suma_s = sum(v[0] for v in out.values())
    suma_u = sum(v[1] for v in out.values())
    control = None if tot is None else (suma_s == tot[0] and suma_u == tot[1] + tot[2], suma_s, suma_u, tot)
    return {k: tuple(v) for k, v in out.items()}, control


def nuevos_sin_datos_plano(ruta, anio, mes):
    """Plano de catastro (cuentas ACTIVAS, ESTADO = S). Por cada dato (coordenadas, CHIP, barrio, manzana, lote,
    parámetros operativos) cuenta las cuentas que NO lo tienen:
      - 'vig_<dato>'  = las ingresadas en el mes (FECHA_INGRESO en el mes),
      - 'ant_<dato>'  = las ingresadas ANTES del mes (periodos anteriores).
    Regla 30-11-2026 (observación 13 de Auditoría externa, octubre): la Auditoría externa cuenta así, con el plano de
    catastro del cierre del mes. Octubre: CHIP 1.095 vigencia + 16.798 anteriores (el informe traía 1.096 y 1.294).
    Regla 02-12-2026: aplica igual a 6.1.10 (coordenadas), 6.1.11 (parámetros), 6.1.13 (CHIP) y 6.1.14 (barrio,
    manzana, lote); ya no es "por analogía".
    'posteriores' = cuentas activas ingresadas DESPUÉS del mes: si es > 0 el plano no es el del cierre (es uno del
    día) y los números no sirven para el informe.
    Se mantiene 'nuevos' y '<dato>' (nuevos sin el dato) por compatibilidad con el control anterior."""
    abrir = bz2.open if _es_bz2(ruta) else open
    sufijo = f"/{mes:02d}/{anio}"
    vacios = ("", "0", ".0")
    campos = {"coordenadas": ("COORDENADA_X", "COORDENADA_Y"), "chip": ("CHIP",), "barrio": ("CODIGO_BARRIO",),
              "manzana": ("MANZANA",), "lote": ("LOTE",), "parametros": ("MICRORECOLECCION",)}
    cuenta = {k: 0 for k in campos}
    for k in campos:
        cuenta["vig_" + k] = 0
        cuenta["ant_" + k] = 0
    nuevos = 0
    posteriores = 0
    with abrir(ruta, "rt", encoding="latin-1") as fh:
        cab = fh.readline().rstrip("\n").split("|")
        ix = {c.strip(): i for i, c in enumerate(cab)}
        if "FECHA_INGRESO" not in ix:
            raise FaltaReporte(f"{ruta.name} no parece el plano de catastro")
        # El "Plano estructura catastro al día" llama COORDENADAX/COORDENADAY y no trae FECHA_CORTE: se lee igual,
        # pero NO sirve para el informe (no es el cierre del mes).
        for viejo, nuevo in (("COORDENADAX", "COORDENADA_X"), ("COORDENADAY", "COORDENADA_Y")):
            if nuevo not in ix and viejo in ix:
                ix[nuevo] = ix[viejo]
        fecha_corte = None
        for linea in fh:
            r = linea.rstrip("\n").split("|")
            if len(r) < len(cab):
                continue
            if fecha_corte is None and "FECHA_CORTE" in ix:
                fecha_corte = r[ix["FECHA_CORTE"]].strip()
            if r[ix["ESTADO"]].strip() != "S":           # solo cuentas activas
                continue
            f = r[ix["FECHA_INGRESO"]].strip()
            es_mes = f.endswith(sufijo)
            if es_mes:
                nuevos += 1
            else:
                try:
                    d, m, a = f.split("/")
                    if (int(a), int(m)) > (anio, mes):    # ingresadas después del mes: no cuentan en este informe
                        posteriores += 1                  # si hay, el plano NO es el del cierre del mes
                        continue
                except ValueError:
                    pass
            for k, cols in campos.items():
                # CHIP: solo vacío cuenta como "sin CHIP" (así lo cuenta la Auditoría externa: 1.095 + 16.798 en octubre;
                # contando también "0" daba 1.096 + 16.999).
                vac = ("",) if k == "chip" else vacios
                if any(r[ix[c]].strip() in vac for c in cols):
                    cuenta[("vig_" if es_mes else "ant_") + k] += 1
                    if es_mes:
                        cuenta[k] += 1
    cuenta["nuevos"] = nuevos
    cuenta["posteriores"] = posteriores
    cuenta["fecha_corte"] = fecha_corte
    import calendar
    ultimo = f"{calendar.monthrange(anio, mes)[1]:02d}/{mes:02d}/{anio}"
    if fecha_corte is None:
        cuenta["problema"] = (f"{ruta.name} no trae FECHA_CORTE: es el 'plano estructura catastro al día', no el "
                              f"PlanoCatastro del cierre")
    elif fecha_corte != ultimo:
        cuenta["problema"] = f"el plano tiene FECHA_CORTE {fecha_corte} y el cierre del mes es {ultimo}"
    elif posteriores:
        cuenta["problema"] = f"el plano trae {posteriores} cuentas activas ingresadas después del mes"
    else:
        cuenta["problema"] = None
    return cuenta


def resumen_catastro_seccion2(ruta):
    """ResumenCatastro, sección 2 (desocupados), fila 'TOTAL COBROS BÁSICOS Y NO COBROS': (suscriptores, usuarios).
    Sirve de CONTROL de la 6.1.5 (debe dar igual que la suma de la columna)."""
    dentro = False
    for et, nums, _ in _filas(ruta):
        e = _norm(et)
        if re.match(r"^2 TOTAL DE SUSCRIPTORES", e):
            dentro = True
        elif re.match(r"^\d(\.\d)? TOTAL DE ", e) and dentro:
            break
        if dentro and e.startswith("TOTAL COBROS BASICOS Y NO") and len(nums) >= 4:
            return _entero(nums[2]), _entero(nums[3])
    return None


def resumen_catastro_seccion3(ruta):
    """ResumenCatastro, sección 3 (sin recolección puerta a puerta = cuentas con descuento):
    fila 'Total 1- Activos con Cobro' → columnas UR, UNR, SUSCRIPTORES, USUARIOS. Devuelve SUSCRIPTORES."""
    dentro = False
    for et, nums, _ in _filas(ruta):
        e = _norm(et)
        if re.match(r"^3 TOTAL DE SUSCRIPTORES", e):
            dentro = True
        elif re.match(r"^\d(\.\d)? TOTAL DE ", e) and dentro:
            break
        if dentro and e.startswith("TOTAL 1-") and len(nums) >= 3:
            return _entero(nums[2])
    raise FaltaReporte(f"No encuentro la sección 3 en {ruta.name}")


# ---------------------------------------------------------------- facturación
def r1_facturacion(ruta):
    ws = openpyxl.load_workbook(ruta, data_only=True).active
    col = {}
    for c in ws[1]:
        n = _norm(c.value)
        if n.startswith("SUSCRIPTORES"):
            col["susc"] = c.column
        elif n == "VIGENCIA":
            col["vig"] = c.column
        elif n == "TOTAL":
            col["total"] = c.column
    if len(col) < 3:
        raise FaltaReporte(f"No reconozco los títulos del R1 de facturación: {ruta.name}")
    urb, rur, general = [], [], None
    for row in ws.iter_rows(min_row=2):
        e = _norm(row[0].value)
        if not e.startswith("TOTAL"):
            continue
        vals = (_entero(_num(ws.cell(row[0].row, col["susc"]).value)),
                _num(ws.cell(row[0].row, col["vig"]).value), _num(ws.cell(row[0].row, col["total"]).value))
        if e.startswith("TOTAL POBLACION: URBAN"):
            urb.append(vals)
        elif e.startswith("TOTAL POBLACION: RURAL"):
            rur.append(vals)
        elif e.startswith("TOTAL GENERAL"):
            general = vals
    if general is None:
        raise FaltaReporte(f"No encuentro 'TOTAL GENERAL' en {ruta.name}")
    return {"general": general, "urbano": urb, "rural": rur}


def r2_descuentos(ruta):
    """Fila 'Total' (la última): pares SUSCRIPTORES/VALOR. Devuelve dict por tipo de descuento."""
    ws = openpyxl.load_workbook(ruta, data_only=True).active
    titulos = {}
    for row in ws.iter_rows(max_row=10):
        for c in row:
            if isinstance(c.value, str) and _norm(c.value).startswith(("DESCUENTO", "TOTAL")):
                titulos[_norm(c.value)] = c.column
    fila_total = None
    for row in ws.iter_rows():
        if _norm(row[0].value) == "TOTAL":
            fila_total = row[0].row
    if fila_total is None or not titulos:
        raise FaltaReporte(f"No reconozco el R2 de descuentos: {ruta.name}")
    out = {}
    for t, c in titulos.items():
        out[t] = (_num(ws.cell(fila_total, c).value) or 0, _num(ws.cell(fila_total, c + 1).value) or 0)
    return out


# ---------------------------------------------------------------- plano de facturación
COLS_PLANO = ["TIPO_FACTURACION", "FACG_PERIODO", "SRVS_SUSCRIPCION", "SUBS_ESTADO", "SUBS_BASICOS",
              "CLASE_FACTURACION", "CICL_NOMBRE", "CLAU_CLASEUSO", "PARM_ESTRATO", "FACG_VALRTOTAL",
              "TIPO_POBLACION"]


def plano_facturacion(ruta):
    abrir = bz2.open if _es_bz2(ruta) else open
    with abrir(ruta, "rt", encoding="latin-1") as fh:
        cab = fh.readline()
    if "TIPO_FACTURACION" not in cab:
        raise FaltaReporte(f"{ruta.name} no es el plano de facturación (no trae columnas; ¿es la tabla del 1 %?)")
    with abrir(ruta, "rt", encoding="latin-1") as fh:
        df = pd.read_csv(fh, sep="|", dtype=str, keep_default_na=False, usecols=lambda c: c in COLS_PLANO)
    return df.apply(lambda s: s.str.strip())


def _es_bz2(ruta):
    with open(ruta, "rb") as f:
        return f.read(3) == b"BZh"


def periodo_principal(ruta):
    """El periodo (AAMM) que más se repite en las primeras 20.000 filas del plano."""
    abrir = bz2.open if _es_bz2(ruta) else open
    with abrir(ruta, "rt", encoding="latin-1") as fh:
        df = pd.read_csv(fh, sep="|", dtype=str, keep_default_na=False, usecols=["FACG_PERIODO"], nrows=20000)
    s = df.FACG_PERIODO.str.strip()
    s = s[s.str.fullmatch(r"\d{4}")]
    return s.mode()[0] if len(s) else ""
