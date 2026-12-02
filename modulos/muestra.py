"""
Muestra aleatoria de cuentas para pedir copias de factura a Comercializadora y Comercializadora 2 + texto de los dos correos.

Patrón (comprobado con el plano de septiembre 2026: las 8 cuentas de Comercializadora y las 7 de Comercializadora 2 cumplían esto):
  - Del plano de facturación del mes: TIPO_FACTURACION = 1 (factura), CLASE_FACTURACION = 3 (conjunta),
    SUBS_ESTADO = S y SUBS_BASICOS = S (activa con cobro).
  - Comercializadora: ciclos distintos de E-90, UNA cuenta por clase de uso y cada una en un CICLO DISTINTO.
  - Comercializadora 2: ciclo E-90, una cuenta por clase de uso.
  - La cuenta Comercializadora / EFC no está en el plano: se busca en el catastro (CUENTA_FAC_CONJUNTA).
La semilla del sorteo queda guardada para poder repetir exactamente la misma muestra.
"""
import bz2
import random

import pandas as pd


def filtrar(df):
    return df[(df.TIPO_FACTURACION == "1") & (df.CLASE_FACTURACION == "3") &
              (df.SUBS_ESTADO == "S") & (df.SUBS_BASICOS == "S")]


def sortear_comercializadora(df, clases, semilla):
    rnd = random.Random(semilla)
    base = filtrar(df)
    base = base[base.CICL_NOMBRE != "E-90"]
    usados, filas, faltan = set(), [], []
    for etiqueta, clase in clases:
        cand = base[(base.CLAU_CLASEUSO == clase) & (~base.CICL_NOMBRE.isin(usados))]
        if cand.empty:
            faltan.append(f"Comercializadora: no hay cuenta {etiqueta} ({clase}) en un ciclo libre")
            continue
        fila = cand.iloc[rnd.randrange(len(cand))]
        usados.add(fila.CICL_NOMBRE)
        filas.append({"Empresa": "Comercializadora", "Clase uso": etiqueta, "Código clase": clase,
                      "Cuenta servicio": fila.SRVS_SUSCRIPCION, "Ciclo": fila.CICL_NOMBRE,
                      "Valor factura": fila.FACG_VALRTOTAL})
    return filas, faltan


def sortear_comercializadora2(df, clases, ciclo, semilla):
    rnd = random.Random(semilla + 1)
    base = filtrar(df)
    base = base[base.CICL_NOMBRE == ciclo]
    filas, faltan = [], []
    for clase in clases:
        cand = base[base.CLAU_CLASEUSO == clase]
        if cand.empty:
            faltan.append(f"Comercializadora 2: no hay cuenta clase {clase} en {ciclo}")
            continue
        fila = cand.iloc[rnd.randrange(len(cand))]
        filas.append({"Empresa": "Comercializadora 2", "Clase uso": clase, "Código clase": clase,
                      "Cuenta servicio": fila.SRVS_SUSCRIPCION, "Ciclo": fila.CICL_NOMBRE,
                      "Valor factura": fila.FACG_VALRTOTAL})
    return filas, faltan


def usar_fijas(df, fijas_comercializadora, fijas_comercializadora2, ciclo_comercializadora2, semilla):
    """Las mismas cuentas de siempre. Cada una se revisa en el plano del mes (factura conjunta S/S); la que no
    cumpla se reemplaza por otra de la misma clase (Comercializadora: en un ciclo libre)."""
    rnd = random.Random(semilla)
    base = filtrar(df)
    avisos, comercializadora, comercializadora2 = [], [], []
    usados = set()
    for etiqueta, clase, servicio, comercializadora_cta in fijas_comercializadora:
        f = base[(base.SRVS_SUSCRIPCION == servicio) & (base.CICL_NOMBRE != ciclo_comercializadora2)]
        if len(f):
            r = f.iloc[0]
            usados.add(r.CICL_NOMBRE)
            comercializadora.append({"Empresa": "Comercializadora", "Clase uso": etiqueta, "Código clase": r.CLAU_CLASEUSO, "Cuenta servicio": servicio,
                         "Ciclo": r.CICL_NOMBRE, "Valor factura": r.FACG_VALRTOTAL, "Cuenta Comercializadora/EFC": comercializadora_cta,
                         "Origen": "fija (la de siempre)"})
            continue
        cand = base[(base.CLAU_CLASEUSO == clase) & (base.CICL_NOMBRE != ciclo_comercializadora2) & (~base.CICL_NOMBRE.isin(usados))]
        if cand.empty:
            avisos.append(f"Comercializadora {etiqueta}: la cuenta {servicio} no está en el plano y no hay reemplazo de clase {clase}")
            continue
        r = cand.iloc[rnd.randrange(len(cand))]
        usados.add(r.CICL_NOMBRE)
        avisos.append(f"Comercializadora {etiqueta}: la cuenta {servicio} ya no cumple (no está como conjunta S/S en el plano); "
                      f"se reemplazó por {r.SRVS_SUSCRIPCION}")
        comercializadora.append({"Empresa": "Comercializadora", "Clase uso": etiqueta, "Código clase": clase, "Cuenta servicio": r.SRVS_SUSCRIPCION,
                     "Ciclo": r.CICL_NOMBRE, "Valor factura": r.FACG_VALRTOTAL, "Cuenta Comercializadora/EFC": "",
                     "Origen": f"reemplazo de {servicio}"})
    for clase, servicio, efc in fijas_comercializadora2:
        f = base[(base.SRVS_SUSCRIPCION == servicio) & (base.CICL_NOMBRE == ciclo_comercializadora2)]
        if len(f):
            r = f.iloc[0]
            comercializadora2.append({"Empresa": "Comercializadora 2", "Clase uso": r.CLAU_CLASEUSO, "Código clase": r.CLAU_CLASEUSO,
                            "Cuenta servicio": servicio, "Ciclo": r.CICL_NOMBRE, "Valor factura": r.FACG_VALRTOTAL,
                            "Cuenta Comercializadora/EFC": efc, "Origen": "fija (la de siempre)"})
            continue
        ya = {x["Cuenta servicio"] for x in comercializadora2}
        cand = base[(base.CLAU_CLASEUSO == clase) & (base.CICL_NOMBRE == ciclo_comercializadora2) & (~base.SRVS_SUSCRIPCION.isin(ya))]
        if cand.empty:
            avisos.append(f"Comercializadora 2: la cuenta {servicio} no está en el plano y no hay reemplazo de clase {clase}")
            continue
        r = cand.iloc[rnd.randrange(len(cand))]
        avisos.append(f"Comercializadora 2: la cuenta {servicio} ya no cumple; se reemplazó por {r.SRVS_SUSCRIPCION}")
        comercializadora2.append({"Empresa": "Comercializadora 2", "Clase uso": clase, "Código clase": clase, "Cuenta servicio": r.SRVS_SUSCRIPCION,
                        "Ciclo": r.CICL_NOMBRE, "Valor factura": r.FACG_VALRTOTAL, "Cuenta Comercializadora/EFC": "",
                        "Origen": f"reemplazo de {servicio}"})
    return comercializadora, comercializadora2, avisos


def base_desde_catastro(ruta_pkl, carpeta_bz2, avisar=print):
    """Sin plano de facturación (Proveedor TI aún no manda los correos 1 y 2): arma la misma tabla que el plano con
    el CATASTRO ACTUAL, para pedir a Comercializadora y Comercializadora 2 desde el día 1 del mes.
    Equivalencias: CONJUNTA -> CLASE_FACTURACION 3 · TIPO_PRODUCTOR = clase de uso · ESTADO/ESTADO_COBRO = S/S.
    No trae valor de la factura (queda vacío)."""
    cols = ["CUENTA_CONTRATO", "TIPO_PRODUCTOR", "ESTADO", "ESTADO_COBRO", "CICLO", "TIPO_FACTURACION",
            "CUENTA_FAC_CONJUNTA"]
    df, nombre = None, ""
    try:
        if ruta_pkl.exists():
            t = pd.read_pickle(ruta_pkl)
            if all(c in t.columns for c in cols):
                df, nombre = t[cols], ruta_pkl.name
    except Exception:
        df = None
    if df is None:
        archivos = sorted([p for p in carpeta_bz2.glob("*") if p.is_file()], key=lambda p: p.stat().st_mtime)
        if not archivos:
            raise FileNotFoundError(f"No hay catastro en {carpeta_bz2}: descárgalo de SISCOM y déjalo ahí")
        avisar(f"   leyendo catastro {archivos[-1].name} (1 minuto)...")
        abrir = bz2.open if archivos[-1].suffix.lower() == ".bz2" else open
        with abrir(archivos[-1], "rt", encoding="latin-1") as fh:
            df = pd.read_csv(fh, sep="|", dtype=str, keep_default_na=False, usecols=cols)
        nombre = archivos[-1].name
    df = df.apply(lambda s: s.astype(str).str.strip())
    out = pd.DataFrame({
        "TIPO_FACTURACION": "1",
        "CLASE_FACTURACION": df.TIPO_FACTURACION.str.upper().map({"CONJUNTA": "3", "DIRECTA": "4"}).fillna(""),
        "SUBS_ESTADO": df.ESTADO, "SUBS_BASICOS": df.ESTADO_COBRO,
        "CICL_NOMBRE": df.CICLO, "CLAU_CLASEUSO": df.TIPO_PRODUCTOR,
        "SRVS_SUSCRIPCION": df.CUENTA_CONTRATO, "FACG_VALRTOTAL": "",
        "CUENTA_FAC_CONJUNTA": df.CUENTA_FAC_CONJUNTA,
    })
    return out, nombre


def cuentas_conjuntas(cuentas, ruta_pkl, carpeta_bz2, avisar=print):
    """{cuenta servicio: cuenta Comercializadora/EFC} desde el catastro (copia rápida del buscador o el .bz2 de 'actual')."""
    cuentas = set(cuentas)
    df = None
    try:
        if ruta_pkl.exists():
            df = pd.read_pickle(ruta_pkl)[["CUENTA_CONTRATO", "CUENTA_FAC_CONJUNTA"]]
    except Exception as e:                       # versión distinta de pandas, etc.
        avisar(f"   (no pude leer la copia rápida: {e}; leo el catastro .bz2)")
        df = None
    if df is None:
        archivos = sorted([p for p in carpeta_bz2.glob("*") if p.is_file()], key=lambda p: p.stat().st_mtime)
        if not archivos:
            avisar("   ⚠ No hay catastro: la cuenta Comercializadora/EFC queda vacía (llénala a mano).")
            return {}
        avisar(f"   leyendo catastro {archivos[-1].name} (1 minuto)...")
        abrir = bz2.open if archivos[-1].suffix.lower() == ".bz2" else open
        with abrir(archivos[-1], "rt", encoding="latin-1") as fh:
            df = pd.read_csv(fh, sep="|", dtype=str, keep_default_na=False,
                             usecols=["CUENTA_CONTRATO", "CUENTA_FAC_CONJUNTA"])
    df = df.apply(lambda s: s.astype(str).str.strip())
    df = df[df.CUENTA_CONTRATO.isin(cuentas)]
    return dict(zip(df.CUENTA_CONTRATO, df.CUENTA_FAC_CONJUNTA))


def correo_comercializadora(mes, anio, ciclos, filas, firma, para, copia):
    num = f"{anio % 100:02d}{mes:02d}"
    from config import MESES
    nombre = MESES[mes - 1]
    t = [f"Para: {para}", f"CC: {copia}", f"Asunto: COMPROBANTES Y COPIAS DE FACTURAS {num}", "",
         "Cordial saludo.", "",
         f"Solicito muy amablemente su colaboración con las certificaciones de entrega del mes de {nombre} de "
         f"{anio} para los siguientes ciclos:", "", "Ciclo\tCuenta Comercializadora"]
    t += [f"{c}\t{n}" for c, n in ciclos]
    t += ["", f"Adicionalmente, agradezco remitir en medio digital un duplicado de la factura conjunta emitida en "
              f"{nombre} de {anio} por cada tipo de productor, de las siguientes cuentas:", "",
          "Clase uso\tCuenta Comercializadora\tCuenta servicio"]
    t += [f"{f['Clase uso']}\t{f.get('Cuenta Comercializadora/EFC') or '[COMPLETAR]'}\t{f['Cuenta servicio']}" for f in filas]
    t += ["", "De antemano agradezco la colaboración y gestión; quedo atento a su respuesta.", "", "Cordialmente,",
          firma]
    return "\n".join(t)


def correo_comercializadora2(mes, anio, filas, firma, para, copia, fecha_limite):
    from config import MESES
    nombre = MESES[mes - 1].upper()
    vig = f"{mes:02d}{anio}"
    # Observación Auditoría externa sept-2026: los duplicados de Comercializadora 2 deben tener en el campo «Vigencia» el mes del
    # informe (sept = 092026). Comercializadora 2 pone en «Vigencia» el MES DE EMISIÓN → se piden las facturas EMITIDAS en el mes.
    t = [f"Para: {para}", f"CC: {copia}", f"Asunto: CERTIFICACIÓN Y COPIA DE FACTURAS {nombre} {anio}", "",
         "Cordial saludo, equipo Comercializadora 2.", "",
         "En línea con el seguimiento mensual, agradezco su apoyo con la certificación de entrega de facturas 50 % "
         f"ciclos, formato digital de factura conjunta, de la vigencia {vig} (facturas emitidas en {nombre} {anio}), "
         f"junto con la copia de las facturas de VIGENCIA {vig} de los siguientes usuarios:", "",
         "Número de cuenta EFC\tNúmero cuenta operador"]
    t += [f"{f.get('Cuenta Comercializadora/EFC') or '[COMPLETAR]'}\t{f['Cuenta servicio']}" for f in filas]
    t += ["", f"De antemano agradezco su colaboración con la entrega de la información, de ser posible antes del "
              f"{fecha_limite}.", "", "Cordialmente,", firma]
    return "\n".join(t)
