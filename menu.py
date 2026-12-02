"""
INFORME DE AUDITORÍA (ZONA) — Catastro y Facturación — VERSIÓN BETA
Solo hace lo que se sabe 100 % de dónde sale (comprobado con septiembre 2026).
Lo demás está en PREGUNTAS_FACTURACION.xlsx.
"""
import datetime as dt
import shutil
import sys
import traceback
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).parent))
import config as C                                    # noqa: E402
from modulos import lectores as L, muestra as M, tablas as T   # noqa: E402


def mes_por_defecto():
    hoy = dt.date.today().replace(day=1) - dt.timedelta(days=1)
    return hoy.month, hoy.year


def pedir_mes():
    m, a = mes_por_defecto()
    t = input(f"Mes del informe (Enter = {C.MESES[m-1]} {a}; o escribe mm/aaaa): ").strip()
    if t:
        m, a = (int(x) for x in t.split("/"))
    return m, a


def carpeta_del_mes(m, a):
    return C.CARPETA_AUDITORIA / f"{C.MESES[m-1]}_{a}"


def salida(cm):
    p = cm / "_herramienta"
    p.mkdir(parents=True, exist_ok=True)
    return p


def faltantes(cm):
    """Lista corta de lo que falta. Avisa también cuando hay PDF pero falta el Excel (o al revés)."""
    nec, otros = [], []
    for sub, patron, desc, oblig in C.ESPERADOS:
        if not [p for p in (cm / sub).glob(patron) if not p.name.startswith("~$")]:
            (nec if oblig else otros).append(desc)
    for emp in ("comercializadora", "comercializadora2"):
        for sub in ("13. copia_facturas", "14. comprobantes"):
            if not any((cm / "02. Facturacion" / sub / emp).glob("*")):
                otros.append(f"{sub.split('. ')[1].replace('_', ' ')} {emp.capitalize()} (llega después; va a mano)")
    if not [p for p in (cm / "02. Facturacion/12. Plano").glob("PlanoFacturacionAuditoría externaOperadores*")]:
        hay_int = any(C.CARPETA_PLANOS_DATOS.glob("PlanoFacturacionAuditoría externa*"))
        if hay_int:
            otros.append("(mientras tanto se usa el plano Auditoría externa para validar y sortear)")
    return nec, otros


def imprimir_faltantes(cm):
    nec, otros = faltantes(cm)
    print("\n" + "-" * 70)
    if not nec and not otros:
        print("✅ No falta nada.")
        return
    if nec:
        print("❌ FALTA Y SE NECESITA para llenar las tablas:")
        for x in nec:
            print(f"     - {x}")
    else:
        print("✅ Ya está todo lo necesario para llenar las tablas (opción 5).")
    if otros:
        print("⏳ Falta para completar el informe (anexos):")
        for x in otros:
            print(f"     - {x}")
    print("-" * 70)


# ---------------------------------------------------------------- 1
def opcion_carpeta(m, a):
    cm = carpeta_del_mes(m, a)
    for sub in C.ESTRUCTURA:
        (cm / sub).mkdir(parents=True, exist_ok=True)
    C.CARPETA_DESCARGAS.mkdir(parents=True, exist_ok=True)
    print(f"\nCarpeta del mes: {cm}")
    print(f"Carpeta para dejar TODO lo descargado: {C.CARPETA_DESCARGAS}\n")
    filas = []
    for sub, patron, desc, oblig in C.ESPERADOS:
        hay = [p.name for p in (cm / sub).glob(patron) if not p.name.startswith("~$")]
        estado = "OK" if hay else ("FALTA (la necesito)" if oblig else "falta")
        filas.append({"Carpeta": sub, "Qué": desc, "Estado": estado, "Archivo": ", ".join(hay)})
        print(f"  [{'✓' if hay else ' '}] {desc:<55} {'' if hay else ('← NECESARIO para las tablas' if oblig else '')}")
    for emp in ("comercializadora", "comercializadora2"):
        for sub in ("13. copia_facturas", "14. comprobantes"):
            n = len(list((cm / "02. Facturacion" / sub / emp).glob("*")))
            filas.append({"Carpeta": f"02. Facturacion/{sub}/{emp}", "Qué": f"{sub} {emp}",
                          "Estado": f"{n} archivos", "Archivo": ""})
            print(f"  [{'✓' if n else ' '}] {sub} {emp}: {n} archivos")
    ruta = salida(cm) / f"checklist_{dt.datetime.now():%Y-%m-%d_%H%M}.xlsx"
    pd.DataFrame(filas).to_excel(ruta, index=False)
    print(f"\nChecklist: {ruta}")
    imprimir_faltantes(cm)


# ---------------------------------------------------------------- 2
def _reglas_reparto():
    """(carpeta destino, patrón) ordenadas de la más específica a la más general
    (así 'ResumenCatastroNuevos*' se reconoce antes que 'ResumenCatastro*')."""
    reglas = [(sub, pat) for sub, pat, _, _ in C.ESPERADOS] + list(C.EXTRA_REPARTO)
    return sorted(reglas, key=lambda r: -len(r[1].replace("*", "").replace("?", "")))


def nombre_corto(nombre: str) -> str:
    """Quita lo que agrega SISCOM al descargar ("_to_date01102026ddMMyyyy_to_date31102026ddMMyyyy___2026113...",
    "_2026_10___2026113...", la marca de hora pegada en los planos). Así la ruta no pasa de 260 caracteres
    (límite de Windows) y queda igual que en septiembre: Catastroxlocalidad.xlsx, PlanoCatastro.bz2..."""
    import re
    p = Path(nombre)
    stem = p.stem
    stem = re.sub(r"_to_date\d{8}ddMMyyyy_to_date\d{8}ddMMyyyy_*\d*$", "", stem)
    stem = re.sub(r"_\d{4}_\d{1,2}_*\d*$", "", stem)
    stem = re.sub(r"^(Plano[A-Za-z]+?)(\d{8,})$", r"\1", stem)
    return (stem or p.stem) + p.suffix


def _mover(origen: Path, destino: Path):
    """Mueve; si la ruta igual queda larga, usa el prefijo de rutas largas de Windows."""
    try:
        shutil.move(str(origen), str(destino))
    except (FileNotFoundError, OSError):
        if sys.platform.startswith("win"):
            shutil.move("\\\\?\\" + str(origen.resolve()), "\\\\?\\" + str(destino.resolve()))
        else:
            raise


def comparar_versiones(reemplazos):
    """Cuando llega una versión nueva de un reporte que va a las tablas, dice si cambian los números."""
    lectores = [
        ("R1-FacturacionConsolidada", L.r1_facturacion, lambda d: {
            "Suscriptores (total)": d["general"][0], "Vigencia (total)": round(d["general"][1], 2),
            "Total facturación": round(d["general"][2], 2),
            "Urbano suscriptores": sum(x[0] for x in d["urbano"]), "Urbano vigencia": round(sum(x[1] for x in d["urbano"]), 2),
            "Rural suscriptores": sum(x[0] for x in d["rural"]), "Rural vigencia": round(sum(x[1] for x in d["rural"]), 2)}),
        ("R2-DescuentoCalidad", L.r2_descuentos, lambda d: {k: v for k, v in d.items()}),
        ("Catastroxlocalidad", L.r1_catastro, lambda d: {"Total (susc, UR, UNR)": d["total"],
                                                         "Urbano": d["urbano"], "Rural": d["rural"]}),
        ("ResumenCatastroNuevos", L.r2_nuevos, lambda d: {"Total (susc, UR, UNR)": d}),
        ("CatastroDesocupados", L.r4_desocupados, lambda d: d),
        ("ResumenCatastro", L.resumen_catastro_seccion3, lambda d: {"Cuentas con descuento": d}),
    ]
    print("\n" + "=" * 70)
    print(" VERSIONES NUEVAS: ¿cambian los números de las tablas?")
    print("=" * 70)
    hubo_cambio = False
    for sub, nuevo, viejo in reemplazos:
        if nuevo.suffix.lower() != ".xlsx":
            print(f"  · {nuevo.name}: versión nueva guardada (el anterior quedó en {viejo.parent.name}).")
            continue
        regla = next((r for r in lectores if nuevo.name.startswith(r[0])), None)
        if regla is None:
            print(f"  · {nuevo.name}: versión nueva guardada (no va a las tablas).")
            continue
        try:
            a, b = regla[2](regla[1](viejo)), regla[2](regla[1](nuevo))
        except Exception as e:
            print(f"  ⚠ {nuevo.name}: no pude compararlo ({e})")
            continue
        dif = [(k, a.get(k), b.get(k)) for k in sorted(set(a) | set(b), key=str) if a.get(k) != b.get(k)]
        if not dif:
            print(f"  ✅ {nuevo.name}: SIN CAMBIOS en los números.")
        else:
            hubo_cambio = True
            print(f"  🔄 {nuevo.name}: CAMBIA:")
            for k, x, y in dif:
                print(f"       {k}: antes {x}  →  ahora {y}")
    if hubo_cambio:
        print("\n  → Hubo cambios: corre otra vez la opción 3 (validar) y la 5 (tablas) y vuelve a copiar la fila.")
    print("=" * 70)


def _destino_libre(destino: Path):
    if not destino.exists():
        return destino
    n = 1
    while True:
        p = destino.with_name(f"{destino.stem} ({n}){destino.suffix}")
        if not p.exists():
            return p
        n += 1


def opcion_repartir(m, a):
    """MUEVE (no copia) lo que está en _descargas a su carpeta del mes. Lo que no reconoce se queda en _descargas."""
    import fnmatch
    cm = carpeta_del_mes(m, a)
    for sub in C.ESTRUCTURA:
        (cm / sub).mkdir(parents=True, exist_ok=True)
    C.CARPETA_DESCARGAS.mkdir(parents=True, exist_ok=True)
    archivos = [p for p in C.CARPETA_DESCARGAS.iterdir()
                if p.is_file() and not p.name.startswith(("~$", "desktop.ini"))]
    if not archivos:
        print(f"\nNo hay nada en {C.CARPETA_DESCARGAS}. Deja ahí todo lo que descargues y vuelve a correr esta opción.")
        return
    reglas = _reglas_reparto()
    movidos, quedan, filas, reemplazos = 0, [], [], []
    for p in sorted(archivos):
        if fnmatch.fnmatch(p.name.lower(), "planofacturacionauditoria[0-9]*"):   # el de 145 columnas
            C.CARPETA_PLANOS_DATOS.mkdir(parents=True, exist_ok=True)
            destino = _destino_libre(C.CARPETA_PLANOS_DATOS / p.name)
            _mover(p, destino)
            movidos += 1
            filas.append({"Archivo": p.name, "Movido a": str(destino)})
            print(f"  → {p.name:<70} regional_a\\datos\\planos\\facturacion_auditoria (no se entrega)")
            continue
        sub = next((s for s, pat in reglas if fnmatch.fnmatch(p.name.lower(), pat.lower())), None)
        if sub is None:
            quedan.append(p.name)
            filas.append({"Archivo": p.name, "Movido a": "(se quedó en _descargas: no lo reconozco)"})
            continue
        nombre = nombre_corto(p.name)
        if sub == "Tablas":   # "Facturación (1).xlsx" → "Facturación.xlsx"
            nombre = "Catastro.xlsx" if p.name.lower().startswith("catastro") else "Facturación.xlsx"
            viejo = cm / sub / nombre
            if viejo.exists():   # la copia anterior se guarda con fecha, no se pierde
                viejo.rename(_destino_libre(viejo.with_name(f"{viejo.stem} anterior {dt.datetime.now():%Y-%m-%d_%H%M}"
                                                            f"{viejo.suffix}")))
        destino = cm / sub / nombre
        if destino.exists() and sub != "Tablas":       # versión nueva de un reporte: el viejo se guarda aparte
            carpeta_ant = cm / sub / f"_anterior_{dt.datetime.now():%Y-%m-%d_%H%M}"
            carpeta_ant.mkdir(exist_ok=True)
            viejo = carpeta_ant / destino.name
            _mover(destino, viejo)
            reemplazos.append((sub, destino, viejo))
        destino = _destino_libre(destino)
        _mover(p, destino)
        movidos += 1
        filas.append({"Archivo": p.name, "Movido a": str(destino.relative_to(cm))})
        print(f"  → {p.name:<70} {sub}")
    ruta = salida(cm) / f"reparto_{dt.datetime.now():%Y-%m-%d_%H%M}.xlsx"
    pd.DataFrame(filas).to_excel(ruta, index=False)
    print(f"\nMovidos: {movidos}. Se quedaron en _descargas: {len(quedan)}")
    for q in quedan:
        print(f"  ? {q}  (muévelo a mano; las copias y comprobantes de Comercializadora/Comercializadora 2 siempre van a mano)")
    print(f"Detalle: {ruta}")
    if reemplazos:
        comparar_versiones(reemplazos)
    imprimir_faltantes(cm)


def plano_para_gestion(cm, m, a):
    """Para validar y sortear: el de OPERADORES del mes; si todavía no está, el plano 'Auditoría externa' (145 col.)
    de regional_a\\datos\\planos\\facturacion_auditoria que traiga el periodo del mes."""
    try:
        return L.buscar(cm, "02. Facturacion/12. Plano", "PlanoFacturacionAuditoría externaOperadores*"), "operadores"
    except L.FaltaReporte:
        pass
    periodo = f"{a % 100:02d}{m:02d}"
    cand = sorted([p for p in C.CARPETA_PLANOS_DATOS.glob("PlanoFacturacionAuditoría externa*")
                   if p.is_file() and "operadores" not in p.name.lower()], key=lambda p: p.stat().st_mtime, reverse=True)
    for p in cand:
        try:
            if L.periodo_principal(p) == periodo:
                print(f"  (todavía no está el plano de OPERADORES: uso {p.name}, que trae el periodo {periodo})")
                return p, "auditoria"
        except Exception:
            continue
    raise L.FaltaReporte(f"Falta el plano de facturación del periodo {periodo} (operadores en 12. Plano, o el de "
                         f"Auditoría externa en {C.CARPETA_PLANOS_DATOS})")


# ---------------------------------------------------------------- 3
def opcion_validar(m, a):
    cm = carpeta_del_mes(m, a)
    filas, ok_total = [], True

    def add(qué, a_, b_, nota=""):
        nonlocal ok_total
        ok = a_ == b_ if not isinstance(a_, float) else abs(a_ - b_) < 1
        ok_total &= ok
        filas.append({"Validación": qué, "Valor 1": a_, "Valor 2": b_, "¿Cuadra?": "SÍ" if ok else "NO", "Nota": nota})
        print(f"  {'✓' if ok else '✗'} {qué}: {a_:,} vs {b_:,}")

    r1f = L.r1_facturacion(L.buscar(cm, "02. Facturacion/01. Facturación_Conceptos", "R1-FacturacionConsolidada*.xlsx"))
    plano, tipo_plano = plano_para_gestion(cm, m, a)
    print(f"Leyendo plano {plano.name} ...")
    df = L.plano_facturacion(plano)
    tot = pd.to_numeric(df.FACG_VALRTOTAL.str.replace(",", "."), errors="coerce").fillna(0).sum()
    add("Facturas (plano tipo 1) = suscriptores R1 TOTAL GENERAL", int((df.TIPO_FACTURACION == "1").sum()), r1f["general"][0])
    add("Total facturado plano = Total R1 TOTAL GENERAL", float(round(tot)), float(round(r1f["general"][2])))
    add("R1 urbano + rural = TOTAL GENERAL (suscriptores)",
        sum(x[0] for x in r1f["urbano"] + r1f["rural"]), r1f["general"][0])

    r1c = L.r1_catastro(L.buscar(cm, "01. Catastro/01. Número_Suscriptores_Localidad", "Catastroxlocalidad*.xlsx"))
    add("Catastro: urbano + rural = total (suscriptores)",
        sum(x[0] for x in r1c["urbano"] + r1c["rural"]), r1c["total"][0])

    # ciclos facturados (para el texto de 6.2.1)
    f1 = df[df.TIPO_FACTURACION == "1"]
    conj = sorted(f1[f1.CLASE_FACTURACION == "3"].CICL_NOMBRE.unique())
    comercializadora = [c for c in conj if c != C.CICLO_COMERCIALIZADORA2]
    comercializadora2 = [c for c in conj if c == C.CICLO_COMERCIALIZADORA2]
    directa = sorted(f1[f1.CLASE_FACTURACION == "4"].CICL_NOMBRE.unique())
    cuantos = f1.groupby("CICL_NOMBRE").size().to_dict()
    texto = (f"Ciclos con factura en el plano — Comercializadora: {', '.join(comercializadora)} · Comercializadora 2: {', '.join(comercializadora2)} · "
             f"Proveedor TI (directa): {', '.join(directa)}")
    print("\n" + texto)
    ruta = salida(cm) / f"validacion_{dt.datetime.now():%Y-%m-%d_%H%M}.xlsx"
    with pd.ExcelWriter(ruta) as xw:
        pd.DataFrame(filas).to_excel(xw, sheet_name="Validación", index=False)
        pd.DataFrame([{"Ciclo": k, "Facturas": v} for k, v in sorted(cuantos.items())]).to_excel(
            xw, sheet_name="ciclos_facturados", index=False)
        pd.DataFrame({"Texto sugerido 6.2.1": [texto]}).to_excel(xw, sheet_name="texto", index=False)
    print(f"\n{'TODO CUADRA ✓' if ok_total else '⚠ HAY DIFERENCIAS: revisa antes de llenar las tablas'}")
    print(f"Detalle: {ruta}")


# ---------------------------------------------------------------- 3
def fecha_limite_defecto(m, a):
    """5 del mes siguiente al informe; si ya pasó, 3 días hábiles desde hoy."""
    sm, sa = (1, a + 1) if m == 12 else (m + 1, a)
    f = dt.date(sa, sm, 5)
    hoy = dt.date.today()
    if f <= hoy:
        f, n = hoy, 0
        while n < 3:
            f += dt.timedelta(days=1)
            if f.weekday() < 5:
                n += 1
    return f"{f.day} de {C.MESES[f.month - 1]} de {f.year}"


def opcion_muestra(m, a):
    """Pedir a terceros YA. No necesita los correos 1 y 2 de Proveedor TI ni el plano de facturación:
    si el plano del mes no está, usa el catastro actual."""
    cm = carpeta_del_mes(m, a)
    try:
        plano, tipo_plano = plano_para_gestion(cm, m, a)
        print(f"Leyendo plano {plano.name} ...")
        df = L.plano_facturacion(plano)
        fuente = plano.name
    except L.FaltaReporte:
        print("Todavía no hay plano de facturación del mes: uso el CATASTRO ACTUAL (no hace falta esperar a Proveedor TI).")
        df, fuente = M.base_desde_catastro(C.CATASTRO_RAPIDO, C.CATASTRO_ACTUAL)
        fuente = f"catastro {fuente}"
    modo = input("¿Usar las MISMAS cuentas de siempre (agosto/septiembre)? (Enter = sí / n = sortear nuevas): ").strip()
    semilla = int(dt.datetime.now().strftime("%H%M%S%f")) % 10_000_000
    if modo.lower().startswith("n"):
        t = input("Semilla del sorteo (Enter = nueva al azar; escribe la de un sorteo anterior para repetirlo): ").strip()
        semilla = int(t) if t else semilla
        comercializadora, f1 = M.sortear_comercializadora(df, C.CLASES_COMERCIALIZADORA, semilla)
        comercializadora2, f2 = M.sortear_comercializadora2(df, C.CLASES_COMERCIALIZADORA2, C.CICLO_COMERCIALIZADORA2, semilla)
        for x in comercializadora + comercializadora2:
            x["Origen"] = "sorteo"
    else:
        comercializadora, comercializadora2, f1 = M.usar_fijas(df, C.MUESTRA_FIJA_COMERCIALIZADORA, C.MUESTRA_FIJA_COMERCIALIZADORA2, C.CICLO_COMERCIALIZADORA2, semilla)
        f2 = []
        print(f"  Cuentas de siempre: Comercializadora {sum(x['Origen'].startswith('fija') for x in comercializadora)}/{len(C.MUESTRA_FIJA_COMERCIALIZADORA)}, "
              f"Comercializadora 2 {sum(x['Origen'].startswith('fija') for x in comercializadora2)}/{len(C.MUESTRA_FIJA_COMERCIALIZADORA2)} siguen cumpliendo.")
    sin_cta = [x for x in comercializadora + comercializadora2 if not x.get("Cuenta Comercializadora/EFC")]
    if sin_cta and "CUENTA_FAC_CONJUNTA" in df.columns:
        mapa = dict(zip(df.SRVS_SUSCRIPCION, df.CUENTA_FAC_CONJUNTA))
        for x in sin_cta:
            x["Cuenta Comercializadora/EFC"] = mapa.get(x["Cuenta servicio"], "")
        sin_cta = [x for x in sin_cta if not x["Cuenta Comercializadora/EFC"]]
    if sin_cta:
        print("Buscando cuenta Comercializadora / EFC en el catastro...")
        mapa = M.cuentas_conjuntas([x["Cuenta servicio"] for x in sin_cta], C.CATASTRO_RAPIDO, C.CATASTRO_ACTUAL)
        for x in sin_cta:
            x["Cuenta Comercializadora/EFC"] = mapa.get(x["Cuenta servicio"], "")
    lim_def = fecha_limite_defecto(m, a)
    limite = input(f"Fecha límite para Comercializadora 2 (Enter = '{lim_def}' o escribe otra): ").strip() or lim_def
    te = M.correo_comercializadora(m, a, C.CICLOS_COMPROBANTES_COMERCIALIZADORA, comercializadora, C.FIRMA, C.CORREOS["comercializadora_para"], C.CORREOS["copia"])
    tb = M.correo_comercializadora2(m, a, comercializadora2, C.FIRMA, C.CORREOS["comercializadora2_para"], C.CORREOS["copia"], limite)
    out = salida(cm)
    marca = f"{dt.datetime.now():%Y-%m-%d_%H%M}"
    with pd.ExcelWriter(out / f"muestra_comercializadora_comercializadora2_{marca}.xlsx") as xw:
        pd.DataFrame(comercializadora + comercializadora2).to_excel(xw, sheet_name="Muestra", index=False)
        pd.DataFrame({"Dato": ["Semilla", "Plano", "Filtros", "Faltantes"],
                      "Valor": [semilla, fuente,
                                "TIPO_FACTURACION=1, CLASE_FACTURACION=3, SUBS_ESTADO=S, SUBS_BASICOS=S; "
                                f"Comercializadora ≠ {C.CICLO_COMERCIALIZADORA2} (1 por clase, ciclos distintos); Comercializadora 2 = {C.CICLO_COMERCIALIZADORA2}",
                                "; ".join(f1 + f2) or "ninguno"]}).to_excel(xw, sheet_name="Trazabilidad", index=False)
    (out / f"correo_comercializadora_{marca}.txt").write_text(te, encoding="utf-8")
    (out / f"correo_comercializadora2_{marca}.txt").write_text(tb, encoding="utf-8")
    for x in f1 + f2:
        print("  ⚠", x)
    sin = [x["Cuenta servicio"] for x in comercializadora + comercializadora2 if not x["Cuenta Comercializadora/EFC"]]
    if sin:
        print(f"  ⚠ Sin cuenta Comercializadora/EFC en el catastro: {', '.join(sin)} → completar a mano ([COMPLETAR] en el correo)")
    if modo.lower().startswith("n"):
        print(f"\nSemilla: {semilla}  (guárdala si quieres repetir el sorteo)")
    print(f"Listo en {out}: muestra_comercializadora_comercializadora2_{marca}.xlsx, correo_comercializadora_{marca}.txt, correo_comercializadora2_{marca}.txt")
    if input("\n¿Crear los 2 BORRADORES en Outlook ahora? (Enter = sí / n = no): ").strip().lower().startswith("n"):
        print("No se crearon borradores. Puedes copiar el texto de los .txt.")
        return
    from modulos import borradores as B
    nombre = C.MESES[m - 1]
    try:
        B.crear_borrador(C.CORREOS["comercializadora_para"], C.CORREOS["copia"], f"COMPROBANTES Y COPIAS DE FACTURAS {a % 100:02d}{m:02d}",
                         B.html_comercializadora(nombre, a, C.CICLOS_COMPROBANTES_COMERCIALIZADORA, comercializadora))
        B.crear_borrador(C.CORREOS["comercializadora2_para"], C.CORREOS["copia"],
                         f"CERTIFICACIÓN Y COPIA DE FACTURAS {nombre.upper()} {a}",
                         B.html_comercializadora2(nombre, a, m, comercializadora2, limite))
        print("✅ Quedaron 2 borradores abiertos en Outlook (Comercializadora y Comercializadora 2). Revísalos y dale Enviar tú.")
    except Exception as e:
        print(f"⚠ No pude crear los borradores en Outlook ({e}). Usa el texto de los .txt.")


# ---------------------------------------------------------------- 4
def opcion_tablas(m, a):
    cm = carpeta_del_mes(m, a)
    fecha = dt.date(a, m, 1)
    d = {
        "r1c": L.r1_catastro(L.buscar(cm, "01. Catastro/01. Número_Suscriptores_Localidad", "Catastroxlocalidad*.xlsx")),
        "r2c": L.r2_nuevos(L.buscar(cm, "01. Catastro/02. Nuevos_Suscriptores", "ResumenCatastroNuevos*.xlsx")),
        "r2c_pob": L.r2_nuevos_por_poblacion(L.buscar(cm, "01. Catastro/02. Nuevos_Suscriptores",
                                                      "ResumenCatastroNuevos*.xlsx")),
        "r4c": L.r4_desocupados(L.buscar(cm, "01. Catastro/04. Suscriptore_Desocupados", "CatastroDesocupados*.xlsx")),
        "descuento": L.resumen_catastro_seccion3(L.buscar(cm, "01. Catastro/07. Planos", "ResumenCatastro*.xlsx")),
    }
    # Facturación puede llegar días después que catastro (correo 1 de Proveedor TI = solo catastro): si falta, se llena
    # solo Catastro.xlsx y Facturación se hace al volver a correr la opción 5.
    try:
        d["r1f"] = L.r1_facturacion(L.buscar(cm, "02. Facturacion/01. Facturación_Conceptos",
                                             "R1-FacturacionConsolidada*.xlsx"))
        d["r2f"] = L.r2_descuentos(L.buscar(cm, "02. Facturacion/02. Valor_Descuentos", "R2-DescuentoCalidad*.xlsx"))
        hay_fact = True
    except L.FaltaReporte as e:
        print(f"  (facturación todavía no: {e}. Se llena solo Catastro; corre otra vez la opción 5 cuando llegue.)")
        hay_fact = False
    # Controles (no detienen nada si faltan)
    try:
        d["plano_nuevos"] = L.nuevos_sin_datos_plano(L.buscar(cm, "01. Catastro/07. Planos", "PlanoCatastro*.bz2"), a, m)
    except Exception as e:
        print(f"  ⚠ SIN plano de catastro del cierre: 6.1.10, 6.1.11, 6.1.13 y 6.1.14 quedan SIN LLENAR ({e})")
    try:
        sec2 = L.resumen_catastro_seccion2(L.buscar(cm, "01. Catastro/07. Planos", "ResumenCatastro*.xlsx"))
    except Exception:
        sec2 = None
    avisos = []
    if sec2:
        _, ctrl = L.desocupados_tabla(d["r4c"])
        if ctrl and (ctrl[1], ctrl[2]) == sec2:
            avisos.append(f"6.1.5 ✓ también cuadra con el ResumenCatastro sección 2 ({sec2[0]} / {sec2[1]}).")
        elif ctrl:
            avisos.append(f"6.1.5 ❌ ResumenCatastro sección 2 dice {sec2} y la columna da {(ctrl[1], ctrl[2])}: REVISAR.")
    tablas = cm / "Tablas"
    nombre = C.MESES[m - 1]
    hechas = []
    tareas = [("Catastro*.xlsx", T.llenar_catastro, "Catastro")]
    if hay_fact:
        tareas.append(("Facturaci*.xlsx", T.llenar_facturacion, "Facturación"))
    for patron, func, base in tareas:
        orig = sorted([p for p in tablas.glob(patron) if "LLENO" not in p.name and "anterior" not in p.name
                       and not p.name.startswith("~$")], key=lambda p: (p.stem.lower() not in ("catastro", "facturación", "facturacion"), -p.stat().st_mtime))
        if not orig:
            print(f"  ⚠ Falta {base}.xlsx en {tablas} (descárgalo del SharePoint)")
            continue
        destino = tablas / f"{base} - {nombre} LLENO {dt.datetime.now():%Y-%m-%d_%H%M}.xlsx"
        shutil.copy2(orig[0], destino)
        hechas += func(destino, destino, fecha, d, avisos)
        print(f"  ✓ {destino.name}")
    for h in hechas:
        print("     -", h)
    for x in avisos:
        print("  ⚠", x)
    print("\nAbre los archivos LLENO: lo AMARILLO son textos para escribir a mano o algo para revisar. "
          "Luego copia lo del mes al SharePoint.")


OPCIONES = {
    "1": ("Crear carpeta del mes y ver qué falta", opcion_carpeta),
    "2": ("Repartir lo descargado (_descargas → carpetas del mes, MUEVE)", opcion_repartir),
    "3": ("Validar: plano vs R1 (y ciclos facturados)", opcion_validar),
    "4": ("PEDIR A TERCEROS YA: copias y certificados Comercializadora / Comercializadora 2 (no espera a Proveedor TI)", opcion_muestra),
    "5": ("Llenar las tablas Catastro y Facturación (copia)", opcion_tablas),
}


def main():
    print("=" * 70)
    print(" INFORME DE AUDITORÍA — Catastro y Facturación (BETA)")
    print("=" * 70)
    m, a = pedir_mes()
    while True:
        print(f"\nMes: {C.MESES[m-1]} {a}  ·  carpeta {carpeta_del_mes(m, a)}")
        for k, (t, _) in OPCIONES.items():
            print(f"  {k}. {t}")
        print("  0. Salir")
        k = input("Opción: ").strip()
        if k == "0":
            return
        if k in OPCIONES:
            try:
                OPCIONES[k][1](m, a)
            except L.FaltaReporte as e:
                print(f"\n⚠ {e}. Corre la opción 1 para ver qué falta.")
            except Exception:
                traceback.print_exc()
                print("\n⚠ Algo falló. Copia el error de arriba y pásaselo a Claude.")


if __name__ == "__main__":
    main()
