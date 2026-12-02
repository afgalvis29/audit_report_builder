"""
Borradores en Outlook para Comercializadora y Comercializadora 2, fieles a los correos de Facturación (2-oct-2026):
mismo asunto, mismos destinatarios/copias, mismo texto y tablas. Ajustes:
  - Comercializadora 2: se piden las facturas de VIGENCIA del mes del informe (observación Auditoría externa sept-2026).
  - Comercializadora: "un duplicado por cada tipo de productor" (misma observación).
NUNCA envía: deja el borrador abierto para que lo revises y le des Enviar.
"""
import subprocess
import sys

ESTILO_TABLA = ('border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:11pt;')
ESTILO_TH = 'border:1px solid #808080;padding:3px 8px;background:#D9E1F2;font-weight:bold;text-align:center;'
ESTILO_TD = 'border:1px solid #808080;padding:3px 8px;text-align:center;'
ESTILO_P = 'font-family:Calibri,Arial,sans-serif;font-size:11pt;margin:0 0 10px 0;'


def _tabla(titulos, filas):
    h = "".join(f'<th style="{ESTILO_TH}">{t}</th>' for t in titulos)
    cuerpo = "".join("<tr>" + "".join(f'<td style="{ESTILO_TD}">{v}</td>' for v in f) + "</tr>" for f in filas)
    return f'<table style="{ESTILO_TABLA}"><tr>{h}</tr>{cuerpo}</table><br>'


def _p(texto):
    return f'<p style="{ESTILO_P}">{texto}</p>'


def html_comercializadora(nombre_mes, anio, ciclos, filas):
    return (_p("Cordial saludo,")
            + _p(f"Solicito muy amablemente su colaboración con la información correspondiente a las certificaciones "
                 f"de entrega del mes de {nombre_mes} de {anio}.")
            + _tabla(["Ciclo", "Cuenta Comercializadora"], ciclos)
            + _p(f"Adicionalmente, agradezco su colaboración remitiendo las copias de las facturas correspondientes al "
                 f"periodo de {nombre_mes} de {anio} (un duplicado en medio digital por cada tipo de productor).")
            + _tabla(["CLASE USO", "CUENTA COMERCIALIZADORA", "CUENTA SERVICIO"],
                     [(f["Clase uso"], f.get("Cuenta Comercializadora/EFC") or "[COMPLETAR]", f["Cuenta servicio"]) for f in filas])
            + _p("De antemano agradezco la colaboración y gestión, quedo atento a su amable respuesta.")
            + _p("Cordialmente,"))


def html_comercializadora2(nombre_mes, anio, mes, filas, fecha_limite):
    vig = f"{mes:02d}{anio}"
    return (_p("Cordial saludo, Equipo Comercializadora 2.")
            + _p(f"En línea al seguimiento mensual agradezco de su apoyo suministrando, la certificación de entrega de "
                 f"facturas 50% ciclos, formato digital de factura conjunta. Para el periodo de "
                 f"{nombre_mes.upper()} {anio} (facturas de <b>vigencia {vig}</b>). Junto con la copia de facturas de "
                 f"vigencia {vig} para los siguientes usuarios.")
            + _tabla(["NUMERO DE CUENTA EFC", "NUMERO CUENTA OPERADOR"],
                     [(f.get("Cuenta Comercializadora/EFC") or "[COMPLETAR]", f["Cuenta servicio"]) for f in filas])
            + _p(f"De antemano agradezco tu colaboración y gestión en la entrega de la información de ser posible "
                 f"antes del {fecha_limite}.")
            + _p("Cordialmente,"))


def _outlook():
    try:
        import win32com.client  # noqa: F401
    except ImportError:
        print("   Instalando el conector de Outlook (pywin32), solo esta vez...")
        subprocess.run([sys.executable, "-m", "pip", "install", "-q", "pywin32"], check=False)
        raise RuntimeError("se instaló el conector de Outlook: CIERRA el menú, ábrelo otra vez y repite la opción 4")
    import win32com.client
    return win32com.client.Dispatch("Outlook.Application")


def crear_borrador(para, cc, asunto, html):
    """Crea el correo, lo muestra (así Outlook pone TU firma) y lo guarda en Borradores. No lo envía."""
    ol = _outlook()
    m = ol.CreateItem(0)
    m.To, m.CC, m.Subject = para, cc, asunto
    m.Display(False)                 # al mostrarlo, Outlook agrega la firma por defecto
    firma = m.HTMLBody or ""
    i = firma.lower().find("<body")
    if i >= 0:
        j = firma.find(">", i) + 1
        m.HTMLBody = firma[:j] + html + firma[j:]
    else:
        m.HTMLBody = html + firma
    m.Save()
    return m
