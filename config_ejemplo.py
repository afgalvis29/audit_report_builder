"""
config.py — Configuración de la herramienta del informe de Auditoría externa (BETA).
Solo cambia algo aquí si cambian las carpetas, las cuentas de muestra o una regla confirmada con Facturación.
"""
from pathlib import Path


def _raiz_onedrive():
    for p in Path(__file__).resolve().parents:
        if p.name.lower().startswith("onedrive"):
            return p
    return Path(r"C:\Users\usuario\OneDrive - Empresa")


RAIZ = _raiz_onedrive()
CARPETA_AUDITORIA = RAIZ / "regional_a" / "auditoria"          # aquí va <mes>_<año> (ej. octubre_2026)
CARPETA_DESCARGAS = CARPETA_AUDITORIA / "_descargas"            # aquí se deja TODO lo descargado, sin ordenar
# Plano de facturación "Auditoría externa" (145 columnas, NO es el de operadores): no se entrega, pero sirve para
# validar y sacar la muestra mientras llega el de operadores. Va a la carpeta de datos de siempre.
CARPETA_PLANOS_DATOS = RAIZ / "regional_a" / "datos" / "planos" / "facturacion_auditoria"
CATASTRO_RAPIDO = RAIZ / "regional_a" / "datos" / "catastro" / "_copia_rapida" / "catastro.pkl"
CATASTRO_ACTUAL = RAIZ / "regional_a" / "datos" / "catastro" / "actual"

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
         "noviembre", "diciembre"]

# ---------------------------------------------------------------- estructura de carpetas (igual a septiembre 2026)
ESTRUCTURA = [
    "01. Catastro/01. Número_Suscriptores_Localidad",
    "01. Catastro/02. Nuevos_Suscriptores",
    "01. Catastro/03. Suscriptores_Ciclo",
    "01. Catastro/04. Suscriptore_Desocupados",
    "01. Catastro/05. Novedades_Suscriptores",
    "01. Catastro/07. Planos",
    "02. Facturacion/01. Facturación_Conceptos",
    "02. Facturacion/02. Valor_Descuentos",
    "02. Facturacion/03. Facturación_Componentes",
    "02. Facturacion/05. Producción_Residuos",
    "02. Facturacion/06. Inconsistencias_Facturación",
    "02. Facturacion/11. Facturación_Nuevos",
    "02. Facturacion/12. Plano",
    "02. Facturacion/13. copia_facturas/comercializadora",
    "02. Facturacion/13. copia_facturas/comercializadora2",
    "02. Facturacion/14. comprobantes/comercializadora",
    "02. Facturacion/14. comprobantes/comercializadora2",
    "02. Facturacion/Anexo facturacion",
    "Tablas",
    "_herramienta",            # lo que deja esta herramienta (muestra, correos, validación)
]

# Qué archivo se espera en cada carpeta (patrón de nombre). (carpeta, patrón, descripción, obligatorio_para_tablas)
ESPERADOS = [
    ("01. Catastro/01. Número_Suscriptores_Localidad", "Catastroxlocalidad*.xlsx", "R1 catastro (Excel)", True),
    ("01. Catastro/01. Número_Suscriptores_Localidad", "Catastroxlocalidad*.pdf", "R1 catastro (PDF)", False),
    ("01. Catastro/02. Nuevos_Suscriptores", "ResumenCatastroNuevos*.xlsx", "R2 catastro nuevos (Excel)", True),
    ("01. Catastro/02. Nuevos_Suscriptores", "ResumenCatastroNuevos*.pdf", "R2 catastro nuevos (PDF)", False),
    ("01. Catastro/03. Suscriptores_Ciclo", "CatastroxCiclo*.xlsx", "R3 catastro por ciclo (Excel)", False),
    ("01. Catastro/03. Suscriptores_Ciclo", "CatastroxCiclo*.pdf", "R3 catastro por ciclo (PDF)", False),
    ("01. Catastro/04. Suscriptore_Desocupados", "CatastroDesocupados*.xlsx", "R4 catastro desocupados (Excel)", True),
    ("01. Catastro/04. Suscriptore_Desocupados", "CatastroDesocupados*.pdf", "R4 catastro desocupados (PDF)", False),
    ("01. Catastro/05. Novedades_Suscriptores", "NovedadesReportadas*.xlsx", "R5 novedades (Excel)", False),
    ("01. Catastro/05. Novedades_Suscriptores", "NovedadesReportadas*.pdf", "R5 novedades (PDF)", False),
    ("01. Catastro/05. Novedades_Suscriptores", "PlanoNovedadesCatastro*", "Plano de novedades de catastro", False),
    ("01. Catastro/07. Planos", "PlanoCatastro*", "Plano de catastro", False),
    ("01. Catastro/07. Planos", "ResumenCatastro*.xlsx", "Resumen de catastro (Excel)", True),
    ("01. Catastro/07. Planos", "ResumenCatastro*.pdf", "Resumen de catastro (PDF)", False),
    ("02. Facturacion/01. Facturación_Conceptos", "R1-FacturacionConsolidada*.xlsx", "R1 facturación (Excel)", True),
    ("02. Facturacion/01. Facturación_Conceptos", "R1-FacturacionConsolidada*.pdf", "R1 facturación (PDF)", False),
    ("02. Facturacion/02. Valor_Descuentos", "R2-DescuentoCalidad*.xlsx", "R2 descuentos calidad (Excel)", True),
    ("02. Facturacion/02. Valor_Descuentos", "R2-DescuentoCalidad*.pdf", "R2 descuentos calidad (PDF)", False),
    ("02. Facturacion/03. Facturación_Componentes", "FacturacionxComponente*.xlsx", "R3 facturación por componente (Excel)", False),
    ("02. Facturacion/03. Facturación_Componentes", "FacturacionxComponente*.pdf", "R3 facturación por componente (PDF)", False),
    ("02. Facturacion/05. Producción_Residuos", "R5-ResiduosFacturados*.xlsx", "R5 residuos (Excel)", False),
    ("02. Facturacion/05. Producción_Residuos", "R5-ResiduosFacturados*.pdf", "R5 residuos (PDF)", False),
    ("02. Facturacion/06. Inconsistencias_Facturación", "R6-Inconsistencias*.xlsx", "R6 inconsistencias (Excel)", False),
    ("02. Facturacion/06. Inconsistencias_Facturación", "R6-Inconsistencias*.pdf", "R6 inconsistencias (PDF)", False),
    ("02. Facturacion/06. Inconsistencias_Facturación", "PlanoInconsistencias*", "Plano de inconsistencias de cierre", False),
    ("02. Facturacion/11. Facturación_Nuevos", "FacturacionNuevos*.xlsx", "R1.1 facturación nuevos (Excel)", False),
    ("02. Facturacion/11. Facturación_Nuevos", "FacturacionNuevos*.pdf", "R1.1 facturación nuevos (PDF)", False),
    ("02. Facturacion/12. Plano", "PlanoFacturacionAuditoría externaOperadores*", "Plano facturación Auditoría externa operadores", False),
    ("02. Facturacion/Anexo facturacion", "NotasyReliquidaciones*.xlsx", "Notas y reliquidaciones (Excel)", False),
    ("02. Facturacion/Anexo facturacion", "NotasyReliquidaciones*.pdf", "Notas y reliquidaciones (PDF)", False),
    ("02. Facturacion/Anexo facturacion", "R4-BalanceSubsidio*.xlsx", "R4 balance subsidios y contribuciones (Excel)", False),
    ("02. Facturacion/Anexo facturacion", "R4-BalanceSubsidio*.pdf", "R4 balance subsidios y contribuciones (PDF)", False),
    ("02. Facturacion/Anexo facturacion", "ANEXO 6.2.11 DEVOLUCIONES*", "Devoluciones (lo manda Proveedor TI)", False),
    ("02. Facturacion/Anexo facturacion", "Acta comite*", "Acta del comité de facturación conjunta (Cartera)", False),
    ("02. Facturacion/Anexo facturacion", "Comit*", "Presentación del comité (Cartera)", False),
    ("Tablas", "Catastro.xlsx", "Tabla Catastro.xlsx (copia del SharePoint)", True),
    ("Tablas", "Facturaci?n.xlsx", "Tabla Facturación.xlsx (copia del SharePoint)", True),
]

# Al repartir la carpeta _descargas también se reconocen las copias que hace el navegador: "Catastro (1).xlsx"
EXTRA_REPARTO = [
    ("Tablas", "Catastro (*).xlsx"),
    ("Tablas", "Facturaci?n (*).xlsx"),
]

# ---------------------------------------------------------------- muestra para Comercializadora y Comercializadora 2
# Patrón observado en septiembre 2026 (todas las cuentas estaban en el plano con estos filtros):
#   TIPO_FACTURACION = 1 (factura, no nota) · CLASE_FACTURACION = 3 (conjunta) · SUBS_ESTADO = S · SUBS_BASICOS = S
# Comercializadora: ciclos distintos de E-90; una cuenta por clase de uso; cada cuenta en un ciclo distinto.
# Comercializadora 2: ciclo E-90; una cuenta por clase de uso.
CLASES_COMERCIALIZADORA = [  # (etiqueta del correo, clase de uso del plano)
    ("Residencial Estrato 1", "011"),
    ("Residencial Estrato 2", "012"),
    ("Residencial Estrato 3", "013"),
    ("Residencial Estrato 4", "014"),
    ("Residencial Estrato 5", "015"),
    ("Residencial Estrato 6", "016"),
    ("Oficial", "0203"),       # ❓ en sept la cuenta "Oficial" tenía clase 0201 (ver PREGUNTAS)
    ("Comercial", "0201"),
]
CLASES_COMERCIALIZADORA2 = ["011", "012", "013", "014", "015", "016", "0201"]   # ❓ sept: 011 x2, sin 013 (ver PREGUNTAS)

# Cuentas FIJAS (las que se piden mes a mes: agosto y septiembre 2026 usaron las mismas).
# Por defecto la herramienta usa ESTAS; si alguna ya no cumple los filtros en el plano del mes, solo esa se
# reemplaza por otra de la misma clase (y avisa). (etiqueta, clase, cuenta servicio, cuenta Comercializadora / EFC)
MUESTRA_FIJA_COMERCIALIZADORA = [   # (etiqueta, clase, cuenta, cuenta del aliado) — valores de EJEMPLO
    ("Residencial Estrato 1", "011", "70000001", "0000001-1"),
    ("Residencial Estrato 2", "012", "70000002", "0000002-2"),
    ("Residencial Estrato 3", "013", "70000003", "0000003-3"),
    ("Residencial Estrato 4", "014", "70000004", "0000004-4"),
    ("Residencial Estrato 5", "015", "70000005", "0000005-5"),
    ("Residencial Estrato 6", "016", "70000006", "0000006-6"),
    ("Oficial", "0201", "70000007", "0000007-7"),
    ("Comercial", "0201", "70000008", "0000008-8"),
]
MUESTRA_FIJA_COMERCIALIZADORA2 = [   # (clase, cuenta, id del aliado 2) — valores de EJEMPLO
    ("011", "80000001", "EB00000001"), ("012", "80000002", "EB00000002"), ("013", "80000003", "EB00000003"),
    ("014", "80000004", "EB00000004"), ("015", "80000005", "EB00000005"), ("016", "80000006", "EB00000006"),
    ("0201", "80000007", "EB00000007"),
]
CICLO_COMERCIALIZADORA2 = "E-90"

# Comprobantes de entrega Comercializadora: lista fija copiada del correo de septiembre 2026 (❓ ver PREGUNTAS)
CICLOS_COMPROBANTES_COMERCIALIZADORA = [
    ("E-01", "0000000"), ("E-02", "0000000"), ("E-03", "0000000"), ("E-07", "0000000"), ("E-08", "0000000"),
    ("E-09", "0000000"), ("E-10", "0000000"), ("E-11", "0000000"), ("E-12", "0000000"), ("E-13", "0000000"),
    ("E-14", "0000000"), ("E-15", "0000000"), ("E-16", "0000000"), ("E-17", "0000000"), ("E-18", "0000000"),
    ("E-19", "0000000"), ("E-20", "0000000"), ("E-33", "0000000"), ("E-39", "0000000"), ("E-40", "0000000"),
    ("E-59", "0000000"), ("E-75", "0000000"), ("E-76", "0000000"),
]

CORREOS = {
    "comercializadora_para": "contacto@externo.com",
    "comercializadora2_para": "contacto@externo.com; contacto@externo.com; contacto@externo.com",
    "copia": "jefe@empresa.com; gerencia@empresa.com; contacto1@empresa.com",
}
FIRMA = "Analista\nProfesional Comercial Senior"

# Celdas que se llenan igual que en septiembre pero están en duda (se pintan de amarillo con nota)
COLOR_DUDA = "FFFF00"
