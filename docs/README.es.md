# Informe mensual de Auditoría externa: catastro y facturación

![Antes y después del proceso](portada.png)

> **In short (EN):** Python tool that prepares the monthly catastro and billing section of the report a regulated services company sends to an external auditor. It creates the month's folder structure, moves
> each downloaded report to its place by file-name pattern, validates the billing extract against the official report,
> draws a reproducible random sample of invoices to request from the billing partners, and fills the report tables in
> a copy of the shared workbook, highlighting anything that needs a human check. Data and credentials are not included.

---

## Impacto

| Indicador | Resultado |
|---|---|
| Archivos ordenados a mano cada mes | **30+ → 0** |
| Precisión validada con informes reales | **16 de 16 celdas** iguales en dos meses ya entregados |
| Muestra para auditoría | **Reproducible** (semilla guardada) |
| Originales modificados | **0**: se llena una copia |
| Pruebas automáticas | **2** |

## Sirve para cualquier empresa

- Cualquier empresa que entrega un informe mensual a un auditor externo o a la junta
- Áreas financieras que concilian un extracto contra un reporte oficial
- Equipos que arman carpetas mensuales con decenas de descargas

---

## El problema

Cada mes hay que entregar a la Auditoría externa un informe con decenas de reportes del sistema comercial (catastro,
facturación, descuentos, subsidios, planos) y llenar dos libros de tablas con las cifras del mes.

El trabajo era manual de punta a punta:

- descargar más de 30 archivos y **ordenarlos a mano** en una estructura de carpetas fija,
- **copiar cifras** de PDF y Excel a las tablas, celda por celda,
- escoger **a ojo** la muestra de facturas que se pide a las comercializadoras,
- y sin un **control cruzado** que dijera si el plano y el reporte oficial cuadraban.

## La solución

Un menú (`menu.bat`) con opciones en orden. Cada opción deja su resultado y se puede repetir sin dañar lo anterior.

```mermaid
flowchart LR
    A[Descargas sueltas<br/>del sistema] -->|opción 2| B[Carpetas del mes<br/>cada archivo en su lugar]
    B -->|opción 3| C[Validación<br/>plano = reporte R1]
    B -->|opción 4| D[Muestra de facturas<br/>con semilla]
    C -->|opción 5| E[Tablas LLENO<br/>en una copia]
    D --> F[Texto de los correos<br/>a las comercializadoras]
```

| Opción | Qué hace | Reemplaza a |
|---|---|---|
| 1 | Crea la estructura del mes y muestra qué falta | Crear carpetas a mano |
| 2 | Mueve cada archivo descargado a su carpeta por patrón de nombre | Ordenar a mano |
| 3 | Valida el plano contra el reporte oficial (facturas y total) y urbano + rural = total | Sin control |
| 4 | Sortea una cuenta por clase de uso, cada una en un ciclo distinto, y redacta los correos | Escoger a ojo |
| 5 | Llena las tablas de catastro y facturación en una copia; lo dudoso queda en amarillo con nota | Copiar celda por celda |

## Resultados

- **Cifras que salen del reporte, no de la memoria.** Cada celda tiene una regla y su fuente documentadas.
- **Reglas comprobadas con meses ya entregados**: las tablas de desocupados cuadraron 16 de 16 celdas con dos informes reales.
- **Los originales nunca se tocan.** Se llena una copia "LLENO" y la persona pasa la fila del mes al libro compartido.
- **Muestra repetible.** La semilla del sorteo se guarda; se puede volver a sacar la misma muestra.

## Decisiones técnicas que vale la pena mirar

- **Lectura de reportes por su texto**, no por posición de celda (`modulos/lectores.py`): si el reporte agrega una fila,
  la herramienta sigue encontrando "TOTAL GENERAL".
- **Controles dobles**: cada tabla se compara con un segundo reporte (por ejemplo, el R4 de catastro contra el resumen
  de catastro). Si no cuadra, se pinta y se explica.
- **Muestra con restricciones** (`modulos/muestra.py`): solo facturas activas con cobro de facturación conjunta, una por
  clase de uso y sin repetir ciclo.
- **Preguntas abiertas en un archivo aparte**: lo que no se sabe con certeza no se inventa; queda marcado.

## Estructura

```
├── menu.py / menu.bat     menú principal
├── modulos/
│   ├── lectores.py        lee los reportes por su texto
│   ├── tablas.py          llena las copias de las tablas
│   ├── muestra.py         sorteo de la muestra y texto de los correos
│   └── borradores.py      borradores en Outlook
├── tests/                 pruebas unitarias (pytest)
├── config_ejemplo.py      carpetas, patrones de archivos, clases y correos
└── instalar.bat
```

## Cómo usarlo

Requiere Windows con Outlook de escritorio.

1. Copia `config_ejemplo.py` como `config.py` y ajusta carpetas y correos.
2. Ejecuta `instalar.bat` y abre `menu.bat`.
3. Cada mes: 1 → (descargar todo en `_descargas`) → 2 → 1 → 3 → 4 → 5.

Pruebas: `python -m pytest tests`

## Lo que sigue

Completar las tablas que todavía dependen de respuestas del área de facturación y generar los textos del informe.

## Sobre los datos

El repositorio no incluye datos de clientes, bases, planos, plantillas Word, rutas, correos ni credenciales de la empresa.
Los nombres de personas, empresas aliadas, sistemas internos y lugares se reemplazaron por roles o nombres genéricos
(`Regional A`, `Comercializadora`, `SISCOM`, `jefe@empresa.com`). Las cuentas y números que aparecen en el código y en las
pruebas son inventados.

---

**Andrés Felipe Galvis** · Ingeniero industrial · Analista de datos y automatización de procesos
[GitHub](https://github.com/afgalvis29)