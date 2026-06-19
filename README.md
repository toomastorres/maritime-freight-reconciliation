# ⚓ Conciliador Marítimo de Fletes — Excel/VBA + Python

> Sistema en Excel con macros que **registra todas las facturas de flete** que emite la casa
> matriz a la agencia y las **concilia contra lo efectivamente cobrado** localmente, para
> controlar los fondos en las cuentas bancarias de la agencia y generar la **rendición** por
> buque hacia las oficinas centrales.

![VBA](https://img.shields.io/badge/Excel-VBA-217346?logo=microsoftexcel&logoColor=white)
![Python](https://img.shields.io/badge/Setup-Python-3776AB?logo=python&logoColor=white)
![License](https://img.shields.io/badge/License-MIT-green)

> ℹ️ Versión **anonimizada para portafolio**: se publica el **código VBA**, los **scripts de
> armado del libro** y la **documentación de reglas**. Los libros `.xlsm` y los `.xlsx` con
> facturas reales **no** se incluyen; razones sociales y números de ejemplo fueron reemplazados.

![Vista previa del dashboard](docs/preview.svg)

---

## El problema

La casa matriz factura cientos de fletes por viaje de buque; la agencia los cobra localmente
y debe **rendir cuentas** de cada peso/dólar: qué se facturó, qué se cobró, qué quedó pendiente,
qué fue trasbordo y cuánta **diferencia de cambio (ROE)** hubo entre la cotización de la matriz
y la de la agencia. Hacerlo a mano sobre decenas de planillas es lento y propenso a error. Este
sistema automatiza la **ingesta, conciliación, detección de trasbordos, motor de ROE y rendición**.

## Arquitectura

Libro Excel con varias hojas (Dashboard, Base Maestra, Base Cobrados, Base Fletes, Análisis,
Registro de Cerrados, Log) y un conjunto de **módulos VBA** por responsabilidad. Los scripts
**Python** (`tools/`) arman el libro vacío y sus hojas/tablas desde cero — así el repo no
necesita versionar binarios `.xlsm`.

```mermaid
flowchart TD
    XLSX[XLSX de la casa matriz] --> IMP[modImportFacturas / modImportFletes]
    COB[Cobranzas locales] --> IMPC[modImportCobrados]
    IMP --> TRA[modTrasbordo<br/>directo vs trasbordo]
    IMP --> CONC[modConciliacion<br/>match FC/NC por Shipment#]
    IMPC --> CONC
    CONC --> ROE[Motor ROE<br/>A FAVOR MATRIZ / NUESTRO]
    ROE --> REN[modRendicion + modCierreViaje]
    REN --> OUT[Rendición por buque + Historial]
```

## Módulos VBA

| Módulo | Rol |
|---|---|
| [`modConfig.bas`](vba/modConfig.bas) | Constantes, rutas relativas, nombres de hojas/tablas, tolerancias |
| [`modUtilidades.bas`](vba/modUtilidades.bas) | Helpers: parseo de nombre de archivo, fechas, formato |
| [`modImportFacturas.bas`](vba/modImportFacturas.bas) | Ingesta de facturas de la matriz (XLSX) |
| [`modImportFletes.bas`](vba/modImportFletes.bas) | Ingesta de la base de fletes |
| [`modImportCobrados.bas`](vba/modImportCobrados.bas) | Ingesta de lo cobrado localmente |
| [`modTrasbordo.bas`](vba/modTrasbordo.bas) | Asignación de buque directo vs detección de trasbordo |
| [`modConciliacion.bas`](vba/modConciliacion.bas) | Match FC/NC por Shipment#, estados y disputas |
| [`modAnalisisCobrados.bas`](vba/modAnalisisCobrados.bas) | Análisis facturado vs cobrado, motor de ROE |
| [`modRendicion.bas`](vba/modRendicion.bas) | Generación de la rendición por buque |
| [`modCierreViaje.bas`](vba/modCierreViaje.bas) | Cierre de viaje, purga a Historial, late arrivals |

Reglas de negocio completas: **[docs/REGLAS_DE_NEGOCIO.md](docs/REGLAS_DE_NEGOCIO.md)**.

## Cómo armarlo

```bash
# 1) Generar el libro vacío con sus hojas y tablas
python tools/setup_workbook_v2.py
python tools/setup_fletes_sheets.py
python tools/setup_dashboard.py
```

Luego, en el editor de VBA (Alt+F11), importar los `.bas` de `vba/` en el orden:
`modConfig → modUtilidades → modImport* → modTrasbordo → modConciliacion →
modAnalisisCobrados → modRendicion → modCierreViaje`.

## Stack

Excel · VBA · Python (`openpyxl` para armar el libro) · diseño por módulos con responsabilidades
separadas y reglas de negocio documentadas.

## ♻️ ¿A quién le sirve / cómo reutilizarlo?

Referencia para **conciliar facturas contra cobranzas en Excel/VBA** con reglas de negocio claras
(matching por ID, estados, diferencia de cambio). Para adaptarlo: armá el libro con los scripts de `tools/`,
importá los módulos de `vba/` y ajustá `modConfig.bas` (hojas, tablas, tolerancias) a tu caso. Las reglas
están documentadas en [docs/REGLAS_DE_NEGOCIO.md](docs/REGLAS_DE_NEGOCIO.md).
