# Stock Report — Qué pedir y qué liquidar en un solo comando
[![CI](https://github.com/serg-es-sh/stock-report/actions/workflows/ci.yml/badge.svg)](https://github.com/serg-es-sh/stock-report/actions/workflows/ci.yml)
![Python 3.11](https://img.shields.io/badge/python-3.11-blue.svg)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

> [Read in English](README.en.md)

Automatización ligera en Python que sustituye ~2 horas manuales de cruces en Excel cada lunes por un informe accionable en **~2 segundos**. ABC/XYZ es el motor interno; el responsable de negocio recibe directamente listas de decisión: **Reponer ya**, **Liquidar** y **Calidad de datos**.

> *Nota: los datos de ejemplo corresponden a la empresa ficticia «Suministros Atlántico» y se generan de forma determinista con `generate_data.py`.*

## Antes y después

| Exportaciones «sucias» del ERP (`data/`) | Resumen ejecutivo (`out/`) |
| --- | --- |
| ![Antes](docs/antes.png) | ![Después](docs/despues.png) |

### Acción directa: hoja «Reponer ya»

El resultado clave para el responsable de compras cada lunes: artículos ordenados por urgencia con su **Cantidad a pedir** y proveedor listos para cursar el pedido.

![Hoja Reponer ya con Cantidad a pedir](docs/reponer.png)

## Qué hace el pipeline

1. **Ingesta y limpieza (`loader.py`, `quality.py`):** lee ventas CSV (`;`, coma decimal, `latin-1`), stock XLSX (cabecera desplazada, celdas combinadas, «12 uds», múltiples ubicaciones) y tarifas multi-hoja («3,45 €», duplicados, tildes inconsistentes).
2. **Auditoría transparente:** cada fila leída, corregida, con formato convertido o descartada queda registrada con ejemplos de SKU en la hoja **Calidad de datos**.
3. **Analítica (`analytics.py`):** clasificación ABC/XYZ, margen bruto, cobertura en días (ventana de 90 días), punto de pedido con stock de seguridad por clase XYZ, cantidad sugerida de pedido, stock muerto y sobrestock. El mes en curso se marca como incompleto en los gráficos y XYZ se calcula solo con meses completos (un mes a medias parecería una caída de demanda).
4. **Entrega (`excel_builder.py`, `notifier.py`):** genera `stock_report_AAAA-MM-DD.xlsx` (5 hojas sin fórmulas, listo para Excel, LibreOffice e impresión en A4 horizontal), resumen gráfico en PNG y envío opcional por Telegram o correo SMTP.

## Inicio rápido

```bash
python -m venv .venv
# Linux / macOS:
source .venv/bin/activate
# Windows (PowerShell):
.\.venv\Scripts\Activate.ps1

pip install -r requirements.txt
python generate_data.py
python -m stock_report
```

Opciones útiles del CLI:

```bash
python -m stock_report --locale en
python -m stock_report --input data/ --out out/ --date 2026-12-18
python -m stock_report --send telegram   # o email / both (requiere .env)
```

Pruebas automáticas:

```bash
python -m pytest
```

## Rendimiento

- **2 horas manuales → ~2 segundos** (medido en ~20 000 líneas de ventas y 300 SKU).
- Resultado 100% reproducible con el mismo `seed` en `config/generator.yaml`.

## Configuración y notificaciones

- `config/settings.yaml`: idioma por defecto (`es` o `en`), umbrales ABC/XYZ, días de cobertura, stock de seguridad y rutas.
- `config/mapping.yaml`: nombres de columnas, codificación, separador y hojas del proveedor.
- `config/generator.yaml`: datos sintéticos de demostración: catálogo, facturación, perfiles de demanda y **calendario de facturación** (`calendar.workdays` y `calendar.holidays`). Por defecto, días laborables de lunes a viernes y festivos nacionales de España. Para otro país o región, sustituye la lista: fechas fijas como `"MM-DD"` y móviles (Semana Santa, fiestas locales) como `"YYYY-MM-DD"`.
- `locales/es.yaml` y `locales/en.yaml`: textos de interfaz, hojas de Excel, cabeceras, meses y mensajes.
- `.env`: copia `.env.example` a `.env` para configurar Telegram (`TELEGRAM_BOT_TOKEN`, `TELEGRAM_CHAT_ID`) o SMTP. Nunca subas `.env` al repositorio.

## Ejecución programada

**Linux / macOS (`cron`, todos los lunes a las 07:30):**

```cron
30 7 * * 1 cd /ruta/a/stock-report && /ruta/a/stock-report/.venv/bin/python -m stock_report --send telegram >> /ruta/a/stock-report/cron.log 2>&1
```

**Windows (Programador de tareas / Task Scheduler):**

1. Crea una tarea básica con desencadenador semanal (lunes, 07:30).
2. Acción: **Iniciar un programa**.
3. Programa: `D:\ruta\a\stock-report\.venv\Scripts\python.exe`
4. Argumentos: `-m stock_report --send telegram`
5. Iniciar en: `D:\ruta\a\stock-report`

## Cómo adaptarlo a tu ERP

1. Exporta tus archivos de ventas, stock y tarifas de proveedores a `data/`.
2. Ajusta nombres de columnas, separador, codificación y fila de cabecera en `config/mapping.yaml` (sin tocar código Python).
3. Define tus umbrales de cobertura, stock de seguridad y días de stock muerto en `config/settings.yaml`.
4. Si tu ERP usa códigos alfanuméricos sin ceros a la izquierda, establece `sku.pad_length: null`.
5. Si necesitas integración directa por API/SQL o reglas de compra por lotes mínimos, se puede ampliar fácilmente sobre `loader.py` y `analytics.py`.