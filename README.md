# Logistics Route Sheet Parser & Automated Box Counter

Aplicación en Python para automatizar la extracción de tablas desde hojas de ruta logísticas en formato PDF, consolidar inventarios por agencia de carga y exportar reportes ejecutivos en **Excel** y **PDF**.

*(Python automation tool to extract tabular data from PDF logistics route sheets, aggregate cargo volumes by shipping agency, and export formatted Excel and PDF reports).*

## Funcionalidades / Key Features
* **Extracción automatizada desde PDF:** Lectura de tablas multipágina y limpieza de registros con `pdfplumber` y `Pandas`.
* **Consolidación operativa:** Agrupación automática por agencia de carga y cálculo de totales por tipo de embalaje (`OCT`, `QB`, `HB`, `FULLES`), filtrando filas duplicadas de subtotales.
* **Generación de reportes listos para auditoría:** Exportación simultánea a hoja de cálculo estructurada (`.xlsx` vía `openpyxl`) y documento resumen formateado (`.pdf` vía `ReportLab`).

## Tecnologías / Tech Stack
* **Python 3** | `Pandas` | `pdfplumber` | `openpyxl` | `ReportLab`

*Nota / Note: Por confidencialidad comercial, no se incluyen hojas de ruta reales ni datos de clientes en este repositorio.*
