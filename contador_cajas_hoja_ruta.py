import os
import pdfplumber
import pandas as pd
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_CENTER

# 1. RUTA RELATIVA DEL ARCHIVO PDF DE ENTRADA Y CARPETA DE SALIDA
pdf_path = "data/hoja_ruta_ejemplo.pdf"
output_dir = "output"
os.makedirs(output_dir, exist_ok=True)

datos_tabla = []

print("Leyendo el archivo PDF...")
with pdfplumber.open(pdf_path) as pdf:
    for pagina in pdf.pages:
        tablas = pagina.extract_tables()
        for tabla in tablas:
            for fila in tabla:
                # Validar que la fila no esté vacía
                if fila and any(celda is not None for celda in fila):
                    datos_tabla.append(fila)

# 2. DEFINIR COLUMNAS Y CREAR DATAFRAME
columnas = [
    "FACT", "CONSIGNATARIO", "AGENCIA_CARGA", "CUARTO_FRIO",
    "PIEZAS", "OCT", "SB", "QB", "HB", "FB", "FULLES"
]
# Tomar datos saltando la fila de encabezados
df = pd.DataFrame(datos_tabla[1:], columns=columnas)

# Limpiar saltos de línea en el texto de las agencias
df["AGENCIA_CARGA"] = df["AGENCIA_CARGA"].str.replace("\n", " ").str.strip()

# Eliminar filas de totales previos para evitar duplicar sumas
df = df[~df["AGENCIA_CARGA"].str.contains("TOTAL", case=False, na=False)]

# 3. CONVERTIR COLUMNAS NUMÉRICAS
columnas_numericas = ["OCT", "QB", "HB", "FULLES"]
for col in columnas_numericas:
    df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(float)

# 4. CALCULAR TOTALES GENERALES
total_oct = df["OCT"].sum()
total_qb = df["QB"].sum()
total_hb = df["HB"].sum()
total_fulles = df["FULLES"].sum()

# 5. AGRUPAR POR AGENCIA DE CARGA Y AGREGAR FILA DE TOTALES
reporte_agencias = (
    df.groupby("AGENCIA_CARGA")[["OCT", "QB", "HB", "FULLES"]].sum().reset_index()
)

fila_total = pd.DataFrame({
    "AGENCIA_CARGA": ["TOTAL GENERAL"],
    "OCT": [total_oct],
    "QB": [total_qb],
    "HB": [total_hb],
    "FULLES": [total_fulles],
})
reporte_agencias_con_total = pd.concat(
    [reporte_agencias, fila_total], ignore_index=True
)

# 6. MOSTRAR RESULTADOS EN CONSOLA
print("\n" + "=" * 40)
print(" RESUMEN DE ENVIOS - REPORTE MENSUAL")
print("=" * 40)
print(f"Total Cajas OCT : {int(total_oct)}")
print(f"Total Cajas QB  : {int(total_qb)}")
print(f"Total Cajas HB  : {int(total_hb)}")
print(f"Total FULLES    : {total_fulles}")
print("=" * 40)
print("\n=== DESGLOSE POR AGENCIA DE CARGA ===")
print(reporte_agencias_con_total.to_string(index=False))

# 7. EXPORTAR AUTOMÁTICAMENTE A EXCEL
excel_output = os.path.join(output_dir, "Reporte_Consolidado_Cajas.xlsx")

resumen_texto = [
    "========================================",
    " RESUMEN DE ENVIOS - REPORTE MENSUAL",
    "========================================",
    f"Total Cajas OCT : {int(total_oct)}",
    f"Total Cajas QB  : {int(total_qb)}",
    f"Total Cajas HB  : {int(total_hb)}",
    f"Total FULLES    : {total_fulles}",
    "========================================",
    "",
    "=== DESGLOSE POR AGENCIA DE CARGA ===",
]
df_resumen_vacio = pd.DataFrame({"REPORTE GENERAL": resumen_texto})

with pd.ExcelWriter(excel_output, engine="openpyxl") as writer:
    df_resumen_vacio.to_excel(writer, sheet_name="Reporte Completo", index=False)
    reporte_agencias_con_total.to_excel(
        writer, sheet_name="Reporte Completo", startrow=12, index=False
    )

print(f"\nArchivo Excel estructurado creado en: '{excel_output}'")

# 8. EXPORTAR AUTOMÁTICAMENTE A PDF
pdf_output = os.path.join(output_dir, "Resumen_Consolidado_Cajas.pdf")

doc = SimpleDocTemplate(
    pdf_output,
    pagesize=letter,
    rightMargin=40,
    leftMargin=40,
    topMargin=40,
    bottomMargin=40,
)
historia = []

estilo_consola_centrado = ParagraphStyle(
    "EstiloConsolaCentrado",
    fontName="Courier",
    fontSize=10,
    leading=14,
    textColor="black",
    alignment=TA_CENTER,
)

texto_consola_completo = (
    "<center>"
    "========================================<br/>"
    " RESUMEN DE ENVIOS - REPORTE MENSUAL<br/>"
    "========================================<br/>"
    f"Total Cajas OCT : {int(total_oct)}<br/>"
    f"Total Cajas QB  : {int(total_qb)}<br/>"
    f"Total Cajas HB  : {int(total_hb)}<br/>"
    f"Total FULLES    : {total_fulles}<br/>"
    "========================================<br/><br/>"
    "=== DESGLOSE POR AGENCIA DE CARGA ===<br/>"
    "</center>"
)

tabla_string = reporte_agencias_con_total.to_string(index=False)

texto_tabla_formateado = ""
for linea in tabla_string.split("\n"):
    texto_tabla_formateado += f"<center>{linea.replace(' ', '&nbsp;')}</center><br/>"

contenido_pdf = texto_consola_completo + texto_tabla_formateado
historia.append(Paragraph(contenido_pdf, estilo_consola_centrado))

doc.build(historia)
print(f"Archivo PDF generado en: '{pdf_output}'")
