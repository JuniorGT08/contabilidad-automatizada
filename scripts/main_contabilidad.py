import re
import time
import fitz
from pathlib import Path
from urllib.parse import unquote
from openpyxl import load_workbook

RUTA_EXCEL = r"D:\jgutierrez\OneDrive - Apparka\CONTABILIDAD_REGISTROS 1.xlsx"

CARPETA_PDFS_FORMS = Path(
    r"D:\jgutierrez\OneDrive - Apparka\Aplicaciones\Microsoft Forms\CONTABILIDAD_REGISTROS\Pregunta"
)

COLUMNAS_REQUERIDAS = [
    "Factura en formato PDF",
    "DESCRIPCION_PDF",
    "FECHA_EMISION_PDF",
    "TOTAL_PDF",
    "ESTADO_PROCESO"
]


def normalizar(texto):
    return str(texto).strip().upper()


def buscar_pdf_local(link_pdf):
    nombre_pdf = unquote(str(link_pdf).split("/")[-1])
    ruta_pdf = CARPETA_PDFS_FORMS / nombre_pdf

    if ruta_pdf.exists():
        return ruta_pdf

    return None


def extraer_datos_pdf(ruta_pdf):
    doc = fitz.open(ruta_pdf)
    texto = ""

    for pagina in doc:
        texto += pagina.get_text()

    doc.close()

    lineas = [x.strip() for x in texto.splitlines() if x.strip()]

    descripcion = ""
    fecha = ""
    total = ""

    # FECHA
    for i, linea in enumerate(lineas):
        if "FECHA EMISIÓN" in normalizar(linea) or "FECHA EMISION" in normalizar(linea):
            bloque = " ".join(lineas[i:i + 5])
            match = re.search(r"\d{2}/\d{2}/\d{4}", bloque)
            if match:
                fecha = match.group()
            break

    # DESCRIPCIÓN
    for i, linea in enumerate(lineas):
        if normalizar(linea) in ["DESCRIPCIÓN", "DESCRIPCION"]:
            bloque = lineas[i + 1:i + 25]

            for valor in bloque:
                limpio = normalizar(valor)

                ignorar = [
                    "CANT.", "CANT", "UM", "U.M.", "CÓD.", "COD.", "CÓDIGO",
                    "V/U", "P/U", "IMPORTE", "ZZ", "NIU", "UNIDAD",
                    "DESCRIPCION", "DESCRIPCIÓN"
                ]

                if limpio in ignorar:
                    continue

                if re.match(r"^\d+(\.\d+)?$", limpio):
                    continue

                if re.search(r"\d+\s*HRS|HRS|MIN", limpio):
                    continue

                descripcion = valor.strip()
                break

            break

    # TOTAL
    for i, linea in enumerate(lineas):
        if normalizar(linea) == "TOTAL":
            moneda = lineas[i + 1] if i + 1 < len(lineas) else ""
            importe = lineas[i + 2] if i + 2 < len(lineas) else ""
            total = f"{moneda} {importe}".strip()
            break

    return descripcion, fecha, total


print("Leyendo Excel sin modificar estructura...")
time.sleep(2)

wb = load_workbook(RUTA_EXCEL)
ws = wb.active

# Leer encabezados de la fila 1
headers = {}

for col in range(1, ws.max_column + 1):
    valor = ws.cell(row=1, column=col).value
    if valor:
        headers[str(valor).strip()] = col

# Validar columnas
faltantes = [col for col in COLUMNAS_REQUERIDAS if col not in headers]

if faltantes:
    print("FALTAN COLUMNAS EN EL EXCEL:")
    for col in faltantes:
        print("-", col)
    print("No se modificó el archivo.")
    raise SystemExit

col_pdf = headers["Factura en formato PDF"]
col_desc = headers["DESCRIPCION_PDF"]
col_fecha = headers["FECHA_EMISION_PDF"]
col_total = headers["TOTAL_PDF"]
col_estado = headers["ESTADO_PROCESO"]

for fila in range(2, ws.max_row + 1):

    estado = ws.cell(row=fila, column=col_estado).value

    if normalizar(estado) == "PROCESADO":
        continue

    link_pdf = ws.cell(row=fila, column=col_pdf).value

    if not link_pdf:
        ws.cell(row=fila, column=col_estado).value = "SIN LINK PDF"
        continue

    try:
        print(f"Procesando fila {fila}...")

        ruta_pdf = buscar_pdf_local(link_pdf)

        if ruta_pdf is None:
            ws.cell(row=fila, column=col_estado).value = "PDF NO ENCONTRADO"
            print("PDF NO ENCONTRADO")
            continue

        descripcion, fecha, total = extraer_datos_pdf(ruta_pdf)

        ws.cell(row=fila, column=col_desc).value = descripcion
        ws.cell(row=fila, column=col_fecha).value = fecha
        ws.cell(row=fila, column=col_total).value = total
        ws.cell(row=fila, column=col_estado).value = "PROCESADO"

        print("PDF:", ruta_pdf.name)
        print("DESCRIPCIÓN:", descripcion)
        print("FECHA:", fecha)
        print("TOTAL:", total)

    except Exception as e:
        ws.cell(row=fila, column=col_estado).value = f"ERROR: {e}"
        print("ERROR:", e)

wb.save(RUTA_EXCEL)
wb.close()

print("Proceso finalizado sin modificar estructura.")