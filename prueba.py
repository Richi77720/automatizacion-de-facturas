import os
import re
import pdfplumber
import pandas as pd
import pytesseract
from tkinter import Tk, filedialog
from openpyxl import load_workbook, Workbook
from PIL import Image

# Intentar importar pdf2image, si no está disponible, marcar como False
try:
    from pdf2image import convert_from_path
    PDF2IMAGE_AVAILABLE = True
except ImportError:
    PDF2IMAGE_AVAILABLE = False


# =====================================
# CONFIGURACIÓN
# =====================================

ARCHIVO_EXCEL = "CONTABILIDAD MES ENERO.xlsx"


# =====================================
# OCR PARA IMÁGENES
# =====================================

def extraer_texto_imagen(ruta_imagen, lang="spa"):
    try:
        if not os.path.exists(ruta_imagen):
            raise FileNotFoundError(f"Archivo no encontrado: {ruta_imagen}")
        imagen = Image.open(ruta_imagen)
        texto = pytesseract.image_to_string(
            imagen,
            lang=lang
        )
        return texto
    except Exception as e:
        raise RuntimeError(f"Error en OCR de imagen: {e}")


# =====================================
# EXTRAER TEXTO PDF
# =====================================

def extraer_texto_pdf(ruta_pdf):
    try:
        if not os.path.exists(ruta_pdf):
            raise FileNotFoundError(f"Archivo PDF no encontrado: {ruta_pdf}")
        texto = ""
        with pdfplumber.open(ruta_pdf) as pdf:
            for pagina in pdf.pages:
                texto_pagina = pagina.extract_text()
                if texto_pagina:
                    texto += texto_pagina + "\n"
        return texto
    except Exception as e:
        raise RuntimeError(f"Error extrayendo texto del PDF: {e}")


# =====================================
# PDF ESCANEADO
# =====================================

def extraer_texto_pdf_ocr(ruta_pdf):
    try:
        if not PDF2IMAGE_AVAILABLE:
            raise ImportError(
                "La librería 'pdf2image' no está instalada. No se puede procesar PDFs escaneados.")
        if not os.path.exists(ruta_pdf):
            raise FileNotFoundError(f"Archivo PDF no encontrado: {ruta_pdf}")
        texto = ""
        paginas = convert_from_path(ruta_pdf)
        for pagina in paginas:
            texto += pytesseract.image_to_string(
                pagina,
                lang="spa"
            )
        return texto
    except Exception as e:
        raise RuntimeError(f"Error en OCR del PDF escaneado: {e}")


# =====================================
# EXTRAER DATOS
# =====================================

def extraer_datos_factura(texto):
    numero_factura = re.search(
        r'(?:Factura|Factura No|No\. Factura)[\s:#-]*(\w+)',
        texto,
        re.IGNORECASE
    )

    fecha = re.search(
        r'(\d{2}[/-]\d{2}[/-]\d{4}|\d{4}[/-]\d{2}[/-]\d{2})',
        texto
    )

    nit = re.search(
        r'NIT[\s:]*([\d\.\-]+)',
        texto,
        re.IGNORECASE
    )

    cliente = re.search(
        r'Cliente[\s:]+(.+)',
        texto,
        re.IGNORECASE
    )

    total = re.search(
        r'(?:TOTAL A PAGAR|TOTAL)\s*[:$ ]*\s*([\d\.,]+)',
        texto,
        re.IGNORECASE
    )

    return {
        "Factura": numero_factura.group(1) if numero_factura else "",
        "Fecha": fecha.group(1) if fecha else "",
        "Cliente": cliente.group(1).strip() if cliente else "",
        "NIT": nit.group(1) if nit else "",
        "Total": total.group(1) if total else ""
    }


# =====================================
# GUARDAR EXCEL
# =====================================

def guardar_en_excel(datos):
    try:
        # Si el archivo existe, lo cargamos; si no, lo creamos
        if os.path.exists(ARCHIVO_EXCEL):
            wb = load_workbook(ARCHIVO_EXCEL)
        else:
            wb = Workbook()
            # Eliminar la hoja por defecto
            if "Sheet" in wb.sheetnames:
                del wb["Sheet"]
            ws = wb.create_sheet("VENTAS")
            # Agregar encabezados
            ws["A1"] = "Fecha"
            ws["B1"] = "Cliente"
            ws["G1"] = "Factura"
            ws["O1"] = "Total"

        # Verificar si la hoja VENTAS existe
        if "VENTAS" not in wb.sheetnames:
            ws = wb.create_sheet("VENTAS")
            # Agregar encabezados
            ws["A1"] = "Fecha"
            ws["B1"] = "Cliente"
            ws["G1"] = "Factura"
            ws["O1"] = "Total"
        else:
            ws = wb["VENTAS"]

        # Buscar la siguiente fila vacía
        fila = ws.max_row + 1

        # Escribir los datos en la fila siguiente
        ws[f"A{fila}"] = datos["Fecha"]
        ws[f"B{fila}"] = datos["Cliente"]
        ws[f"G{fila}"] = datos["Factura"]
        ws[f"O{fila}"] = datos["Total"]

        # Guardar los cambios en el archivo Excel
        wb.save(ARCHIVO_EXCEL)
        print(f"Datos guardados correctamente en {ARCHIVO_EXCEL}")
    except Exception as e:
        raise RuntimeError(f"Error guardando en Excel: {e}")


# =====================================
# PROCESAR PDF
# =====================================

def procesar_pdf(ruta_pdf):
    print(f"\nProcesando PDF: {ruta_pdf}")
    try:
        texto = extraer_texto_pdf(ruta_pdf)

        # Si no encuentra texto y pdf2image está disponible, usa OCR
        if len(texto.strip()) < 50:
            if PDF2IMAGE_AVAILABLE:
                print("PDF escaneado detectado. Ejecutando OCR...")
                texto = extraer_texto_pdf_ocr(ruta_pdf)
            else:
                print(
                    "PDF escaneado detectado, pero 'pdf2image' no está instalado. Saltando este PDF.")
                print("Instálalo con: pip install pdf2image")
                return

        datos = extraer_datos_factura(texto)
        print("Datos extraídos:", datos)
        guardar_en_excel(datos)

    except Exception as e:
        print(f"Error procesando {ruta_pdf}: {e}")


# =====================================
# PROCESAR IMAGEN
# =====================================

def procesar_imagen(ruta_imagen):
    print(f"\nProcesando imagen: {ruta_imagen}")
    try:
        texto = extraer_texto_imagen(ruta_imagen)
        datos = extraer_datos_factura(texto)
        print("Datos extraídos:", datos)
        guardar_en_excel(datos)
    except Exception as e:
        print(f"Error procesando {ruta_imagen}: {e}")


# =====================================
# PROCESAR ARCHIVOS SELECCIONADOS
# =====================================

def procesar_archivos_seleccionados(archivos):
    if not archivos:
        print("No se seleccionaron archivos.")
        return

    for archivo in archivos:
        try:
            if archivo.lower().endswith(".pdf"):
                procesar_pdf(archivo)
            elif archivo.lower().endswith((".jpg", ".jpeg", ".png")):
                procesar_imagen(archivo)
            else:
                print(f"Ignorando archivo: {archivo} (formato no compatible)")
        except Exception as e:
            print(f"Error procesando {archivo}: {e}")

    print("\nProceso finalizado.")
    print(f"Datos guardados en {ARCHIVO_EXCEL}")


# =====================================
# PROCESAR CARPETA COMPLETA
# =====================================

def procesar_carpeta(carpeta):
    if not os.path.exists(carpeta):
        os.makedirs(carpeta)
        print(
            f"Carpeta '{carpeta}' creada. Coloca tus facturas en esta carpeta.")
        return

    archivos = os.listdir(carpeta)

    if not archivos:
        print(
            f"No hay archivos para procesar en la carpeta '{carpeta}'.")
        return

    for archivo in archivos:
        ruta = os.path.join(carpeta, archivo)

        try:
            if archivo.lower().endswith(".pdf"):
                procesar_pdf(ruta)
            elif archivo.lower().endswith((".jpg", ".jpeg", ".png")):
                procesar_imagen(ruta)
            else:
                print(f"Ignorando archivo: {archivo} (formato no compatible)")

        except Exception as e:
            print(f"Error procesando {archivo}: {e}")

    print("\nProceso finalizado.")
    print(f"Datos guardados en {ARCHIVO_EXCEL}")


# =====================================
# MAIN
# =====================================

if __name__ == "__main__":
    # Ocultar ventana principal de tkinter
    root = Tk()
    root.withdraw()

    # Preguntar al usuario si quiere usar carpeta o seleccionar archivos
    opcion = input(
        "¿Qué deseas hacer?\n1. Procesar carpeta (FACTURAS)\n2. Seleccionar archivos manualmente\nElije una opción (1 o 2): ")

    if opcion == "1":
        procesar_carpeta("FACTURAS")
    elif opcion == "2":
        # Seleccionar archivos
        archivos = filedialog.askopenfilenames(
            title="Selecciona las facturas",
            filetypes=[
                ("Facturas", "*.pdf *.jpg *.jpeg *.png")
            ]
        )
        procesar_archivos_seleccionados(archivos)
    else:
        print("Opción inválida.")
