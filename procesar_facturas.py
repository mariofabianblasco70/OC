import os
import re
import sys
from datetime import datetime
from pathlib import Path

from PIL import Image
import pytesseract
from openpyxl import Workbook, load_workbook

CARPETA_FACTURAS = Path("facturas")
CARPETA_PLANILLAS = Path("planillas")
PLANILLA_SALIDA = CARPETA_PLANILLAS / "facturas.xlsx"
EXTENSIONES = {".png", ".jpg", ".jpeg", ".bmp", ".tiff", ".tif", ".webp"}

pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
os.environ["TESSDATA_PREFIX"] = os.path.join(os.environ["USERPROFILE"], ".tesseract", "tessdata")


def extraer_datos(texto):
    fecha = ""
    importe = ""
    forma_pago = ""
    comercio = ""

    lineas = [l.strip() for l in texto.split("\n") if l.strip()]

    # --- MERCHANT: first meaningful name line ---
    for l in lineas:
        if not any(k in l.upper() for k in ("DE ", "CUIT", "IVA", "FACTURA", "TICKET", "BOLETA",
                                              "RESP", "DOMICILIO", "FECHA", "HORA", "CONSUMIDOR",
                                              "COND.", "ING.", "INICIO", "PAGOS", "CANT")):
            comercio = l
            break

    # --- DATE: prefer line with "Fecha:" ---
    for l in lineas:
        m = re.search(r"fecha\s*:?\s*(\d{2}[/\-]\d{2}[/\-]\d{2,4})", l, re.IGNORECASE)
        if m:
            fecha = m.group(1).replace("-", "/")
            break
    if not fecha:
        for l in lineas:
            m = re.search(r"\b(\d{2}[/\-]\d{2}[/\-]\d{4})\b", l)
            if m:
                fecha = m.group(1).replace("-", "/")
                break

    # --- AMOUNT: prefer "Importe Total" or "Total" line ---
    for l in lineas:
        m = re.search(r"(?:importe\s*total|total\s*\$?|total\s+pagado)\s*:?\s*\$?\s*([\d.,]+)", l, re.IGNORECASE)
        if m:
            importe = m.group(1)
            break
    if not importe:
        for l in lineas:
            m = re.search(r"(?:total|importe)\s*[:$]?\s*\$?\s*([\d.,]+)", l, re.IGNORECASE)
            if m:
                importe = m.group(1)
                break
    if not importe:
        for l in lineas:
            m = re.search(r"\$\s*([\d.,]+)", l)
            if m:
                importe = m.group(1)
                break

    # --- PAYMENT METHOD (with fuzzy OCR) ---
    metodos = {
        "EFECTIVO": "Efectivo",
        "ELECIVO": "Efectivo",
        "EFECTIVO": "Efectivo",
        "TARJETA DE CREDITO": "Tarjeta de Crédito",
        "TARJETA DE DÉBITO": "Tarjeta de Débito",
        "TARJETA DE DEBITO": "Tarjeta de Débito",
        "TARJETA CREDITO": "Tarjeta de Crédito",
        "TARJETA DEBITO": "Tarjeta de Débito",
        "CREDITO": "Tarjeta de Crédito",
        "DEBITO": "Tarjeta de Débito",
        "MERCADO PAGO": "Mercado Pago",
        "MERCADOPAGO": "Mercado Pago",
        "TRANSFERENCIA": "Transferencia",
        "CHEQUE": "Cheque",
        "CUENTA DNI": "Cuenta DNI",
        "CUENTADNI": "Cuenta DNI",
    }
    # fuzzy: normalize common OCR misreads
    texto_normalizado = texto.upper().replace("ELECIVO", "EFECTIVO")
    for clave, valor in metodos.items():
        if clave in texto_normalizado:
            forma_pago = valor
            break

    return comercio, fecha, importe, forma_pago


def procesar_imagen(ruta):
    try:
        img = Image.open(ruta)
        texto = pytesseract.image_to_string(img, lang="spa")
        comercio, fecha, importe, forma_pago = extraer_datos(texto)
        return {
            "archivo": ruta.name,
            "comercio": comercio,
            "fecha": fecha,
            "importe": importe,
            "forma_pago": forma_pago,
        }
    except Exception as e:
        print(f"  Error procesando {ruta.name}: {e}")
        return None


def main():
    if not CARPETA_FACTURAS.exists():
        print(f"Creando carpeta: {CARPETA_FACTURAS}")
        CARPETA_FACTURAS.mkdir(parents=True)
    CARPETA_PLANILLAS.mkdir(parents=True, exist_ok=True)

    imagenes = sorted([f for f in CARPETA_FACTURAS.iterdir() if f.suffix.lower() in EXTENSIONES])
    if not imagenes:
        print(f"No se encontraron imágenes en '{CARPETA_FACTURAS}/'")
        print("Colocá allí tus facturas/recibos en formato imagen y ejecutá de nuevo.")
        return

    print(f"Procesando {len(imagenes)} archivo(s)...\n")
    resultados = []
    for img in imagenes:
        print(f"  Leyendo: {img.name}")
        r = procesar_imagen(img)
        if r:
            resultados.append(r)

    if not resultados:
        print("\nNo se pudo extraer datos de ningún archivo.")
        return

    # --- WRITE EXCEL ---
    if PLANILLA_SALIDA.exists():
        wb = load_workbook(PLANILLA_SALIDA)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Facturas"
        ws.append(["Fecha", "Importe", "Forma de Pago", "Nombre Comercio", "Archivo"])

    for r in resultados:
        ws.append([r["fecha"], r["importe"], r["forma_pago"], r["comercio"], r["archivo"]])

    wb.save(PLANILLA_SALIDA)
    print(f"\nPlanilla generada: {PLANILLA_SALIDA.resolve()}")
    print(f"Total de registros: {len(resultados)}")


if __name__ == "__main__":
    main()
