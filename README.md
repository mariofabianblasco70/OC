# OCR Facturas

Script que lee facturas y recibos con OCR y genera una planilla de cálculo con los datos extraídos.

## Requisitos

- Python 3.12+
- Tesseract OCR (instalado automáticamente con winget)

## Instalación

```bash
pip install openpyxl Pillow pytesseract
```

## Uso

1. Colocá las imágenes de tus facturas/recibos en la carpeta `facturas/`
2. Ejecutá `procesar.bat` (doble clic) o `python procesar_facturas.py`
3. La planilla se genera en `planillas/facturas.xlsx`

## Datos extraídos

| Campo | Descripción |
|---|---|
| Fecha | Fecha de la factura |
| Importe | Monto total |
| Forma de pago | Efectivo, Tarjeta, etc. |
| Nombre Comercio | Nombre del comercio o razón social |
