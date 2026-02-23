# Script de extracción para revisión de texto completo

Este repositorio incluye un script en Python para pre-evaluar artículos de texto completo usando el formulario **Data Extraction Form – Full Text Review**.

## Archivo principal
- `extraction_full_text_review.py`

## Qué formato acepta
- `.pdf` (principal)
- `.txt` (opcional)

## Qué genera
- **Hoja 1**: Data extraction
- **Hoja 2**: Coding domains
- **Hoja 3**: Taxonomy classification
- **Hoja 4**: Risk of bias summary

Si `openpyxl` está disponible, genera un único archivo `.xlsx` con esas 4 hojas.
Si no está disponible, genera los 4 archivos `.csv` equivalentes.

## Uso
```bash
python extraction_full_text_review.py --articles ./articulos --out ./salida --json
```

## Requisitos
- Python 3.9+
- Para extracción de PDF (uno de los dos):
  - `pypdf` (recomendado), o
  - utilidad de sistema `pdftotext`
- Opcional: `openpyxl` para exportación Excel multi-hoja

## Nota metodológica
El script realiza una **pre-codificación heurística** (no sustituye extracción manual por dos revisores).
Se recomienda usarlo como apoyo para:
1. acelerar screening de definiciones de fracaso terapéutico,
2. estandarizar dominios,
3. reducir omisiones en extracción estructurada.

> Nota: si un PDF es escaneado (imagen sin OCR), primero aplica OCR para extraer texto legible.
