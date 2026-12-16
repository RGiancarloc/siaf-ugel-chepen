# Sistema de Gestión, Conciliación y Conversión SIAF-SP
**Unidad Ejecutora:** `301 REGION LA LIBERTAD-EDUCACION CHEPEN [835]`  
**Reporte:** Análisis de Cuenta Registro (`rpt_libro_auxiliar_cuenta_regis`)

## Estructura del Proyecto
- `app.py`: Interfaz gráfica web en Streamlit (conversión multiformato, botón Swap, modo conciliación/actualización y panel de auditoría).
- `siaf_schema.py`: Esquema estricto de 41 columnas SIAF-SP, catálogos de documentos y utilidades de normalización.
- `parsers.py`: Lectores para `PDF` (`pdfplumber`), `XLSX` (`openpyxl`), `DOCX` (`python-docx`), `LIN` y `TXT` (`UTF-8` / `ANSI cp1252`).
- `reconciler.py`: Detección de brechas temporales, inserción jerárquica por bloque `(mayor, subCta)`, recálculo de `saldo_acumulado` y validación matemática contra subtotales del PDF.
- `exporters.py`: Generadores para `XLSX`, `PDF`, `DOCX`, `LIN` y `TXT` preservando 2 decimales y codificación.
- `sample_generator.py`: Generador de archivos de prueba (corte septiembre 2026 en XLSX y octubre 2026 en PDF).

## Instalación y Ejecución
1. Instalar dependencias:
   ```bash
   pip install -r requirements.txt
   ```
2. Ejecutar la aplicación:
   ```bash
   streamlit run app.py
   ```
3. Ejecutar pruebas automatizadas:
   ```bash
   pytest -v
   ```
