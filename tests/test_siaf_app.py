"""Pruebas unitarias e integración para el sistema SIAF-SP UGEL 301 Chepén [835]."""

from __future__ import annotations

import io

import openpyxl

from exporters import export_any_format
from parsers import parse_any_format
from reconciler import reconcile_incremental
from sample_generator import build_sample_base_xlsx, build_sample_october_pdf
from siaf_schema import SHEET_NAME_SIAF, SIAF_41_COLUMNS, parse_cuenta, parse_operacion
from workbook_updater import detect_cuenta_mayor_from_pdf, find_matching_sheet_for_mayor, update_workbook_from_pdf


def test_schema_parsing_helpers() -> None:
    assert len(SIAF_41_COLUMNS) == 41
    assert parse_cuenta("1101.030102") == (1101, 30102)
    assert parse_cuenta("1101.1201") == (1101, 1201)
    assert parse_operacion("IR-1333199-4303.030199") == ("I", "R", "1333199")


def test_incremental_reconciliation_pdf_to_xlsx() -> None:
    base_bytes = build_sample_base_xlsx()
    pdf_bytes = build_sample_october_pdf()

    base_parsed = parse_any_format(base_bytes, "XLSX")
    pdf_parsed = parse_any_format(pdf_bytes, "PDF")

    assert base_parsed.df.shape[0] == 3
    # El PDF tiene 6 movimientos reales (y 4 filas de subtotales que no deben duplicarse como filas)
    assert pdf_parsed.df.shape[0] == 6
    assert len(pdf_parsed.subtotals) == 4

    result = reconcile_incremental(base_parsed, pdf_parsed)

    assert result.base_count == 3
    assert result.inserted_count == 3
    assert result.detected_gap_months == [10]
    assert result.all_matched is True

    # Verificar ordenamiento jerárquico por bloque subCta: 30102 -> 1201 -> 1209
    subctas_sequence = result.merged_df["subCta"].tolist()
    assert subctas_sequence == [30102, 30102, 1201, 1201, 1209, 1209]

    # Verificar recálculo secuencial de saldo_acumulado por subcuenta
    saldos_30102 = result.merged_df.loc[result.merged_df["subCta"] == 30102, "saldo_acumulado"].tolist()
    assert saldos_30102 == [15000.00, 17500.00]

    saldos_1201 = result.merged_df.loc[result.merged_df["subCta"] == 1201, "saldo_acumulado"].tolist()
    assert saldos_1201 == [1250.50, 2095.50]

    saldos_1209 = result.merged_df.loc[result.merged_df["subCta"] == 1209, "saldo_acumulado"].tolist()
    assert saldos_1209 == [-400.00, -720.00]

    # Verificar limpieza de saltos de línea en detalle/proveedor
    oct_1201_desc = result.merged_df.loc[
        (result.merged_df["subCta"] == 1201) & (result.merged_df["mes"] == 10),
        "detalle/proveedor",
    ].iloc[0]
    assert "\n" not in oct_1201_desc
    assert "OTROS SERVICIOS DE EDUCACIÓN" in oct_1201_desc

    # Exportar a XLSX y validar hoja y filas
    out_xlsx, ext, _ = export_any_format(
        result.merged_df,
        "XLSX",
        base_xlsx_bytes=base_bytes,
        new_row_indices=result.new_row_indices,
    )
    assert ext == "xlsx"
    wb = openpyxl.load_workbook(io.BytesIO(out_xlsx))
    assert SHEET_NAME_SIAF in wb.sheetnames
    ws = wb[SHEET_NAME_SIAF]
    assert ws.max_row == 7  # 1 cabecera + 6 registros


def test_multiformat_conversions_roundtrip() -> None:
    base_bytes = build_sample_base_xlsx()
    base_parsed = parse_any_format(base_bytes, "XLSX")

    # XLSX -> LIN (ANSI cp1252) -> TXT (UTF-8) -> DOCX -> PDF
    lin_bytes, lin_ext, _ = export_any_format(base_parsed.df, "LIN", encoding="cp1252")
    assert lin_ext == "lin"
    lin_parsed = parse_any_format(lin_bytes, "LIN", encoding="cp1252")
    assert len(lin_parsed.df) == 3
    assert lin_parsed.df["rubro"].tolist() == ["09", "09", "09"]

    txt_bytes, txt_ext, _ = export_any_format(lin_parsed.df, "TXT", encoding="utf-8")
    assert txt_ext == "txt"
    txt_parsed = parse_any_format(txt_bytes, "TXT", encoding="utf-8")
    assert len(txt_parsed.df) == 3
    assert float(txt_parsed.df["debe"].iloc[1]) == 1250.50

    docx_bytes, docx_ext, _ = export_any_format(txt_parsed.df, "DOCX")
    assert docx_ext == "docx"
    docx_parsed = parse_any_format(docx_bytes, "DOCX")
    assert len(docx_parsed.df) == 3

    pdf_bytes, pdf_ext, _ = export_any_format(txt_parsed.df, "PDF")
    assert pdf_ext == "pdf"
    assert pdf_bytes.startswith(b"%PDF")


def test_multisheet_workbook_mayor_detection_and_update() -> None:
    """Verifica detección de Cuenta Mayor en PDF, búsqueda de hoja en libro multi-hoja e inserción de faltantes."""
    pdf_bytes = build_sample_october_pdf()
    mayor, _ = detect_cuenta_mayor_from_pdf(pdf_bytes)
    assert mayor == "1101"

    # Crear libro multi-hoja estilo UGEL Chepén (hojas '1201', '1101', '1209')
    wb = openpyxl.Workbook()
    ws_1201 = wb.active
    ws_1201.title = "1201"
    ws_1201.append(["ANALISIS DE LA CUENTA 1201 CUENTAS POR COBRAR"])

    ws_1101 = wb.create_sheet("1101")
    ws_1101.append(["ANALISIS DE LA"])
    ws_1101.append(["CUENTA 1101 CAJA Y BANCOS"])
    ws_1101.append(["UGEL CHEPEN"])
    ws_1101.append(["1101", "CAJA Y BANCOS", None, None, None, 15850.50])
    ws_1101.append(["1101.03", "DEPOSITOS EN INSTITUCIONES FINANCIERAS PUBLICAS", None, None, None, 15000.00])
    ws_1101.append([None, "1101.030102", "RECURSOS DIRECTAMENTE RECAUDADOS", None, None, 15000.00])
    ws_1101.append(["ENERO"])
    ws_1101.append([None, "02/01/2026", "C 0000000001", "ASIENTO DE APERTURA CUENTA CORRIENTE RDR", 15000.00])
    ws_1101.append(["1101.12", "Recursos Centralizados en la CUT", None, None, None, 850.50])
    ws_1101.append([None, "1101.1201", "Recursos Directamente Recaudados - CUT", None, None, 1250.50])
    ws_1101.append(["SEPTIEMBRE"])
    ws_1101.append([None, "18/09/2026", "R 0000000510", "OTROS SERVICIOS DE EDUCACION-DERECHOS ADMINISTRATIVOS", 1250.50])
    ws_1101.append([None, "1101.1209", "Canon, Sobre Canon", None, None, -400.00])
    ws_1101.append(["SEPTIEMBRE"])
    ws_1101.append([None, "25/09/2026", "G 0000000515", "PAGO PROVEEDOR UTILES DE ESCRITORIO", -400.00])

    ws_1209 = wb.create_sheet("1209")
    ws_1209.append(["CUENTA 1209"])

    buf = io.BytesIO()
    wb.save(buf)

    matched, layout = find_matching_sheet_for_mayor(wb, mayor)
    assert matched == "1101"
    assert layout == "ANALISIS_JERARQUICO"

    res = update_workbook_from_pdf(pdf_bytes, buf.getvalue())
    assert res.cuenta_mayor == "1101"
    assert res.matched_sheet == "1101"
    assert res.existing_count == 3
    assert res.inserted_count == 3
    assert res.all_sheets == ["1201", "1101", "1209"]

    # Verificar que los totales actualizados cuadran (15000+2500 + 1250.50+845 - 400-320 = 18875.50)
    wb_out = openpyxl.load_workbook(io.BytesIO(res.updated_xlsx_bytes))
    ws_out = wb_out["1101"]
    assert ws_out.cell(4, 6).value == 18875.50
    assert "1201" in wb_out.sheetnames and "1209" in wb_out.sheetnames


def test_borderless_siaf_pdf_and_month_in_col_d() -> None:
    """Regresión: PDF SIAF sin bordes de fila (solo cabecera) + Excel con meses en Col D y subcuentas float."""
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.pdfgen import canvas

    pdf_buf = io.BytesIO()
    c = canvas.Canvas(pdf_buf, pagesize=landscape(A4))
    c.setFont("Helvetica-Bold", 10)
    c.drawString(40, 560, "ANALISIS CUENTA REGISTRO AL MES DE OCTUBRE DEL 2026")
    c.drawString(40, 545, "EJECUTORA: 301 REGION LA LIBERTAD-EDUCACION CHEPEN [835]")
    c.drawString(40, 530, "CUENTA MAYOR: 1101 CAJA Y BANCOS")
    c.drawString(650, 560, "Fecha: 24/11/2026")
    # Solo líneas alrededor de la cabecera (como en el SIAF real)
    c.line(35, 515, 780, 515)
    c.drawString(40, 502, "Cuenta Fec. Doc   CA/Reg/Nota   Cod.Doc   Abrev.Doc.   Numero Doc.   Operacion   Detalle/Proveedor   RB   Bco   Cta   Debe   Haber   Saldo")
    c.line(35, 495, 780, 495)
    c.setFont("Helvetica", 8)
    c.drawString(40, 480, "1101.1201 Recursos Directamente Recaudados - CUT")
    c.drawString(40, 465, "29/09/2026 R 0000000550 099 PAPELETA 26000134 IR-1333199-4303.030199 OTROS SERVICIOS DE EDUCACION 09 999 999 3.00 0.00 3.00")
    c.drawString(40, 450, "01/10/2026 R 0000000552 099 PAPELETA 26000135 IR-1333199-4303.030199 OTROS SERVICIOS DE EDUCACION-EDUCACION 09 999 999 127.00 0.00 127.00")
    c.drawString(40, 435, "05/10/2026 R 0000000555 099 PAPELETA 26000136 IR-1333199-4303.030199 OTROS SERVICIOS DE EDUCACION-EDUCACION 09 999 999 7.00 0.00 7.00")
    c.drawString(40, 420, "MOV. AL MES SUB-CTA 2: 1101.1201 137.00 0.00 137.00")
    c.save()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "1101"
    ws.append(["CUENTA"])
    ws.append([1101, "CAJA Y BANCOS", None, None, None, 3.00])
    ws.append([1101.12, "Recursos Centralizados en la CUT", None, None, None, 3.00])
    ws.append([None, 1101.1201, "Recursos Directamente Recaudados - CUT", None, None, 3.00])
    ws.append([None, None, None, "SEPTIEMBRE"])
    ws.append([None, "29/09/2026", "R 0000000550", "OTROS SERVICIOS DE EDUCACION", 3.00])
    ws.append([None, 1101.1209, "Canon", None, None, 0.00])
    ws.append([None, None, None, "ENERO"])
    ws.merge_cells("D8:E8")

    xlsx_buf = io.BytesIO()
    wb.save(xlsx_buf)

    res = update_workbook_from_pdf(pdf_buf.getvalue(), xlsx_buf.getvalue())
    assert res.cuenta_mayor == "1101"
    assert res.matched_sheet == "1101"
    assert res.pdf_count == 3
    assert res.existing_count == 1
    assert res.inserted_count == 2
    assert res.inserted_df["fecha_documento"].tolist() == ["01/10/2026", "05/10/2026"]
    assert all("OTROS SERVICIOS DE EDUCACION" in d for d in res.inserted_df["detalle"].tolist())

    wb_out = openpyxl.load_workbook(io.BytesIO(res.updated_xlsx_bytes))
    ws_out = wb_out["1101"]
    # Verificar que OCTUBRE se insertó en Col B combinado B:E, centrado, sin fondo verde y con celdas combinadas desplazadas
    col_b_vals = [ws_out.cell(r, 2).value for r in range(1, ws_out.max_row + 1)]
    assert "OCTUBRE" in col_b_vals
    oct_row = col_b_vals.index("OCTUBRE") + 1
    assert ws_out.cell(oct_row, 2).alignment.horizontal == "center"
    assert f"B{oct_row}:E{oct_row}" in [str(r) for r in ws_out.merged_cells.ranges]
    assert ws_out.cell(oct_row + 1, 5).fill.fill_type is None
    assert "D11:E11" in [str(r) for r in ws_out.merged_cells.ranges]
    assert ws_out.cell(2, 6).value == 137.00


def test_universal_converter_modo_a_roundtrip_and_pdf(tmp_path):
    from universal_converter import UniversalReportConverter, SCHEMA_SHEET_NAME

    sample_lis = (
        "UGEL CHEPÉN - BOLETA DE PAGO\n"
        "DNI : 00451239   NOMBRE : PÉREZ NUÑEZ JOSÉ\n"
        "CARGO : DOCENTE   CODIGO : 000835\n"
        "----------------------------------------\n"
        "+ REMUNERACION BASICA          2500.50\n"
        "- DESCUENTO AFP                 325.10\n"
        "----------------------------------------\n"
        "NETO A PAGAR : 2175.40\n"
        "\f"
        "UGEL CHEPÉN - BOLETA DE PAGO\n"
        "DNI : 01239876   NOMBRE : QUISPE PEÑA MARÍA\n"
        "CARGO : AUXILIAR   CODIGO : 000912\n"
        "----------------------------------------\n"
        "+ REMUNERACION BASICA          1800.00\n"
        "+ BONIFICACION                  150.00\n"
        "----------------------------------------\n"
        "NETO A PAGAR : 1950.00\n"
    )
    in_lis = tmp_path / "boletas.lis"
    in_lis.write_bytes(sample_lis.encode("utf-8"))

    conv = UniversalReportConverter()
    parsed = conv.inspect_and_parse(in_lis)
    assert parsed.mode.startswith("MODO_A")
    assert len(parsed.df) == 2
    assert "00451239" in parsed.df["DNI"].tolist()
    assert "000835" in parsed.df["CODIGO"].tolist()

    out_xlsx = tmp_path / "boletas.xlsx"
    conv.to_excel(out_xlsx, parsed)

    wb = openpyxl.load_workbook(out_xlsx)
    assert wb.active.title == "Reporte_1a1"
    assert wb["Reporte_1a1"].cell(2, 1).value == "UGEL CHEPÉN - BOLETA DE PAGO"
    assert wb["Reporte_1a1"].cell(2, 1).font.name == "Consolas"
    assert wb["Reporte_1a1"].cell(2, 1).fill.start_color.rgb.endswith("E9EFF7")
    assert "Datos" in wb.sheetnames
    assert SCHEMA_SHEET_NAME in wb.sheetnames
    assert wb[SCHEMA_SHEET_NAME].sheet_state == "hidden"
    ws = wb["Datos"]
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    dni_col = headers.index("DNI") + 1
    assert ws.cell(2, dni_col).number_format == "@"
    assert ws.cell(2, dni_col).value == "00451239"

    out_lis = tmp_path / "boletas_reconstruido.lis"
    conv.from_excel_to_text(out_xlsx, out_lis)
    assert out_lis.read_bytes() == in_lis.read_bytes()

    out_pdf = tmp_path / "boletas.pdf"
    conv.to_pdf(in_lis, out_pdf)
    assert out_pdf.exists()
    assert out_pdf.read_bytes()[:4] == b"%PDF"


def test_universal_converter_modo_b_fixed_delimited_and_fallback(tmp_path):
    from universal_converter import UniversalReportConverter
    import pandas as pd

    # 1) Ancho fijo con tildes, Ñ, ceros a la izquierda y totales
    fixed_txt = (
        "REPORTE DE PADRON DE DOCENTES - UGEL CHEPÉN\r\n"
        "CODIGO    APELLIDOS Y NOMBRES       MONTO   \r\n"
        "000123    NUÑEZ PÉREZ CARLOS        1250.50 \r\n"
        "000456    GARCÍA PEÑA LUISA          980.00 \r\n"
        "TOTAL GENERAL                       2230.50 \r\n"
    )
    in_fixed = tmp_path / "padron.txt"
    in_fixed.write_bytes(fixed_txt.encode("utf-8"))

    conv = UniversalReportConverter()
    parsed_fixed = conv.inspect_and_parse(in_fixed)
    assert parsed_fixed.mode == "MODO_B_ANCHO_FIJO"
    assert len(parsed_fixed.df) == 2

    xlsx_fixed = tmp_path / "padron.xlsx"
    conv.to_excel(xlsx_fixed, parsed_fixed)
    rec_fixed = tmp_path / "padron_rec.txt"
    conv.from_excel_to_text(xlsx_fixed, rec_fixed)
    assert rec_fixed.read_bytes() == in_fixed.read_bytes()

    # 2) Delimitado con pipe '|'
    delim_txt = (
        "COD|NOMBRE|IMPORTE\n"
        "001|ANA PEÑA|100.50\n"
        "002|JOSÉ ÑIQUE|200.00\n"
    )
    in_delim = tmp_path / "delim.lis"
    in_delim.write_bytes(delim_txt.encode("utf-8"))
    parsed_delim = conv.inspect_and_parse(in_delim)
    assert parsed_delim.mode == "MODO_B_DELIMITADO"
    xlsx_delim = tmp_path / "delim.xlsx"
    conv.to_excel(xlsx_delim, parsed_delim)
    rec_delim = tmp_path / "delim_rec.lis"
    conv.from_excel_to_text(xlsx_delim, rec_delim)
    assert rec_delim.read_bytes() == in_delim.read_bytes()

    # 3) Fallback sin _SCHEMA_MAP + PDF desde Excel
    plain_xlsx = tmp_path / "plain.xlsx"
    pd.DataFrame(
        [
            {"CODIGO": "007", "DESCRIPCION": "CAÑÓN MULTIMEDIA", "MONTO": 1500.25},
            {"CODIGO": "008", "DESCRIPCION": "IMPRESORA LÁSER", "MONTO": 890.00},
        ]
    ).to_excel(plain_xlsx, index=False)

    plain_txt = tmp_path / "plain_out.txt"
    conv.from_excel_to_text(plain_xlsx, plain_txt)
    txt_content = plain_txt.read_text(encoding="utf-8")
    assert "007" in txt_content
    assert "CAÑÓN MULTIMEDIA" in txt_content
    assert "1,500.25" in txt_content

    plain_pdf = tmp_path / "plain.pdf"
    conv.to_pdf(plain_xlsx, plain_pdf)
    assert plain_pdf.exists()
    assert plain_pdf.read_bytes()[:4] == b"%PDF"


