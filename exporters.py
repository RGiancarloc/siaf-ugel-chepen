"""Exportadores multiformato (XLSX, PDF, DOCX, LIN, TXT) preservando integridad contable."""

from __future__ import annotations

import io
from typing import Any

import openpyxl
import pandas as pd
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.shared import Inches, Pt
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from siaf_schema import (
    NUMERIC_2DEC_COLUMNS,
    SHEET_NAME_SIAF,
    UNIDAD_EJECUTORA_DEFAULT,
    ZERO_PADDED_STR_COLUMNS,
    format_zero_padded,
    parse_amount,
)


def _format_df_for_text(df: pd.DataFrame) -> pd.DataFrame:
    """Formatea valores numéricos a exactamente 2 decimales y preserva ceros a la izquierda."""
    out = df.copy()
    for col in out.columns:
        if col in NUMERIC_2DEC_COLUMNS:
            out[col] = out[col].apply(lambda v: f"{parse_amount(v):.2f}")
        elif col in ZERO_PADDED_STR_COLUMNS:
            width = ZERO_PADDED_STR_COLUMNS[col]
            out[col] = out[col].apply(lambda v, w=width: format_zero_padded(v, w))
    return out


def export_xlsx(
    df: pd.DataFrame,
    base_xlsx_bytes: bytes | None = None,
    new_row_indices: set[int] | None = None,
) -> bytes:
    """Exporta a .xlsx en la hoja rpt_libro_auxiliar_cuenta_regis con formato contable y resaltado de filas nuevas."""
    new_row_indices = new_row_indices or set()

    if base_xlsx_bytes:
        wb = openpyxl.load_workbook(io.BytesIO(base_xlsx_bytes))
        sheet_name = SHEET_NAME_SIAF if SHEET_NAME_SIAF in wb.sheetnames else wb.sheetnames[0]
        ws = wb[sheet_name]
        # Limpiar filas de datos existentes preservando encabezados y propiedades de hoja
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = SHEET_NAME_SIAF

    headers = list(df.columns)
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    new_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    # Escribir cabecera si está vacía
    if ws.max_row == 1 and ws.cell(1, 1).value is None or not base_xlsx_bytes:
        for col_idx, col_name in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border

    for row_idx, (_, row) in enumerate(df.iterrows()):
        excel_row = row_idx + 2
        is_new = row_idx in new_row_indices
        for col_idx, col_name in enumerate(headers, start=1):
            val: Any = row[col_name]
            if col_name in NUMERIC_2DEC_COLUMNS:
                val = round(parse_amount(val), 2)
            elif col_name in ZERO_PADDED_STR_COLUMNS:
                val = format_zero_padded(val, ZERO_PADDED_STR_COLUMNS[col_name])

            cell = ws.cell(row=excel_row, column=col_idx, value=val)
            cell.font = Font(name="Calibri", size=10, bold=is_new)
            cell.border = thin_border
            if is_new:
                cell.fill = new_fill
            if col_name in NUMERIC_2DEC_COLUMNS:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")
            elif col_name in ZERO_PADDED_STR_COLUMNS:
                cell.number_format = "@"

    # Ajustar anchos de columna razonables
    for col_idx, col_name in enumerate(headers, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = max(
            [len(str(col_name))] + [len(str(v)) for v in df[col_name].head(50).tolist()]
        )
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 42)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def export_lin(df: pd.DataFrame, encoding: str = "cp1252") -> bytes:
    """Exporta a archivo plano SIAF .lin delimitado por '|' con codificación ANSI (cp1252) o UTF-8."""
    formatted = _format_df_for_text(df)
    csv_text = formatted.to_csv(sep="|", index=False, lineterminator="\r\n")
    return csv_text.encode(encoding, errors="replace")


def export_txt(df: pd.DataFrame, encoding: str = "utf-8") -> bytes:
    """Exporta a archivo plano .txt delimitado por tabuladores con codificación UTF-8 o ANSI (cp1252)."""
    formatted = _format_df_for_text(df)
    csv_text = formatted.to_csv(sep="\t", index=False, lineterminator="\r\n")
    return csv_text.encode(encoding, errors="replace")


def _select_report_columns(df: pd.DataFrame) -> list[str]:
    """Selecciona columnas clave legibles para reportes PDF y DOCX."""
    preferred = [
        "mayor",
        "subCta",
        "fecha_documento",
        "nro.expediente",
        "des_documento",
        "numero_doc",
        "nota_com",
        "detalle/proveedor",
        "debe",
        "haber",
        "saldo_acumulado",
    ]
    cols = [c for c in preferred if c in df.columns]
    return cols if cols else list(df.columns[:10])


def export_docx(df: pd.DataFrame, title: str = "ANÁLISIS DE CUENTA REGISTRO - SIAF-SP") -> bytes:
    """Genera un reporte Word (.docx) apaisado con tabla contable formateada."""
    doc = Document()
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width
    section.left_margin = Inches(0.4)
    section.right_margin = Inches(0.4)

    heading = doc.add_heading(title, level=1)
    heading.runs[0].font.size = Pt(13)
    doc.add_paragraph(f"Unidad Ejecutora: {UNIDAD_EJECUTORA_DEFAULT}")

    cols = _select_report_columns(df)
    formatted = _format_df_for_text(df[cols])

    table = doc.add_table(rows=1, cols=len(cols))
    table.style = "Table Grid"
    for i, col_name in enumerate(cols):
        cell = table.rows[0].cells[i]
        cell.text = col_name
        for p in cell.paragraphs:
            for r in p.runs:
                r.font.bold = True
                r.font.size = Pt(8)

    for _, row in formatted.iterrows():
        cells = table.add_row().cells
        for i, col_name in enumerate(cols):
            cells[i].text = str(row[col_name])
            for p in cells[i].paragraphs:
                for r in p.runs:
                    r.font.size = Pt(7.5)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def export_pdf(df: pd.DataFrame, title: str = "ANÁLISIS DE CUENTA REGISTRO - SIAF-SP") -> bytes:
    """Genera un reporte PDF apaisado estilo SIAF con totales por subcuenta y cuenta mayor."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=landscape(A4),
        leftMargin=20,
        rightMargin=20,
        topMargin=24,
        bottomMargin=24,
    )
    styles = getSampleStyleSheet()
    elements: list[Any] = [
        Paragraph(f"<b>{title}</b>", styles["Title"]),
        Paragraph(f"Unidad Ejecutora: {UNIDAD_EJECUTORA_DEFAULT}", styles["Normal"]),
        Spacer(1, 10),
    ]

    cols = _select_report_columns(df)
    formatted = _format_df_for_text(df[cols])

    table_data: list[list[Any]] = [cols]
    for _, row in formatted.iterrows():
        table_data.append([Paragraph(str(row[c]), styles["BodyText"]) if c == "detalle/proveedor" else str(row[c]) for c in cols])

    # Agregar fila de totales generales
    if "debe" in df.columns and "haber" in df.columns:
        tot_debe = sum(parse_amount(v) for v in df["debe"])
        tot_haber = sum(parse_amount(v) for v in df["haber"])
        tot_saldo = tot_debe - tot_haber
        total_row = []
        for c in cols:
            if c == cols[0]:
                total_row.append("TOTAL")
            elif c == "debe":
                total_row.append(f"{tot_debe:.2f}")
            elif c == "haber":
                total_row.append(f"{tot_haber:.2f}")
            elif c == "saldo_acumulado":
                total_row.append(f"{tot_saldo:.2f}")
            else:
                total_row.append("")
        table_data.append(total_row)

    tbl = Table(table_data, repeatRows=1)
    tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 7),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#D9E1F2")),
                ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
            ]
        )
    )
    elements.append(tbl)
    doc.build(elements)
    return buf.getvalue()


def export_any_format(
    df: pd.DataFrame,
    fmt: str,
    *,
    encoding: str = "utf-8",
    base_xlsx_bytes: bytes | None = None,
    new_row_indices: set[int] | None = None,
) -> tuple[bytes, str, str]:
    """Despachador unificado de salida. Retorna (bytes, extension, mime_type)."""
    fmt_up = fmt.upper().strip()
    if fmt_up == "XLSX":
        return (
            export_xlsx(df, base_xlsx_bytes=base_xlsx_bytes, new_row_indices=new_row_indices),
            "xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    if fmt_up == "PDF":
        return export_pdf(df), "pdf", "application/pdf"
    if fmt_up == "DOCX":
        return (
            export_docx(df),
            "docx",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
    if fmt_up == "LIN":
        return export_lin(df, encoding=encoding), "lin", "text/plain"
    if fmt_up == "TXT":
        return export_txt(df, encoding=encoding), "txt", "text/plain"
    raise ValueError(f"Formato de salida no soportado: {fmt}")
