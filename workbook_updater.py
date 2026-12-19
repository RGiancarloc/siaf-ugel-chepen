"""Detección de Cuenta Mayor en PDF, coincidencia automática de hoja en XLSX y actualización incremental multi-hoja."""

from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any

import openpyxl
import pandas as pd
import pdfplumber
from openpyxl.styles import Alignment, Font, PatternFill

from parsers import ParsedSiafData, parse_pdf_siaf
from siaf_schema import clean_text, parse_amount

MONTH_NAMES_ES = {
    1: "ENERO",
    2: "FEBRERO",
    3: "MARZO",
    4: "ABRIL",
    5: "MAYO",
    6: "JUNIO",
    7: "JULIO",
    8: "AGOSTO",
    9: "SEPTIEMBRE",
    10: "OCTUBRE",
    11: "NOVIEMBRE",
    12: "DICIEMBRE",
}

_CUENTA_MAYOR_RE = re.compile(
    r"CUENTA\s+MAYOR\s*[:\-]?\s*(\d{4})\s*([^\n\r]*)",
    re.IGNORECASE,
)
_SUBCTA_CODE_RE = re.compile(r"^(\d{4}\.\d{2,6})$")
_LEVEL2_CODE_RE = re.compile(r"^(\d{4}\.\d{2})$")
_SIAF_REF_RE = re.compile(r"([NRGC])\s*[/ ]\s*(\d{6,10})", re.IGNORECASE)


@dataclass
class WorkbookUpdateResult:
    """Resultado de la detección de Cuenta Mayor, hoja coincidente y actualización del XLSX."""

    cuenta_mayor: str
    cuenta_mayor_desc: str
    matched_sheet: str
    all_sheets: list[str]
    sheet_layout: str  # "ANALISIS_JERARQUICO" | "TABULAR_SIAF"
    existing_count: int
    pdf_count: int
    inserted_count: int
    inserted_df: pd.DataFrame
    updated_xlsx_bytes: bytes
    warnings: list[str] = field(default_factory=list)


def detect_cuenta_mayor_from_pdf(pdf_bytes: bytes) -> tuple[str, str]:
    """Extrae el código de Cuenta Mayor (ej. '1101') y su descripción desde el PDF SIAF."""
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages[:2]:
            text = page.extract_text() or ""
            m = _CUENTA_MAYOR_RE.search(text)
            if m:
                return m.group(1).strip(), clean_text(m.group(2))
            # Respaldo: buscar primera subcuenta 1101.xxxx
            m_sub = re.search(r"\b(\d{4})\.\d{4,6}\b", text)
            if m_sub:
                return m_sub.group(1), ""
    return "", ""


def find_matching_sheet_for_mayor(wb: openpyxl.Workbook, cuenta_mayor: str) -> tuple[str, str]:
    """
    Encuentra la hoja del libro Excel que coincide con el número de Cuenta Mayor.
    Retorna (nombre_hoja, tipo_layout).
    """
    if not cuenta_mayor:
        first = wb.sheetnames[0]
        return first, _detect_sheet_layout(wb[first])

    # 1. Coincidencia exacta o por prefijo en nombre de hoja (ej. '1101', '1101 CAJA Y BANCOS', 'CTA 1101')
    for name in wb.sheetnames:
        if name.strip() == cuenta_mayor:
            return name, _detect_sheet_layout(wb[name])
    for name in wb.sheetnames:
        if re.search(rf"\b{re.escape(cuenta_mayor)}\b", name):
            return name, _detect_sheet_layout(wb[name])

    # 2. Coincidencia en las primeras 15 filas de cada hoja (ej. 'CUENTA 1101 CAJA Y BANCOS' o celda A='1101')
    for name in wb.sheetnames:
        ws = wb[name]
        for row in ws.iter_rows(min_row=1, max_row=min(15, ws.max_row), max_col=6, values_only=True):
            row_text = " ".join(str(c) for c in row if c is not None)
            if re.search(rf"\b{re.escape(cuenta_mayor)}\b", row_text):
                return name, _detect_sheet_layout(ws)

    # 3. Respaldo: primera hoja
    first = wb.sheetnames[0]
    return first, _detect_sheet_layout(wb[first])


def _detect_sheet_layout(ws: openpyxl.worksheet.worksheet.Worksheet) -> str:
    """Distingue entre formato tabular SIAF (41 cols) y formato jerárquico 'ANALISIS DE LA CUENTA'."""
    for row in ws.iter_rows(min_row=1, max_row=min(15, ws.max_row), max_col=6, values_only=True):
        vals = [str(c).strip().upper() for c in row if c is not None]
        joined = " ".join(vals)
        if "ANIO_EJERCICIO" in vals or "SUBCTA" in vals or "SALDO_ACUMULADO" in vals:
            return "TABULAR_SIAF"
        if "ANALISIS" in joined or "SIAF" in vals:
            return "ANALISIS_JERARQUICO"
    return "ANALISIS_JERARQUICO"


def _normalize_siaf_ref(ref_str: Any) -> str:
    """Normaliza 'R/0000000519' o 'R 0000000519' -> 'R 0000000519'."""
    s = clean_text(ref_str)
    m = _SIAF_REF_RE.search(s)
    if m:
        return f"{m.group(1).upper()} {m.group(2).zfill(10)}"
    return s.upper()


def _normalize_date_str(val: Any) -> str:
    """Normaliza fechas Excel (datetime, 'YYYY-MM-DD', 'DD/MM/YYYY') a 'DD/MM/YYYY'."""
    if isinstance(val, datetime):
        return val.strftime("%d/%m/%Y")
    s = clean_text(val)
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(s, fmt).strftime("%d/%m/%Y")
        except ValueError:
            continue
    return s


def _subcta_code_from_int(mayor: int, sub_cta: int) -> str:
    s = str(sub_cta)
    if len(s) == 5:
        s = s.zfill(6)
    elif len(s) < 4:
        s = s.zfill(4)
    return f"{mayor}.{s}"


def update_workbook_from_pdf(pdf_bytes: bytes, xlsx_bytes: bytes) -> WorkbookUpdateResult:
    """
    Flujo integral:
    1. Analiza el PDF y detecta la Cuenta Mayor.
    2. Analiza el XLSX y detecta la hoja coincidente con esa Cuenta Mayor.
    3. Inserta los registros faltantes en la hoja correspondiente y devuelve el XLSX actualizado.
    """
    cuenta_mayor, mayor_desc = detect_cuenta_mayor_from_pdf(pdf_bytes)
    pdf_parsed: ParsedSiafData = parse_pdf_siaf(pdf_bytes)

    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
    matched_sheet, layout = find_matching_sheet_for_mayor(wb, cuenta_mayor)
    ws = wb[matched_sheet]

    if layout == "TABULAR_SIAF":
        return _update_tabular_sheet(
            wb=wb,
            ws=ws,
            matched_sheet=matched_sheet,
            cuenta_mayor=cuenta_mayor,
            mayor_desc=mayor_desc,
            pdf_parsed=pdf_parsed,
        )

    return _update_hierarchical_sheet(
        wb=wb,
        ws=ws,
        matched_sheet=matched_sheet,
        cuenta_mayor=cuenta_mayor,
        mayor_desc=mayor_desc,
        pdf_parsed=pdf_parsed,
    )


def _normalize_code_cell(val: Any) -> str:
    """Normaliza códigos de cuenta en Excel (float o str, coma o punto) -> '1101.1201'."""
    if val is None:
        return ""
    if isinstance(val, (int, float)):
        s = str(val)
    else:
        s = clean_text(val).replace(",", ".")
    return s


def _find_month_in_row(row_vals: list[Any]) -> tuple[str, int] | None:
    """Detecta si alguna celda de la fila contiene un nombre de mes (ENERO..DICIEMBRE) y su columna (1-based)."""
    for col_idx, val in enumerate(row_vals, start=1):
        s = clean_text(val).upper()
        for m_name in MONTH_NAMES_ES.values():
            if s == m_name or s.startswith(f"{m_name} "):
                return m_name, col_idx
    return None


def _update_hierarchical_sheet(
    *,
    wb: openpyxl.Workbook,
    ws: openpyxl.worksheet.worksheet.Worksheet,
    matched_sheet: str,
    cuenta_mayor: str,
    mayor_desc: str,
    pdf_parsed: ParsedSiafData,
) -> WorkbookUpdateResult:
    """Actualiza una hoja con formato jerárquico 'ANALISIS DE LA CUENTA' insertando los faltantes por subcuenta."""
    warnings: list[str] = list(pdf_parsed.warnings)
    pdf_df = pdf_parsed.df.copy()

    if cuenta_mayor and "mayor" in pdf_df.columns and not pdf_df.empty:
        pdf_df = pdf_df[pdf_df["mayor"].astype(str) == str(int(cuenta_mayor))].copy()

    # Escanear estructura de la hoja Excel: bloques de subcuentas, meses (en cualquier col), filas existentes y totales
    existing_keys: set[tuple[str, str, float]] = set()
    existing_count = 0
    subcta_blocks: dict[str, dict[str, Any]] = {}
    level2_rows: dict[str, int] = {}
    mayor_total_row: int | None = None
    month_col_default = 1
    default_template_row: int | None = None

    current_subcta: str | None = None
    last_level2_code: str | None = None

    for r_idx in range(1, ws.max_row + 1):
        row_vals = [ws.cell(r_idx, c).value for c in range(1, 7)]
        a_val, b_val, c_val, d_val, e_val, _ = row_vals

        a_str = _normalize_code_cell(a_val)
        b_str = _normalize_code_cell(b_val)

        if cuenta_mayor and a_str == cuenta_mayor and mayor_total_row is None:
            mayor_total_row = r_idx

        if _LEVEL2_CODE_RE.match(a_str):
            level2_rows[a_str] = r_idx
            last_level2_code = a_str
            current_subcta = None
            if a_str not in subcta_blocks:
                subcta_blocks[a_str] = {
                    "header_row": r_idx,
                    "last_row": r_idx,
                    "last_month": "",
                    "month_col": month_col_default,
                    "template_row": None,
                    "month_template_row": None,
                }
            continue

        if _SUBCTA_CODE_RE.match(b_str):
            current_subcta = b_str
            subcta_blocks[current_subcta] = {
                "header_row": r_idx,
                "last_row": r_idx,
                "last_month": "",
                "month_col": month_col_default,
                "template_row": None,
                "month_template_row": None,
            }
            continue

        active_subcta = current_subcta or last_level2_code
        if active_subcta is not None:
            m_found = _find_month_in_row(row_vals)
            if m_found and e_val is None:
                m_name, m_col = m_found
                subcta_blocks[active_subcta]["last_month"] = m_name
                subcta_blocks[active_subcta]["month_col"] = m_col
                subcta_blocks[active_subcta]["last_row"] = r_idx
                subcta_blocks[active_subcta]["month_template_row"] = r_idx
                month_col_default = m_col
                continue

            if b_val is not None and c_val is not None and e_val is not None:
                fecha_norm = _normalize_date_str(b_val)
                siaf_norm = _normalize_siaf_ref(c_val)
                monto_norm = round(parse_amount(e_val), 2)
                existing_keys.add((active_subcta, siaf_norm, monto_norm))
                existing_keys.add((active_subcta, fecha_norm, monto_norm))
                existing_count += 1
                subcta_blocks[active_subcta]["last_row"] = r_idx
                subcta_blocks[active_subcta]["template_row"] = r_idx
                default_template_row = r_idx

    # Identificar registros faltantes del PDF agrupados por subcuenta
    missing_by_subcta: dict[str, list[dict[str, Any]]] = {}
    inserted_records: list[dict[str, Any]] = []

    for _, row in pdf_df.iterrows():
        m_int = int(row["mayor"])
        s_int = int(row["subCta"])
        cand_2 = f"{m_int}.{str(s_int).zfill(2)}"
        sub_code = cand_2 if cand_2 in subcta_blocks else _subcta_code_from_int(m_int, s_int)
        siaf_ref = _normalize_siaf_ref(row.get("tipo_registro", ""))
        fecha_doc = _normalize_date_str(row.get("fecha_documento", ""))
        monto = round(parse_amount(row.get("debe", 0.0)) - parse_amount(row.get("haber", 0.0)), 2)

        if (sub_code, siaf_ref, monto) in existing_keys or (sub_code, fecha_doc, monto) in existing_keys:
            continue

        existing_keys.add((sub_code, siaf_ref, monto))
        rec = {
            "subcuenta": sub_code,
            "mes": int(row.get("mes", 1)),
            "mes_nombre": MONTH_NAMES_ES.get(int(row.get("mes", 1)), "OCTUBRE"),
            "fecha_documento": fecha_doc,
            "siaf": siaf_ref,
            "detalle": clean_text(row.get("detalle/proveedor", "")),
            "monto": monto,
        }
        missing_by_subcta.setdefault(sub_code, []).append(rec)
        inserted_records.append(rec)

    # Insertar de abajo hacia arriba para no desplazar índices de filas superiores
    bold_font = Font(name="Calibri", size=10, bold=True)
    data_font = Font(name="Calibri", size=10)
    from copy import copy
    from openpyxl.styles import Border, Side
    thin_side = Side(style="thin", color="BFBFBF")
    month_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    def _style_month_row(row_idx: int, month_name: str) -> None:
        """Coloca el nombre del mes centrado y combinado en las columnas B-C-D-E."""
        ws.merge_cells(start_row=row_idx, start_column=2, end_row=row_idx, end_column=5)
        c_m = ws.cell(row_idx, 2, month_name)
        c_m.font = bold_font
        c_m.alignment = Alignment(horizontal="center", vertical="center")
        for col_i in range(2, 6):
            ws.cell(row_idx, col_i).border = month_border

    def _insert_rows_preserving_merges(insert_at: int, amount: int) -> None:
        """Inserta filas desplazando también los rangos de celdas combinadas existentes."""
        merges_to_shift = []
        for rng in list(ws.merged_cells.ranges):
            if rng.min_row >= insert_at:
                merges_to_shift.append((rng.min_row, rng.min_col, rng.max_row, rng.max_col))
                ws.unmerge_cells(str(rng))
        ws.insert_rows(insert_at, amount=amount)
        for min_r, min_c, max_r, max_c in merges_to_shift:
            ws.merge_cells(
                start_row=min_r + amount,
                start_column=min_c,
                end_row=max_r + amount,
                end_column=max_c,
            )

    # Capturar estilos exactos de fila plantilla antes de insertar filas
    def _capture_row_styles(tpl_row: int | None) -> dict[int, dict[str, Any]]:
        styles: dict[int, dict[str, Any]] = {}
        if tpl_row is None:
            return styles
        for col_i in range(1, 7):
            src = ws.cell(tpl_row, col_i)
            styles[col_i] = {
                "font": copy(src.font),
                "border": copy(src.border),
                "alignment": copy(src.alignment),
                "fill": copy(src.fill),
                "number_format": src.number_format,
            }
        return styles

    def _apply_data_row_styles(row_idx: int, col_styles: dict[int, dict[str, Any]]) -> None:
        if col_styles:
            for col_i in range(2, 6):
                cell = ws.cell(row_idx, col_i)
                st_dict = col_styles.get(col_i)
                if st_dict:
                    cell.font = copy(st_dict["font"])
                    cell.border = copy(st_dict["border"])
                    cell.alignment = copy(st_dict["alignment"])
                    if st_dict["fill"] and st_dict["fill"].fill_type:
                        cell.fill = copy(st_dict["fill"])
                    if st_dict["number_format"]:
                        cell.number_format = st_dict["number_format"]
        else:
            ws.cell(row_idx, 2).font = data_font
            ws.cell(row_idx, 3).font = data_font
            c_d = ws.cell(row_idx, 4)
            c_d.font = data_font
            c_d.alignment = Alignment(wrap_text=True, vertical="center")
            c_e = ws.cell(row_idx, 5)
            c_e.font = data_font
            c_e.number_format = "#,##0.00"
            c_e.alignment = Alignment(horizontal="right")

    default_col_styles = _capture_row_styles(default_template_row)

    # Ordenar subcuentas existentes por su last_row descendente
    ordered_existing = sorted(
        [sc for sc in missing_by_subcta if sc in subcta_blocks],
        key=lambda sc: subcta_blocks[sc]["last_row"],
        reverse=True,
    )

    for sub_code in ordered_existing:
        recs = sorted(missing_by_subcta[sub_code], key=lambda x: (x["mes"], x["fecha_documento"]))
        block = subcta_blocks[sub_code]
        insert_at = block["last_row"] + 1
        last_month = block["last_month"]
        col_styles = _capture_row_styles(block.get("template_row")) or default_col_styles

        rows_to_insert: list[tuple[str | None, Any, Any, Any, Any, bool]] = []
        for rec in recs:
            if rec["mes_nombre"] != last_month:
                rows_to_insert.append((rec["mes_nombre"], None, None, None, None, True))
                last_month = rec["mes_nombre"]
            rows_to_insert.append((None, rec["fecha_documento"], rec["siaf"], rec["detalle"], rec["monto"], False))

        _insert_rows_preserving_merges(insert_at, len(rows_to_insert))
        for offset, (col_a, col_b, col_c, col_d, col_e, is_month_hdr) in enumerate(rows_to_insert):
            r = insert_at + offset
            if is_month_hdr and col_a:
                _style_month_row(r, col_a)
            else:
                ws.cell(r, 2, col_b)
                ws.cell(r, 3, col_c)
                ws.cell(r, 4, col_d)
                ws.cell(r, 5, col_e)
                _apply_data_row_styles(r, col_styles)

    # Si hay subcuentas nuevas que no existían en la hoja, agregarlas antes del final
    new_subctas = [sc for sc in missing_by_subcta if sc not in subcta_blocks]
    if new_subctas:
        append_row = ws.max_row + 1
        for sub_code in new_subctas:
            ws.cell(append_row, 2, sub_code).font = bold_font
            append_row += 1
            last_month = ""
            for rec in sorted(missing_by_subcta[sub_code], key=lambda x: (x["mes"], x["fecha_documento"])):
                if rec["mes_nombre"] != last_month:
                    _style_month_row(append_row, rec["mes_nombre"])
                    last_month = rec["mes_nombre"]
                    append_row += 1
                ws.cell(append_row, 2, rec["fecha_documento"])
                ws.cell(append_row, 3, rec["siaf"])
                ws.cell(append_row, 4, rec["detalle"])
                ws.cell(append_row, 5, rec["monto"])
                _apply_data_row_styles(append_row, default_col_styles)
                append_row += 1

    # Recalcular totales en Columna F para subcuentas, nivel 2 y cuenta mayor
    _recalculate_hierarchical_totals(ws, cuenta_mayor)

    buf = io.BytesIO()
    wb.save(buf)
    inserted_df = pd.DataFrame(inserted_records)

    return WorkbookUpdateResult(
        cuenta_mayor=cuenta_mayor,
        cuenta_mayor_desc=mayor_desc,
        matched_sheet=matched_sheet,
        all_sheets=list(wb.sheetnames),
        sheet_layout="ANALISIS_JERARQUICO",
        existing_count=existing_count,
        pdf_count=len(pdf_df),
        inserted_count=len(inserted_df),
        inserted_df=inserted_df,
        updated_xlsx_bytes=buf.getvalue(),
        warnings=warnings,
    )


def _recalculate_hierarchical_totals(ws: openpyxl.worksheet.worksheet.Worksheet, cuenta_mayor: str) -> None:
    """Recalcula los totales en Columna F por subcuenta, nivel 2 y cuenta mayor."""
    subcta_totals: dict[int, float] = {}
    level2_totals: dict[int, float] = {}
    mayor_row: int | None = None
    total_mayor = 0.0

    current_sub_row: int | None = None
    current_lvl2_row: int | None = None

    for r_idx in range(1, ws.max_row + 1):
        a_str = _normalize_code_cell(ws.cell(r_idx, 1).value)
        b_str = _normalize_code_cell(ws.cell(r_idx, 2).value)
        e_val = ws.cell(r_idx, 5).value

        if cuenta_mayor and a_str == cuenta_mayor and mayor_row is None:
            mayor_row = r_idx
            continue

        if _LEVEL2_CODE_RE.match(a_str):
            current_lvl2_row = r_idx
            level2_totals[r_idx] = 0.0
            current_sub_row = None
            continue

        if _SUBCTA_CODE_RE.match(b_str):
            current_sub_row = r_idx
            subcta_totals[r_idx] = 0.0
            continue

        if e_val is not None and isinstance(e_val, (int, float)):
            val = float(e_val)
            total_mayor += val
            if current_sub_row is not None:
                subcta_totals[current_sub_row] += val
            if current_lvl2_row is not None:
                level2_totals[current_lvl2_row] += val

    for r_idx, tot in subcta_totals.items():
        ws.cell(r_idx, 6, round(tot, 2)).number_format = "#,##0.00"
    for r_idx, tot in level2_totals.items():
        ws.cell(r_idx, 6, round(tot, 2)).number_format = "#,##0.00"
    if mayor_row is not None:
        ws.cell(mayor_row, 6, round(total_mayor, 2)).number_format = "#,##0.00"


def _update_tabular_sheet(
    *,
    wb: openpyxl.Workbook,
    ws: openpyxl.worksheet.worksheet.Worksheet,
    matched_sheet: str,
    cuenta_mayor: str,
    mayor_desc: str,
    pdf_parsed: ParsedSiafData,
) -> WorkbookUpdateResult:
    """Actualiza una hoja tabular SIAF (41 columnas) dentro de un libro multi-hoja."""
    from exporters import export_xlsx
    from parsers import normalize_dataframe_types
    from reconciler import reconcile_incremental

    rows = list(ws.iter_rows(values_only=True))
    headers = [str(h).strip() if h is not None else f"col_{i}" for i, h in enumerate(rows[0])]
    data_rows = [r for r in rows[1:] if any(c is not None and str(c).strip() != "" for c in r)]
    base_df = normalize_dataframe_types(pd.DataFrame(data_rows, columns=headers))
    base_parsed = ParsedSiafData(df=base_df, source_format="XLSX", raw_columns=headers)

    rec_res = reconcile_incremental(base_parsed, pdf_parsed)

    # Escribir solo la hoja coincidente preservando las demás hojas del libro
    single_buf = io.BytesIO(export_xlsx(rec_res.merged_df, new_row_indices=rec_res.new_row_indices))
    single_wb = openpyxl.load_workbook(single_buf)
    src_ws = single_wb.active

    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)
    for r_idx in range(2, src_ws.max_row + 1):
        for c_idx in range(1, src_ws.max_column + 1):
            src_cell = src_ws.cell(r_idx, c_idx)
            dst_cell = ws.cell(r_idx, c_idx, src_cell.value)
            dst_cell.number_format = src_cell.number_format
            if src_cell.fill and src_cell.fill.fill_type:
                dst_cell.fill = PatternFill(
                    start_color=src_cell.fill.start_color,
                    end_color=src_cell.fill.end_color,
                    fill_type=src_cell.fill.fill_type,
                )

    out_buf = io.BytesIO()
    wb.save(out_buf)

    return WorkbookUpdateResult(
        cuenta_mayor=cuenta_mayor,
        cuenta_mayor_desc=mayor_desc,
        matched_sheet=matched_sheet,
        all_sheets=list(wb.sheetnames),
        sheet_layout="TABULAR_SIAF",
        existing_count=rec_res.base_count,
        pdf_count=rec_res.incoming_count,
        inserted_count=rec_res.inserted_count,
        inserted_df=rec_res.new_records_df,
        updated_xlsx_bytes=out_buf.getvalue(),
        warnings=list(pdf_parsed.warnings),
    )
