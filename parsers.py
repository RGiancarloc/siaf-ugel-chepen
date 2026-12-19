"""Parsers multiformato (PDF, XLSX, DOCX, LIN, TXT) para reportes SIAF-SP."""

from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from typing import Any

import openpyxl
import pandas as pd
import pdfplumber
from docx import Document

from siaf_schema import (
    ANIO_DEFAULT,
    SHEET_NAME_SIAF,
    SIAF_41_COLUMNS,
    UNIDAD_EJECUTORA_DEFAULT,
    ZERO_PADDED_STR_COLUMNS,
    clean_text,
    format_zero_padded,
    infer_secuencia_correlativo,
    parse_amount,
    parse_cuenta,
    parse_expediente,
    parse_operacion,
    resolve_doc_catalog,
)


@dataclass
class SubtotalLine:
    """Línea de resumen extraída del PDF para auditoría matemática."""

    level: str  # "SUB-CTA" | "CUENTA"
    cuenta_key: str  # ej. "1101.1201" o "1101"
    label: str
    debe: float
    haber: float
    saldo: float


@dataclass
class ParsedSiafData:
    """Resultado estandarizado de cualquier parser de entrada."""

    df: pd.DataFrame
    source_format: str
    anio_ejercicio: int = ANIO_DEFAULT
    unidad_ejecutora: str = UNIDAD_EJECUTORA_DEFAULT
    subtotals: list[SubtotalLine] = field(default_factory=list)
    encoding_used: str = "utf-8"
    raw_columns: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


_DATE_RE = re.compile(r"\b(\d{2}/\d{2}/\d{4})\b")
_CUENTA_RE = re.compile(r"\b(\d{4}\.\d{2,6})\b")
_SUBCTA_TOTAL_RE = re.compile(
    r"MOV\.?\s*AL\s*MES\s*SUB[-\s]*CTA[:\s]*([0-9.]+)?.*?([\d,]+\.\d{2})\s+([\d,]+\.\d{2})(?:\s+(-?[\d,]+\.\d{2}))?",
    re.IGNORECASE,
)
_CUENTA_TOTAL_RE = re.compile(
    r"MOVIMIENTO\s*AL\s*MES\s*CUENTA[:\s]*(\d{4})?.*?([\d,]+\.\d{2})\s+([\d,]+\.\d{2})(?:\s+(-?[\d,]+\.\d{2}))?",
    re.IGNORECASE,
)


def decode_bytes_with_fallback(data: bytes, preferred: str = "auto") -> tuple[str, str]:
    """Decodifica bytes en UTF-8 o ANSI (cp1252/latin-1)."""
    if preferred != "auto":
        return data.decode(preferred, errors="replace"), preferred
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return data.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return data.decode("latin-1", errors="replace"), "latin-1"


def _build_record_from_pdf_fields(
    *,
    anio: int,
    unidad_ejecutora: str,
    mayor: int,
    sub_cta: int,
    fecha_doc: str,
    ca_reg_nota: str,
    doc_raw: str,
    cod_doc_raw: int | None,
    numero_doc: str,
    operacion: str,
    detalle: str,
    rubro: str,
    anio_cta_cte: str,
    banco: str,
    cta_bancaria: str,
    debe: float,
    haber: float,
    secue_operacion: int,
) -> dict[str, Any]:
    """Construye un diccionario con las 41 columnas del esquema SIAF."""
    mes = int(fecha_doc.split("/")[1]) if "/" in fecha_doc else 1
    nro_exp, exp_padded = parse_expediente(ca_reg_nota)
    is_apertura = "APERTURA" in detalle.upper() or "APERTURA" in doc_raw.upper()
    cat = resolve_doc_catalog(doc_raw, cod_doc=cod_doc_raw, is_apertura=is_apertura)
    ciclo, fase, clasificador = parse_operacion(operacion)
    secuencia, correlativo = infer_secuencia_correlativo(ciclo, is_apertura=is_apertura)
    saldo = round(debe - haber, 2)
    tipo_d_h = "D" if debe > 0 else ("H" if haber > 0 else "D")
    tipo_registro = f"{fase} {exp_padded}" if nro_exp else ""
    datos_origen = "NOT" if cat["cod.doc"] == 28 else "CTA"

    return {
        "anio_ejercicio": anio,
        "anio_contable": anio,
        "unidad_ejecutora": unidad_ejecutora,
        "mes": mes,
        "nro.asiento": cat["nro.asiento"],
        "fecha_documento": fecha_doc,
        "nro.expediente": nro_exp,
        "cod.doc": cat["cod.doc"],
        "numero_doc": clean_text(numero_doc),
        "tipo_ctb": 1,
        "des_documento": cat["des_documento"],
        "abrev.doc": cat["abrev.doc"],
        "nombre_documento": cat["nombre_documento"],
        "orden": cat["orden"],
        "secue_operacion": secue_operacion,
        "ciclo": ciclo,
        "fase": fase,
        "tipo_registro": tipo_registro,
        "secuencia": secuencia,
        "correlativo": correlativo,
        "clasificador": clasificador,
        "mayor": mayor,
        "subCta": sub_cta,
        "detalle/proveedor": clean_text(detalle),
        "rubro": format_zero_padded(rubro, 2),
        "anio.cta.cte": format_zero_padded(anio_cta_cte, 3),
        "banco": format_zero_padded(banco, 3),
        "cta.bancaria": format_zero_padded(cta_bancaria, 3),
        "tipo_d_h": tipo_d_h,
        "nota_com": clean_text(operacion),
        "debe": round(debe, 2),
        "haber": round(haber, 2),
        "saldo": saldo,
        "saldo_acumulado": saldo,
        "saldo_ca": 0.0,
        "certificado": "",
        "certificado_sec": "",
        "prioridad": "",
        "datos_origen": datos_origen,
        "fuente_financ": format_zero_padded(rubro, 2),
        "tipo_operacion": f"{ciclo}{fase}" if ciclo and fase else "",
    }


def _extract_header_metadata(text: str) -> tuple[int, str]:
    """Extrae año de ejercicio y unidad ejecutora de la cabecera del PDF SIAF."""
    anio = ANIO_DEFAULT
    m_anio = re.search(r"EJERCICIO\s*[:\-]?\s*(\d{4})|AÑO\s*[:\-]?\s*(\d{4})|\b(20\d{2})\b", text, re.IGNORECASE)
    if m_anio:
        for grp in m_anio.groups():
            if grp:
                anio = int(grp)
                break

    ue = UNIDAD_EJECUTORA_DEFAULT
    m_ue = re.search(r"(301\s+REGION\s+LA\s+LIBERTAD[^\n\r]+)", text, re.IGNORECASE)
    if m_ue:
        ue = clean_text(m_ue.group(1))
    return anio, ue


def _is_subtotal_row(row_text: str) -> bool:
    up = row_text.upper()
    return (
        "MOV. AL MES" in up
        or "MOV.AL MES" in up
        or "MOVIMIENTO AL MES" in up
        or "SALDO ANTERIOR" in up
        or "TOTAL GENERAL" in up
    )


def _try_capture_subtotal(row_text: str, current_mayor: int, current_subcta: int) -> SubtotalLine | None:
    m_sub = _SUBCTA_TOTAL_RE.search(row_text)
    if m_sub:
        key = m_sub.group(1) or f"{current_mayor}.{str(current_subcta).zfill(4)}"
        debe = parse_amount(m_sub.group(2))
        haber = parse_amount(m_sub.group(3))
        saldo = parse_amount(m_sub.group(4)) if m_sub.group(4) else round(debe - haber, 2)
        return SubtotalLine("SUB-CTA", clean_text(key), clean_text(row_text), debe, haber, saldo)

    m_cta = _CUENTA_TOTAL_RE.search(row_text)
    if m_cta:
        key = m_cta.group(1) or str(current_mayor)
        debe = parse_amount(m_cta.group(2))
        haber = parse_amount(m_cta.group(3))
        saldo = parse_amount(m_cta.group(4)) if m_cta.group(4) else round(debe - haber, 2)
        return SubtotalLine("CUENTA", clean_text(key), clean_text(row_text), debe, haber, saldo)
    return None


def parse_pdf_siaf(file_bytes: bytes) -> ParsedSiafData:
    """Extrae movimientos contables y subtotales desde un PDF SIAF 'Análisis Cuenta Registro'."""
    records: list[dict[str, Any]] = []
    subtotals: list[SubtotalLine] = []
    warnings: list[str] = []

    anio = ANIO_DEFAULT
    ue = UNIDAD_EJECUTORA_DEFAULT
    current_mayor = 1101
    current_subcta = 1201
    secue = 1

    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        if pdf.pages:
            first_text = pdf.pages[0].extract_text() or ""
            anio, ue = _extract_header_metadata(first_text)
            m_may = re.search(r"CUENTA\s+MAYOR\s*[:\-]?\s*(\d{4})\b", first_text, re.IGNORECASE)
            if not m_may:
                m_may = re.search(r"\b(\d{4})\.\d{2,6}\b", first_text)
            if m_may:
                current_mayor = int(m_may.group(1))
                current_subcta = 0

        for page in pdf.pages:
            page_records: list[dict[str, Any]] = []
            tables = page.extract_tables() or []
            if tables:
                pending_row: list[str] | None = None
                pending_cta: tuple[int, int] = (current_mayor, current_subcta)
                for table in tables:
                    for raw_row in table:
                        cells = [clean_text(c) for c in (raw_row or [])]
                        row_joined = " ".join(c for c in cells if c)
                        if not row_joined:
                            continue

                        # Detectar cambio de cuenta contable en fila de agrupación
                        m_cta_hdr = _CUENTA_RE.search(row_joined)
                        if m_cta_hdr and not _DATE_RE.search(row_joined):
                            if pending_row is not None:
                                rec = _row_cells_to_record(
                                    pending_row, anio, ue, pending_cta[0], pending_cta[1], secue
                                )
                                if rec:
                                    page_records.append(rec)
                                    secue += 1
                                pending_row = None
                            current_mayor, current_subcta = parse_cuenta(m_cta_hdr.group(1))
                            if _is_subtotal_row(row_joined):
                                sub = _try_capture_subtotal(row_joined, current_mayor, current_subcta)
                                if sub:
                                    subtotals.append(sub)
                            continue

                        if _is_subtotal_row(row_joined):
                            if pending_row is not None:
                                rec = _row_cells_to_record(
                                    pending_row, anio, ue, pending_cta[0], pending_cta[1], secue
                                )
                                if rec:
                                    page_records.append(rec)
                                    secue += 1
                                pending_row = None
                            sub = _try_capture_subtotal(row_joined, current_mayor, current_subcta)
                            if sub:
                                subtotals.append(sub)
                            continue

                        # Saltar encabezados de tabla
                        if "FECHA" in row_joined.upper() and ("DEBE" in row_joined.upper() or "DOCUMENTO" in row_joined.upper()):
                            continue
                        if "CUENTA" in row_joined.upper() and "FEC. DOC" in row_joined.upper():
                            continue

                        if _DATE_RE.search(row_joined):
                            if pending_row is not None:
                                rec = _row_cells_to_record(
                                    pending_row, anio, ue, pending_cta[0], pending_cta[1], secue
                                )
                                if rec:
                                    page_records.append(rec)
                                    secue += 1
                            pending_row = cells
                            pending_cta = (current_mayor, current_subcta)
                        elif pending_row is not None:
                            # Continuación multilínea (ej. detalle/proveedor)
                            for idx, val in enumerate(cells):
                                if val and idx < len(pending_row):
                                    pending_row[idx] = clean_text(f"{pending_row[idx]} {val}")

                if pending_row is not None:
                    rec = _row_cells_to_record(
                        pending_row, anio, ue, pending_cta[0], pending_cta[1], secue
                    )
                    if rec:
                        page_records.append(rec)
                        secue += 1

            if page_records:
                records.extend(page_records)
            else:
                # Fallback por líneas de texto cuando el PDF solo tiene bordes en la cabecera o no tiene cuadrícula
                text = page.extract_text() or ""
                text_recs, text_subs, current_mayor, current_subcta, secue = _parse_pdf_text_lines(
                    text, anio, ue, current_mayor, current_subcta, secue
                )
                records.extend(text_recs)
                subtotals.extend(text_subs)

    if not records:
        warnings.append("No se detectaron registros transaccionales en el PDF.")

    df = pd.DataFrame(records, columns=SIAF_41_COLUMNS) if records else pd.DataFrame(columns=SIAF_41_COLUMNS)
    return ParsedSiafData(
        df=df,
        source_format="PDF",
        anio_ejercicio=anio,
        unidad_ejecutora=ue,
        subtotals=subtotals,
        raw_columns=list(df.columns),
        warnings=warnings,
    )


def _extract_detalle_from_joined_line(
    joined: str,
    *,
    fecha_doc: str,
    ca_reg: str,
    numero_doc: str,
    operacion: str,
) -> str:
    """Extrae el texto de detalle/proveedor desde una línea combinada del PDF SIAF."""
    s = joined
    if fecha_doc:
        s = s.replace(fecha_doc, " ", 1)
    if operacion:
        idx = s.find(operacion)
        if idx != -1:
            s = s[idx + len(operacion):]
    if ca_reg and ca_reg != "0":
        s = re.sub(rf"\b{re.escape(ca_reg)}\b", " ", s)
    if numero_doc:
        s = re.sub(rf"\b{re.escape(numero_doc)}\b", " ", s)
    # Quitar montos numéricos (Debe, Haber, Saldo)
    s = re.sub(r"(?<![A-Za-z0-9.])(-?\d{1,3}(?:,\d{3})*\.\d{2}|-?\d+\.\d{2})(?![A-Za-z0-9.])", " ", s)
    # Quitar códigos cortos sueltos de RB, T/G, Bco, Cta.Bcria (ej. '09', '999', '001', '028', 'N', 'R')
    s = re.sub(r"\b[NRGC]\b", " ", s)
    s = re.sub(r"\b\d{2,3}\b", " ", s)
    # Quitar nombres de documento si quedaron al inicio
    for doc_kw in ("PAPELETA DEP.T6", "PAPELETA", "NOTA DE CONTAB.", "NOTA DE ABONO", "NOTA PAGO"):
        s = re.sub(rf"\b{re.escape(doc_kw)}\b", " ", s, flags=re.IGNORECASE)
    return clean_text(s)


def _row_cells_to_record(
    cells: list[str],
    anio: int,
    ue: str,
    default_mayor: int,
    default_subcta: int,
    secue: int,
) -> dict[str, Any] | None:
    """Mapea una fila de tabla PDF (SIAF Análisis Cuenta Registro) al esquema de 41 columnas."""
    non_empty = [c for c in cells if c]
    if not non_empty:
        return None
    joined = " ".join(non_empty)
    m_date = _DATE_RE.search(joined)
    if not m_date:
        return None
    fecha_doc = m_date.group(1)

    m_op = re.search(r"\b([IGC][A-Z]-\d{4,8}-[\d.]+)\b", joined, re.IGNORECASE)
    operacion = m_op.group(1) if m_op else ""

    mayor, sub_cta = default_mayor, default_subcta
    joined_without_op = joined.replace(operacion, "") if operacion else joined
    m_cta = _CUENTA_RE.search(joined_without_op)
    if m_cta:
        mayor, sub_cta = parse_cuenta(m_cta.group(1))

    # Extraer montos numéricos al final (Debe, Haber, Saldo)
    amounts = re.findall(r"(?<![A-Za-z0-9.])(-?\d{1,3}(?:,\d{3})*\.\d{2}|-?\d+\.\d{2})(?![A-Za-z0-9.])", joined)
    if len(amounts) >= 3:
        cand_debe = parse_amount(amounts[-3])
        cand_haber = parse_amount(amounts[-2])
        cand_saldo = parse_amount(amounts[-1])
        if abs(round(cand_debe - cand_haber, 2) - cand_saldo) < 0.02:
            debe, haber = cand_debe, cand_haber
        else:
            debe, haber = parse_amount(amounts[-2]), parse_amount(amounts[-1])
    elif len(amounts) == 2:
        debe, haber = parse_amount(amounts[0]), parse_amount(amounts[1])
    elif len(amounts) == 1:
        debe, haber = parse_amount(amounts[0]), 0.0
    else:
        debe, haber = 0.0, 0.0

    # Extraer CA/Reg/Nota (10 dígitos)
    m_exp = re.search(r"\b(\d{8,10})\b", joined)
    ca_reg = m_exp.group(1) if m_exp else "0"

    # Extraer documento y número
    doc_raw = "NOTA DE CONTAB"
    for key in ("PAPELETA", "NOTA DE ABONO", "NOTA PAGO", "NOTA DE CONTAB", "APERTURA"):
        if key in joined.upper():
            doc_raw = key
            break

    m_num_doc = re.search(r"\b(\d{6,9})\b", joined.replace(ca_reg, ""))
    numero_doc = m_num_doc.group(1) if m_num_doc else ""

    # Rubro, año cta, banco, cta bancaria
    rubro = "09"
    anio_cta, banco, cta_bancaria = "999", "001", "028"
    m_cta_ban = re.search(r"\b(\d{2})\s+(\d{3})\s+(\d{3})\s+(\d{3})\b", joined)
    if m_cta_ban:
        rubro, anio_cta, banco, cta_bancaria = m_cta_ban.groups()

    # Detalle: si viene en celdas separadas usar la celda de descripción; si viene en línea única extraerlo del texto
    if len(cells) > 1:
        text_candidates = [
            c for c in cells
            if c and re.search(r"[A-Za-z]{4,}", c) and not _DATE_RE.search(c)
            and c.upper() not in {"PAPELETA", "PAPELETA DEP.T6", "NOTA DE CONTAB.", "NOTA DE ABONO", "NOTA PAGO"}
            and (not operacion or operacion not in c)
        ]
        detalle = max(text_candidates, key=len) if text_candidates else ""
    else:
        detalle = ""

    if not detalle:
        detalle = _extract_detalle_from_joined_line(
            joined,
            fecha_doc=fecha_doc,
            ca_reg=ca_reg,
            numero_doc=numero_doc,
            operacion=operacion,
        )

    return _build_record_from_pdf_fields(
        anio=anio,
        unidad_ejecutora=ue,
        mayor=mayor,
        sub_cta=sub_cta,
        fecha_doc=fecha_doc,
        ca_reg_nota=ca_reg,
        doc_raw=doc_raw,
        cod_doc_raw=None,
        numero_doc=numero_doc,
        operacion=operacion,
        detalle=detalle,
        rubro=rubro,
        anio_cta_cte=anio_cta,
        banco=banco,
        cta_bancaria=cta_bancaria,
        debe=debe,
        haber=haber,
        secue_operacion=secue,
    )


def _parse_pdf_text_lines(
    text: str,
    anio: int,
    ue: str,
    current_mayor: int,
    current_subcta: int,
    secue: int,
) -> tuple[list[dict[str, Any]], list[SubtotalLine], int, int, int]:
    """Parser de respaldo línea por línea para PDFs sin cuadrícula."""
    records: list[dict[str, Any]] = []
    subtotals: list[SubtotalLine] = []
    lines = text.splitlines()
    buffer_lines: list[str] = []

    def flush_buffer() -> None:
        nonlocal secue
        if not buffer_lines:
            return
        combined = " ".join(buffer_lines)
        rec = _row_cells_to_record([combined], anio, ue, current_mayor, current_subcta, secue)
        if rec:
            records.append(rec)
            secue += 1
        buffer_lines.clear()

    def _is_page_header_line(ln: str) -> bool:
        up = ln.upper()
        return any(
            up.startswith(prefix)
            for prefix in (
                "DEPARTAMENTO:",
                "PROVINCIA:",
                "EJECUTORA:",
                "CUENTA MAYOR:",
                "FECHA:",
                "FECHA GEN",
                "HORA:",
                "PÁGINA:",
                "PAGINA:",
                "SISTEMA INTEGRADO",
                "DIRECCIÓN GENERAL",
                "DIRECCION GENERAL",
                "RELEASE ",
                "ANALISIS CUENTA REGISTRO",
            )
        )

    for line in lines:
        clean = clean_text(line)
        if not clean or _is_page_header_line(clean):
            continue
        if _is_subtotal_row(clean):
            flush_buffer()
            sub = _try_capture_subtotal(clean, current_mayor, current_subcta)
            if sub:
                subtotals.append(sub)
            continue
        m_cta = _CUENTA_RE.search(clean)
        if m_cta and not _DATE_RE.search(clean) and not re.search(r"\b[IGC][A-Z]-\d+", clean):
            flush_buffer()
            current_mayor, current_subcta = parse_cuenta(m_cta.group(1))
            continue
        if _DATE_RE.search(clean):
            flush_buffer()
            buffer_lines.append(clean)
        elif buffer_lines:
            buffer_lines.append(clean)

    flush_buffer()
    return records, subtotals, current_mayor, current_subcta, secue


def normalize_dataframe_types(df: pd.DataFrame) -> pd.DataFrame:
    """Normaliza tipos numéricos (2 decimales) y campos zero-padded en un DataFrame SIAF."""
    out = df.copy()
    for col in ("debe", "haber", "saldo", "saldo_acumulado", "saldo_ca"):
        if col in out.columns:
            out[col] = out[col].apply(parse_amount)

    for col, width in ZERO_PADDED_STR_COLUMNS.items():
        if col in out.columns:
            out[col] = out[col].apply(lambda v, w=width: format_zero_padded(v, w))

    for col in ("mayor", "subCta", "mes", "anio_ejercicio", "anio_contable", "nro.expediente", "secue_operacion"):
        if col in out.columns:
            out[col] = pd.to_numeric(out[col], errors="coerce").fillna(0).astype(int)

    return out


def parse_xlsx_siaf(file_bytes: bytes) -> ParsedSiafData:
    """Lee la hoja rpt_libro_auxiliar_cuenta_regis de un archivo .xlsx."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    sheet_name = SHEET_NAME_SIAF if SHEET_NAME_SIAF in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return ParsedSiafData(df=pd.DataFrame(columns=SIAF_41_COLUMNS), source_format="XLSX")

    headers = [str(h).strip() if h is not None else f"col_{i}" for i, h in enumerate(rows[0])]
    data_rows = [r for r in rows[1:] if any(cell is not None and str(cell).strip() != "" for cell in r)]
    df = pd.DataFrame(data_rows, columns=headers)
    df = normalize_dataframe_types(df)

    anio = int(df["anio_ejercicio"].iloc[0]) if "anio_ejercicio" in df.columns and len(df) else ANIO_DEFAULT
    ue = str(df["unidad_ejecutora"].iloc[0]) if "unidad_ejecutora" in df.columns and len(df) else UNIDAD_EJECUTORA_DEFAULT

    return ParsedSiafData(
        df=df,
        source_format="XLSX",
        anio_ejercicio=anio,
        unidad_ejecutora=ue,
        raw_columns=headers,
    )


def parse_docx_siaf(file_bytes: bytes) -> ParsedSiafData:
    """Extrae la tabla SIAF desde un archivo Word .docx."""
    doc = Document(io.BytesIO(file_bytes))
    if not doc.tables:
        return ParsedSiafData(
            df=pd.DataFrame(columns=SIAF_41_COLUMNS),
            source_format="DOCX",
            warnings=["El documento DOCX no contiene tablas."],
        )

    table = max(doc.tables, key=lambda t: len(t.rows))
    raw_rows = [[clean_text(cell.text) for cell in row.cells] for row in table.rows]
    if len(raw_rows) < 2:
        return ParsedSiafData(df=pd.DataFrame(columns=SIAF_41_COLUMNS), source_format="DOCX")

    headers = raw_rows[0]
    df = pd.DataFrame(raw_rows[1:], columns=headers)
    df = normalize_dataframe_types(df)
    return ParsedSiafData(df=df, source_format="DOCX", raw_columns=headers)


def _parse_delimited_siaf(file_bytes: bytes, source_format: str, encoding: str = "auto") -> ParsedSiafData:
    """Parser común para archivos planos .lin y .txt (UTF-8 / ANSI cp1252)."""
    text, enc_used = decode_bytes_with_fallback(file_bytes, preferred=encoding)
    lines = [ln for ln in text.splitlines() if ln.strip()]
    if not lines:
        return ParsedSiafData(df=pd.DataFrame(columns=SIAF_41_COLUMNS), source_format=source_format, encoding_used=enc_used)

    # Detectar delimitador: pipe '|', tab '\t', o punto y coma ';'
    sample = lines[0]
    sep = "|" if "|" in sample else ("\t" if "\t" in sample else (";" if ";" in sample else ","))
    df = pd.read_csv(io.StringIO("\n".join(lines)), sep=sep, dtype=str, keep_default_na=False)
    df.columns = [c.strip() for c in df.columns]
    df = normalize_dataframe_types(df)

    return ParsedSiafData(
        df=df,
        source_format=source_format,
        encoding_used=enc_used,
        raw_columns=list(df.columns),
    )


def parse_lin_siaf(file_bytes: bytes, encoding: str = "auto") -> ParsedSiafData:
    """Lee un archivo plano SIAF/bancario .lin."""
    return _parse_delimited_siaf(file_bytes, source_format="LIN", encoding=encoding)


def parse_txt_siaf(file_bytes: bytes, encoding: str = "auto") -> ParsedSiafData:
    """Lee un archivo plano .txt."""
    return _parse_delimited_siaf(file_bytes, source_format="TXT", encoding=encoding)


def parse_any_format(file_bytes: bytes, fmt: str, encoding: str = "auto") -> ParsedSiafData:
    """Despachador unificado de entrada según el formato seleccionado."""
    fmt_up = fmt.upper().strip()
    if fmt_up == "PDF":
        return parse_pdf_siaf(file_bytes)
    if fmt_up == "XLSX":
        return parse_xlsx_siaf(file_bytes)
    if fmt_up == "DOCX":
        return parse_docx_siaf(file_bytes)
    if fmt_up == "LIN":
        return parse_lin_siaf(file_bytes, encoding=encoding)
    if fmt_up == "TXT":
        return parse_txt_siaf(file_bytes, encoding=encoding)
    raise ValueError(f"Formato de entrada no soportado: {fmt}")
