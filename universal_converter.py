"""Motor universal y agnóstico de conversión bidireccional (.lis/.txt/.prn ⇄ .xlsx / .pdf) con reconstrucción 1:1."""

from __future__ import annotations

import io
import json
import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape, portrait
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

SCHEMA_SHEET_NAME = "_SCHEMA_MAP"
DATA_SHEET_NAME = "Datos"
_CHUNK_SIZE = 30000

_KV_PAIR_RE = re.compile(r"([A-Za-zÁÉÍÓÚÜÑáéíóúüñ0-9./°º()\- ]{2,40}?)\s*([:=])\s*(.+?)(?=\s{2,}[A-Za-zÁÉÍÓÚÜÑáéíóúüñ0-9./°º()\- ]{2,40}?\s*[:=]|$)")
_SEP_LINE_RE = re.compile(r"^\s*([=\-*_~])\1{4,}\s*$")
_SINGLE_CHAR_SEP_RE = re.compile(r"^\s*[.|*#]\s*$")
_CONCEPT_AMOUNT_RE = re.compile(
    r"^(.+?)\s+([+-]?\s*\d{1,3}(?:,\d{3})*\.\d{2}|[+-]?\s*\d+\.\d{2})\s*$"
)
_NUMERIC_DECIMAL_RE = re.compile(r"^[+-]?\d{1,3}(?:,\d{3})*\.\d{2}$|^[+-]?\d+\.\d{2}$")
_LEADING_ZERO_CODE_RE = re.compile(r"^0\d+$")


@dataclass
class SchemaSlot:
    """Especificación posicional de un placeholder en una línea plantilla."""

    col: str
    width: int
    align: str = "left"  # "left" | "right" | "center"
    pad_char: str = " "
    is_numeric: bool = False
    decimals: int = 2
    comma_sep: bool = False
    has_sign: bool = False


@dataclass
class ParsedUniversalReport:
    """Resultado del análisis agnóstico de un archivo de texto plano."""

    mode: str  # "MODO_A_BLOQUES" | "MODO_B_ANCHO_FIJO" | "MODO_B_DELIMITADO"
    df: pd.DataFrame
    schema_map: dict[str, Any]
    encoding: str = "utf-8"
    newline: str = "\n"
    raw_text: str = ""
    warnings: list[str] = field(default_factory=list)


def _register_unicode_mono_font() -> str:
    """Registra una fuente monoespaciada compatible con UTF-8 (tildes y Ñ) para ReportLab."""
    candidates = [
        ("ConsolasMono", r"C:\Windows\Fonts\consola.ttf"),
        ("CourierNewMono", r"C:\Windows\Fonts\cour.ttf"),
        ("LucidaConsoleMono", r"C:\Windows\Fonts\lucon.ttf"),
        ("DejaVuSansMono", "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf"),
    ]
    for name, path in candidates:
        if name in pdfmetrics.getRegisteredFontNames():
            return name
        if os.path.exists(path):
            try:
                pdfmetrics.registerFont(TTFont(name, path))
                return name
            except Exception:
                continue
    return "Courier"


def _sanitize_col_name(name: str, existing: set[str]) -> str:
    """Normaliza un nombre de columna único."""
    cleaned = re.sub(r"\s+", " ", name.strip())
    if not cleaned:
        cleaned = "COL"
    base = cleaned
    idx = 2
    while cleaned in existing:
        cleaned = f"{base}_{idx}"
        idx += 1
    existing.add(cleaned)
    return cleaned


def _infer_value_and_type(raw_val: str) -> tuple[Any, dict[str, Any]]:
    """Infiere tipo estricto (código con cero a la izquierda -> str, decimal -> float, etc.)."""
    stripped = raw_val.strip()
    meta: dict[str, Any] = {"is_numeric": False, "decimals": 2, "comma_sep": False, "has_sign": False}
    if not stripped:
        return "", meta

    # Códigos con ceros a la izquierda (DNI, cuentas, correlativos) -> Texto obligatorio
    if _LEADING_ZERO_CODE_RE.match(stripped):
        return stripped, meta

    # Montos decimales (con o sin comas de miles y signo)
    compact = stripped.replace(" ", "")
    if _NUMERIC_DECIMAL_RE.match(compact):
        meta["is_numeric"] = True
        meta["comma_sep"] = "," in compact
        meta["has_sign"] = compact.startswith("+") or compact.startswith("-")
        val = float(compact.replace(",", ""))
        return round(val, 2), meta

    return stripped, meta


def _format_value_for_slot(val: Any, slot: dict[str, Any]) -> str:
    """Formatea un valor respetando exactamente ancho, alineación y decimales del slot original."""
    width = int(slot.get("width", 0))
    align = slot.get("align", "left")
    pad_char = slot.get("pad_char", " ") or " "
    is_numeric = bool(slot.get("is_numeric", False))
    decimals = int(slot.get("decimals", 2))
    comma_sep = bool(slot.get("comma_sep", False))
    has_sign = bool(slot.get("has_sign", False))

    if val is None or (isinstance(val, float) and pd.isna(val)):
        text = ""
    elif is_numeric:
        try:
            num = float(str(val).replace(",", ""))
            fmt = f"{{:{',' if comma_sep else ''}.{decimals}f}}"
            text = fmt.format(num)
            if has_sign and num > 0 and not text.startswith("+"):
                text = f"+{text}"
        except ValueError:
            text = str(val)
    else:
        text = str(val)

    if width <= 0:
        return text
    if len(text) > width:
        return text[:width]
    if align == "right":
        return text.rjust(width, pad_char)
    if align == "center":
        return text.center(width, pad_char)
    return text.ljust(width, pad_char)


def _detect_alignment(raw_slice: str) -> str:
    """Infiere alineación dentro de un campo de ancho fijo."""
    if not raw_slice.strip():
        return "left"
    left_sp = len(raw_slice) - len(raw_slice.lstrip(" "))
    right_sp = len(raw_slice) - len(raw_slice.rstrip(" "))
    if left_sp > right_sp and left_sp > 0:
        return "right"
    if left_sp > 0 and right_sp > 0 and abs(left_sp - right_sp) <= 1:
        return "center"
    return "left"


class UniversalReportConverter:
    """Motor universal y agnóstico de conversión bidireccional (.lis/.txt ⇄ .xlsx / .pdf)."""

    def __init__(self) -> None:
        self.last_parsed: ParsedUniversalReport | None = None

    def inspect_and_parse(self, file_path: str | Path) -> ParsedUniversalReport:
        """Lee un archivo .lis/.txt/.prn en UTF-8, detecta el paradigma y extrae datos + mapa 1:1."""
        raw_bytes = Path(file_path).read_bytes()
        return self.inspect_and_parse_bytes(raw_bytes)

    def inspect_and_parse_bytes(self, raw_bytes: bytes) -> ParsedUniversalReport:
        """Versión en memoria de inspect_and_parse para integración con interfaces web."""
        if raw_bytes.startswith(b"\xef\xbb\xbf"):
            encoding = "utf-8-sig"
            text = raw_bytes.decode("utf-8-sig", errors="replace")
        else:
            encoding = "utf-8"
            try:
                text = raw_bytes.decode("utf-8")
            except UnicodeDecodeError:
                encoding = "cp1252"
                text = raw_bytes.decode("cp1252", errors="replace")

        newline = "\r\n" if "\r\n" in text else "\n"
        norm_text = text.replace("\r\n", "\n")
        trailing_newline = norm_text.endswith("\n")

        # Clasificación automática: Modo A (Bloques repetitivos) vs Modo B (Tabular)
        if self._looks_like_block_report(norm_text):
            parsed = self._parse_mode_a_blocks(norm_text, encoding=encoding, newline=newline)
        else:
            parsed = self._parse_mode_b_tabular(norm_text, encoding=encoding, newline=newline)

        parsed.schema_map["trailing_newline"] = trailing_newline
        parsed.raw_text = norm_text
        self.last_parsed = parsed
        return parsed

    def _looks_like_block_report(self, norm_text: str) -> bool:
        """Determina si el texto corresponde a Modo A (bloques repetitivos) o Modo B (tabular)."""
        if "\f" in norm_text:
            # Múltiples páginas con pares clave:valor indican boletas/fichas
            kv_hits = sum(1 for ln in norm_text.splitlines() if len(_KV_PAIR_RE.findall(ln)) >= 1)
            if kv_hits >= 2:
                return True

        lines = norm_text.splitlines()
        kv_lines = sum(1 for ln in lines if _KV_PAIR_RE.search(ln))
        single_char_seps = sum(1 for ln in lines if _SINGLE_CHAR_SEP_RE.match(ln))
        # Si hay varios pares Clave:Valor o separadores de registro de un carácter
        if single_char_seps >= 1 and kv_lines >= 2:
            return True
        if kv_lines >= max(3, len(lines) // 6):
            # Verificar si hay repetición de una etiqueta o separadores múltiples
            sep_count = sum(1 for ln in lines if _SEP_LINE_RE.match(ln))
            if sep_count >= 2 or "\f" in norm_text:
                return True
        return False

    # ------------------------------------------------------------------
    # MODO A: REPORTE MULTI-REGISTRO / BLOQUES REPETITIVOS
    # ------------------------------------------------------------------
    def _split_blocks(self, norm_text: str, newline: str = "\n") -> tuple[list[list[str]], list[str]]:
        """Divide el texto en bloques de registro y guarda el separador exacto entre cada par."""
        if "\f" in norm_text:
            pages = norm_text.split("\f")
            non_empty_pages = [p for p in pages if p.strip()]
            blocks = [p.splitlines() for p in non_empty_pages]
            seps: list[str] = []
            for p in non_empty_pages[:-1]:
                seps.append((newline if p.endswith("\n") else "") + "\f")
            return blocks, seps

        lines = norm_text.splitlines()
        blocks: list[list[str]] = []
        seps: list[str] = []
        current: list[str] = []

        # Detectar encabezado institucional repetido
        first_non_empty = next((ln for ln in lines if ln.strip()), "")
        repeated_hdr = first_non_empty if first_non_empty and lines.count(first_non_empty) >= 2 else ""

        for ln in lines:
            if _SINGLE_CHAR_SEP_RE.match(ln):
                if current:
                    blocks.append(current)
                    current = []
                    seps.append(ln)
                continue
            if repeated_hdr and ln == repeated_hdr and current:
                blocks.append(current)
                current = [ln]
                seps.append("")
                continue
            current.append(ln)

        if current:
            blocks.append(current)

        # Fallback si solo quedó 1 bloque pero hay líneas separadoras === / ---
        if len(blocks) <= 1 and lines:
            sep_indices = [i for i, ln in enumerate(lines) if _SEP_LINE_RE.match(ln)]
            if len(sep_indices) >= 2:
                # Si la primera línea de bloque se repite después de separadores, ya fue capturada;
                # si no, dividir por líneas en blanco dobles o separadores externos
                pass

        return blocks, seps

    def _parse_mode_a_blocks(self, norm_text: str, *, encoding: str, newline: str) -> ParsedUniversalReport:
        blocks, seps = self._split_blocks(norm_text, newline=newline)
        records: list[dict[str, Any]] = []
        record_skeletons: list[dict[str, Any]] = []
        all_columns: list[str] = []
        col_types: dict[str, str] = {}

        for blk_lines in blocks:
            row_data: dict[str, Any] = {}
            used_cols: set[str] = set()
            skeleton_lines: list[dict[str, Any]] = []
            in_subtable = False

            for ln in blk_lines:
                if _SEP_LINE_RE.match(ln):
                    in_subtable = not in_subtable
                    skeleton_lines.append({"template": ln, "slots": []})
                    continue

                # 1) Pares Clave : Valor o Clave = Valor (uno o varios por línea)
                kv_matches = list(_KV_PAIR_RE.finditer(ln))
                if kv_matches and not in_subtable:
                    tpl_parts: list[str] = []
                    slots: list[dict[str, Any]] = []
                    cursor = 0
                    for m in kv_matches:
                        label_raw = m.group(1).strip()
                        val_raw = m.group(3)
                        # Inicio exacto del valor dentro de ln
                        val_start = m.start(3)
                        val_end = m.end(3)
                        col_name = _sanitize_col_name(label_raw, used_cols)
                        if col_name not in all_columns:
                            all_columns.append(col_name)

                        typed_val, meta = _infer_value_and_type(val_raw)
                        row_data[col_name] = typed_val
                        col_types[col_name] = "number" if meta["is_numeric"] else (
                            "text" if isinstance(typed_val, str) and _LEADING_ZERO_CODE_RE.match(typed_val) else col_types.get(col_name, "text")
                        )

                        tpl_parts.append(ln[cursor:val_start])
                        tpl_parts.append(f"{{{{{col_name}}}}}")
                        slots.append({
                            "col": col_name,
                            "width": len(val_raw),
                            "align": _detect_alignment(val_raw),
                            "pad_char": " ",
                            **meta,
                        })
                        cursor = val_end

                    tpl_parts.append(ln[cursor:])
                    skeleton_lines.append({"template": "".join(tpl_parts), "slots": slots})
                    continue

                # 2) Sub-tabla interna de Concepto + Monto (ej. dentro de ---- / ====)
                if in_subtable:
                    # Puede haber dos columnas paralelas de Concepto + Monto separadas por 3+ espacios
                    m_ca = _CONCEPT_AMOUNT_RE.match(ln.strip())
                    if m_ca:
                        concept_raw = m_ca.group(1).strip()
                        amt_raw = m_ca.group(2)
                        col_name = _sanitize_col_name(concept_raw, used_cols)
                        if col_name not in all_columns:
                            all_columns.append(col_name)

                        typed_val, meta = _infer_value_and_type(amt_raw)
                        row_data[col_name] = typed_val
                        col_types[col_name] = "number"

                        idx_amt = ln.rfind(amt_raw)
                        tpl = f"{ln[:idx_amt]}{{{{{col_name}}}}}{ln[idx_amt + len(amt_raw):]}"
                        skeleton_lines.append({
                            "template": tpl,
                            "slots": [{
                                "col": col_name,
                                "width": len(amt_raw),
                                "align": "right",
                                "pad_char": " ",
                                **meta,
                            }],
                        })
                        continue

                # 3) Línea literal / estática (título, pie, etc.)
                skeleton_lines.append({"template": ln, "slots": []})

            records.append(row_data)
            record_skeletons.append({"lines": skeleton_lines})

        df = pd.DataFrame(records, columns=all_columns) if all_columns else pd.DataFrame()
        schema_map = {
            "version": 1,
            "mode": "MODO_A_BLOQUES",
            "encoding": encoding,
            "newline": newline,
            "columns": all_columns,
            "column_types": col_types,
            "separators": seps,
            "record_skeletons": record_skeletons,
        }
        return ParsedUniversalReport(
            mode="MODO_A_BLOQUES",
            df=df,
            schema_map=schema_map,
            encoding=encoding,
            newline=newline,
        )

    # ------------------------------------------------------------------
    # MODO B: REPORTE TABULAR (DELIMITADO O ANCHO FIJO)
    # ------------------------------------------------------------------
    def _parse_mode_b_tabular(self, norm_text: str, *, encoding: str, newline: str) -> ParsedUniversalReport:
        lines = norm_text.splitlines()
        non_empty = [ln for ln in lines if ln.strip()]
        if not non_empty:
            return ParsedUniversalReport(
                mode="MODO_B_ANCHO_FIJO",
                df=pd.DataFrame(),
                schema_map={"version": 1, "mode": "MODO_B_ANCHO_FIJO", "encoding": encoding, "newline": newline},
                encoding=encoding,
                newline=newline,
                warnings=["El archivo de entrada está vacío."],
            )

        # Detectar delimitador explícito (|, ;, \t)
        for delim in ("|", "\t", ";"):
            counts = [ln.count(delim) for ln in non_empty[:30]]
            if counts and max(counts) >= 2 and sum(1 for c in counts if c == max(counts)) >= max(2, len(counts) // 2):
                return self._parse_delimited_tabular(lines, delim=delim, encoding=encoding, newline=newline)

        return self._parse_fixed_width_tabular(lines, encoding=encoding, newline=newline)

    def _parse_delimited_tabular(
        self, lines: list[str], *, delim: str, encoding: str, newline: str
    ) -> ParsedUniversalReport:
        # Encontrar primera línea con el delimitador mayoritario como cabecera de columnas
        max_cols = max(ln.count(delim) for ln in lines if ln.strip()) + 1
        hdr_idx = next(i for i, ln in enumerate(lines) if ln.count(delim) + 1 == max_cols)

        prefix_lines = lines[:hdr_idx]
        raw_headers = [h.strip() for h in lines[hdr_idx].split(delim)]
        used: set[str] = set()
        columns = [_sanitize_col_name(h, used) for h in raw_headers]

        records: list[dict[str, Any]] = []
        row_skeletons: list[dict[str, Any]] = []
        col_types: dict[str, str] = {}

        for ln in lines[hdr_idx + 1:]:
            if not ln.strip() or _SEP_LINE_RE.match(ln):
                row_skeletons.append({"kind": "literal", "template": ln, "slots": []})
                continue
            parts = ln.split(delim)
            if len(parts) != len(columns):
                row_skeletons.append({"kind": "literal", "template": ln, "slots": []})
                continue

            row_data: dict[str, Any] = {}
            tpl_parts: list[str] = []
            slots: list[dict[str, Any]] = []
            for idx, (col_name, raw_cell) in enumerate(zip(columns, parts)):
                typed_val, meta = _infer_value_and_type(raw_cell)
                row_data[col_name] = typed_val
                if meta["is_numeric"]:
                    col_types[col_name] = "number"
                elif col_name not in col_types:
                    col_types[col_name] = "text"
                tpl_parts.append(f"{{{{{col_name}}}}}")
                slots.append({
                    "col": col_name,
                    "width": len(raw_cell),
                    "align": _detect_alignment(raw_cell),
                    "pad_char": " ",
                    **meta,
                })
                if idx < len(columns) - 1:
                    tpl_parts.append(delim)

            records.append(row_data)
            row_skeletons.append({"kind": "data", "row_idx": len(records) - 1, "template": "".join(tpl_parts), "slots": slots})

        df = pd.DataFrame(records, columns=columns)
        schema_map = {
            "version": 1,
            "mode": "MODO_B_DELIMITADO",
            "delimiter": delim,
            "encoding": encoding,
            "newline": newline,
            "columns": columns,
            "column_types": col_types,
            "prefix_lines": prefix_lines,
            "header_line": lines[hdr_idx],
            "row_skeletons": row_skeletons,
        }
        return ParsedUniversalReport(mode="MODO_B_DELIMITADO", df=df, schema_map=schema_map, encoding=encoding, newline=newline)

    def _parse_fixed_width_tabular(
        self, lines: list[str], *, encoding: str, newline: str
    ) -> ParsedUniversalReport:
        """Detecta límites de columnas por histograma vertical de espacios en blanco."""
        # Identificar líneas de cuerpo densas (ignorar títulos cortos y líneas separadoras)
        candidate_indices = [
            i for i, ln in enumerate(lines)
            if ln.strip() and not _SEP_LINE_RE.match(ln) and len(ln.strip()) >= 12
        ]
        if not candidate_indices:
            return ParsedUniversalReport(
                mode="MODO_B_ANCHO_FIJO",
                df=pd.DataFrame({"LINEA": lines}),
                schema_map={"version": 1, "mode": "MODO_B_ANCHO_FIJO", "encoding": encoding, "newline": newline},
                encoding=encoding,
                newline=newline,
            )

        # Ubicar inicio de tabla: primera línea seguida de separador o con >=1 separación multi-espacio
        hdr_idx = candidate_indices[0]
        found_sep = False
        for idx in candidate_indices[:-1]:
            if _SEP_LINE_RE.match(lines[idx + 1]):
                hdr_idx = idx
                found_sep = True
                break
        if not found_sep:
            for idx in candidate_indices:
                if re.search(r" {2,}", lines[idx].strip()):
                    hdr_idx = idx
                    break

        body_lines = [
            ln for ln in lines[hdr_idx:]
            if ln.strip() and not _SEP_LINE_RE.match(ln)
        ]
        max_len = max(len(ln) for ln in body_lines)
        padded_body = [ln.ljust(max_len) for ln in body_lines]

        # Histograma vertical de espacios: columnas donde >= 85% de líneas tienen espacio
        threshold = max(1, int(len(padded_body) * 0.85))
        raw_space_col = [
            sum(1 for ln in padded_body if ln[pos] == " ") >= threshold
            for pos in range(max_len)
        ]
        # Exigir al menos 2 espacios consecutivos para separar columnas (evita partir nombres con 1 espacio)
        is_space_col = list(raw_space_col)
        for pos in range(max_len):
            if raw_space_col[pos]:
                prev_sp = raw_space_col[pos - 1] if pos > 0 else False
                next_sp = raw_space_col[pos + 1] if pos + 1 < max_len else False
                if not prev_sp and not next_sp:
                    is_space_col[pos] = False

        # Construir rangos (start, end) de contenido no-espacio
        col_ranges: list[tuple[int, int]] = []
        in_col = False
        start = 0
        for pos, sp in enumerate(is_space_col):
            if not sp and not in_col:
                in_col = True
                start = pos
            elif sp and in_col:
                in_col = False
                col_ranges.append((start, pos))
        if in_col:
            col_ranges.append((start, max_len))

        if not col_ranges:
            col_ranges = [(0, max_len)]

        # Expandir cada rango hasta el siguiente para preservar el ancho exacto 1:1
        full_slices: list[tuple[int, int]] = []
        for idx, (s, e) in enumerate(col_ranges):
            next_s = col_ranges[idx + 1][0] if idx + 1 < len(col_ranges) else max_len
            full_slices.append((s if idx > 0 else 0, next_s))

        hdr_line = lines[hdr_idx].ljust(max_len)
        used: set[str] = set()
        columns = [_sanitize_col_name(hdr_line[s:e].strip() or f"COL_{i+1}", used) for i, (s, e) in enumerate(full_slices)]

        prefix_lines = lines[:hdr_idx]
        records: list[dict[str, Any]] = []
        row_skeletons: list[dict[str, Any]] = []
        col_types: dict[str, str] = {}

        for ln in lines[hdr_idx + 1:]:
            if not ln.strip() or _SEP_LINE_RE.match(ln) or re.match(r"^\s*(TOTAL|SUBTOTAL)\b", ln, re.IGNORECASE):
                row_skeletons.append({"kind": "literal", "template": ln, "slots": []})
                continue

            ln_pad = ln.ljust(max_len)
            row_data: dict[str, Any] = {}
            tpl_parts: list[str] = []
            slots: list[dict[str, Any]] = []

            for col_name, (s, e) in zip(columns, full_slices):
                raw_slice = ln_pad[s:e]
                typed_val, meta = _infer_value_and_type(raw_slice)
                row_data[col_name] = typed_val
                if meta["is_numeric"]:
                    col_types[col_name] = "number"
                elif col_name not in col_types:
                    col_types[col_name] = "text"

                tpl_parts.append(f"{{{{{col_name}}}}}")
                slots.append({
                    "col": col_name,
                    "width": len(raw_slice),
                    "align": _detect_alignment(raw_slice),
                    "pad_char": " ",
                    **meta,
                })

            records.append(row_data)
            row_skeletons.append({"kind": "data", "row_idx": len(records) - 1, "template": "".join(tpl_parts), "slots": slots})

        df = pd.DataFrame(records, columns=columns)
        schema_map = {
            "version": 1,
            "mode": "MODO_B_ANCHO_FIJO",
            "encoding": encoding,
            "newline": newline,
            "columns": columns,
            "column_types": col_types,
            "prefix_lines": prefix_lines,
            "header_line": lines[hdr_idx],
            "row_skeletons": row_skeletons,
        }
        return ParsedUniversalReport(mode="MODO_B_ANCHO_FIJO", df=df, schema_map=schema_map, encoding=encoding, newline=newline)

    # ------------------------------------------------------------------
    # FLUJO 1: .lis / .txt -> .xlsx (Datos + _SCHEMA_MAP oculta)
    # ------------------------------------------------------------------
    def to_excel(self, output_xlsx: str | Path, parsed: ParsedUniversalReport | None = None) -> Path:
        """Genera el Excel con hoja 'Datos' tipada y hoja oculta '_SCHEMA_MAP' para reconstrucción 1:1."""
        data = parsed or self.last_parsed
        if data is None:
            raise ValueError("Debe ejecutar inspect_and_parse antes de exportar a Excel.")

        xlsx_bytes = self.to_excel_bytes(data)
        out_path = Path(output_xlsx)
        out_path.write_bytes(xlsx_bytes)
        return out_path

    def _build_1to1_sheet(self, wb: openpyxl.Workbook, data: ParsedUniversalReport) -> None:
        """Crea la hoja principal 'Reporte_1a1' con el contenido exacto 1:1 y formato visual."""
        ws_1a1 = wb.active
        ws_1a1.title = "Reporte_1a1"
        ws_1a1.views.sheetView[0].showGridLines = True
        ws_1a1.freeze_panes = "A2"

        # Estilos profesionales (fuente monoespaciada para alinear columnas 1:1)
        banner_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        banner_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

        hdr_fill = PatternFill(start_color="E9EFF7", end_color="E9EFF7", fill_type="solid")
        hdr_font = Font(name="Consolas", size=10.5, bold=True, color="1F4E78")
        hdr_border = Border(bottom=Side(style="medium", color="8EA9DB"))

        total_fill = PatternFill(start_color="D1E7DD", end_color="D1E7DD", fill_type="solid")
        total_font = Font(name="Consolas", size=10, bold=True, color="0F5132")
        total_border = Border(
            top=Side(style="thin", color="A3CFBB"),
            bottom=Side(style="double", color="A3CFBB"),
        )

        sep_fill = PatternFill(start_color="F3F4F6", end_color="F3F4F6", fill_type="solid")
        sep_font = Font(name="Consolas", size=9, color="6B7280")

        page_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        page_font = Font(name="Consolas", size=9, italic=True, color="1F4E78")

        even_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        odd_fill = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")
        body_font = Font(name="Consolas", size=10, color="1F2937")
        body_border = Border(
            left=Side(style="thin", color="E5E7EB"),
            right=Side(style="thin", color="E5E7EB"),
            bottom=Side(style="hair", color="E5E7EB"),
        )
        left_align = Alignment(horizontal="left", vertical="center", wrap_text=False)
        center_align = Alignment(horizontal="center", vertical="center")

        banner_cell = ws_1a1.cell(
            1,
            1,
            f"REPORTE 1:1 ({data.mode} | {data.encoding.upper()}) — CONTENIDO ORIGINAL PRESERVADO",
        )
        banner_cell.fill = banner_fill
        banner_cell.font = banner_font
        banner_cell.alignment = left_align
        ws_1a1.row_dimensions[1].height = 24

        raw_text = data.raw_text
        if not raw_text and data.schema_map:
            raw_text = self._reconstruct_from_schema(data.df, data.schema_map)

        pages = raw_text.split("\f")
        r_idx = 2
        max_line_len = 40

        for p_idx, page in enumerate(pages):
            if p_idx > 0:
                ws_1a1.row_breaks.append(Break(id=r_idx - 1))
                p_cell = ws_1a1.cell(r_idx, 1, f"─── SALTO DE PÁGINA ({p_idx + 1}) ───")
                p_cell.fill = page_fill
                p_cell.font = page_font
                p_cell.alignment = center_align
                p_cell.number_format = "@"
                ws_1a1.row_dimensions[r_idx].height = 16
                r_idx += 1

            lines = page.splitlines()
            first_line = next((ln for ln in lines if ln.strip()), "")
            for ln in lines:
                max_line_len = max(max_line_len, len(ln))
                cell = ws_1a1.cell(r_idx, 1, ln)
                cell.number_format = "@"
                cell.alignment = left_align

                stripped = ln.strip()
                upper = stripped.upper()
                if _SEP_LINE_RE.match(ln) or _SINGLE_CHAR_SEP_RE.match(ln):
                    cell.fill = sep_fill
                    cell.font = sep_font
                    ws_1a1.row_dimensions[r_idx].height = 15
                elif re.search(r"\b(TOTAL|SUBTOTAL|NETO A PAGAR|RESUMEN)\b", upper):
                    cell.fill = total_fill
                    cell.font = total_font
                    cell.border = total_border
                    ws_1a1.row_dimensions[r_idx].height = 20
                elif stripped and (
                    ln == first_line
                    or re.search(r"\b(UGEL|BOLETA|PLANILLA|PADRON|REPORTE|MINISTERIO)\b", upper)
                ) and ":" not in stripped:
                    cell.fill = hdr_fill
                    cell.font = hdr_font
                    cell.border = hdr_border
                    ws_1a1.row_dimensions[r_idx].height = 20
                else:
                    cell.fill = even_fill if (r_idx % 2 == 0) else odd_fill
                    cell.font = body_font
                    cell.border = body_border
                    ws_1a1.row_dimensions[r_idx].height = 18
                r_idx += 1

        ws_1a1.column_dimensions["A"].width = min(max(max_line_len + 4, 50), 180)

    def to_excel_bytes(self, data: ParsedUniversalReport) -> bytes:
        """Genera los bytes del archivo .xlsx con hoja 'Reporte_1a1', 'Datos' y '_SCHEMA_MAP'."""
        wb = openpyxl.Workbook()
        self._build_1to1_sheet(wb, data)

        ws = wb.create_sheet(DATA_SHEET_NAME)

        df = data.df
        columns = list(df.columns)
        col_types = data.schema_map.get("column_types", {})

        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        thin = Side(style="thin", color="D9D9D9")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        body_font = Font(name="Calibri", size=10)
        right_align = Alignment(horizontal="right")
        apply_heavy_styles = (len(df) * len(columns)) <= 25000

        for c_idx, col_name in enumerate(columns, start=1):
            cell = ws.cell(1, c_idx, col_name)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

        records_matrix = df.where(pd.notna(df), "").values.tolist()
        for r_idx, row_vals in enumerate(records_matrix, start=2):
            for c_idx, (col_name, val) in enumerate(zip(columns, row_vals), start=1):
                cell = ws.cell(r_idx, c_idx, val)
                if apply_heavy_styles:
                    cell.font = body_font
                    cell.border = border
                if isinstance(val, (int, float)) and not isinstance(val, bool) and col_types.get(col_name) == "number":
                    cell.number_format = "#,##0.00"
                    if apply_heavy_styles:
                        cell.alignment = right_align
                elif isinstance(val, str) and val != "" and (_LEADING_ZERO_CODE_RE.match(val) or col_types.get(col_name) == "text"):
                    cell.number_format = "@"

        for c_idx, col_name in enumerate(columns, start=1):
            sample_lens = [len(str(v)) for v in df[col_name].head(50).tolist()]
            ws.column_dimensions[get_column_letter(c_idx)].width = min(max([len(str(col_name))] + sample_lens) + 3, 45)

        # Hoja oculta _SCHEMA_MAP con JSON serializado en fragmentos <= 30k caracteres
        ws_map = wb.create_sheet(SCHEMA_SHEET_NAME)
        ws_map.sheet_state = "hidden"
        payload = json.dumps(data.schema_map, ensure_ascii=False)
        chunks = [payload[i:i + _CHUNK_SIZE] for i in range(0, len(payload), _CHUNK_SIZE)] or ["{}"]
        ws_map.cell(1, 1, "chunk_index")
        ws_map.cell(1, 2, "json_payload")
        for idx, chunk in enumerate(chunks, start=1):
            ws_map.cell(idx + 1, 1, idx)
            ws_map.cell(idx + 1, 2, chunk)

        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue()

    # ------------------------------------------------------------------
    # FLUJO 2: .xlsx -> .lis / .txt (Reconstrucción 1:1 o Fallback)
    # ------------------------------------------------------------------
    def from_excel_to_text(self, input_xlsx: str | Path, output_txt: str | Path) -> Path:
        """Reconstruye el archivo plano 1:1 en UTF-8 desde Excel usando _SCHEMA_MAP o fallback tabular."""
        xlsx_bytes = Path(input_xlsx).read_bytes()
        out_bytes, _, _ = self.from_excel_bytes_to_text(xlsx_bytes)
        out_path = Path(output_txt)
        out_path.write_bytes(out_bytes)
        return out_path

    def from_excel_bytes_to_text(self, xlsx_bytes: bytes) -> tuple[bytes, str, bool]:
        """Reconstruye bytes UTF-8 desde bytes XLSX. Retorna (bytes, encoding, used_schema_map)."""
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
        ws_data = wb[DATA_SHEET_NAME] if DATA_SHEET_NAME in wb.sheetnames else wb.active

        rows = list(ws_data.iter_rows(values_only=True))
        if not rows:
            return b"", "utf-8", False

        headers = [str(h) if h is not None else f"COL_{i+1}" for i, h in enumerate(rows[0])]
        data_rows = rows[1:]
        df = pd.DataFrame(data_rows, columns=headers)

        schema_map: dict[str, Any] | None = None
        if SCHEMA_SHEET_NAME in wb.sheetnames:
            ws_map = wb[SCHEMA_SHEET_NAME]
            chunks = [
                str(r[1])
                for r in ws_map.iter_rows(min_row=2, max_col=2, values_only=True)
                if r[1] is not None
            ]
            if chunks:
                schema_map = json.loads("".join(chunks))

        if schema_map:
            text_out = self._reconstruct_from_schema(df, schema_map)
            enc = schema_map.get("encoding", "utf-8")
            return text_out.encode(enc, errors="replace"), enc, True

        # Fallback inteligente para Excel sin _SCHEMA_MAP
        text_out = self._fallback_tabular_text(df)
        return text_out.encode("utf-8"), "utf-8", False

    def _reconstruct_from_schema(self, df: pd.DataFrame, schema_map: dict[str, Any]) -> str:
        mode = schema_map.get("mode", "")
        newline = schema_map.get("newline", "\n")

        if mode == "MODO_A_BLOQUES":
            skeletons = schema_map.get("record_skeletons", [])
            seps = schema_map.get("separators", [])
            out_blocks: list[str] = []

            for idx, (_, row) in enumerate(df.iterrows()):
                skel = skeletons[idx] if idx < len(skeletons) else (skeletons[-1] if skeletons else {"lines": []})
                rendered_lines: list[str] = []
                for line_spec in skel.get("lines", []):
                    line_str = line_spec["template"]
                    for slot in line_spec.get("slots", []):
                        col = slot["col"]
                        val = row.get(col, "")
                        formatted = _format_value_for_slot(val, slot)
                        line_str = line_str.replace(f"{{{{{col}}}}}", formatted, 1)
                    rendered_lines.append(line_str)
                out_blocks.append(newline.join(rendered_lines))

            if seps and "\f" in seps[0]:
                parts: list[str] = []
                for idx, blk in enumerate(out_blocks):
                    parts.append(blk)
                    if idx < len(seps):
                        parts.append(seps[idx])
                res = "".join(parts)
            else:
                parts = []
                for idx, blk in enumerate(out_blocks):
                    parts.append(blk)
                    if idx < len(seps) and seps[idx]:
                        parts.append(seps[idx])
                res = newline.join(parts)
            return res + (newline if schema_map.get("trailing_newline") else "")

        # Modo B (Delimitado o Ancho Fijo)
        out_lines: list[str] = []
        out_lines.extend(schema_map.get("prefix_lines", []))
        if "header_line" in schema_map:
            out_lines.append(schema_map["header_line"])

        for skel in schema_map.get("row_skeletons", []):
            if skel.get("kind") == "literal":
                out_lines.append(skel["template"])
                continue
            r_idx = int(skel.get("row_idx", 0))
            if r_idx >= len(df):
                continue
            row = df.iloc[r_idx]
            line_str = skel["template"]
            for slot in skel.get("slots", []):
                col = slot["col"]
                val = row.get(col, "")
                formatted = _format_value_for_slot(val, slot)
                line_str = line_str.replace(f"{{{{{col}}}}}", formatted, 1)
            out_lines.append(line_str)

        res = newline.join(out_lines)
        return res + (newline if schema_map.get("trailing_newline") else "")

    def _fallback_tabular_text(self, df: pd.DataFrame) -> str:
        """Genera texto plano alineado por ancho fijo cuando no existe _SCHEMA_MAP."""
        if df.empty and len(df.columns) == 0:
            return ""
        cols = list(df.columns)
        formatted_cols: dict[str, list[str]] = {}
        is_num_col: dict[str, bool] = {}

        for col in cols:
            vals = df[col].tolist()
            num_count = sum(1 for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool) and not pd.isna(v))
            is_num = num_count > 0 and num_count >= len(vals) / 2
            is_num_col[col] = is_num
            col_strs: list[str] = []
            for v in vals:
                if v is None or (isinstance(v, float) and pd.isna(v)):
                    col_strs.append("")
                elif is_num and isinstance(v, (int, float)):
                    col_strs.append(f"{float(v):,.2f}")
                else:
                    col_strs.append(str(v))
            formatted_cols[col] = col_strs

        widths = {
            col: max([len(str(col))] + [len(s) for s in formatted_cols[col]]) + 2
            for col in cols
        }
        lines = ["".join(str(col).ljust(widths[col]) for col in cols).rstrip()]
        lines.append("-" * sum(widths.values()))
        for r_idx in range(len(df)):
            parts = []
            for col in cols:
                s = formatted_cols[col][r_idx]
                parts.append(s.rjust(widths[col] - 2) + "  " if is_num_col[col] else s.ljust(widths[col]))
            lines.append("".join(parts).rstrip())
        return "\n".join(lines)

    # ------------------------------------------------------------------
    # FLUJO 3: .lis/.txt o .xlsx -> .pdf
    # ------------------------------------------------------------------
    def to_pdf(self, input_path: str | Path, output_pdf: str | Path) -> Path:
        """Convierte .lis/.txt/.prn o .xlsx a PDF sin desbordamiento ni cortes de línea."""
        in_path = Path(input_path)
        raw = in_path.read_bytes()
        is_excel = in_path.suffix.lower() in {".xlsx", ".xlsm"}
        pdf_bytes = self.bytes_to_pdf(raw, is_excel=is_excel, title=in_path.stem)
        out_path = Path(output_pdf)
        out_path.write_bytes(pdf_bytes)
        return out_path

    def bytes_to_pdf(self, raw_bytes: bytes, *, is_excel: bool, title: str = "REPORTE") -> bytes:
        """Convierte bytes de texto plano o XLSX a PDF."""
        if is_excel:
            return self._excel_bytes_to_pdf(raw_bytes, title=title)
        return self._text_bytes_to_pdf(raw_bytes, title=title)

    def _text_bytes_to_pdf(self, raw_bytes: bytes, title: str = "REPORTE") -> bytes:
        if raw_bytes.startswith(b"\xef\xbb\xbf"):
            text = raw_bytes.decode("utf-8-sig", errors="replace")
        else:
            try:
                text = raw_bytes.decode("utf-8")
            except UnicodeDecodeError:
                text = raw_bytes.decode("cp1252", errors="replace")
        text = text.replace("\r\n", "\n")
        pages = text.split("\f") if "\f" in text else [text]
        all_lines = [ln for p in pages for ln in p.splitlines()]
        max_chars = max((len(ln) for ln in all_lines), default=80)

        # Elegir orientación y escalar font_size para que ninguna línea se corte ni envuelva
        page_size = portrait(A4) if max_chars <= 95 else landscape(A4)
        page_w, page_h = page_size
        margin_x, margin_y = 24, 28
        usable_w = page_w - 2 * margin_x
        font_name = _register_unicode_mono_font()

        # En fuentes monoespaciadas, ancho por carácter ≈ 0.61 * font_size
        font_size = min(10.0, max(4.5, (usable_w - 12) / (max(1, max_chars) * 0.61)))
        leading = max(font_size * 1.38, 8.5)
        banner_h = 20.0

        c_banner_bg = colors.HexColor("#1F4E78")
        c_hdr_bg = colors.HexColor("#E9EFF7")
        c_hdr_fg = colors.HexColor("#1F4E78")
        c_hdr_line = colors.HexColor("#8EA9DB")
        c_tot_bg = colors.HexColor("#D1E7DD")
        c_tot_fg = colors.HexColor("#0F5132")
        c_tot_line = colors.HexColor("#A3CFBB")
        c_sep_bg = colors.HexColor("#F3F4F6")
        c_sep_fg = colors.HexColor("#6B7280")
        c_even_bg = colors.HexColor("#FFFFFF")
        c_odd_bg = colors.HexColor("#F9FAFB")
        c_body_fg = colors.HexColor("#1F2937")
        c_grid = colors.HexColor("#E5E7EB")

        buf = io.BytesIO()
        c = canvas.Canvas(buf, pagesize=page_size)
        pdf_page_num = 0

        def _draw_page_banner() -> float:
            nonlocal pdf_page_num
            pdf_page_num += 1
            top_y = page_h - margin_y
            c.setFillColor(c_banner_bg)
            c.rect(margin_x, top_y - banner_h, usable_w, banner_h, stroke=0, fill=1)
            c.setFillColor(colors.white)
            c.setFont("Helvetica-Bold", 9.5)
            c.drawString(margin_x + 8, top_y - banner_h + 6, f"REPORTE 1:1 — {title}")
            c.setFont("Helvetica", 8.5)
            c.drawRightString(margin_x + usable_w - 8, top_y - banner_h + 6, f"Pág. {pdf_page_num}")
            return top_y - banner_h - 4

        for p_idx, page_text in enumerate(pages):
            if p_idx > 0:
                c.showPage()
            y = _draw_page_banner()
            page_lines = page_text.splitlines()
            first_line = next((ln for ln in page_lines if ln.strip()), "")

            for row_idx, ln in enumerate(page_lines):
                if y - leading < margin_y:
                    c.showPage()
                    y = _draw_page_banner()

                rect_y = y - leading
                stripped = ln.strip()
                upper = stripped.upper()

                if _SEP_LINE_RE.match(ln) or _SINGLE_CHAR_SEP_RE.match(ln):
                    bg, fg, border_c = c_sep_bg, c_sep_fg, None
                    ln_font_sz = max(font_size - 0.5, 4.5)
                elif re.search(r"\b(TOTAL|SUBTOTAL|NETO A PAGAR|RESUMEN)\b", upper):
                    bg, fg, border_c = c_tot_bg, c_tot_fg, c_tot_line
                    ln_font_sz = font_size
                elif stripped and (
                    ln == first_line
                    or re.search(r"\b(UGEL|BOLETA|PLANILLA|PADRON|REPORTE|MINISTERIO)\b", upper)
                ) and ":" not in stripped:
                    bg, fg, border_c = c_hdr_bg, c_hdr_fg, c_hdr_line
                    ln_font_sz = min(font_size + 0.4, 10.5)
                else:
                    bg = c_even_bg if (row_idx % 2 == 0) else c_odd_bg
                    fg = c_body_fg
                    border_c = c_grid
                    ln_font_sz = font_size

                c.setFillColor(bg)
                c.rect(margin_x, rect_y, usable_w, leading, stroke=0, fill=1)
                if border_c is not None:
                    c.setStrokeColor(border_c)
                    c.setLineWidth(0.35)
                    c.line(margin_x, rect_y, margin_x + usable_w, rect_y)

                c.setFillColor(fg)
                c.setFont(font_name, ln_font_sz)
                text_y = rect_y + (leading - ln_font_sz) * 0.45
                c.drawString(margin_x + 5, text_y, ln)
                y -= leading

        c.save()
        return buf.getvalue()

    def _excel_bytes_to_pdf(self, xlsx_bytes: bytes, *, title: str) -> bytes:
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
        ws = wb[DATA_SHEET_NAME] if DATA_SHEET_NAME in wb.sheetnames else wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return self._text_bytes_to_pdf(b"(Hoja vacia)")

        headers = [str(h) if h is not None else "" for h in rows[0]]
        body = [[("" if v is None else (f"{v:,.2f}" if isinstance(v, float) else str(v))) for v in r] for r in rows[1:]]

        buf = io.BytesIO()
        page_size = landscape(A4)
        doc = SimpleDocTemplate(buf, pagesize=page_size, leftMargin=18, rightMargin=18, topMargin=22, bottomMargin=22)
        styles = getSampleStyleSheet()
        elements: list[Any] = [Paragraph(f"<b>{title}</b>", styles["Title"]), Spacer(1, 8)]

        table_data = [headers] + body
        usable_w = page_size[0] - 36
        col_count = max(1, len(headers))
        col_widths = [usable_w / col_count] * col_count
        font_sz = max(5.5, min(8.0, 95.0 / col_count))

        tbl = Table(table_data, colWidths=col_widths, repeatRows=1)
        tbl.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, -1), font_sz),
                    ("GRID", (0, 0), (-1, -1), 0.35, colors.grey),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ]
            )
        )
        elements.append(tbl)
        doc.build(elements)
        return buf.getvalue()
