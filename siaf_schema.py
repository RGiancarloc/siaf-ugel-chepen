"""Esquema contable SIAF-SP y catálogos para UGEL 301 Educación Chepén [835]."""

from __future__ import annotations

import re
from typing import Any

UNIDAD_EJECUTORA_DEFAULT = "301 REGION LA LIBERTAD-EDUCACION CHEPEN [835]"
SHEET_NAME_SIAF = "rpt_libro_auxiliar_cuenta_regis"
ANIO_DEFAULT = 2026

# Esquema estricto de 41 columnas del reporte SIAF rpt_libro_auxiliar_cuenta_regis
SIAF_41_COLUMNS: list[str] = [
    "anio_ejercicio",
    "anio_contable",
    "unidad_ejecutora",
    "mes",
    "nro.asiento",
    "fecha_documento",
    "nro.expediente",
    "cod.doc",
    "numero_doc",
    "tipo_ctb",
    "des_documento",
    "abrev.doc",
    "nombre_documento",
    "orden",
    "secue_operacion",
    "ciclo",
    "fase",
    "tipo_registro",
    "secuencia",
    "correlativo",
    "clasificador",
    "mayor",
    "subCta",
    "detalle/proveedor",
    "rubro",
    "anio.cta.cte",
    "banco",
    "cta.bancaria",
    "tipo_d_h",
    "nota_com",
    "debe",
    "haber",
    "saldo",
    "saldo_acumulado",
    "saldo_ca",
    "certificado",
    "certificado_sec",
    "prioridad",
    "datos_origen",
    "fuente_financ",
    "tipo_operacion",
]

NUMERIC_2DEC_COLUMNS = {
    "debe",
    "haber",
    "saldo",
    "saldo_acumulado",
    "saldo_ca",
}

INT_COLUMNS = {
    "anio_ejercicio",
    "anio_contable",
    "mes",
    "nro.asiento",
    "nro.expediente",
    "cod.doc",
    "tipo_ctb",
    "orden",
    "secue_operacion",
    "secuencia",
    "correlativo",
    "mayor",
    "subCta",
}

ZERO_PADDED_STR_COLUMNS: dict[str, int] = {
    "rubro": 2,
    "anio.cta.cte": 3,
    "banco": 3,
    "cta.bancaria": 3,
}

# Catálogo de documentos SIAF-SP
DOC_CATALOG: dict[str, dict[str, Any]] = {
    "PAPELETA": {
        "cod.doc": 99,
        "des_documento": "PAPELETA DEP.T6",
        "abrev.doc": "PAP",
        "nombre_documento": "PAPELETA DE DEPOSITO T-6",
        "nro.asiento": 2,
        "orden": 21,
    },
    "PAPELETA DEP.T6": {
        "cod.doc": 99,
        "des_documento": "PAPELETA DEP.T6",
        "abrev.doc": "PAP",
        "nombre_documento": "PAPELETA DE DEPOSITO T-6",
        "nro.asiento": 2,
        "orden": 21,
    },
    "NOTA DE CONTAB": {
        "cod.doc": 28,
        "des_documento": "NOTA DE CONTAB.",
        "abrev.doc": "N/C",
        "nombre_documento": "NOTA DE CONTABILIDAD",
        "nro.asiento": 1,
        "orden": 21,
    },
    "NOTA DE ABONO": {
        "cod.doc": 137,
        "des_documento": "NOTA DE ABONO",
        "abrev.doc": "N/A",
        "nombre_documento": "NOTA DE ABONO BANCARIO",
        "nro.asiento": 2,
        "orden": 21,
    },
    "NOTA PAGO": {
        "cod.doc": 243,
        "des_documento": "NOTA PAGO",
        "abrev.doc": "N/P",
        "nombre_documento": "NOTA DE PAGO",
        "nro.asiento": 1,
        "orden": 21,
    },
    "APERTURA": {
        "cod.doc": 28,
        "des_documento": "NOTA DE CONTAB.",
        "abrev.doc": "APE",
        "nombre_documento": "ASIENTO DE APERTURA",
        "nro.asiento": 1,
        "orden": 11,
    },
}

COD_DOC_TO_KEY: dict[int, str] = {
    99: "PAPELETA DEP.T6",
    28: "NOTA DE CONTAB",
    137: "NOTA DE ABONO",
    243: "NOTA PAGO",
}


def clean_text(text: Any) -> str:
    """Limpia saltos de línea y espacios redundantes en textos extraídos de PDF."""
    if text is None:
        return ""
    s = str(text).replace("\r\n", " ").replace("\n", " ").replace("\r", " ")
    return re.sub(r"\s+", " ", s).strip()


def format_zero_padded(value: Any, width: int) -> str:
    """Formatea códigos con ceros a la izquierda (ej. '09', '999', '001', '028')."""
    if value is None or str(value).strip() == "":
        return ""
    raw = str(value).strip()
    if raw.endswith(".0") and raw[:-2].isdigit():
        raw = raw[:-2]
    if raw.isdigit():
        return raw.zfill(width)
    return raw


def parse_cuenta(cuenta_str: str) -> tuple[int, int]:
    """Separa '1101.1201' -> (1101, 1201) y '1101.030102' -> (1101, 30102)."""
    cleaned = clean_text(cuenta_str)
    if "." in cleaned:
        left, right = cleaned.split(".", 1)
        mayor = int(re.sub(r"\D", "", left) or 0)
        sub_digits = re.sub(r"\D", "", right)
        sub_cta = int(sub_digits) if sub_digits else 0
        return mayor, sub_cta
    digits = re.sub(r"\D", "", cleaned)
    if len(digits) >= 4:
        return int(digits[:4]), int(digits[4:] or 0)
    return int(digits or 0), 0


def parse_expediente(ca_reg_nota: str) -> tuple[int, str]:
    """Extrae el número entero de expediente y su versión zero-padded a 10 dígitos."""
    digits = re.sub(r"\D", "", str(ca_reg_nota or ""))
    if not digits:
        return 0, "0000000000"
    return int(digits), digits.zfill(10)


def parse_operacion(operacion_str: str) -> tuple[str, str, str]:
    """Extrae (ciclo, fase, clasificador) de un código tipo 'IR-1333199-4303.030199'."""
    op = clean_text(operacion_str)
    if not op:
        return "C", "C", ""
    parts = op.split("-")
    prefix = parts[0].upper() if parts else ""
    ciclo = prefix[0] if len(prefix) >= 1 and prefix[0] in {"I", "G", "C"} else "C"
    fase = prefix[1] if len(prefix) >= 2 and prefix[1] in {"R", "D", "G", "C", "P"} else ciclo
    clasificador = ""
    if len(parts) >= 2 and re.match(r"^[0-9A-Za-z.]+$", parts[1]):
        clasificador = parts[1].replace(".", "")
    return ciclo, fase, clasificador


def resolve_doc_catalog(doc_name: str, cod_doc: int | None = None, is_apertura: bool = False) -> dict[str, Any]:
    """Resuelve el catálogo de documento SIAF a partir del nombre o código."""
    if is_apertura:
        return dict(DOC_CATALOG["APERTURA"])
    norm = clean_text(doc_name).upper()
    for key, info in DOC_CATALOG.items():
        if key in norm:
            return dict(info)
    if cod_doc is not None and cod_doc in COD_DOC_TO_KEY:
        return dict(DOC_CATALOG[COD_DOC_TO_KEY[cod_doc]])
    return {
        "cod.doc": cod_doc or 28,
        "des_documento": norm or "NOTA DE CONTAB.",
        "abrev.doc": norm[:3] if norm else "N/C",
        "nombre_documento": norm or "NOTA DE CONTABILIDAD",
        "nro.asiento": 1,
        "orden": 21,
    }


def infer_secuencia_correlativo(ciclo: str, is_apertura: bool = False) -> tuple[int, int]:
    """Retorna (secuencia, correlativo) según ciclo SIAF."""
    if is_apertura:
        return 0, 0
    if ciclo == "I":
        return 2, 1
    if ciclo == "G":
        return 3, 1
    return 1, 1


def parse_amount(value: Any) -> float:
    """Convierte montos con comas o espacios a float con 2 decimales."""
    if value is None or value == "":
        return 0.0
    if isinstance(value, (int, float)):
        return round(float(value), 2)
    s = str(value).strip().replace(" ", "")
    # Maneja formatos 1,234.56 o 1234.56
    if "," in s and "." in s:
        if s.rfind(",") < s.rfind("."):
            s = s.replace(",", "")
        else:
            s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        parts = s.split(",")
        if len(parts[-1]) == 2:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    try:
        return round(float(s), 2)
    except ValueError:
        return 0.0
