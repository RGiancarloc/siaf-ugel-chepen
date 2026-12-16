"""Generador de datos de prueba SIAF-SP (UGEL 301 Educación Chepén [835]) para demostración y pruebas."""

from __future__ import annotations

import io
from typing import Any

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from exporters import export_xlsx
from siaf_schema import SIAF_41_COLUMNS, UNIDAD_EJECUTORA_DEFAULT


def build_sample_base_xlsx() -> bytes:
    """Genera un .xlsx base con corte a septiembre 2026 (subcuentas 30102, 1201 y 1209)."""
    rows: list[dict[str, Any]] = [
        {
            "anio_ejercicio": 2026,
            "anio_contable": 2026,
            "unidad_ejecutora": UNIDAD_EJECUTORA_DEFAULT,
            "mes": 1,
            "nro.asiento": 1,
            "fecha_documento": "02/01/2026",
            "nro.expediente": 1,
            "cod.doc": 28,
            "numero_doc": "26000001",
            "tipo_ctb": 1,
            "des_documento": "NOTA DE CONTAB.",
            "abrev.doc": "APE",
            "nombre_documento": "ASIENTO DE APERTURA",
            "orden": 11,
            "secue_operacion": 1,
            "ciclo": "C",
            "fase": "C",
            "tipo_registro": "C 0000000001",
            "secuencia": 0,
            "correlativo": 0,
            "clasificador": "",
            "mayor": 1101,
            "subCta": 30102,
            "detalle/proveedor": "ASIENTO DE APERTURA CUENTA CORRIENTE RDR",
            "rubro": "09",
            "anio.cta.cte": "999",
            "banco": "001",
            "cta.bancaria": "028",
            "tipo_d_h": "D",
            "nota_com": "CC-0000000-4303.030102",
            "debe": 15000.00,
            "haber": 0.00,
            "saldo": 15000.00,
            "saldo_acumulado": 15000.00,
            "saldo_ca": 0.00,
            "certificado": "",
            "certificado_sec": "",
            "prioridad": "",
            "datos_origen": "NOT",
            "fuente_financ": "09",
            "tipo_operacion": "CC",
        },
        {
            "anio_ejercicio": 2026,
            "anio_contable": 2026,
            "unidad_ejecutora": UNIDAD_EJECUTORA_DEFAULT,
            "mes": 9,
            "nro.asiento": 2,
            "fecha_documento": "18/09/2026",
            "nro.expediente": 510,
            "cod.doc": 99,
            "numero_doc": "26000110",
            "tipo_ctb": 1,
            "des_documento": "PAPELETA DEP.T6",
            "abrev.doc": "PAP",
            "nombre_documento": "PAPELETA DE DEPOSITO T-6",
            "orden": 21,
            "secue_operacion": 2,
            "ciclo": "I",
            "fase": "R",
            "tipo_registro": "R 0000000510",
            "secuencia": 2,
            "correlativo": 1,
            "clasificador": "1333199",
            "mayor": 1101,
            "subCta": 1201,
            "detalle/proveedor": "OTROS SERVICIOS DE EDUCACION-DERECHOS ADMINISTRATIVOS",
            "rubro": "09",
            "anio.cta.cte": "999",
            "banco": "001",
            "cta.bancaria": "028",
            "tipo_d_h": "D",
            "nota_com": "IR-1333199-4303.030199",
            "debe": 1250.50,
            "haber": 0.00,
            "saldo": 1250.50,
            "saldo_acumulado": 1250.50,
            "saldo_ca": 0.00,
            "certificado": "",
            "certificado_sec": "",
            "prioridad": "",
            "datos_origen": "CTA",
            "fuente_financ": "09",
            "tipo_operacion": "IR",
        },
        {
            "anio_ejercicio": 2026,
            "anio_contable": 2026,
            "unidad_ejecutora": UNIDAD_EJECUTORA_DEFAULT,
            "mes": 9,
            "nro.asiento": 1,
            "fecha_documento": "25/09/2026",
            "nro.expediente": 515,
            "cod.doc": 243,
            "numero_doc": "26000115",
            "tipo_ctb": 1,
            "des_documento": "NOTA PAGO",
            "abrev.doc": "N/P",
            "nombre_documento": "NOTA DE PAGO",
            "orden": 21,
            "secue_operacion": 3,
            "ciclo": "G",
            "fase": "G",
            "tipo_registro": "G 0000000515",
            "secuencia": 3,
            "correlativo": 1,
            "clasificador": "231512",
            "mayor": 1101,
            "subCta": 1209,
            "detalle/proveedor": "PAGO PROVEEDOR UTILES DE ESCRITORIO",
            "rubro": "09",
            "anio.cta.cte": "999",
            "banco": "001",
            "cta.bancaria": "028",
            "tipo_d_h": "H",
            "nota_com": "GG-231512-1101.1209",
            "debe": 0.00,
            "haber": 400.00,
            "saldo": -400.00,
            "saldo_acumulado": -400.00,
            "saldo_ca": 0.00,
            "certificado": "",
            "certificado_sec": "",
            "prioridad": "",
            "datos_origen": "CTA",
            "fuente_financ": "09",
            "tipo_operacion": "GG",
        },
    ]
    df = pd.DataFrame(rows, columns=SIAF_41_COLUMNS)
    return export_xlsx(df)


def build_sample_october_pdf() -> bytes:
    """Genera un PDF SIAF 'Análisis Cuenta Registro' con corte a octubre 2026 (incluye histórico + octubre + subtotales)."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=landscape(A4),
        leftMargin=20,
        rightMargin=20,
        topMargin=20,
        bottomMargin=20,
    )
    styles = getSampleStyleSheet()
    elements: list[Any] = [
        Paragraph("<b>SISTEMA INTEGRADO DE ADMINISTRACIÓN FINANCIERA - SIAF-SP</b>", styles["Title"]),
        Paragraph(f"ANÁLISIS DE CUENTA REGISTRO - EJERCICIO: 2026 | {UNIDAD_EJECUTORA_DEFAULT}", styles["Normal"]),
        Spacer(1, 8),
    ]

    headers = ["Fecha", "CA/Reg/Nota", "Documento", "Nro Doc", "Operación", "Detalle / Proveedor", "Cta Cte", "Debe", "Haber"]
    data = [
        headers,
        ["CUENTA: 1101.030102", "", "", "", "", "", "", "", ""],
        ["02/01/2026", "0000000001", "APERTURA", "26000001", "CC-0000000-4303.030102", "ASIENTO DE APERTURA CUENTA CORRIENTE RDR", "09 999 001 028", "15,000.00", "0.00"],
        ["12/10/2026", "0000000540", "NOTA DE ABONO", "26000129", "IR-1333199-4303.030102", "TRANSFERENCIA INTERBANCARIA RDR\nOCTUBRE 2026", "09 999 001 028", "2,500.00", "0.00"],
        ["MOV. AL MES SUB-CTA: 1101.030102", "", "", "", "", "", "", "17,500.00", "0.00"],
        ["CUENTA: 1101.1201", "", "", "", "", "", "", "", ""],
        ["18/09/2026", "0000000510", "PAPELETA", "26000110", "IR-1333199-4303.030199", "OTROS SERVICIOS DE EDUCACION-DERECHOS ADMINISTRATIVOS", "09 999 001 028", "1,250.50", "0.00"],
        ["15/10/2026", "0000000552", "PAPELETA", "26000135", "IR-1333199-4303.030199", "OTROS SERVICIOS DE EDUCACION-\nOTROS SERVICIOS DE EDUCACIÓN", "09 999 001 028", "845.00", "0.00"],
        ["MOV. AL MES SUB-CTA: 1101.1201", "", "", "", "", "", "", "2,095.50", "0.00"],
        ["CUENTA: 1101.1209", "", "", "", "", "", "", "", ""],
        ["25/09/2026", "0000000515", "NOTA PAGO", "26000115", "GG-231512-1101.1209", "PAGO PROVEEDOR UTILES DE ESCRITORIO", "09 999 001 028", "0.00", "400.00"],
        ["22/10/2026", "0000000561", "NOTA PAGO", "26000142", "GG-231512-1101.1209", "ADQUISICION MATERIALES DE OFICINA\nCHEPEN OCTUBRE", "09 999 001 028", "0.00", "320.00"],
        ["MOV. AL MES SUB-CTA: 1101.1209", "", "", "", "", "", "", "0.00", "720.00"],
        ["MOVIMIENTO AL MES CUENTA: 1101", "", "", "", "", "", "", "19,595.50", "720.00"],
    ]

    tbl = Table(data, repeatRows=1)
    tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 7.5),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ]
        )
    )
    elements.append(tbl)
    doc.build(elements)
    return buf.getvalue()
