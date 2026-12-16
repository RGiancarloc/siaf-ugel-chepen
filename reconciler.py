"""Motor de conciliación, detección de brechas temporales y recálculo de saldos SIAF."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from typing import Any

import pandas as pd

from parsers import ParsedSiafData, SubtotalLine, normalize_dataframe_types
from siaf_schema import SIAF_41_COLUMNS, parse_amount


@dataclass
class AuditSubcuentaRow:
    """Resultado de auditoría matemática para una subcuenta o cuenta mayor."""

    nivel: str  # "SUB-CTA" | "CUENTA"
    cuenta: str
    debe_calculado: float
    haber_calculado: float
    saldo_calculado: float
    debe_pdf: float | None = None
    haber_pdf: float | None = None
    saldo_pdf: float | None = None
    estado: str = "SIN REFERENCIA PDF"

    @property
    def diferencia(self) -> float:
        if self.saldo_pdf is None:
            return 0.0
        return round(self.saldo_calculado - self.saldo_pdf, 2)


@dataclass
class ReconciliationResult:
    """Resultado completo del proceso de conciliación y actualización incremental."""

    merged_df: pd.DataFrame
    new_records_df: pd.DataFrame
    new_row_indices: set[int]
    base_count: int
    incoming_count: int
    inserted_count: int
    last_base_mes: int
    detected_gap_months: list[int]
    audit_rows: list[AuditSubcuentaRow] = field(default_factory=list)
    all_matched: bool = True


def _parse_fecha_sort_key(fecha_str: Any) -> tuple[int, int, int]:
    """Convierte 'DD/MM/YYYY' a (YYYY, MM, DD) para ordenamiento cronológico."""
    s = str(fecha_str or "").strip()
    try:
        dt = datetime.strptime(s, "%d/%m/%Y")
        return (dt.year, dt.month, dt.day)
    except ValueError:
        return (9999, 12, 31)


def _dedup_key(row: pd.Series) -> tuple[Any, ...]:
    """Llave compuesta para detectar transacciones ya existentes en el XLSX base."""
    return (
        int(row.get("mayor", 0)),
        int(row.get("subCta", 0)),
        str(row.get("fecha_documento", "")).strip(),
        int(row.get("nro.expediente", 0)),
        str(row.get("numero_doc", "")).strip(),
        round(parse_amount(row.get("debe", 0.0)), 2),
        round(parse_amount(row.get("haber", 0.0)), 2),
    )


def _subcta_display_key(mayor: int, sub_cta: int) -> str:
    """Formatea (1101, 30102) -> '1101.030102' o (1101, 1201) -> '1101.1201'."""
    sub_str = str(sub_cta)
    if len(sub_str) == 5:
        sub_str = sub_str.zfill(6)
    elif len(sub_str) < 4:
        sub_str = sub_str.zfill(4)
    return f"{mayor}.{sub_str}"


def reconcile_incremental(
    base_data: ParsedSiafData,
    incoming_data: ParsedSiafData,
) -> ReconciliationResult:
    """
    Detecta brechas temporales entre la base histórica (XLSX) y el reporte actualizado (PDF/TXT/LIN),
    inserta los registros faltantes en el bloque de su respectiva subCta, ordena cronológicamente
    y recalcula saldo_acumulado por subcuenta.
    """
    base_df = normalize_dataframe_types(base_data.df.copy())
    inc_df = normalize_dataframe_types(incoming_data.df.copy())

    target_columns = list(base_df.columns) if len(base_df.columns) > 0 else list(SIAF_41_COLUMNS)

    # Asegurar que ambos DataFrames tengan todas las columnas destino
    for col in target_columns:
        if col not in base_df.columns:
            base_df[col] = ""
        if col not in inc_df.columns:
            inc_df[col] = ""

    base_df = base_df[target_columns].copy()
    inc_df = inc_df[target_columns].copy()

    base_df["__is_new"] = False
    inc_df["__is_new"] = True

    last_base_mes = int(base_df["mes"].max()) if len(base_df) and "mes" in base_df.columns else 0
    existing_keys = {_dedup_key(row) for _, row in base_df.iterrows()}

    # Filtrar solo transacciones nuevas (mes faltante o transacción ausente)
    new_rows: list[pd.Series] = []
    for _, row in inc_df.iterrows():
        key = _dedup_key(row)
        if key not in existing_keys:
            existing_keys.add(key)
            new_rows.append(row)

    new_records_df = pd.DataFrame(new_rows) if new_rows else pd.DataFrame(columns=list(target_columns) + ["__is_new"])
    detected_gap_months = sorted({int(m) for m in new_records_df["mes"].tolist()}) if len(new_records_df) else []

    # Asignar secue_operacion correlativo continuo respecto al último registro del XLSX
    max_secue = int(base_df["secue_operacion"].max()) if len(base_df) and "secue_operacion" in base_df.columns else 0
    if len(new_records_df):
        new_records_df = new_records_df.copy()
        new_records_df["secue_operacion"] = range(max_secue + 1, max_secue + 1 + len(new_records_df))

    # Preservar el orden jerárquico de bloques (mayor, subCta) del XLSX base
    block_order: list[tuple[int, int]] = []
    for _, row in base_df.iterrows():
        pair = (int(row["mayor"]), int(row["subCta"]))
        if pair not in block_order:
            block_order.append(pair)
    for _, row in new_records_df.iterrows():
        pair = (int(row["mayor"]), int(row["subCta"]))
        if pair not in block_order:
            block_order.append(pair)

    combined = pd.concat([base_df, new_records_df], ignore_index=True)

    # Ordenar dentro de cada bloque (mayor, subCta) cronológicamente y recalcular saldo_acumulado
    ordered_blocks: list[pd.DataFrame] = []
    for mayor_val, sub_val in block_order:
        mask = (combined["mayor"] == mayor_val) & (combined["subCta"] == sub_val)
        grp = combined.loc[mask].copy()
        if grp.empty:
            continue

        grp["__sort_date"] = grp["fecha_documento"].apply(_parse_fecha_sort_key)
        grp["__sort_mes"] = grp["mes"].astype(int)
        grp = grp.sort_values(
            by=["__sort_mes", "__sort_date", "__is_new", "secue_operacion"],
            kind="mergesort",
        ).drop(columns=["__sort_date", "__sort_mes"])

        # Recálculo crítico de saldo y saldo_acumulado secuencial por subCta
        running_saldo = 0.0
        saldos: list[float] = []
        acumulados: list[float] = []
        for _, r in grp.iterrows():
            debe = round(parse_amount(r.get("debe", 0.0)), 2)
            haber = round(parse_amount(r.get("haber", 0.0)), 2)
            s = round(debe - haber, 2)
            running_saldo = round(running_saldo + s, 2)
            saldos.append(s)
            acumulados.append(running_saldo)

        grp["saldo"] = saldos
        grp["saldo_acumulado"] = acumulados
        ordered_blocks.append(grp)

    merged_with_flag = (
        pd.concat(ordered_blocks, ignore_index=True)
        if ordered_blocks
        else pd.DataFrame(columns=list(target_columns) + ["__is_new"])
    )

    new_row_indices = set(merged_with_flag.index[merged_with_flag["__is_new"]].tolist())
    merged_df = merged_with_flag.drop(columns=["__is_new"]).reset_index(drop=True)
    clean_new_df = new_records_df.drop(columns=["__is_new"], errors="ignore").reset_index(drop=True)

    audit_rows, all_matched = build_audit_report(merged_df, incoming_data.subtotals)

    return ReconciliationResult(
        merged_df=merged_df,
        new_records_df=clean_new_df,
        new_row_indices=new_row_indices,
        base_count=len(base_df),
        incoming_count=len(inc_df),
        inserted_count=len(clean_new_df),
        last_base_mes=last_base_mes,
        detected_gap_months=detected_gap_months,
        audit_rows=audit_rows,
        all_matched=all_matched,
    )


def build_audit_report(
    df: pd.DataFrame,
    pdf_subtotals: list[SubtotalLine],
) -> tuple[list[AuditSubcuentaRow], bool]:
    """Valida sumas de debe, haber y saldo_acumulado final por subcuenta y cuenta mayor contra el PDF."""
    audit_rows: list[AuditSubcuentaRow] = []
    all_matched = True

    if df.empty:
        return audit_rows, True

    sub_pdf_map: dict[str, SubtotalLine] = {}
    cta_pdf_map: dict[str, SubtotalLine] = {}
    for st in pdf_subtotals:
        if st.level == "SUB-CTA":
            norm_key = st.cuenta_key.replace(" ", "")
            sub_pdf_map[norm_key] = st
            # También indexar por versión sin ceros a la izquierda en subCta
            if "." in norm_key:
                m, s = norm_key.split(".", 1)
                sub_pdf_map[f"{int(m)}.{int(s)}"] = st
        elif st.level == "CUENTA":
            cta_pdf_map[st.cuenta_key.strip()] = st

    # Auditoría por subcuenta
    for (mayor_val, sub_val), grp in df.groupby(["mayor", "subCta"], sort=False):
        debe_calc = round(float(grp["debe"].sum()), 2)
        haber_calc = round(float(grp["haber"].sum()), 2)
        saldo_calc = round(float(grp["saldo_acumulado"].iloc[-1]), 2)
        disp = _subcta_display_key(int(mayor_val), int(sub_val))
        alt_key = f"{int(mayor_val)}.{int(sub_val)}"

        ref = sub_pdf_map.get(disp) or sub_pdf_map.get(alt_key)
        if ref:
            ok = (
                abs(debe_calc - ref.debe) < 0.01
                and abs(haber_calc - ref.haber) < 0.01
                and abs(saldo_calc - ref.saldo) < 0.01
            )
            estado = "CUADRADO" if ok else "DIFERENCIA"
            if not ok:
                all_matched = False
            audit_rows.append(
                AuditSubcuentaRow(
                    nivel="SUB-CTA",
                    cuenta=disp,
                    debe_calculado=debe_calc,
                    haber_calculado=haber_calc,
                    saldo_calculado=saldo_calc,
                    debe_pdf=ref.debe,
                    haber_pdf=ref.haber,
                    saldo_pdf=ref.saldo,
                    estado=estado,
                )
            )
        else:
            audit_rows.append(
                AuditSubcuentaRow(
                    nivel="SUB-CTA",
                    cuenta=disp,
                    debe_calculado=debe_calc,
                    haber_calculado=haber_calc,
                    saldo_calculado=saldo_calc,
                    estado="CALCULADO",
                )
            )

    # Auditoría por cuenta mayor
    for mayor_val, grp in df.groupby("mayor", sort=False):
        debe_calc = round(float(grp["debe"].sum()), 2)
        haber_calc = round(float(grp["haber"].sum()), 2)
        saldo_calc = round(debe_calc - haber_calc, 2)
        mayor_str = str(int(mayor_val))
        ref = cta_pdf_map.get(mayor_str)
        if ref:
            ok = (
                abs(debe_calc - ref.debe) < 0.01
                and abs(haber_calc - ref.haber) < 0.01
                and abs(saldo_calc - ref.saldo) < 0.01
            )
            estado = "CUADRADO" if ok else "DIFERENCIA"
            if not ok:
                all_matched = False
            audit_rows.append(
                AuditSubcuentaRow(
                    nivel="CUENTA",
                    cuenta=mayor_str,
                    debe_calculado=debe_calc,
                    haber_calculado=haber_calc,
                    saldo_calculado=saldo_calc,
                    debe_pdf=ref.debe,
                    haber_pdf=ref.haber,
                    saldo_pdf=ref.saldo,
                    estado=estado,
                )
            )
        else:
            audit_rows.append(
                AuditSubcuentaRow(
                    nivel="CUENTA",
                    cuenta=mayor_str,
                    debe_calculado=debe_calc,
                    haber_calculado=haber_calc,
                    saldo_calculado=saldo_calc,
                    estado="CALCULADO",
                )
            )

    return audit_rows, all_matched
