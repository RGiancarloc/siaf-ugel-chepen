"""Aplicación Streamlit para gestión, conciliación y conversión multiformato SIAF-SP (UGEL 301 Chepén [835])."""

from __future__ import annotations

import pandas as pd
import streamlit as st

from exporters import export_any_format
from reconciler import ReconciliationResult, reconcile_incremental
from siaf_schema import UNIDAD_EJECUTORA_DEFAULT
from universal_converter import UniversalReportConverter
from workbook_updater import update_workbook_from_pdf

FORMATS = ["pdf", "xlsx", "docx", "lis", "txt"]

st.set_page_config(
    page_title="SIAF-SP | UGEL 301 Chepén [835]",
    page_icon="📊",
    layout="wide",
)


def _apply_background_logo() -> None:
    """Agrega el logo institucional como marca de agua sutil en el fondo (esquina inferior derecha)."""
    import base64
    from pathlib import Path

    candidates = [
        Path(__file__).parent / "assets" / "ugel_chepen_logo.jpg",
        Path(__file__).parent / "ugel_chepen_logo.jpg",
        Path(r"C:\Users\yoshi\.gemini\antigravity\brain\b6752be5-86a3-40bb-96dd-9e55814a8daf\.user_uploaded\media_1797398742760_a022c570.jpg"),
    ]
    logo_path = next((p for p in candidates if p.exists()), None)
    if logo_path is None:
        return

    b64 = base64.b64encode(logo_path.read_bytes()).decode("ascii")
    st.markdown(
        f"""
        <style>
        [data-testid="stAppViewContainer"]::before {{
            content: "";
            position: fixed;
            right: 2.2rem;
            bottom: 2.0rem;
            width: 260px;
            height: 260px;
            background-image: url("data:image/jpeg;base64,{b64}");
            background-size: contain;
            background-repeat: no-repeat;
            background-position: center;
            opacity: 0.25;
            filter: brightness(1.08);
            border-radius: 50%;
            pointer-events: none;
            z-index: 0;
        }}
        [data-testid="stAppViewContainer"] > .main {{
            position: relative;
            z-index: 1;
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )


_apply_background_logo()

if "input_fmt" not in st.session_state:
    st.session_state.input_fmt = "pdf"
if "output_fmt" not in st.session_state:
    st.session_state.output_fmt = "xlsx"
if "dark_mode" not in st.session_state:
    st.session_state.dark_mode = False


def _apply_theme(dark: bool) -> None:
    """Aplica estilos CSS para alternar entre modo claro y modo oscuro."""
    if dark:
        st.markdown(
            """
            <style>
            [data-testid="stAppViewContainer"], [data-testid="stHeader"] {
                background-color: #0E1117 !important;
                color: #E6EDF3 !important;
            }
            [data-testid="stSidebar"] {
                background-color: #161B22 !important;
                color: #E6EDF3 !important;
            }
            [data-testid="stAppViewContainer"] h1,
            [data-testid="stAppViewContainer"] h2,
            [data-testid="stAppViewContainer"] h3,
            [data-testid="stAppViewContainer"] p,
            [data-testid="stAppViewContainer"] label,
            [data-testid="stSidebar"] p,
            [data-testid="stSidebar"] label,
            [data-testid="stSidebar"] h2,
            [data-testid="stMetricValue"],
            [data-testid="stMetricLabel"] {
                color: #E6EDF3 !important;
            }
            [data-testid="stFileUploaderDropzone"],
            div[data-baseweb="select"] > div,
            textarea, input {
                background-color: #1C2128 !important;
                color: #E6EDF3 !important;
                border-color: #30363D !important;
            }
            [data-testid="stFileUploaderDropzone"] span,
            [data-testid="stFileUploaderDropzone"] small,
            [data-testid="stFileUploaderDropzone"] div,
            [data-testid="stFileUploaderDropzoneInstructions"] *,
            [data-testid="stFileUploaderFileName"],
            [data-testid="stFileUploader"] small {
                color: #F0F6FC !important;
            }
            [data-testid="stFileUploaderDropzone"] button {
                background-color: #21262D !important;
                color: #FFFFFF !important;
                border: 1px solid #444C56 !important;
            }
            [data-testid="stFileUploaderDropzone"] button:hover {
                background-color: #30363D !important;
                border-color: #8B949E !important;
            }
            </style>
            """,
            unsafe_allow_html=True,
        )
    else:
        st.markdown(
            """
            <style>
            [data-testid="stAppViewContainer"], [data-testid="stHeader"] {
                background-color: #FFFFFF !important;
                color: #1F2937 !important;
            }
            [data-testid="stSidebar"] {
                background-color: #F0F2F6 !important;
                color: #1F2937 !important;
            }
            [data-testid="stAppViewContainer"] h1,
            [data-testid="stAppViewContainer"] h2,
            [data-testid="stAppViewContainer"] h3,
            [data-testid="stAppViewContainer"] p,
            [data-testid="stAppViewContainer"] label,
            [data-testid="stSidebar"] p,
            [data-testid="stSidebar"] label,
            [data-testid="stSidebar"] h2,
            [data-testid="stMetricValue"],
            [data-testid="stMetricLabel"] {
                color: #1F2937 !important;
            }
            </style>
            """,
            unsafe_allow_html=True,
        )

for _k in ("input_fmt", "output_fmt"):
    _v = str(st.session_state[_k]).lower()
    st.session_state[_k] = "lis" if _v == "lin" else (_v if _v in FORMATS else "pdf")


def swap_formats() -> None:
    st.session_state.input_fmt, st.session_state.output_fmt = (
        st.session_state.output_fmt,
        st.session_state.input_fmt,
    )


st.title("📊 Sistema de Conciliación y Conversión Contable SIAF-SP")
st.caption(f"Unidad Ejecutora: **{UNIDAD_EJECUTORA_DEFAULT}** — Reporte: *Análisis de Cuenta Registro*")

with st.sidebar:
    st.toggle("🌙 Modo oscuro", key="dark_mode")
    _apply_theme(st.session_state.dark_mode)
    st.header("⚙️ Configuración de Operación")
    mode = st.radio(
        "Modo de trabajo",
        [
            "Actualización por Cuenta Mayor (PDF → Libro XLSX)",
            "Modo Conciliación / Actualización",
            "Conversor Universal Agnóstico (.lis/.txt ⇄ .xlsx / .pdf)",
        ],
        index=0,
    )

    st.divider()
    col_in, col_sw, col_out = st.columns([2, 1, 2])
    with col_in:
        in_fmt = st.selectbox(
            "Entrada (Input)",
            FORMATS,
            index=FORMATS.index(st.session_state.input_fmt),
            key="sel_in_fmt",
        )
        st.session_state.input_fmt = in_fmt
    with col_sw:
        st.write("")
        st.write("")
        st.button("⇄", help="Intercambiar formato de origen y destino", on_click=swap_formats, use_container_width=True)
    with col_out:
        out_fmt = st.selectbox(
            "Salida (Output)",
            FORMATS,
            index=FORMATS.index(st.session_state.output_fmt),
            key="sel_out_fmt",
        )
        st.session_state.output_fmt = out_fmt

    encoding_in = "auto"
    encoding_out = "utf-8"
    if in_fmt in {"lis", "txt"}:
        encoding_in = st.selectbox("Codificación Entrada (.lis/.txt)", ["auto", "utf-8", "cp1252"], index=0)
    if out_fmt in {"lis", "txt"}:
        default_enc_idx = 1 if out_fmt == "lis" else 0
        encoding_out = st.selectbox("Codificación Salida (.lis/.txt)", ["utf-8", "cp1252"], index=default_enc_idx)

# Carga de archivos
base_bytes: bytes | None = None
incoming_bytes: bytes | None = None
incoming_fmt_effective = st.session_state.input_fmt

if mode == "Actualización por Cuenta Mayor (PDF → Libro XLSX)":
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("1. Reporte SIAF en PDF")
        pdf_file = st.file_uploader("Subir PDF (Análisis Cuenta Registro)", type=["pdf"], key="mayor_pdf_up")
        if pdf_file is not None:
            incoming_bytes = pdf_file.read()
    with c2:
        st.subheader("2. Libro Excel Multi-Hoja (.xlsx)")
        xlsx_file = st.file_uploader("Subir libro Excel (.xlsx)", type=["xlsx"], key="mayor_xlsx_up")
        if xlsx_file is not None:
            base_bytes = xlsx_file.read()

elif mode == "Modo Conciliación / Actualización":
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("1. Reporte Actualizado (PDF / TXT / LIN)")
        inc_file = st.file_uploader(
            f"Subir reporte actualizado ({incoming_fmt_effective})",
            type=["pdf", "txt", "lin", "lis"],
            key="inc_uploader",
        )
        if inc_file is not None:
            incoming_bytes = inc_file.read()
            ext_up = inc_file.name.rsplit(".", 1)[-1].upper()
            incoming_fmt_effective = "LIN" if ext_up == "LIS" else ext_up

    with c2:
        st.subheader("2. Base Histórica (XLSX)")
        base_file = st.file_uploader(
            "Subir base histórica (.xlsx)",
            type=["xlsx"],
            key="base_uploader",
        )
        if base_file is not None:
            base_bytes = base_file.read()

# Procesamiento y Panel de Auditoría
if mode == "Actualización por Cuenta Mayor (PDF → Libro XLSX)" and base_bytes and incoming_bytes:
    wb_res = update_workbook_from_pdf(incoming_bytes, base_bytes)

    st.divider()
    st.subheader("🎯 Detección Automática y Actualización de Hoja")
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Cuenta Mayor (PDF)", wb_res.cuenta_mayor or "No detectada")
    k2.metric("Hoja Excel Coincidente", wb_res.matched_sheet)
    k3.metric("Registros Existentes", wb_res.existing_count)
    k4.metric("Datos Faltantes Insertados", wb_res.inserted_count)

    st.caption(
        f"Descripción: **{wb_res.cuenta_mayor_desc or 'N/A'}** | "
        f"Formato detectado en hoja: `{wb_res.sheet_layout}` | "
        f"Hojas en el libro: `{len(wb_res.all_sheets)}`"
    )

    if wb_res.warnings:
        for w in wb_res.warnings:
            st.warning(w)

    if wb_res.inserted_count > 0:
        st.success(
            f"Se insertaron **{wb_res.inserted_count}** registros faltantes en la hoja **{wb_res.matched_sheet}**."
        )
        st.dataframe(wb_res.inserted_df, use_container_width=True, height=340)
    else:
        st.info("La hoja seleccionada ya se encuentra al día; no se detectaron registros faltantes.")

    st.download_button(
        label=f"⬇️ Descargar Libro Excel Actualizado (Hoja {wb_res.matched_sheet})",
        data=wb_res.updated_xlsx_bytes,
        file_name=f"Analisis_Cuentas_UGEL301_Act_{wb_res.cuenta_mayor or 'SIAF'}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

elif mode == "Modo Conciliación / Actualización" and base_bytes and incoming_bytes:
    base_parsed: ParsedSiafData = parse_any_format(base_bytes, "XLSX")
    inc_parsed: ParsedSiafData = parse_any_format(incoming_bytes, incoming_fmt_effective, encoding=encoding_in)
    result: ReconciliationResult = reconcile_incremental(base_parsed, inc_parsed)

    st.divider()
    st.subheader("🔍 Panel de Auditoría y Vista Previa")

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Registros Base (XLSX)", result.base_count)
    m2.metric("Registros Detectados (Origen)", result.incoming_count)
    m3.metric("Registros Nuevos (Delta)", result.inserted_count)
    gap_label = ", ".join(str(m) for m in result.detected_gap_months) if result.detected_gap_months else "Sin brecha"
    m4.metric("Meses Faltantes Detectados", gap_label)

    # Validación matemática
    st.markdown("#### Validación Matemática (`MOV. AL MES SUB-CTA` / `CUENTA`)")
    if result.all_matched:
        st.success("✅ Cuadratura matemática exacta frente a los subtotales del PDF.")
    else:
        st.warning("⚠️ Se detectaron diferencias respecto a los subtotales del PDF. Revise el detalle abajo.")

    audit_df = pd.DataFrame(
        [
            {
                "Nivel": a.nivel,
                "Cuenta": a.cuenta,
                "Debe Calc.": f"{a.debe_calculado:,.2f}",
                "Haber Calc.": f"{a.haber_calculado:,.2f}",
                "Saldo Calc.": f"{a.saldo_calculado:,.2f}",
                "Debe PDF": f"{a.debe_pdf:,.2f}" if a.debe_pdf is not None else "-",
                "Haber PDF": f"{a.haber_pdf:,.2f}" if a.haber_pdf is not None else "-",
                "Saldo PDF": f"{a.saldo_pdf:,.2f}" if a.saldo_pdf is not None else "-",
                "Estado": a.estado,
            }
            for a in result.audit_rows
        ]
    )
    st.dataframe(audit_df, use_container_width=True, hide_index=True)

    # Vista previa con registros nuevos resaltados
    st.markdown("#### Vista Previa Consolidada (Registros Nuevos Resaltados)")
    preview_df = result.merged_df.copy()
    preview_df.insert(0, "Estado", ["NUEVO" if idx in result.new_row_indices else "BASE" for idx in preview_df.index])

    def _highlight_new(row: pd.Series) -> list[str]:
        color = "background-color: #E2EFDA; font-weight: bold;" if row["Estado"] == "NUEVO" else ""
        return [color] * len(row)

    st.dataframe(preview_df.style.apply(_highlight_new, axis=1), use_container_width=True, height=380)

    out_fmt_api = "LIN" if out_fmt == "lis" else out_fmt.upper()
    out_bytes, ext, mime = export_any_format(
        result.merged_df,
        out_fmt_api,
        encoding=encoding_out,
        base_xlsx_bytes=base_bytes if out_fmt_api == "XLSX" else None,
        new_row_indices=result.new_row_indices,
    )
    st.download_button(
        label=f"⬇️ Descargar Archivo Conciliado (.{ext})",
        data=out_bytes,
        file_name=f"Analisis_Cuenta_Registro_UGEL301_Actualizado.{ext}",
        mime=mime,
        type="primary",
    )

elif mode == "Conversor Universal Agnóstico (.lis/.txt ⇄ .xlsx / .pdf)":
    st.divider()
    st.subheader("🧩 Conversor Universal Agnóstico (.lis / .txt / .prn ⇄ .xlsx / .pdf)")
    st.caption(
        "Motor agnóstico de ingeniería inversa: detecta automáticamente bloques repetitivos (Modo A) "
        "o tablas de ancho fijo/delimitadas (Modo B), preserva ceros a la izquierda y UTF-8 (tildes, Ñ) "
        "con reconstrucción 1:1 mediante hoja oculta `_SCHEMA_MAP`."
    )
    univ_file = st.file_uploader(
        "Cargar archivo de reporte (.lis, .txt, .prn o .xlsx)",
        type=["lis", "txt", "prn", "xlsx"],
        key="universal_converter_upload",
    )
    if univ_file is not None:
        import hashlib

        raw_bytes = univ_file.getvalue()
        fname = univ_file.name
        stem = fname.rsplit(".", 1)[0] if "." in fname else fname
        is_excel_in = fname.lower().endswith(".xlsx")
        target_fmt = out_fmt.lower()

        if target_fmt not in {"xlsx", "pdf", "lis", "txt"}:
            st.warning("El Conversor Universal Agnóstico solo admite salida en `xlsx`, `pdf`, `lis` o `txt`. Selecciona uno de esos formatos en **Salida (Output)**.")
        else:
            file_hash = hashlib.md5(raw_bytes).hexdigest()
            cache_key = f"univ_cache_{file_hash}_{target_fmt}"

            convert_clicked = st.button(
                f"🚀 Convertir Archivo a {target_fmt}",
                type="primary",
                key=f"btn_convert_{file_hash}_{target_fmt}",
            )

            if convert_clicked:
                converter = UniversalReportConverter()
                if not is_excel_in:
                    with st.spinner(f"Convirtiendo {fname} a {target_fmt}..."):
                        parsed_u = converter.inspect_and_parse_bytes(raw_bytes)
                        out_bytes: bytes
                        out_ext: str
                        out_mime: str
                        out_label: str
                        if target_fmt == "xlsx":
                            out_bytes = converter.to_excel_bytes(parsed_u)
                            out_ext = "xlsx"
                            out_mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                            out_label = "⬇️ Descargar Excel 1:1 Formateado (.xlsx)"
                        elif target_fmt == "pdf":
                            out_bytes = converter.bytes_to_pdf(raw_bytes, is_excel=False, title=stem)
                            out_ext = "pdf"
                            out_mime = "application/pdf"
                            out_label = "⬇️ Descargar PDF Formateado (.pdf)"
                        else:
                            out_bytes = raw_bytes
                            out_ext = target_fmt
                            out_mime = "text/plain; charset=utf-8"
                            out_label = f"⬇️ Descargar Archivo Plano (.{out_ext})"

                        st.session_state[cache_key] = {
                            "is_excel": False,
                            "parsed": parsed_u,
                            "out_bytes": out_bytes,
                            "out_ext": out_ext,
                            "out_mime": out_mime,
                            "out_label": out_label,
                        }
                else:
                    with st.spinner(f"Convirtiendo {fname} a {target_fmt}..."):
                        if target_fmt == "pdf":
                            out_bytes = converter.bytes_to_pdf(raw_bytes, is_excel=True, title=stem)
                            out_ext = "pdf"
                            out_mime = "application/pdf"
                            out_label = "⬇️ Descargar PDF Estilizado (.pdf)"
                            has_map = False
                            preview_text = ""
                        elif target_fmt == "xlsx":
                            out_bytes = raw_bytes
                            out_ext = "xlsx"
                            out_mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                            out_label = "⬇️ Descargar Excel (.xlsx)"
                            has_map = False
                            preview_text = ""
                        else:
                            out_bytes, _, has_map = converter.from_excel_bytes_to_text(raw_bytes)
                            out_ext = target_fmt
                            out_mime = "text/plain; charset=utf-8"
                            out_label = f"⬇️ Descargar Texto Plano (.{out_ext})"
                            preview_text = out_bytes.decode("utf-8", errors="replace")

                        st.session_state[cache_key] = {
                            "is_excel": True,
                            "out_bytes": out_bytes,
                            "out_ext": out_ext,
                            "out_mime": out_mime,
                            "out_label": out_label,
                            "has_map": has_map,
                            "preview_text": preview_text,
                        }

            if cache_key not in st.session_state:
                st.info(f"Archivo listo: **{fname}** → Salida seleccionada: **{target_fmt}**. Presiona **🚀 Convertir Archivo a {target_fmt}** para iniciar.")
            else:
                cached = st.session_state[cache_key]
                if not cached["is_excel"]:
                    parsed_u = cached["parsed"]
                    m1, m2, m3, m4 = st.columns(4)
                    m1.metric("Modo Detectado", parsed_u.mode)
                    m2.metric("Codificación", parsed_u.encoding)
                    m3.metric("Registros", len(parsed_u.df))
                    m4.metric("Columnas Dinámicas", len(parsed_u.df.columns))

                    for w in parsed_u.warnings:
                        st.warning(w)

                    st.download_button(
                        label=cached["out_label"],
                        data=cached["out_bytes"],
                        file_name=f"{stem}.{cached['out_ext']}",
                        mime=cached["out_mime"],
                        type="primary",
                    )

                    tab_1a1, tab_datos = st.tabs(["📄 Vista 1:1 del Contenido Original", "📊 Datos Extraídos (Tabla)"])
                    with tab_1a1:
                        st.code(parsed_u.raw_text[:15000], language=None)
                    with tab_datos:
                        st.dataframe(parsed_u.df.head(500), use_container_width=True, height=360)
                else:
                    if cached["out_ext"] in {"txt", "lis"}:
                        if cached["has_map"]:
                            st.success("Hoja oculta `_SCHEMA_MAP` detectada: reconstrucción 1:1 exacta activada.")
                        else:
                            st.info("Sin `_SCHEMA_MAP`: usando Fallback Tabular de ancho fijo alineado en UTF-8.")

                    st.download_button(
                        label=cached["out_label"],
                        data=cached["out_bytes"],
                        file_name=f"{stem}.{cached['out_ext']}",
                        mime=cached["out_mime"],
                        type="primary",
                    )

                    if cached["preview_text"]:
                        st.text_area("Vista previa del texto reconstruido (UTF-8)", cached["preview_text"][:6000], height=320)
