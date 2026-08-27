"""Aplicación Streamlit para encontrar códigos repetidos entre hojas de Excel."""

from __future__ import annotations

import hashlib
import re

import streamlit as st

from excel_checker import (
    analyze_workbook,
    build_csv_report,
    build_excel_report,
    build_pdf_report,
    build_txt_report,
    describe_column,
    detect_header_code_columns,
    load_workbook_data,
    suggested_source_sheet,
    used_column_count,
)


st.set_page_config(
    page_title="Verificador de Códigos Excel",
    page_icon="",
    layout="wide",
)

st.markdown(
    """
    <style>
        .block-container {max-width: 1180px; padding-top: 2rem; padding-bottom: 3rem;}
        .app-hero {
            padding: 1.5rem 1.7rem;
            border-radius: 18px;
            background: linear-gradient(135deg, #12355b 0%, #1f6aa5 100%);
            color: white;
            margin-bottom: 1.25rem;
            box-shadow: 0 10px 24px rgba(18, 53, 91, 0.16);
        }
        .app-hero h1 {font-size: 2rem; margin: 0 0 .35rem 0; color: white;}
        .app-hero p {font-size: 1rem; margin: 0; color: #e7f3ff;}
        .step-note {
            padding: .8rem 1rem;
            border-left: 4px solid #1f6aa5;
            background: #f3f8fc;
            border-radius: 4px 10px 10px 4px;
            margin-bottom: 1rem;
        }
        div[data-testid="stMetric"] {
            border: 1px solid #dce8f2;
            border-radius: 14px;
            padding: .8rem 1rem;
            background: white;
        }
        .stButton button {font-weight: 700; min-height: 46px; border-radius: 10px;}
        .small-help {color: #52677a; font-size: .92rem;}
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="app-hero">
        <h1> Verificador de Códigos Excel</h1>
        <p>Sube un archivo, elige la hoja de origen y descubre en qué otras hojas se repite cada código.</p>
    </div>
    """,
    unsafe_allow_html=True,
)


@st.cache_data(show_spinner=False)
def read_uploaded_workbook(file_bytes: bytes):
    return load_workbook_data(file_bytes)


st.markdown("### 1. Sube tu archivo de Excel")
uploaded_file = st.file_uploader(
    "Selecciona un archivo .xlsx o .xlsm",
    type=["xlsx", "xlsm"],
    help="El archivo se analiza en memoria y no se modifica.",
)

if uploaded_file is None:
    st.info("Cuando subas el Excel aparecerán las opciones para elegir la hoja y buscar.")
    st.stop()

file_bytes = uploaded_file.getvalue()
file_fingerprint = hashlib.sha256(file_bytes).hexdigest()
if st.session_state.get("file_fingerprint") != file_fingerprint:
    st.session_state["file_fingerprint"] = file_fingerprint
    st.session_state.pop("analysis", None)

try:
    with st.spinner("Leyendo las hojas del archivo..."):
        workbook_data = read_uploaded_workbook(file_bytes)
except Exception as error:
    st.error(
        "No pude abrir el archivo. Comprueba que sea un Excel válido (.xlsx o .xlsm)."
    )
    with st.expander("Ver detalle del error"):
        st.code(str(error))
    st.stop()

sheets = workbook_data.sheets
sheet_names = list(sheets)
if not sheet_names:
    st.error("El archivo no contiene hojas para revisar.")
    st.stop()

for warning in workbook_data.warnings:
    st.warning(warning)

st.success(f"Archivo leído correctamente: {len(sheet_names)} hojas encontradas.")
st.markdown("### 2. Elige de dónde salen tus códigos")

suggested_sheet = suggested_source_sheet(sheets)
source_sheet = st.selectbox(
    "Hoja de origen",
    options=sheet_names,
    index=sheet_names.index(suggested_sheet),
    help=(
        "Es la hoja que contiene la lista que deseas revisar. "
        "Esta hoja no se contará como repetida."
    ),
)

source_rows = sheets[source_sheet]
detected_source_columns = detect_header_code_columns(source_rows)
source_column_count = used_column_count(source_rows)

if detected_source_columns:
    code_column_options = detected_source_columns
else:
    code_column_options = list(range(source_column_count))
    st.warning(
        "No encontré un encabezado llamado CÓDIGO en esta hoja. "
        "Selecciona manualmente la columna correcta."
    )

if not code_column_options:
    st.error("La hoja seleccionada está vacía.")
    st.stop()

source_code_column = st.selectbox(
    "Columna que contiene los códigos",
    options=code_column_options,
    format_func=lambda index: describe_column(source_rows, index),
)

with st.expander("Opciones avanzadas", expanded=False):
    description_options: list[int | None] = [None] + list(range(source_column_count))
    suggested_description = (
        source_code_column + 1
        if source_code_column + 1 < source_column_count
        else None
    )
    source_description_column = st.selectbox(
        "Columna de descripción (opcional)",
        options=description_options,
        index=description_options.index(suggested_description),
        format_func=lambda index: (
            "No incluir descripción"
            if index is None
            else describe_column(source_rows, index)
        ),
    )

    available_comparison_sheets = [
        name for name in sheet_names if name != source_sheet
    ]
    comparison_sheets = st.multiselect(
        "Hojas donde se buscará",
        options=available_comparison_sheets,
        default=available_comparison_sheets,
    )

    include_auxiliary_columns = st.checkbox(
        "Buscar también en listas auxiliares con NO EXISTE o #N/A",
        value=True,
        help=(
            "Sirve para encontrar listas de códigos sueltas, aunque no tengan "
            "un encabezado llamado CÓDIGO."
        ),
    )
    numeric_only = st.checkbox(
        "Mis códigos son solamente números",
        value=True,
        help="Hace que 0079, 79 y 79.0 se consideren el mismo código.",
    )

st.markdown(
    '<div class="step-note"><strong>Importante:</strong> la hoja de origen se excluye automáticamente. Solo se mostrarán las demás hojas.</div>',
    unsafe_allow_html=True,
)

current_configuration = (
    source_sheet,
    source_code_column,
    source_description_column,
    tuple(comparison_sheets),
    include_auxiliary_columns,
    numeric_only,
)

if st.button("Buscar códigos repetidos", type="primary", use_container_width=True):
    if not comparison_sheets:
        st.warning("Selecciona por lo menos una hoja donde buscar.")
    else:
        try:
            with st.spinner("Revisando los códigos en todas las hojas..."):
                results, details, reviewed, analysis_warnings = analyze_workbook(
                    sheets=sheets,
                    source_sheet=source_sheet,
                    source_code_column=source_code_column,
                    source_description_column=source_description_column,
                    comparison_sheets=comparison_sheets,
                    include_auxiliary_columns=include_auxiliary_columns,
                    numeric_only=numeric_only,
                )
                report = build_excel_report(
                    results=results,
                    details=details,
                    reviewed_columns=reviewed,
                    source_sheet=source_sheet,
                )

            st.session_state["analysis"] = {
                "results": results,
                "details": details,
                "reviewed": reviewed,
                "warnings": analysis_warnings,
                "report": report,
                "source_sheet": source_sheet,
                "configuration": current_configuration,
            }
        except Exception as error:
            st.error("No pude terminar el análisis con las opciones seleccionadas.")
            with st.expander("Ver detalle del error"):
                st.code(str(error))

analysis = st.session_state.get("analysis")
if analysis and analysis.get("configuration") != current_configuration:
    st.info("Cambiaste una opción. Pulsa nuevamente **Buscar códigos repetidos**.")
    analysis = None

if analysis:
    results = analysis["results"]
    repeated = results.loc[results["Se repite"] == "SÍ"]
    not_repeated = len(results) - len(repeated)

    st.divider()
    st.markdown("### 3. Resultado")

    metric_columns = st.columns(4)
    metric_columns[0].metric("Códigos analizados", len(results))
    metric_columns[1].metric("Se repiten", len(repeated))
    metric_columns[2].metric("No se repiten", not_repeated)
    metric_columns[3].metric("Hojas comparadas", len(analysis["reviewed"]))

    show_only_repeated = st.toggle("Mostrar solamente los códigos repetidos", value=True)
    visible_results = repeated if show_only_repeated else results

    if visible_results.empty:
        st.info("No se encontraron códigos repetidos en las hojas seleccionadas.")
    else:
        st.dataframe(
            visible_results,
            hide_index=True,
            use_container_width=True,
            column_config={
                "Código": st.column_config.TextColumn("Código", width="small"),
                "Descripción": st.column_config.TextColumn("Descripción", width="large"),
                "Guía de origen": st.column_config.TextColumn("Guía de origen", width="medium"),
                "Se repite": st.column_config.TextColumn("Se repite", width="small"),
                "Hojas donde aparece": st.column_config.TextColumn(
                    "Hojas donde aparece", width="large"
                ),
            },
        )

    original_base_name = uploaded_file.name.rsplit(".", 1)[0]
    safe_original_name = re.sub(r"[^A-Za-z0-9_-]+", "_", original_base_name).strip("_")
    safe_original_name = safe_original_name or "excel"
    scope_name = "solo_repetidos" if show_only_repeated else "todos"
    scope_label = (
        "Solo códigos repetidos"
        if show_only_repeated
        else "Todos los códigos analizados"
    )

    csv_report = build_csv_report(visible_results)
    txt_report = build_txt_report(
        visible_results,
        source_sheet=analysis["source_sheet"],
        scope_label=scope_label,
    )
    pdf_report = build_pdf_report(
        visible_results,
        source_sheet=analysis["source_sheet"],
        scope_label=scope_label,
    )

    st.markdown("#### Descargar resultados")
    st.caption(
        "Excel incluye el reporte completo. PDF, CSV y TXT incluyen la tabla "
        "que estás viendo en pantalla."
    )
    download_columns = st.columns(4)
    with download_columns[0]:
        st.download_button(
            "📗 Excel completo",
            data=analysis["report"],
            file_name=f"resultado_codigos_{safe_original_name}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )
    with download_columns[1]:
        st.download_button(
            "📕 PDF",
            data=pdf_report,
            file_name=f"resultado_codigos_{safe_original_name}_{scope_name}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )
    with download_columns[2]:
        st.download_button(
            "📄 CSV",
            data=csv_report,
            file_name=f"resultado_codigos_{safe_original_name}_{scope_name}.csv",
            mime="text/csv",
            use_container_width=True,
        )
    with download_columns[3]:
        st.download_button(
            "📝 TXT",
            data=txt_report,
            file_name=f"resultado_codigos_{safe_original_name}_{scope_name}.txt",
            mime="text/plain",
            use_container_width=True,
        )

    for warning in analysis["warnings"]:
        st.warning(warning)

    with st.expander("Ver dónde se encontró cada coincidencia"):
        if analysis["details"].empty:
            st.write("No hay coincidencias para mostrar.")
        else:
            st.dataframe(
                analysis["details"],
                hide_index=True,
                use_container_width=True,
            )

    with st.expander("Ver las columnas revisadas en cada hoja"):
        st.dataframe(
            analysis["reviewed"],
            hide_index=True,
            use_container_width=True,
        )

st.caption(
    "La aplicación compara columnas con encabezados como CÓDIGO o Código interno. "
    "También puede reconocer listas auxiliares junto a NO EXISTE o #N/A."
)
