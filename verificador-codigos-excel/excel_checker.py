"""Lógica para buscar códigos repetidos entre hojas de un libro de Excel."""

from __future__ import annotations

from collections import OrderedDict, defaultdict
from dataclasses import dataclass
from datetime import datetime
from html import escape
from io import BytesIO
import math
import numbers
from pathlib import Path
import re
import unicodedata
from typing import Any, Iterable

import pandas as pd
import reportlab
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table as ExcelTable, TableStyleInfo
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    LongTable,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table as PdfTable,
    TableStyle as PdfTableStyle,
)


MAX_SHEET_ROWS = 50_000
MAX_SHEET_COLUMNS = 120
HEADER_SCAN_ROWS = 150

AUXILIARY_MARKERS = {
    "#N/A",
    "N/A",
    "NO EXISTE",
    "NO ENCONTRADO",
    "NO ENCONTRADA",
    "NO SE ENCUENTRA",
}

PDF_FONT_REGULAR = "Vera"
PDF_FONT_BOLD = "Vera-Bold"


def _register_pdf_fonts() -> None:
    """Registra las fuentes incluidas en ReportLab para un PDF consistente."""

    if PDF_FONT_REGULAR in pdfmetrics.getRegisteredFontNames():
        return
    font_directory = Path(reportlab.__file__).resolve().parent / "fonts"
    pdfmetrics.registerFont(TTFont(PDF_FONT_REGULAR, font_directory / "Vera.ttf"))
    pdfmetrics.registerFont(TTFont(PDF_FONT_BOLD, font_directory / "VeraBd.ttf"))
    pdfmetrics.registerFontFamily(
        "Vera",
        normal=PDF_FONT_REGULAR,
        bold=PDF_FONT_BOLD,
    )


@dataclass
class WorkbookData:
    """Contenido ya leído del libro, listo para analizar."""

    sheets: dict[str, list[list[Any]]]
    warnings: list[str]


def normalize_text(value: Any) -> str:
    """Convierte texto a mayúsculas y quita tildes/espacios repetidos."""

    if value is None:
        return ""
    text = str(value).replace("\u00a0", " ").strip()
    text = "".join(
        character
        for character in unicodedata.normalize("NFD", text)
        if unicodedata.category(character) != "Mn"
    )
    return re.sub(r"\s+", " ", text).upper()


def is_code_header(value: Any) -> bool:
    """Indica si una celda parece un encabezado de columna de códigos."""

    text = normalize_text(value)
    return len(text) <= 80 and bool(re.search(r"\bCODIGO\b", text))


def display_code(value: Any) -> str:
    """Devuelve el código para mostrar, conservando ceros iniciales si existen."""

    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, numbers.Integral):
        return str(int(value))
    if isinstance(value, numbers.Real):
        number = float(value)
        if math.isfinite(number) and number.is_integer():
            return str(int(number))
        return str(value).strip()

    text = str(value).replace("\u00a0", " ").strip()
    if text.startswith("'"):
        text = text[1:].strip()
    match = re.fullmatch(r"(\d+)\.0+", text)
    return match.group(1) if match else text


def normalize_code(value: Any, numeric_only: bool = True) -> str | None:
    """
    Crea una llave comparable para un código.

    Por ejemplo, 0079, 79 y 79.0 se consideran el mismo código.
    """

    shown = display_code(value)
    if not shown:
        return None

    numeric_match = re.fullmatch(r"\d+", shown)
    if numeric_match:
        return shown.lstrip("0") or "0"

    if numeric_only:
        return None

    normalized = normalize_text(shown)
    return normalized or None


def excel_column_letter(zero_based_index: int) -> str:
    return get_column_letter(zero_based_index + 1)


def used_column_count(rows: list[list[Any]]) -> int:
    return max((len(row) for row in rows), default=0)


def value_at(row: list[Any], column_index: int) -> Any:
    return row[column_index] if 0 <= column_index < len(row) else None


def load_workbook_data(file_bytes: bytes) -> WorkbookData:
    """Lee un .xlsx/.xlsm en memoria sin modificarlo."""

    workbook = load_workbook(
        filename=BytesIO(file_bytes),
        read_only=True,
        data_only=True,
    )

    sheets: dict[str, list[list[Any]]] = {}
    warnings: list[str] = []

    for worksheet in workbook.worksheets:
        max_row = min(worksheet.max_row or 1, MAX_SHEET_ROWS)
        max_column = min(worksheet.max_column or 1, MAX_SHEET_COLUMNS)

        if (worksheet.max_row or 0) > MAX_SHEET_ROWS:
            warnings.append(
                f"{worksheet.title}: solo se revisaron las primeras "
                f"{MAX_SHEET_ROWS:,} filas."
            )
        if (worksheet.max_column or 0) > MAX_SHEET_COLUMNS:
            warnings.append(
                f"{worksheet.title}: solo se revisaron las primeras "
                f"{MAX_SHEET_COLUMNS} columnas."
            )

        rows = [
            list(row)
            for row in worksheet.iter_rows(
                min_row=1,
                max_row=max_row,
                max_col=max_column,
                values_only=True,
            )
        ]
        sheets[worksheet.title] = rows

    workbook.close()
    return WorkbookData(sheets=sheets, warnings=warnings)


def detect_header_code_columns(rows: list[list[Any]]) -> list[int]:
    """Encuentra columnas cuyo encabezado contiene la palabra CÓDIGO."""

    columns: set[int] = set()
    for row in rows[:HEADER_SCAN_ROWS]:
        for column_index, value in enumerate(row):
            if is_code_header(value):
                columns.add(column_index)
    return sorted(columns)


def detect_auxiliary_code_columns(
    rows: list[list[Any]], main_columns: Iterable[int]
) -> list[int]:
    """
    Detecta listas auxiliares de códigos.

    Se considera auxiliar una columna con valores numéricos cuya celda de la
    derecha contiene mensajes como NO EXISTE o #N/A.
    """

    main = set(main_columns)
    column_count = used_column_count(rows)
    auxiliary: list[int] = []

    for column_index in range(max(0, column_count - 1)):
        if column_index in main:
            continue

        marker_pairs = 0
        for row in rows:
            code = normalize_code(value_at(row, column_index), numeric_only=True)
            marker = normalize_text(value_at(row, column_index + 1))
            if code is not None and marker in AUXILIARY_MARKERS:
                marker_pairs += 1

        if marker_pairs:
            auxiliary.append(column_index)

    return auxiliary


def find_header(rows: list[list[Any]], column_index: int) -> tuple[str, int | None]:
    """Devuelve el primer encabezado útil y su número de fila."""

    for row_number, row in enumerate(rows[:HEADER_SCAN_ROWS], start=1):
        value = value_at(row, column_index)
        if is_code_header(value):
            return str(value).strip(), row_number

    for row_number, row in enumerate(rows[:30], start=1):
        value = value_at(row, column_index)
        if value not in (None, ""):
            return str(value).strip(), row_number

    return "Sin encabezado", None


def describe_column(
    rows: list[list[Any]], column_index: int, auxiliary: bool = False
) -> str:
    letter = excel_column_letter(column_index)
    if auxiliary:
        return f"{letter} — lista auxiliar detectada"

    header, row_number = find_header(rows, column_index)
    suffix = f" (fila {row_number})" if row_number else ""
    return f"{letter} — {header}{suffix}"


def source_candidate_score(rows: list[list[Any]]) -> int:
    """Puntaje para sugerir automáticamente la hoja de origen."""

    codes: set[str] = set()
    for column_index in detect_header_code_columns(rows):
        for row in rows:
            code = normalize_code(value_at(row, column_index), numeric_only=True)
            if code is not None:
                codes.add(code)
    guide_labels = sum(1 for row in rows if _guide_in_row(row))
    return len(codes) + (guide_labels * 10_000)


def suggested_source_sheet(sheets: dict[str, list[list[Any]]]) -> str:
    """Sugiere la hoja con más códigos únicos detectados."""

    if not sheets:
        raise ValueError("El libro no contiene hojas.")
    return max(sheets, key=lambda name: source_candidate_score(sheets[name]))


def _guide_in_row(row: list[Any]) -> str:
    for value in row:
        if not isinstance(value, str):
            continue
        normalized = normalize_text(value)
        if (
            normalized.startswith("GUIA ")
            and len(normalized.split()) <= 3
            and re.search(r"\d", normalized)
        ):
            return value.strip()
    return ""


def extract_source_codes(
    rows: list[list[Any]],
    code_column: int,
    description_column: int | None,
    numeric_only: bool,
) -> OrderedDict[str, dict[str, Any]]:
    """Obtiene los códigos únicos de la hoja elegida por el usuario."""

    records: OrderedDict[str, dict[str, Any]] = OrderedDict()
    current_guide = ""

    for row_number, row in enumerate(rows, start=1):
        guide = _guide_in_row(row)
        if guide:
            current_guide = guide

        raw_code = value_at(row, code_column)
        if is_code_header(raw_code):
            continue

        canonical = normalize_code(raw_code, numeric_only=numeric_only)
        if canonical is None:
            continue

        description_value = (
            value_at(row, description_column)
            if description_column is not None
            else None
        )
        description = "" if description_value is None else str(description_value).strip()

        if canonical not in records:
            records[canonical] = {
                "Código": display_code(raw_code),
                "Descripción": description,
                "Guías de origen": [],
                "Filas de origen": [],
            }

        record = records[canonical]
        record["Filas de origen"].append(row_number)
        if current_guide and current_guide not in record["Guías de origen"]:
            record["Guías de origen"].append(current_guide)
        if not record["Descripción"] and description:
            record["Descripción"] = description

    return records


def analyze_workbook(
    sheets: dict[str, list[list[Any]]],
    source_sheet: str,
    source_code_column: int,
    source_description_column: int | None,
    comparison_sheets: list[str],
    include_auxiliary_columns: bool = True,
    numeric_only: bool = True,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, list[str]]:
    """Busca los códigos del origen en las columnas de códigos de otras hojas."""

    if source_sheet not in sheets:
        raise ValueError(f"No existe la hoja de origen: {source_sheet}")

    source_records = extract_source_codes(
        sheets[source_sheet],
        source_code_column,
        source_description_column,
        numeric_only,
    )
    if not source_records:
        raise ValueError(
            "No se encontraron códigos en la columna de origen seleccionada."
        )

    found: dict[str, dict[str, int]] = defaultdict(lambda: defaultdict(int))
    detail_rows: list[dict[str, Any]] = []
    reviewed_rows: list[dict[str, Any]] = []
    warnings: list[str] = []

    ordered_comparison_sheets = [
        name
        for name in comparison_sheets
        if name in sheets and name != source_sheet
    ]

    for sheet_name in ordered_comparison_sheets:
        rows = sheets[sheet_name]
        main_columns = detect_header_code_columns(rows)
        auxiliary_columns = (
            detect_auxiliary_code_columns(rows, main_columns)
            if include_auxiliary_columns
            else []
        )
        columns = [(index, "Código") for index in main_columns]
        columns.extend(
            (index, "Lista auxiliar")
            for index in auxiliary_columns
            if index not in main_columns
        )

        if not columns:
            warnings.append(
                f"{sheet_name}: no se detectó una columna con encabezado CÓDIGO."
            )
            reviewed_rows.append(
                {
                    "Hoja": sheet_name,
                    "Columnas revisadas": "Ninguna",
                }
            )
            continue

        reviewed_rows.append(
            {
                "Hoja": sheet_name,
                "Columnas revisadas": ", ".join(
                    f"{excel_column_letter(column)} ({kind.lower()})"
                    for column, kind in columns
                ),
            }
        )

        for column_index, column_kind in columns:
            letter = excel_column_letter(column_index)
            for row_number, row in enumerate(rows, start=1):
                raw_value = value_at(row, column_index)
                if is_code_header(raw_value):
                    continue

                canonical = normalize_code(raw_value, numeric_only=numeric_only)
                if canonical not in source_records:
                    continue

                found[canonical][sheet_name] += 1
                detail_rows.append(
                    {
                        "Código": source_records[canonical]["Código"],
                        "Hoja": sheet_name,
                        "Celda": f"{letter}{row_number}",
                        "Valor encontrado": display_code(raw_value),
                        "Tipo de columna": column_kind,
                    }
                )

    result_rows: list[dict[str, Any]] = []
    for canonical, source_record in source_records.items():
        sheets_found = [
            sheet_name
            for sheet_name in ordered_comparison_sheets
            if found[canonical].get(sheet_name, 0) > 0
        ]
        result_rows.append(
            {
                "Código": source_record["Código"],
                "Descripción": source_record["Descripción"],
                "Guía de origen": ", ".join(source_record["Guías de origen"]),
                "Se repite": "SÍ" if sheets_found else "NO",
                "Hojas donde aparece": ", ".join(sheets_found),
                "N.º de hojas": len(sheets_found),
                "Apariciones": sum(found[canonical].values()),
                "Filas de origen": ", ".join(
                    str(number) for number in source_record["Filas de origen"]
                ),
            }
        )

    result_columns = [
        "Código",
        "Descripción",
        "Guía de origen",
        "Se repite",
        "Hojas donde aparece",
        "N.º de hojas",
        "Apariciones",
        "Filas de origen",
    ]
    detail_columns = [
        "Código",
        "Hoja",
        "Celda",
        "Valor encontrado",
        "Tipo de columna",
    ]
    reviewed_columns = ["Hoja", "Columnas revisadas"]

    return (
        pd.DataFrame(result_rows, columns=result_columns),
        pd.DataFrame(detail_rows, columns=detail_columns),
        pd.DataFrame(reviewed_rows, columns=reviewed_columns),
        warnings,
    )


def _style_table_sheet(worksheet, table_name: str) -> None:
    """Aplica formato legible a una tabla exportada."""

    worksheet.sheet_view.showGridLines = False
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    worksheet.row_dimensions[1].height = 25

    if worksheet.max_row >= 2 and worksheet.max_column >= 1:
        table = ExcelTable(displayName=table_name, ref=worksheet.dimensions)
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        worksheet.add_table(table)

    headers = {cell.value: cell.column for cell in worksheet[1]}
    code_column = headers.get("Código")
    repeat_column = headers.get("Se repite")

    for row in worksheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top")
        if code_column:
            row[code_column - 1].number_format = "@"
        if repeat_column:
            status_cell = row[repeat_column - 1]
            status_cell.alignment = Alignment(horizontal="center", vertical="center")
            if status_cell.value == "SÍ":
                status_cell.fill = PatternFill("solid", fgColor="C6EFCE")
                status_cell.font = Font(color="006100", bold=True)
            elif status_cell.value == "NO":
                status_cell.fill = PatternFill("solid", fgColor="F2F2F2")

    for column_cells in worksheet.columns:
        header = str(column_cells[0].value or "")
        longest = max(
            (len(str(cell.value)) for cell in column_cells if cell.value is not None),
            default=10,
        )
        if header == "Descripción":
            width = min(max(longest + 2, 28), 58)
        elif header in {"Hojas donde aparece", "Guía de origen"}:
            width = min(max(longest + 2, 22), 48)
        else:
            width = min(max(longest + 2, 12), 28)
        worksheet.column_dimensions[get_column_letter(column_cells[0].column)].width = width

    for header_name in {"Descripción", "Hojas donde aparece", "Guía de origen"}:
        column_number = headers.get(header_name)
        if column_number:
            for row_number in range(2, worksheet.max_row + 1):
                worksheet.cell(row_number, column_number).alignment = Alignment(
                    vertical="top", wrap_text=True
                )


def build_excel_report(
    results: pd.DataFrame,
    details: pd.DataFrame,
    reviewed_columns: pd.DataFrame,
    source_sheet: str,
) -> bytes:
    """Crea un Excel descargable con resumen, resultados y coincidencias."""

    repeated = results.loc[results["Se repite"] == "SÍ"].copy()
    output = BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        results.to_excel(writer, sheet_name="Resultado", index=False)
        repeated.to_excel(writer, sheet_name="Solo repetidos", index=False)
        details.to_excel(writer, sheet_name="Coincidencias", index=False)
        reviewed_columns.to_excel(writer, sheet_name="Columnas revisadas", index=False)

        workbook = writer.book
        summary = workbook.create_sheet("Resumen", 0)
        summary.sheet_view.showGridLines = False
        summary.merge_cells("A1:D1")
        summary["A1"] = "VERIFICADOR DE CÓDIGOS EXCEL"
        summary["A1"].fill = PatternFill("solid", fgColor="1F4E78")
        summary["A1"].font = Font(color="FFFFFF", bold=True, size=16)
        summary["A1"].alignment = Alignment(horizontal="center", vertical="center")
        summary.row_dimensions[1].height = 34

        metrics = [
            ("Hoja de origen", source_sheet),
            ("Códigos analizados", len(results)),
            ("Códigos repetidos", len(repeated)),
            ("Códigos no repetidos", len(results) - len(repeated)),
            ("Hojas comparadas", len(reviewed_columns)),
        ]
        for row_number, (label, value) in enumerate(metrics, start=3):
            summary.cell(row_number, 1, label)
            summary.cell(row_number, 2, value)
            summary.cell(row_number, 1).font = Font(bold=True, color="1F4E78")
            summary.cell(row_number, 2).fill = PatternFill("solid", fgColor="D9EAF7")

        summary["A10"] = (
            "La hoja de origen se excluye automáticamente de la comparación. "
            "Los códigos numéricos se comparan sin importar sus ceros iniciales."
        )
        summary.merge_cells("A10:D11")
        summary["A10"].alignment = Alignment(wrap_text=True, vertical="top")
        summary["A10"].fill = PatternFill("solid", fgColor="FFF2CC")
        summary.column_dimensions["A"].width = 28
        summary.column_dimensions["B"].width = 25
        summary.column_dimensions["C"].width = 18
        summary.column_dimensions["D"].width = 18

        sheet_configs = [
            ("Resultado", "TablaResultado"),
            ("Solo repetidos", "TablaRepetidos"),
            ("Coincidencias", "TablaCoincidencias"),
            ("Columnas revisadas", "TablaColumnas"),
        ]
        for sheet_name, table_name in sheet_configs:
            _style_table_sheet(workbook[sheet_name], table_name)

        workbook["Resultado"].sheet_properties.tabColor = "1F4E78"
        workbook["Solo repetidos"].sheet_properties.tabColor = "70AD47"
        workbook["Coincidencias"].sheet_properties.tabColor = "5B9BD5"

    return output.getvalue()


def build_csv_report(results: pd.DataFrame) -> bytes:
    """Crea un CSV compatible con Excel en español y con codificación UTF-8."""

    return results.to_csv(index=False, sep=";", lineterminator="\n").encode(
        "utf-8-sig"
    )


def build_txt_report(
    results: pd.DataFrame,
    source_sheet: str,
    scope_label: str,
) -> bytes:
    """Crea un reporte de texto tabulado fácil de leer o copiar."""

    repeated_count = int((results["Se repite"] == "SÍ").sum()) if not results.empty else 0
    header = [
        "VERIFICADOR DE CÓDIGOS EXCEL",
        f"Hoja de origen: {source_sheet}",
        f"Contenido: {scope_label}",
        f"Registros incluidos: {len(results)}",
        f"Códigos repetidos incluidos: {repeated_count}",
        "",
    ]
    table = results.to_csv(index=False, sep="\t", lineterminator="\n")
    return ("\n".join(header) + table).encode("utf-8-sig")


def _pdf_paragraph(value: Any, style: ParagraphStyle) -> Paragraph:
    text = "" if value is None or pd.isna(value) else str(value)
    return Paragraph(escape(text).replace("\n", "<br/>"), style)


def build_pdf_report(
    results: pd.DataFrame,
    source_sheet: str,
    scope_label: str,
) -> bytes:
    """Crea un PDF horizontal con resumen y tabla multipágina."""

    _register_pdf_fonts()
    output = BytesIO()
    page_width, _ = landscape(A4)
    document = SimpleDocTemplate(
        output,
        pagesize=landscape(A4),
        leftMargin=10 * mm,
        rightMargin=10 * mm,
        topMargin=12 * mm,
        bottomMargin=14 * mm,
        title="Resultado de códigos repetidos",
        author="Verificador de Códigos Excel",
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "ReportTitle",
        parent=styles["Title"],
        fontName=PDF_FONT_BOLD,
        fontSize=17,
        leading=21,
        textColor=colors.HexColor("#1F4E78"),
        alignment=TA_CENTER,
        spaceAfter=7,
    )
    subtitle_style = ParagraphStyle(
        "ReportSubtitle",
        parent=styles["Normal"],
        fontName=PDF_FONT_REGULAR,
        fontSize=9,
        leading=12,
        textColor=colors.HexColor("#41566A"),
        alignment=TA_CENTER,
        spaceAfter=8,
    )
    header_style = ParagraphStyle(
        "TableHeader",
        parent=styles["Normal"],
        fontName=PDF_FONT_BOLD,
        fontSize=7.2,
        leading=8.5,
        textColor=colors.white,
        alignment=TA_CENTER,
    )
    body_style = ParagraphStyle(
        "TableBody",
        parent=styles["Normal"],
        fontName=PDF_FONT_REGULAR,
        fontSize=7,
        leading=8.7,
        textColor=colors.HexColor("#243447"),
    )
    center_style = ParagraphStyle(
        "TableBodyCenter",
        parent=body_style,
        alignment=TA_CENTER,
    )

    repeated_count = int((results["Se repite"] == "SÍ").sum()) if not results.empty else 0
    story = [
        Paragraph("Verificador de Códigos Excel", title_style),
        Paragraph(
            f"Hoja de origen: <b>{escape(source_sheet)}</b> &nbsp;&nbsp;|&nbsp;&nbsp; "
            f"Contenido: <b>{escape(scope_label)}</b>",
            subtitle_style,
        ),
    ]

    summary_data = [
        [
            _pdf_paragraph("Registros incluidos", header_style),
            _pdf_paragraph("Códigos repetidos", header_style),
            _pdf_paragraph("Fecha del reporte", header_style),
        ],
        [
            _pdf_paragraph(len(results), center_style),
            _pdf_paragraph(repeated_count, center_style),
            _pdf_paragraph(datetime.now().strftime("%d/%m/%Y %H:%M"), center_style),
        ],
    ]
    summary_table = PdfTable(summary_data, colWidths=[58 * mm, 58 * mm, 58 * mm])
    summary_table.setStyle(
        PdfTableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
                ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#EAF3FA")),
                ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#B8CDDC")),
                ("INNERGRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#C9D9E5")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    story.extend([summary_table, Spacer(1, 8 * mm)])

    pdf_columns = [
        "Código",
        "Descripción",
        "Guía de origen",
        "Se repite",
        "Hojas donde aparece",
        "N.º de hojas",
        "Apariciones",
    ]
    headings = [
        "Código",
        "Descripción",
        "Guía de origen",
        "Repite",
        "Hojas donde aparece",
        "N.º hojas",
        "Apariciones",
    ]
    table_data: list[list[Paragraph]] = [
        [_pdf_paragraph(heading, header_style) for heading in headings]
    ]

    for _, row in results.iterrows():
        table_data.append(
            [
                _pdf_paragraph(row[column], center_style if column in {
                    "Código", "Se repite", "N.º de hojas", "Apariciones"
                } else body_style)
                for column in pdf_columns
            ]
        )

    column_widths = [17 * mm, 84 * mm, 40 * mm, 16 * mm, 62 * mm, 18 * mm, 23 * mm]
    result_table = LongTable(
        table_data,
        colWidths=column_widths,
        repeatRows=1,
        hAlign="CENTER",
    )
    result_table.setStyle(
        PdfTableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                    colors.white,
                    colors.HexColor("#F4F8FB"),
                ]),
                ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#C9D5DF")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    story.append(result_table)

    def draw_footer(canvas, doc):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#D6E0E8"))
        canvas.line(doc.leftMargin, 9 * mm, page_width - doc.rightMargin, 9 * mm)
        canvas.setFont(PDF_FONT_REGULAR, 7.5)
        canvas.setFillColor(colors.HexColor("#607587"))
        canvas.drawString(doc.leftMargin, 5.5 * mm, "Verificador de Códigos Excel")
        canvas.drawRightString(
            page_width - doc.rightMargin,
            5.5 * mm,
            f"Página {doc.page}",
        )
        canvas.restoreState()

    document.build(story, onFirstPage=draw_footer, onLaterPages=draw_footer)
    return output.getvalue()
