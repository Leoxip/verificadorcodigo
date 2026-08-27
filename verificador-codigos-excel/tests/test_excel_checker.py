from io import BytesIO

from openpyxl import Workbook

from excel_checker import (
    analyze_workbook,
    build_csv_report,
    build_pdf_report,
    build_txt_report,
    load_workbook_data,
    normalize_code,
)


def make_test_workbook() -> bytes:
    workbook = Workbook()
    source = workbook.active
    source.title = "Origen"
    source.append(["N°", "UNIDAD", "CÓDIGO", "DESCRIPCIÓN"])
    source.append([1, "NIU", "0079", "Producto A"])
    source.append([2, "NIU", "1243", "Producto B"])
    source.append([3, "NIU", "9999", "Producto C"])

    other = workbook.create_sheet("Otra hoja")
    other.append(["CÓDIGO", "DESCRIPCIÓN"])
    other.append([79, "Coincide sin ceros"])
    other.append([1243, "Coincide"])

    auxiliary = workbook.create_sheet("Auxiliar")
    auxiliary["H1"] = "9999"
    auxiliary["I1"] = "#N/A"

    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def test_normalize_code_ignores_leading_zeros():
    assert normalize_code("0079") == "79"
    assert normalize_code(79) == "79"
    assert normalize_code("79.0") == "79"


def test_analyzer_finds_main_and_auxiliary_columns():
    data = load_workbook_data(make_test_workbook())
    results, details, reviewed, warnings = analyze_workbook(
        sheets=data.sheets,
        source_sheet="Origen",
        source_code_column=2,
        source_description_column=3,
        comparison_sheets=["Otra hoja", "Auxiliar"],
        include_auxiliary_columns=True,
        numeric_only=True,
    )

    matches = dict(zip(results["Código"], results["Hojas donde aparece"]))
    assert matches == {
        "0079": "Otra hoja",
        "1243": "Otra hoja",
        "9999": "Auxiliar",
    }
    assert len(details) == 3
    assert len(reviewed) == 2
    assert warnings == []

    csv_report = build_csv_report(results)
    txt_report = build_txt_report(results, "Origen", "Todos los códigos")
    pdf_report = build_pdf_report(results, "Origen", "Todos los códigos")

    assert csv_report.startswith(b"\xef\xbb\xbf")
    assert b";" in csv_report
    assert txt_report.startswith(b"\xef\xbb\xbf")
    assert pdf_report.startswith(b"%PDF-")
