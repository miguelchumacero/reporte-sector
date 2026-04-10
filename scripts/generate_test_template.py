"""
Script para generar la plantilla Excel de prueba y verificar su estructura.

Uso:
    python scripts/generate_test_template.py

Genera: output/test_template.xlsx
Imprime PASS/FAIL para cada verificación estructural.
"""

import sys
from io import BytesIO
from pathlib import Path

# Asegurar que el root del proyecto esté en el path
ROOT = Path(__file__).parent.parent
sys.path.insert(0, str(ROOT))

from openpyxl import load_workbook

from app.templates.excel_template import DETAIL_COLUMN_WIDTHS, SECTOR_COLUMNS, ExcelTemplateBuilder
from tests.fixtures.sample_sector_data import get_sample_report_data

OUTPUT_PATH = ROOT / "output" / "test_template.xlsx"


def check(description: str, condition: bool, detail: str = "") -> bool:
    status = "PASS" if condition else "FAIL"
    msg = f"  [{status}] {description}"
    if not condition and detail:
        msg += f"\n         → {detail}"
    print(msg)
    return condition


def main():
    print("=" * 60)
    print("Generando plantilla Excel de prueba...")
    print("=" * 60)

    # Generar
    data = get_sample_report_data()
    builder = ExcelTemplateBuilder()

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    builder.save(data, str(OUTPUT_PATH))
    print(f"\nArchivo generado: {OUTPUT_PATH}\n")

    # Cargar para verificar
    wb = load_workbook(str(OUTPUT_PATH))

    results = []
    print("=== Verificaciones generales ===")

    # 1. Sheet names
    results.append(check(
        'Sheet names son ["Sector", "Detalle Excel"]',
        wb.sheetnames == ["Sector", "Detalle Excel"],
        f"actual: {wb.sheetnames}",
    ))

    ws1 = wb["Sector"]
    ws2 = wb["Detalle Excel"]

    print("\n=== Sheet 1: Sector — Headers ===")

    # 2. Todos los headers correctos
    expected_headers = {col: hdr for col, hdr, _ in SECTOR_COLUMNS if hdr}
    for col_letter, expected_text in expected_headers.items():
        actual = ws1[f"{col_letter}1"].value
        results.append(check(
            f"Header [{col_letter}1] = {repr(expected_text[:30])}",
            actual == expected_text,
            f"actual: {repr(actual)}",
        ))

    # 3. Fill gris en headers
    for col_letter, hdr, _ in SECTOR_COLUMNS:
        if not hdr:
            continue
        cell = ws1[f"{col_letter}1"]
        rgb = cell.fill.fgColor.rgb if cell.fill else None
        results.append(check(
            f"Header [{col_letter}1] fill = FFD9D9D9",
            rgb == "FFD9D9D9",
            f"actual: {rgb}",
        ))

    # 4. Row height del header
    results.append(check(
        "Header row height = 46.5",
        ws1.row_dimensions[1].height == 46.5,
        f"actual: {ws1.row_dimensions[1].height}",
    ))

    print("\n=== Sheet 1: Sector — Anchos de columna ===")

    for col_letter, _, expected_width in SECTOR_COLUMNS:
        actual = ws1.column_dimensions[col_letter].width
        results.append(check(
            f"Col {col_letter} width = {expected_width}",
            abs(actual - expected_width) < 0.01,
            f"actual: {actual}",
        ))

    print("\n=== Sheet 1: Sector — Colores de sector ===")

    sector_rows = {
        "Banca":              (2, "FF0000FF", "FFFFFFFF"),
        "Seguros":            (3, "FF70AD47", None),
        "Telecomunicaciones": (4, "FFD0E0E3", None),
        "Retail PE":          (5, "FF93C47D", None),
        "Belleza":            (6, "FFC27BA0", None),
        "Educación":          (9, "FFE69138", None),
    }
    for sector_name, (row, expected_fill, expected_font) in sector_rows.items():
        cell = ws1[f"A{row}"]
        results.append(check(
            f"A{row} ({sector_name}) valor correcto",
            cell.value == sector_name,
            f"actual: {repr(cell.value)}",
        ))
        actual_fill = cell.fill.fgColor.rgb if cell.fill else None
        results.append(check(
            f"A{row} ({sector_name}) fill = {expected_fill}",
            actual_fill == expected_fill,
            f"actual: {actual_fill}",
        ))
        if expected_font:
            actual_font = cell.font.color.rgb if cell.font.color else None
            results.append(check(
                f"A{row} ({sector_name}) font color = {expected_font}",
                actual_font == expected_font,
                f"actual: {actual_font}",
            ))

    # Sin fill para Consumo Masivo y Laboratorios
    for row, name in [(7, "Consumo Masivo"), (8, "Laboratorios")]:
        cell = ws1[f"A{row}"]
        has_no_fill = cell.fill.fill_type in (None, "none")
        results.append(check(
            f"A{row} ({name}) sin fill de color",
            has_no_fill,
            f"actual fill_type: {cell.fill.fill_type}",
        ))

    print("\n=== Sheet 2: Detalle Excel — Anchos de columna ===")

    for col_letter, expected_width in DETAIL_COLUMN_WIDTHS.items():
        actual = ws2.column_dimensions[col_letter].width
        results.append(check(
            f"Col {col_letter} width = {expected_width}",
            abs(actual - expected_width) < 0.01,
            f"actual: {actual}",
        ))

    print("\n=== Sheet 2: Detalle Excel — Secciones ===")

    # Verificar secciones presentes
    all_values = {cell.value for row in ws2.iter_rows() for cell in row if cell.value}
    for expected_header in [
        "Banca: Ingresos Financieros (BM00101 - Hoja 2)",
        "Banca: Utilidad previa a impuestos ( RESULTADO ANTES DE IMPUESTO A LA RENTA )",
        "Seguros: Ingresos Financieros",
        "Telecomunicaciones: Ingresos Financieros",
        "Sector: Belleza",
    ]:
        results.append(check(
            f"Sección '{expected_header[:50]}' presente",
            expected_header in all_values,
        ))

    # Verificar datos de Banca en Sheet 2
    results.append(check(
        "BCP en tabla izquierda Banca (B4)",
        ws2["B4"].value == "Banco de Crédito del Perú",
        f"actual: {repr(ws2['B4'].value)}",
    ))
    results.append(check(
        "BCP 2024 ingresos en E4",
        abs((ws2["E4"].value or 0) - 16000662.08) < 1,
        f"actual: {ws2['E4'].value}",
    ))

    # Resumen
    passed = sum(1 for r in results if r)
    failed = len(results) - passed
    print("\n" + "=" * 60)
    print(f"RESULTADO: {passed}/{len(results)} checks PASS  |  {failed} FAIL")
    print("=" * 60)

    if failed > 0:
        print(f"\nAbre el archivo generado para revisión visual:")
        print(f"  {OUTPUT_PATH}")
        sys.exit(1)
    else:
        print(f"\nPlantilla generada correctamente.")
        print(f"  {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
