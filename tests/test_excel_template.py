"""
Tests de verificación para la plantilla Excel.

Verifica:
- Nombres correctos de sheets
- Headers de Sheet 1 con texto y estilos correctos
- Colores de sector en columna A
- Anchos de columna en ambas sheets
- Estructura de secciones en Sheet 2
"""

from io import BytesIO

import pytest
from openpyxl import load_workbook

from app.models.sector import ReportData
from app.templates.excel_template import SECTOR_COLUMNS, ExcelTemplateBuilder
from tests.fixtures.sample_sector_data import get_sample_report_data


@pytest.fixture
def sample_data() -> ReportData:
    return get_sample_report_data()


@pytest.fixture
def workbook(sample_data):
    builder = ExcelTemplateBuilder()
    buf = BytesIO(builder.to_bytes(sample_data))
    return load_workbook(buf)


# ---------------------------------------------------------------------------
# Sheet names
# ---------------------------------------------------------------------------


def test_sheet_names(workbook):
    assert workbook.sheetnames == ["Sector", "Detalle Excel"]


# ---------------------------------------------------------------------------
# Sheet 1 — Sector
# ---------------------------------------------------------------------------


class TestSectorSheet:
    def test_header_row_has_correct_values(self, workbook):
        ws = workbook["Sector"]
        expected = {col: header for col, header, _ in SECTOR_COLUMNS if header}
        for col_letter, expected_text in expected.items():
            assert ws[f"{col_letter}1"].value == expected_text, (
                f"Header [{col_letter}1] expected {repr(expected_text)}, "
                f"got {repr(ws[f'{col_letter}1'].value)}"
            )

    def test_header_fill_is_gray(self, workbook):
        ws = workbook["Sector"]
        for col_letter, header, _ in SECTOR_COLUMNS:
            if not header:
                continue
            cell = ws[f"{col_letter}1"]
            assert cell.fill.fill_type == "solid", f"[{col_letter}1] fill_type should be solid"
            assert cell.fill.fgColor.rgb == "FFD9D9D9", (
                f"[{col_letter}1] fill color should be FFD9D9D9, got {cell.fill.fgColor.rgb}"
            )

    def test_header_font_is_bold(self, workbook):
        ws = workbook["Sector"]
        for col_letter, header, _ in SECTOR_COLUMNS:
            if not header:
                continue
            cell = ws[f"{col_letter}1"]
            assert cell.font.bold is True, f"[{col_letter}1] font should be bold"
            assert cell.font.size == 9, f"[{col_letter}1] font size should be 9"

    def test_header_row_height(self, workbook):
        ws = workbook["Sector"]
        assert ws.row_dimensions[1].height == 46.5

    def test_column_widths(self, workbook):
        ws = workbook["Sector"]
        for col_letter, _, expected_width in SECTOR_COLUMNS:
            actual = ws.column_dimensions[col_letter].width
            assert abs(actual - expected_width) < 0.01, (
                f"Column {col_letter} width: expected {expected_width}, got {actual}"
            )

    def test_banca_row_color(self, workbook):
        ws = workbook["Sector"]
        cell = ws["A2"]
        assert cell.value == "Banca"
        assert cell.fill.fill_type == "solid"
        assert cell.fill.fgColor.rgb == "FF0000FF", (
            f"Banca fill should be FF0000FF (blue), got {cell.fill.fgColor.rgb}"
        )
        assert cell.font.color.rgb == "FFFFFFFF", "Banca font should be white"
        assert cell.font.bold is True

    def test_sector_rows_are_present(self, workbook):
        ws = workbook["Sector"]
        sector_names = [ws.cell(row, 1).value for row in range(2, 4) if ws.cell(row, 1).value]
        assert sector_names == ["Banca", "Seguros"]

    def test_sector_colors(self, workbook):
        ws = workbook["Sector"]
        # (row, expected_fill_rgb)
        color_checks = [
            (3, "FF70AD47"),   # Seguros — verde
        ]
        for row, expected_rgb in color_checks:
            cell = ws[f"A{row}"]
            assert cell.fill.fgColor.rgb == expected_rgb, (
                f"Row {row} ({cell.value}) fill: expected {expected_rgb}, "
                f"got {cell.fill.fgColor.rgb}"
            )

    def test_glosario_section_exists(self, workbook):
        ws = workbook["Sector"]
        values = [ws.cell(r, 1).value for r in range(1, ws.max_row + 1)]
        assert "Glosario " in values or "Glosario" in values


# ---------------------------------------------------------------------------
# Sheet 2 — Detalle Excel
# ---------------------------------------------------------------------------


class TestDetalleSheet:
    def test_column_widths(self, workbook):
        from app.templates.excel_template import DETAIL_COLUMN_WIDTHS

        ws = workbook["Detalle Excel"]
        for col_letter, expected_width in DETAIL_COLUMN_WIDTHS.items():
            actual = ws.column_dimensions[col_letter].width
            assert abs(actual - expected_width) < 0.01, (
                f"Column {col_letter} width: expected {expected_width}, got {actual}"
            )

    def test_banca_section_header(self, workbook):
        ws = workbook["Detalle Excel"]
        assert ws["B1"].value == "Banca: Ingresos Financieros (BM00101 - Hoja 2)"
        assert ws["B1"].font.bold is True
        assert ws["I1"].value == "Banca: Utilidad Neta del Ejercicio ( RESULTADO NETO DEL EJERCICIO )"
        assert ws["I1"].font.bold is True

    def test_banca_data_rows(self, workbook):
        ws = workbook["Detalle Excel"]
        # Fila 4 debería ser BCP (primera empresa de la tabla izquierda)
        assert ws["B4"].value == "Banco de Crédito del Perú"
        assert ws["E4"].value == pytest.approx(16000662.08, rel=1e-3)
        # Tabla derecha: BCP utilidad neta (RESULTADO NETO)
        assert ws["I4"].value == "Banco de Crédito del Perú"
        assert ws["L4"].value == pytest.approx(5216692.19, rel=1e-3)

    def test_seguros_section_exists(self, workbook):
        ws = workbook["Detalle Excel"]
        # Buscar la celda con el título de Seguros
        found = False
        for row in ws.iter_rows():
            for cell in row:
                if cell.value == "Seguros: Ingresos Financieros":
                    found = True
                    assert cell.font.bold is True
                    break
        assert found, "Seguros section header not found in Sheet 2"

    def test_seguros_merged_cells(self, workbook):
        ws = workbook["Detalle Excel"]
        merged = [str(mc) for mc in ws.merged_cells.ranges]
        # Debe haber celdas combinadas para Seguros
        assert len(merged) > 0, "Should have merged cells in Sheet 2"

    def test_table_header_fill_color(self, workbook):
        """Headers de columna en Sheet 2 deben tener fondo azul oscuro FF0A29CD."""
        ws = workbook["Detalle Excel"]
        # Row 3 = encabezados de tabla Banca (Nombre, fechas, Graph)
        for col in ("B", "C", "D", "E", "F"):
            cell = ws[f"{col}3"]
            assert cell.fill.fill_type == "solid", f"[{col}3] debe tener fill sólido"
            assert cell.fill.fgColor.rgb == "FF0A29CD", (
                f"[{col}3] fill color debe ser FF0A29CD (azul), got {cell.fill.fgColor.rgb}"
            )
            assert cell.font.color.rgb == "FFFFFFFF", (
                f"[{col}3] font color debe ser blanco FFFFFFFF"
            )

    def test_numeric_format_miles_soles(self, workbook):
        """Celdas de Miles Soles deben tener formato #,##0."""
        ws = workbook["Detalle Excel"]
        # Fila 4 = primera empresa Banca; columnas C, D, E = años 2022, 2023, 2024
        for col in ("C", "D", "E"):
            cell = ws[f"{col}4"]
            assert cell.number_format == "#,##0", (
                f"[{col}4] number_format debe ser '#,##0', got {repr(cell.number_format)}"
            )

    def test_seguros_utilidad_neta_format(self, workbook):
        """Celdas de utilidad neta en Seguros deben tener formato #,##0 (Miles Soles)."""
        ws = workbook["Detalle Excel"]
        seguros_title_row = None
        for row in ws.iter_rows():
            for cell in row:
                if cell.value == "Seguros: Ingresos Financieros":
                    seguros_title_row = cell.row
                    break
            if seguros_title_row:
                break
        assert seguros_title_row is not None, "No se encontró sección Seguros"

        # r_header = seguros_title_row + 2; datos empiezan en r_header + 1
        data_start = seguros_title_row + 3
        # Columnas J, K, L = utilidad neta (tabla derecha) — formato Miles Soles
        for col in ("J", "K", "L"):
            cell = ws[f"{col}{data_start}"]
            assert cell.number_format == "#,##0", (
                f"[{col}{data_start}] number_format debe ser '#,##0', got {repr(cell.number_format)}"
            )


# ---------------------------------------------------------------------------
# Serialización
# ---------------------------------------------------------------------------


def test_to_bytes_returns_valid_excel(sample_data):
    builder = ExcelTemplateBuilder()
    data = builder.to_bytes(sample_data)
    assert isinstance(data, bytes)
    assert len(data) > 1000  # Excel válido no puede ser trivialmente pequeño
    # Debe poder cargarse de vuelta
    wb = load_workbook(BytesIO(data))
    assert "Sector" in wb.sheetnames
    assert "Detalle Excel" in wb.sheetnames
