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
        sector_names = [ws.cell(row, 1).value for row in range(2, 10) if ws.cell(row, 1).value]
        expected = [
            "Banca", "Seguros", "Telecomunicaciones", "Retail PE",
            "Belleza", "Consumo Masivo", "Laboratorios", "Educación",
        ]
        assert sector_names == expected

    def test_sector_colors(self, workbook):
        ws = workbook["Sector"]
        # (row, expected_fill_rgb or None)
        color_checks = [
            (3, "FF70AD47"),   # Seguros — verde
            (4, "FFD0E0E3"),   # Telecomunicaciones — azul claro
            (5, "FF93C47D"),   # Retail PE — verde claro
            (6, "FFC27BA0"),   # Belleza — rosa
            (9, "FFE69138"),   # Educación — naranja
        ]
        for row, expected_rgb in color_checks:
            cell = ws[f"A{row}"]
            assert cell.fill.fgColor.rgb == expected_rgb, (
                f"Row {row} ({cell.value}) fill: expected {expected_rgb}, "
                f"got {cell.fill.fgColor.rgb}"
            )

    def test_sectors_without_fill(self, workbook):
        ws = workbook["Sector"]
        for row in (7, 8):  # Consumo Masivo, Laboratorios
            cell = ws[f"A{row}"]
            assert cell.fill.fill_type in (None, "none", "patternType"), (
                f"Row {row} ({cell.value}) should have no fill"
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
        assert ws["I1"].value == "Banca: Utilidad previa a impuestos ( RESULTADO ANTES DE IMPUESTO A LA RENTA )"
        assert ws["I1"].font.bold is True

    def test_banca_data_rows(self, workbook):
        ws = workbook["Detalle Excel"]
        # Fila 4 debería ser BCP (primera empresa de la tabla izquierda)
        assert ws["B4"].value == "Banco de Crédito del Perú"
        assert ws["E4"].value == pytest.approx(16000662.08, rel=1e-3)
        # Tabla derecha: BCP utilidades
        assert ws["I4"].value == "Banco de Crédito del Perú"
        assert ws["L4"].value == pytest.approx(6939815.0, rel=1e-3)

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

    def test_telecom_section_exists(self, workbook):
        ws = workbook["Detalle Excel"]
        found = any(
            cell.value == "Telecomunicaciones: Ingresos Financieros"
            for row in ws.iter_rows()
            for cell in row
        )
        assert found, "Telecomunicaciones section not found in Sheet 2"

    def test_belleza_section_exists(self, workbook):
        ws = workbook["Detalle Excel"]
        found = any(
            cell.value == "Sector: Belleza"
            for row in ws.iter_rows()
            for cell in row
        )
        assert found, "Belleza section not found in Sheet 2"

    def test_seguros_merged_cells(self, workbook):
        ws = workbook["Detalle Excel"]
        merged = [str(mc) for mc in ws.merged_cells.ranges]
        # Debe haber celdas combinadas para Seguros
        assert len(merged) > 0, "Should have merged cells in Sheet 2"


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
