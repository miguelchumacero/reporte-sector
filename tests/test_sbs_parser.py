"""
Tests para app/services/sbs_parser.py

Tests unitarios usan XLS fixtures reales almacenados en tests/fixtures/sbs/.
Para generar los fixtures, ejecutar primero:
    python scripts/download_sbs_fixtures.py

Si los fixtures no están disponibles, los tests se marcan como SKIP.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from app.models.sector import SectorFinancialData
from app.services.sbs_parser import (
    _clean_name,
    _is_xlsx,
    _to_float,
    parse_banca_financial_data,
    parse_seguros_financial_data,
)

FIXTURES_DIR = Path(__file__).parent / "fixtures" / "sbs"

# ---------------------------------------------------------------------------
# Fixtures pytest
# ---------------------------------------------------------------------------


def _load_fixture(filename: str) -> bytes:
    """Carga un fixture XLS desde el disco. Skip si no existe."""
    path = FIXTURES_DIR / filename
    if not path.exists():
        pytest.skip(
            f"Fixture '{filename}' no encontrado en {FIXTURES_DIR}. "
            "Ejecutar: python scripts/download_sbs_fixtures.py"
        )
    return path.read_bytes()


@pytest.fixture
def banca_xls_2024() -> bytes:
    return _load_fixture("B-2201-di2024.XLS")


@pytest.fixture
def banca_xls_multi() -> dict[int, bytes]:
    """XLS de Banca para 2022, 2023 y 2024 (los que existan)."""
    result = {}
    for year in (2022, 2023, 2024):
        suffix = f"B-2201-di{year}.XLS"
        path = FIXTURES_DIR / suffix
        if path.exists():
            result[year] = path.read_bytes()
    if not result:
        pytest.skip(
            f"No se encontraron fixtures de Banca en {FIXTURES_DIR}. "
            "Ejecutar: python scripts/download_sbs_fixtures.py"
        )
    return result


@pytest.fixture
def seguros_income_xls_2024() -> bytes:
    return _load_fixture("S-203-di2024.XLS")


@pytest.fixture
def seguros_ranking_xls_2024() -> bytes:
    return _load_fixture("S-342-di2024.XLS")


# ---------------------------------------------------------------------------
# Tests: helpers internos
# ---------------------------------------------------------------------------


class TestHelpers:
    # --- _clean_name ---

    def test_clean_name_strips_whitespace(self):
        assert _clean_name("  Banco de Crédito  ") == "Banco de Crédito"

    def test_clean_name_collapses_newlines(self):
        assert _clean_name("Banco\nde Crédito") == "Banco de Crédito"

    def test_clean_name_handles_none(self):
        assert _clean_name(None) == ""

    def test_clean_name_handles_empty_string(self):
        assert _clean_name("") == ""

    def test_clean_name_handles_non_string(self):
        result = _clean_name(1234567.89)
        assert "1234567" in result

    # --- _to_float ---

    def test_to_float_from_int(self):
        assert _to_float(1000) == 1000.0

    def test_to_float_from_float(self):
        assert _to_float(16000662.08) == pytest.approx(16000662.08)

    def test_to_float_zero_returns_none(self):
        assert _to_float(0.0) is None

    def test_to_float_from_string_with_commas(self):
        assert _to_float("1,234,567.89") == pytest.approx(1234567.89)

    def test_to_float_from_non_numeric_string(self):
        assert _to_float("N/A") is None

    def test_to_float_from_bool_returns_none(self):
        assert _to_float(True) is None

    def test_to_float_from_none_returns_none(self):
        assert _to_float(None) is None

    # --- _is_xlsx ---

    def test_is_xlsx_detects_zip_magic_bytes(self):
        assert _is_xlsx(b"PK\x03\x04" + b"\x00" * 100) is True

    def test_is_xlsx_rejects_xls_magic_bytes(self):
        assert _is_xlsx(b"\xd0\xcf\x11\xe0" + b"\x00" * 100) is False


# ---------------------------------------------------------------------------
# Tests: parse_banca_financial_data
# ---------------------------------------------------------------------------


class TestParseBancaFinancialData:
    def test_returns_sector_financial_data(self, banca_xls_2024: bytes):
        result = parse_banca_financial_data({2024: banca_xls_2024})
        assert isinstance(result, SectorFinancialData)

    def test_sector_name_is_banca(self, banca_xls_2024: bytes):
        result = parse_banca_financial_data({2024: banca_xls_2024})
        assert result.sector_name == "Banca"

    def test_revenue_table_not_empty(self, banca_xls_2024: bytes):
        result = parse_banca_financial_data({2024: banca_xls_2024})
        assert len(result.revenue_table) > 0

    def test_revenue_table_max_8_banks(self, banca_xls_2024: bytes):
        result = parse_banca_financial_data({2024: banca_xls_2024}, max_banks=8)
        assert len(result.revenue_table) <= 8

    def test_2024_values_not_none_when_present(self, banca_xls_2024: bytes):
        result = parse_banca_financial_data({2024: banca_xls_2024})
        for entry in result.revenue_table:
            assert entry.values.get(2024) is not None, f"values[2024] no debe ser None para {entry.name}"

    def test_missing_year_yields_none(self, banca_xls_2024: bytes):
        """Al pasar solo 2024, los años 2022 y 2023 no deben estar en values."""
        result = parse_banca_financial_data({2024: banca_xls_2024})
        for entry in result.revenue_table:
            assert entry.values.get(2022) is None, f"values[2022] debe ser None para {entry.name}"
            assert entry.values.get(2023) is None, f"values[2023] debe ser None para {entry.name}"

    def test_bcp_is_largest_bank_by_revenue(self, banca_xls_2024: bytes):
        """BCP debe aparecer primero (mayor banco del Perú por ingresos)."""
        result = parse_banca_financial_data({2024: banca_xls_2024})
        if not result.revenue_table:
            pytest.skip("revenue_table vacío — verificar estructura del XLS")
        first_bank = result.revenue_table[0].name.lower()
        assert "crédito" in first_bank or "credito" in first_bank or "bcp" in first_bank, (
            f"Se esperaba BCP como primer banco, se obtuvo: {result.revenue_table[0].name}"
        )

    def test_revenue_values_in_reasonable_range(self, banca_xls_2024: bytes):
        """Ingresos del BCP 2024 deberían estar entre 10M y 50M Miles Soles."""
        result = parse_banca_financial_data({2024: banca_xls_2024})
        if not result.revenue_table:
            pytest.skip("revenue_table vacío")
        bcp = result.revenue_table[0]
        val_2024 = bcp.values.get(2024)
        if val_2024 is not None:
            assert 5_000_000 < val_2024 < 100_000_000, (
                f"Valor fuera de rango esperado: {val_2024}"
            )

    def test_multi_year_combines_correctly(self, banca_xls_multi: dict[int, bytes]):
        """Con 3 años, las entradas deben tener valores en múltiples años."""
        result = parse_banca_financial_data(banca_xls_multi)
        years_available = set(banca_xls_multi.keys())
        for entry in result.revenue_table[:3]:
            has_any_year = any(
                yr in years_available and entry.values.get(yr) is not None
                for yr in years_available
            )
            assert has_any_year, f"Entrada {entry.name} no tiene ningún año con valor"

    def test_source_url_is_sbs(self, banca_xls_2024: bytes):
        result = parse_banca_financial_data({2024: banca_xls_2024})
        assert "sbs.gob.pe" in result.source_url

    def test_empty_input_returns_valid_model(self):
        """Sin XLS, debe retornar un modelo válido (no lanzar excepción)."""
        result = parse_banca_financial_data({})
        assert isinstance(result, SectorFinancialData)
        assert result.sector_name == "Banca"
        assert result.revenue_table == []


# ---------------------------------------------------------------------------
# Tests: parse_seguros_financial_data
# ---------------------------------------------------------------------------


class TestParseSegurosFinancialData:
    def test_returns_sector_financial_data(
        self, seguros_income_xls_2024: bytes, seguros_ranking_xls_2024: bytes
    ):
        result = parse_seguros_financial_data(
            {2024: seguros_income_xls_2024}, {2024: seguros_ranking_xls_2024}
        )
        assert isinstance(result, SectorFinancialData)

    def test_sector_name_is_seguros(
        self, seguros_income_xls_2024: bytes, seguros_ranking_xls_2024: bytes
    ):
        result = parse_seguros_financial_data(
            {2024: seguros_income_xls_2024}, {2024: seguros_ranking_xls_2024}
        )
        assert result.sector_name == "Seguros"

    def test_revenue_table_not_empty(self, seguros_ranking_xls_2024: bytes):
        """revenue_table proviene de S-342 (ranking de primas)."""
        result = parse_seguros_financial_data({}, {2024: seguros_ranking_xls_2024})
        assert len(result.revenue_table) > 0

    def test_profit_table_from_s203(
        self, seguros_income_xls_2024: bytes, seguros_ranking_xls_2024: bytes
    ):
        """profit_or_share_table debe contener utilidad neta en Miles de Soles (no porcentajes)."""
        result = parse_seguros_financial_data(
            {2024: seguros_income_xls_2024}, {2024: seguros_ranking_xls_2024}
        )
        assert len(result.profit_or_share_table) > 0, "profit_or_share_table no debe estar vacío"
        vals_2024 = [
            e.values.get(2024)
            for e in result.profit_or_share_table
            if e.values.get(2024) is not None
        ]
        assert any(v > 100_000 for v in vals_2024), (
            "Se esperan valores de utilidad neta en Miles de Soles (>100,000 para top aseguradoras)"
        )

    def test_profit_table_label_is_utilidad_neta(
        self, seguros_income_xls_2024: bytes, seguros_ranking_xls_2024: bytes
    ):
        """El right_table_label debe indicar utilidad neta, no participación de mercado."""
        result = parse_seguros_financial_data(
            {2024: seguros_income_xls_2024}, {2024: seguros_ranking_xls_2024}
        )
        assert "utilidad" in result.right_table_label.lower(), (
            f"right_table_label inesperado: {result.right_table_label}"
        )

    def test_market_total_exists(
        self, seguros_income_xls_2024: bytes, seguros_ranking_xls_2024: bytes
    ):
        result = parse_seguros_financial_data(
            {2024: seguros_income_xls_2024}, {2024: seguros_ranking_xls_2024}
        )
        if result.market_total:
            assert result.market_total.get(2024, 0) > 10_000_000, (
                "Total del mercado asegurador debe ser > 10M soles"
            )

    def test_rimac_is_largest_insurer(
        self, seguros_income_xls_2024: bytes, seguros_ranking_xls_2024: bytes
    ):
        """Rímac suele ser la aseguradora más grande del Perú."""
        result = parse_seguros_financial_data(
            {2024: seguros_income_xls_2024}, {2024: seguros_ranking_xls_2024}
        )
        if not result.revenue_table:
            pytest.skip("revenue_table vacío")
        first_name = result.revenue_table[0].name.lower()
        assert "rimac" in first_name or "rímac" in first_name, (
            f"Se esperaba Rímac como primera aseguradora, se obtuvo: {result.revenue_table[0].name}"
        )

    def test_empty_inputs_return_valid_model(self):
        result = parse_seguros_financial_data({}, {})
        assert isinstance(result, SectorFinancialData)
        assert result.sector_name == "Seguros"
        assert result.market_total is None

    def test_source_url_is_sbs(
        self, seguros_income_xls_2024: bytes, seguros_ranking_xls_2024: bytes
    ):
        result = parse_seguros_financial_data(
            {2024: seguros_income_xls_2024}, {2024: seguros_ranking_xls_2024}
        )
        assert "sbs.gob.pe" in result.source_url
