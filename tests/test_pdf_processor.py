"""
Tests para app/services/pdf_processor.py

Tests unitarios usan un PDF sintético mínimo generado con PyMuPDF.
Tests de integración usan un PDF real del IESF (requieren red o caché local).

Prerrequisito: instalar Visual C++ Redistributable 2022 x64 para que PyMuPDF funcione.
    winget install --id Microsoft.VCRedist.2015+.x64
"""

from __future__ import annotations

import io

import pytest

try:
    import fitz
    _FITZ_OK = True
except ImportError:
    fitz = None  # type: ignore[assignment]
    _FITZ_OK = False

pytestmark = pytest.mark.skipif(
    not _FITZ_OK,
    reason=(
        "PyMuPDF (fitz) no disponible. "
        "Instalar Visual C++ Redistributable 2022 x64: "
        "winget install --id Microsoft.VCRedist.2015+.x64"
    ),
)

from app.services.pdf_processor import (  # noqa: E402
    extract_pdf_metadata,
    extract_tables_from_pdf,
    extract_text_from_pdf,
)


# ---------------------------------------------------------------------------
# Fixture: PDF sintético de 3 páginas
# ---------------------------------------------------------------------------


@pytest.fixture
def sample_pdf_bytes() -> bytes:
    """PDF de 3 páginas generado con PyMuPDF para tests unitarios."""
    doc = fitz.open()  # type: ignore[union-attr]
    for i in range(1, 4):
        page = doc.new_page()
        page.insert_text((50, 50), f"Página {i}: Contenido del informe financiero")
        if i == 2:
            # Insertar texto con estructura de tabla en página 2
            page.insert_text((50, 100), "Banca  |  Ingresos  |  Utilidades")
            page.insert_text((50, 120), "BCP    |  16000662  |  6939815")
            page.insert_text((50, 140), "BBVA   |  8941858   |  2418492")

    buf = io.BytesIO()
    doc.save(buf)
    doc.close()
    return buf.getvalue()


@pytest.fixture
def iesf_pdf_bytes() -> bytes:
    """PDF real del IESF desde caché local. Skip si no está disponible."""
    from pathlib import Path

    cache_paths = [
        Path(".cache/sbs/Portals/0/IESF-2024-2.pdf"),
        Path(".cache/sbs/Portals/0/IESF-2024-1.pdf"),
        Path(".cache/sbs/Portals/0/IESF-2025-1.pdf"),
    ]
    for p in cache_paths:
        if p.exists():
            return p.read_bytes()
    pytest.skip("PDF real del IESF no está en caché local; ejecutar tests de integración primero")


# ---------------------------------------------------------------------------
# Tests: extract_text_from_pdf
# ---------------------------------------------------------------------------


class TestExtractTextFromPdf:
    def test_returns_string(self, sample_pdf_bytes: bytes):
        text = extract_text_from_pdf(sample_pdf_bytes)
        assert isinstance(text, str)

    def test_non_empty(self, sample_pdf_bytes: bytes):
        text = extract_text_from_pdf(sample_pdf_bytes)
        assert len(text) > 50

    def test_page_markers_present(self, sample_pdf_bytes: bytes):
        text = extract_text_from_pdf(sample_pdf_bytes)
        assert "--- PAGE 1 ---" in text
        assert "--- PAGE 2 ---" in text
        assert "--- PAGE 3 ---" in text

    def test_page_count_matches_markers(self, sample_pdf_bytes: bytes):
        text = extract_text_from_pdf(sample_pdf_bytes)
        page_count = text.count("--- PAGE ")
        assert page_count == 3

    def test_content_from_pages_present(self, sample_pdf_bytes: bytes):
        text = extract_text_from_pdf(sample_pdf_bytes)
        assert "Página 1" in text
        assert "Página 2" in text
        assert "Página 3" in text

    def test_financial_terms_in_page_2(self, sample_pdf_bytes: bytes):
        text = extract_text_from_pdf(sample_pdf_bytes)
        assert "Ingresos" in text or "ingresos" in text.lower()

    def test_empty_pdf_returns_page_markers_only(self):
        doc = fitz.open()  # type: ignore[union-attr]
        doc.new_page()
        buf = io.BytesIO()
        doc.save(buf)
        doc.close()
        text = extract_text_from_pdf(buf.getvalue())
        assert "--- PAGE 1 ---" in text

    @pytest.mark.integration
    def test_iesf_pdf_has_financial_content(self, iesf_pdf_bytes: bytes):
        text = extract_text_from_pdf(iesf_pdf_bytes)
        assert len(text) > 50_000
        assert "Banca" in text or "banca" in text.lower()
        assert "--- PAGE 1 ---" in text


# ---------------------------------------------------------------------------
# Tests: extract_tables_from_pdf
# ---------------------------------------------------------------------------


class TestExtractTablesFromPdf:
    def test_returns_list(self, sample_pdf_bytes: bytes):
        tables = extract_tables_from_pdf(sample_pdf_bytes)
        assert isinstance(tables, list)

    def test_cells_are_strings(self, sample_pdf_bytes: bytes):
        tables = extract_tables_from_pdf(sample_pdf_bytes)
        for table in tables:
            for row in table:
                for cell in row:
                    assert isinstance(cell, str)

    def test_page_filter(self, sample_pdf_bytes: bytes):
        # Solo página 1 — no debería encontrar tablas (texto plano)
        tables_p1 = extract_tables_from_pdf(sample_pdf_bytes, page_numbers=[1])
        tables_all = extract_tables_from_pdf(sample_pdf_bytes)
        # La página 1 tiene menos contenido estructurado
        assert len(tables_p1) <= len(tables_all)

    @pytest.mark.integration
    def test_iesf_pdf_has_tables(self, iesf_pdf_bytes: bytes):
        # El IESF tiene tablas de datos financieros — al menos algunas páginas
        tables = extract_tables_from_pdf(iesf_pdf_bytes)
        assert len(tables) > 0, "El IESF debe contener al menos una tabla"


# ---------------------------------------------------------------------------
# Tests: extract_pdf_metadata
# ---------------------------------------------------------------------------


class TestExtractPdfMetadata:
    def test_returns_dict(self, sample_pdf_bytes: bytes):
        meta = extract_pdf_metadata(sample_pdf_bytes)
        assert isinstance(meta, dict)

    def test_required_keys_present(self, sample_pdf_bytes: bytes):
        meta = extract_pdf_metadata(sample_pdf_bytes)
        assert "title" in meta
        assert "author" in meta
        assert "creation_date" in meta
        assert "page_count" in meta

    def test_page_count_is_correct(self, sample_pdf_bytes: bytes):
        meta = extract_pdf_metadata(sample_pdf_bytes)
        assert meta["page_count"] == "3"

    def test_all_values_are_strings(self, sample_pdf_bytes: bytes):
        meta = extract_pdf_metadata(sample_pdf_bytes)
        for key, value in meta.items():
            assert isinstance(value, str), f"Metadata '{key}' debe ser str, got {type(value)}"

    @pytest.mark.integration
    def test_iesf_page_count_substantial(self, iesf_pdf_bytes: bytes):
        meta = extract_pdf_metadata(iesf_pdf_bytes)
        assert int(meta["page_count"]) > 50, "El IESF debe tener más de 50 páginas"
