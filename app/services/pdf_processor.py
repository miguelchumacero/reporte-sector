"""
Fase 2 — Extracción de texto y tablas de PDFs regulatorios.

Procesa PDFs del IESF (SBS) y REF (BCRP) para preparar el contexto
que usará el análisis LLM en Fase 3.

No realiza llamadas LLM: solo extrae, formatea y retorna texto/datos.

Requiere: pymupdf>=1.24 (importado como ``fitz``)
"""

from __future__ import annotations

import io
import logging

try:
    import fitz  # PyMuPDF
    _FITZ_AVAILABLE = True
except ImportError:
    _FITZ_AVAILABLE = False
    fitz = None  # type: ignore[assignment]

logger = logging.getLogger(__name__)

# Marcador de página para que el LLM pueda citar números de página
_PAGE_SEPARATOR = "\n\n--- PAGE {n} ---\n\n"


def _require_fitz() -> None:
    if not _FITZ_AVAILABLE:
        raise ImportError(
            "PyMuPDF (fitz) no está disponible. "
            "Instala el Visual C++ Redistributable 2022 x64 y luego: uv pip install pymupdf>=1.24"
        )


def extract_text_from_pdf(pdf_bytes: bytes) -> str:
    """Extrae texto completo de un PDF con marcadores de página.

    Los marcadores ``--- PAGE N ---`` permiten que la Fase 3 cite
    páginas específicas al analizar los documentos.

    Args:
        pdf_bytes: Contenido del PDF en bytes.

    Returns:
        Texto completo del PDF con marcadores de página intercalados.
    """
    _require_fitz()
    parts: list[str] = []

    with fitz.open(stream=io.BytesIO(pdf_bytes), filetype="pdf") as doc:
        for i, page in enumerate(doc, start=1):
            parts.append(_PAGE_SEPARATOR.format(n=i))
            parts.append(page.get_text("text"))

    text = "".join(parts)
    logger.debug(
        "Extraídos %d caracteres de PDF (%d páginas)",
        len(text),
        text.count("--- PAGE "),
    )
    return text


def extract_tables_from_pdf(
    pdf_bytes: bytes,
    *,
    page_numbers: list[int] | None = None,
) -> list[list[list[str]]]:
    """Extrae tablas de un PDF usando el detector integrado de PyMuPDF.

    Útil como fallback para sectores sin XLS disponible (ej. Telecom, Retail).

    Args:
        pdf_bytes: Contenido del PDF en bytes.
        page_numbers: Lista de páginas a procesar (base 1).
                      Si es None, procesa todas las páginas.

    Returns:
        Lista de tablas. Cada tabla es List[fila], cada fila es List[celda_str].
        Las celdas None se convierten a cadena vacía.
    """
    _require_fitz()
    all_tables: list[list[list[str]]] = []
    page_set = set(page_numbers) if page_numbers else None

    with fitz.open(stream=io.BytesIO(pdf_bytes), filetype="pdf") as doc:
        for page_idx, page in enumerate(doc, start=1):
            if page_set is not None and page_idx not in page_set:
                continue

            found = page.find_tables()
            for table in found.tables:
                rows = table.extract()
                # Convertir None → "" para consistencia
                clean_rows = [
                    [str(cell) if cell is not None else "" for cell in row]
                    for row in rows
                ]
                all_tables.append(clean_rows)

    logger.debug(
        "Extraídas %d tabla(s) del PDF (páginas: %s)",
        len(all_tables),
        page_numbers or "todas",
    )
    return all_tables


def extract_pdf_metadata(pdf_bytes: bytes) -> dict[str, str]:
    """Extrae metadatos básicos del PDF.

    Returns:
        Diccionario con claves: ``title``, ``author``, ``creation_date``,
        ``page_count``.
    """
    _require_fitz()
    with fitz.open(stream=io.BytesIO(pdf_bytes), filetype="pdf") as doc:
        meta = doc.metadata or {}
        return {
            "title": meta.get("title", ""),
            "author": meta.get("author", ""),
            "creation_date": meta.get("creationDate", ""),
            "page_count": str(doc.page_count),
        }
