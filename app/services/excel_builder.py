"""
Fase 3 — Constructor Excel con columnas G/H rellenas por LLM.

Thin wrapper sobre ``ExcelTemplateBuilder`` que hace explícita la intención
de que ``retos_principales`` (columna G) y ``tendencias`` (columna H) deben
estar presentes en los datos antes de generar el Excel.

Registra un warning en log si alguna columna LLM quedó vacía, de modo que
el equipo pueda detectar fácilmente cuándo el análisis de Gemini no se ejecutó.
"""

from __future__ import annotations

import logging

from app.models.sector import ReportData
from app.templates.excel_template import ExcelTemplateBuilder

logger = logging.getLogger(__name__)


def build_enriched_excel(report_data: ReportData) -> bytes:
    """Genera el Excel completo a partir de ReportData con análisis LLM.

    Verifica que las columnas G (retos_principales) y H (tendencias) estén
    rellenas para cada sector. Si alguna está vacía, emite un warning en el
    log pero continúa generando el archivo sin errores.

    Args:
        report_data: ReportData con ``sectors`` enriquecidos por LLM.

    Returns:
        Bytes del archivo ``.xlsx`` listo para entregar al cliente.
    """
    for sector in report_data.sectors:
        if not sector.retos_principales:
            logger.warning(
                "Sector '%s': columna G (retos_principales) está vacía. "
                "¿Se ejecutó con use_llm=True y GOOGLE_API_KEY configurada?",
                sector.nombre_sector,
            )
        if not sector.tendencias:
            logger.warning(
                "Sector '%s': columna H (tendencias) está vacía.",
                sector.nombre_sector,
            )

    return ExcelTemplateBuilder().to_bytes(report_data)
