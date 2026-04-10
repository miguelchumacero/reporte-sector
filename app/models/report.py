"""Modelos de request/response para la API (reservado para Fase 3)."""

from pydantic import BaseModel


class GenerateReportRequest(BaseModel):
    """
    Request simplificado para Fase 3.
    En Fase 3 el backend orquestará fetching + análisis LLM internamente.
    """

    periodo: str  # Ej: "2025-11"
    sectores: list[str] = []  # Vacío = todos los sectores configurados
    use_cache: bool = True  # Reusar PDFs ya descargados en GCS
