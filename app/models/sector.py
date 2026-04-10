from __future__ import annotations

from datetime import UTC, datetime
from typing import Dict, List, Optional

from pydantic import BaseModel, Field


class FinancialEntry(BaseModel):
    """Una empresa con sus valores financieros por año."""

    name: str
    year_2022: Optional[float] = None
    year_2023: Optional[float] = None
    year_2024: Optional[float] = None


class SectorFinancialData(BaseModel):
    """Tablas financieras para un sector (Sheet 2 - Detalle Excel)."""

    sector_name: str
    # Tabla izquierda: ingresos / primas ganadas netas
    revenue_table: List[FinancialEntry] = Field(default_factory=list)
    # Tabla derecha: utilidades / participación de mercado
    profit_or_share_table: List[FinancialEntry] = Field(default_factory=list)
    # Total del mercado asegurador (solo Seguros)
    market_total: Optional[Dict[str, float]] = None
    # Unidades de la tabla izquierda (ej. "Miles Soles", "%")
    left_unit: str = "Valor nominal (Miles Soles)"
    # Unidades de la tabla derecha
    right_unit: str = "Valor nominal (Miles Soles)"
    # Etiqueta de la tabla derecha (ej. "Utilidad previa a impuestos", "Participación de Mercado")
    right_table_label: str = ""
    # URL fuente de los datos
    source_url: str = ""


class SectorAnalysis(BaseModel):
    """Datos de análisis de un sector (Sheet 1 - Sector)."""

    nombre_sector: str
    prioridad: float = 1.0
    periodo: str = ""
    # Columna D: ranking por ventas
    ranking_ventas: str = ""
    # Columna E: ranking por utilidades
    ranking_utilidades: str = ""
    # Columna F: competencia futura (startups)
    competencia_futura: str = ""
    # Columna G: 3 retos principales — generado por LLM (Fase 3)
    retos_principales: str = ""
    # Columna H: tendencias — generado por LLM (Fase 3)
    tendencias: str = ""
    # Columna I: benchmark global
    benchmark_global: str = ""
    # Columna J: notas
    notas: str = ""
    # Columna M: fuentes
    fuentes: str = ""


class ReportData(BaseModel):
    """Datos completos para generar el informe Excel."""

    sectors: List[SectorAnalysis] = Field(default_factory=list)
    financial_data: List[SectorFinancialData] = Field(default_factory=list)
    generated_at: datetime = Field(default_factory=lambda: datetime.now(UTC))
