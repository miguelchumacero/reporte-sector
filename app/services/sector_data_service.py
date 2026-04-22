"""
Fase 2 — Orquestador de adquisición de datos por sector.

Sectores disponibles: Banca y Seguros (regulados por SBS).
Provee tanto SectorFinancialData (Sheet 2) como SectorAnalysis (Sheet 1)
para cada sector, combinando datos parseados del XLS con información
cualitativa fija (rankings derivados de datos financieros + fixtures).
"""

from __future__ import annotations

import asyncio
import logging

from app.core.config import get_latest_semester, semester_to_years
from app.models.sector import FinancialEntry, SectorAnalysis, SectorFinancialData
from app.services.document_fetcher import (
    download_sbs_banca_xls,
    download_sbs_seguros_income_xls,
    download_sbs_seguros_ranking_xls,
)
from app.services.sbs_parser import parse_banca_financial_data, parse_seguros_financial_data

logger = logging.getLogger(__name__)

DEFAULT_YEARS: list[int] = semester_to_years(get_latest_semester())


# ---------------------------------------------------------------------------
# Helpers de análisis cualitativo (Sheet 1)
# ---------------------------------------------------------------------------


def _derive_ranking_string(entries: list[FinancialEntry], max_entries: int = 8) -> str:
    """Genera string de ranking a partir de una lista de FinancialEntry.

    Ordena por el año más reciente disponible (descendente) y formatea como:
        '1. Empresa A\\n2. Empresa B\\n...'
    """
    if not entries:
        return ""
    # Determinar el año de referencia como el mayor entre todos los valores disponibles
    all_years = [yr for e in entries for yr in e.values.keys()]
    sort_year = max(all_years) if all_years else 0
    sorted_entries = sorted(
        [e for e in entries if e.values.get(sort_year) is not None],
        key=lambda e: e.values.get(sort_year) or 0,
        reverse=True,
    )
    return "\n".join(
        f"{i + 1}. {e.name}"
        for i, e in enumerate(sorted_entries[:max_entries])
    )


def build_banca_analysis(
    fd: SectorFinancialData,
    semestre: str | None = None,
) -> SectorAnalysis:
    """Construye SectorAnalysis de Banca combinando datos financieros + fixtures cualitativos.

    - ranking_ventas y ranking_utilidades se derivan del XLS parseado.
    - Resto de campos cualitativos: fixtures fijos.
    - retos_principales y tendencias vacíos (Fase 3 LLM).
    """
    return SectorAnalysis(
        nombre_sector="Banca",
        prioridad=1.0,
        periodo=semestre or get_latest_semester(),
        ranking_ventas=_derive_ranking_string(fd.revenue_table),
        ranking_utilidades=_derive_ranking_string(fd.profit_or_share_table),
        competencia_futura="",  # Fase 3 web search
        retos_principales="",   # Fase 3 LLM
        tendencias="",           # Fase 3 LLM
        benchmark_global="",    # Fase 3 web search
        fuentes="",              # Fase 3 dinámico desde URLs reales
    )


def build_seguros_analysis(
    fd: SectorFinancialData,
    semestre: str | None = None,
) -> SectorAnalysis:
    """Construye SectorAnalysis de Seguros combinando datos financieros + fixtures cualitativos.

    - ranking_ventas se deriva del XLS (S-342, primas ganadas netas).
    - ranking_utilidades no puede derivarse de S-342 (mercado != utilidad contable);
      se usa fixture con el ranking de utilidades del Excel de referencia.
    - retos_principales y tendencias vacíos (Fase 3 LLM).
    """
    return SectorAnalysis(
        nombre_sector="Seguros",
        prioridad=1.0,
        periodo=semestre or get_latest_semester(),
        ranking_ventas=_derive_ranking_string(fd.revenue_table),
        ranking_utilidades="",  # Fase 3 web search (S-342 no tiene utilidades)
        competencia_futura="",  # Fase 3 web search
        retos_principales="",   # Fase 3 LLM
        tendencias="",           # Fase 3 LLM
        benchmark_global="",    # Fase 3 web search
        fuentes="",              # Fase 3 dinámico desde URLs reales
    )


# ---------------------------------------------------------------------------
# Fetch de datos financieros (Sheet 2)
# ---------------------------------------------------------------------------


async def fetch_banca_data(years: list[int] | None = None) -> SectorFinancialData:
    """Descarga y parsea datos financieros de Banca desde SBS B-2201."""
    target_years = years or DEFAULT_YEARS
    logger.info("Obteniendo datos de Banca para años: %s", target_years)
    xls_by_year = await download_sbs_banca_xls(target_years)

    if not xls_by_year:
        logger.error("No se obtuvo ningún XLS de Banca; retornando datos vacíos")
        return SectorFinancialData(
            sector_name="Banca",
            years=target_years,
            source_url="https://www.sbs.gob.pe/app/stats_net/stats/EstadisticaBoletinEstadistico.aspx?p=1#",
        )

    return parse_banca_financial_data(xls_by_year)


async def fetch_seguros_data(years: list[int] | None = None) -> SectorFinancialData:
    """Descarga y parsea datos de Seguros desde SBS S-203 (ingresos) y S-342 (ranking)."""
    target_years = years or DEFAULT_YEARS
    logger.info("Obteniendo datos de Seguros para años: %s", target_years)

    income_task = download_sbs_seguros_income_xls(target_years)
    ranking_task = download_sbs_seguros_ranking_xls(target_years)
    income_xls, ranking_xls = await asyncio.gather(income_task, ranking_task)

    if not income_xls and not ranking_xls:
        logger.error("No se obtuvieron XLS de Seguros; retornando datos vacíos")
        return SectorFinancialData(
            sector_name="Seguros",
            years=target_years,
            source_url="https://www.sbs.gob.pe/app/stats_net/stats/EstadisticaBoletinEstadistico.aspx?p=25#",
        )

    return parse_seguros_financial_data(income_xls, ranking_xls)


# ---------------------------------------------------------------------------
# Entrypoint principal
# ---------------------------------------------------------------------------

_SECTOR_REGISTRY: dict[str, callable] = {
    "Banca":   fetch_banca_data,
    "Seguros": fetch_seguros_data,
}

_ANALYSIS_BUILDERS: dict[str, callable] = {
    "Banca":   build_banca_analysis,
    "Seguros": build_seguros_analysis,
}


async def fetch_all_financial_data(
    sectors: list[str] | None = None,
    years: list[int] | None = None,
) -> list[SectorFinancialData]:
    """Obtiene datos financieros (Sheet 2) para los sectores indicados en paralelo.

    Args:
        sectors: Lista de nombres de sectores. Si es None, devuelve todos.
        years: Años a incluir. Default: [2022, 2023, 2024].

    Returns:
        Lista de SectorFinancialData en el orden de ``sectors``.
    """
    target_sectors = sectors or list(_SECTOR_REGISTRY.keys())
    unknown = [s for s in target_sectors if s not in _SECTOR_REGISTRY]
    if unknown:
        logger.warning("Sectores no disponibles (se omiten): %s", unknown)

    tasks = []
    names = []
    for sector_name in target_sectors:
        fetcher = _SECTOR_REGISTRY.get(sector_name)
        if fetcher is None:
            continue
        tasks.append(fetcher(years))
        names.append(sector_name)

    results = await asyncio.gather(*tasks, return_exceptions=True)

    output = []
    for name, result in zip(names, results):
        if isinstance(result, Exception):
            logger.error("Error obteniendo datos para %s: %s", name, result)
        else:
            output.append(result)

    return output


def build_sector_analyses(
    financial_data: list[SectorFinancialData],
    semestre: str | None = None,
) -> list[SectorAnalysis]:
    """Genera SectorAnalysis (Sheet 1) para cada SectorFinancialData.

    Combina rankings derivados automáticamente del XLS con datos cualitativos fijos.

    Args:
        financial_data: Lista de SectorFinancialData parseados del XLS.
        semestre: Semestre de análisis (ej. "2024-H2"). Se usa como campo ``periodo``.
                  Si None, se usa el último semestre publicado.
    """
    analyses = []
    for fd in financial_data:
        builder = _ANALYSIS_BUILDERS.get(fd.sector_name)
        if builder:
            analyses.append(builder(fd, semestre))
        else:
            analyses.append(SectorAnalysis(nombre_sector=fd.sector_name))
    return analyses
