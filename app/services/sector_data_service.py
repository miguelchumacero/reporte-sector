"""
Fase 2 — Orquestador de adquisición de datos por sector.

Interfaz única para que Fase 3 obtenga SectorFinancialData de cualquier sector.
Coordina document_fetcher (HTTP/caché) y sbs_parser (XLS → Pydantic).

Sectores regulados (SBS/BCRP): descarga datos en tiempo real.
Sectores no regulados (Telecom, Belleza, etc.): retorna datos de fixtures
con fuente documentada, marcados para actualización manual o futura Fase.
"""

from __future__ import annotations

import asyncio
import logging

from app.models.sector import FinancialEntry, SectorFinancialData
from app.services.document_fetcher import (
    download_sbs_banca_xls,
    download_sbs_seguros_income_xls,
    download_sbs_seguros_ranking_xls,
)
from app.services.sbs_parser import parse_banca_financial_data, parse_seguros_financial_data

logger = logging.getLogger(__name__)

# Sectores disponibles y sus funciones de fetch
_SECTOR_FETCHERS: dict[str, callable] = {}

DEFAULT_YEARS = [2022, 2023, 2024]


# ---------------------------------------------------------------------------
# Sectores regulados (SBS)
# ---------------------------------------------------------------------------


async def fetch_banca_data(years: list[int] | None = None) -> SectorFinancialData:
    """Descarga y parsea datos financieros de Banca desde SBS B-2201.

    Returns:
        SectorFinancialData con ingresos netos y utilidades de los 8 mayores bancos.
    """
    target_years = years or DEFAULT_YEARS
    logger.info("Obteniendo datos de Banca para años: %s", target_years)
    xls_by_year = await download_sbs_banca_xls(target_years)

    if not xls_by_year:
        logger.error("No se obtuvo ningún XLS de Banca; retornando datos vacíos")
        return SectorFinancialData(
            sector_name="Banca",
            source_url="https://www.sbs.gob.pe/app/stats_net/stats/EstadisticaBoletinEstadistico.aspx?p=1#",
        )

    return parse_banca_financial_data(xls_by_year)


async def fetch_seguros_data(years: list[int] | None = None) -> SectorFinancialData:
    """Descarga y parsea datos de Seguros desde SBS S-203 (ingresos) y S-342 (ranking).

    Returns:
        SectorFinancialData con primas ganadas netas, participación de mercado
        y total del mercado asegurador.
    """
    target_years = years or DEFAULT_YEARS
    logger.info("Obteniendo datos de Seguros para años: %s", target_years)

    # Descargar ambos XLS en paralelo
    income_task = download_sbs_seguros_income_xls(target_years)
    ranking_task = download_sbs_seguros_ranking_xls(target_years)
    income_xls, ranking_xls = await asyncio.gather(income_task, ranking_task)

    if not income_xls and not ranking_xls:
        logger.error("No se obtuvieron XLS de Seguros; retornando datos vacíos")
        return SectorFinancialData(
            sector_name="Seguros",
            source_url="https://www.sbs.gob.pe/app/stats_net/stats/EstadisticaBoletinEstadistico.aspx?p=25#",
        )

    return parse_seguros_financial_data(income_xls, ranking_xls)


# ---------------------------------------------------------------------------
# Sectores no regulados (datos de fixtures / actualización manual)
# ---------------------------------------------------------------------------


def _telecom_fixture() -> SectorFinancialData:
    """Datos de Telecomunicaciones.

    Fuente: OSIPTEL — Estadísticas de Servicios Públicos de Telecomunicaciones.
    Los datos de ingresos 2022/2023 no están disponibles en formato machine-readable
    estable en el portal de OSIPTEL. Se requiere actualización manual desde:
    https://www.osiptel.gob.pe/estadisticasweb/

    TODO Fase futura: implementar scraping de osiptel.gob.pe/estadisticasweb
    cuando el portal estabilice su formato de descarga.
    """
    return SectorFinancialData(
        sector_name="Telecomunicaciones",
        left_unit="Valor nominal (Millones Soles)",
        right_unit="Valor nominal (Millones Soles)",
        right_table_label="Utilidad previa a impuestos",
        source_url="https://www.osiptel.gob.pe/estadisticasweb/",
        revenue_table=[
            FinancialEntry(name="Telefónica", year_2022=None, year_2023=None, year_2024=5362.0),
            FinancialEntry(name="Claro",      year_2022=None, year_2023=None, year_2024=4838.0),
            FinancialEntry(name="Entel",      year_2022=None, year_2023=None, year_2024=2979.0),
            FinancialEntry(name="Viettel",    year_2022=None, year_2023=None, year_2024=1075.4),
            FinancialEntry(name="Directv",    year_2022=None, year_2023=None, year_2024=330.5),
            FinancialEntry(name="Americatel", year_2022=None, year_2023=None, year_2024=38.0),
        ],
        profit_or_share_table=[],
    )


def _belleza_fixture() -> SectorFinancialData:
    """Datos de Belleza.

    Fuente: Reportes de Euromonitor International / Statista / memorias anuales.
    No existe un portal gubernamental con descarga automática para este sector.
    Los datos deben actualizarse manualmente con reportes de consultoras.

    TODO Fase futura: integrar API de Statista o similar si se adquiere licencia.
    """
    return SectorFinancialData(
        sector_name="Belleza",
        left_unit="Ingresos anuales (ventas netas)",
        right_unit="Participación de mercado",
        right_table_label="Participación de mercado",
        source_url="https://www.euromonitor.com/beauty-and-personal-care-in-peru",
        revenue_table=[
            FinancialEntry(name="Belcorp",  year_2022=1100000.0, year_2023=1150000.0, year_2024=1250000.0),
            FinancialEntry(name="Yanbal",   year_2022=900000.0,  year_2023=1080000.0, year_2024=1200000.0),
            FinancialEntry(name="Natura",   year_2022=800000.0,  year_2023=750000.0,  year_2024=900000.0),
            FinancialEntry(name="Oriflame", year_2022=300000.0,  year_2023=320000.0,  year_2024=350000.0),
        ],
        profit_or_share_table=[
            FinancialEntry(name="Belcorp",  year_2022=0.130, year_2023=0.131, year_2024=0.134),
            FinancialEntry(name="Yanbal",   year_2022=0.112, year_2023=0.123, year_2024=0.130),
            FinancialEntry(name="Natura",   year_2022=0.100, year_2023=0.085, year_2024=0.095),
            FinancialEntry(name="Oriflame", year_2022=0.036, year_2023=0.036, year_2024=0.036),
        ],
    )


async def fetch_telecom_data() -> SectorFinancialData:
    """Retorna datos de Telecomunicaciones (fixture con fuente OSIPTEL documentada)."""
    logger.info("Usando datos de fixture para Telecomunicaciones (OSIPTEL no tiene descarga automática estable)")
    return _telecom_fixture()


async def fetch_belleza_data() -> SectorFinancialData:
    """Retorna datos de Belleza (fixture — actualización manual requerida)."""
    logger.info("Usando datos de fixture para Belleza (sector no regulado)")
    return _belleza_fixture()


# ---------------------------------------------------------------------------
# Entrypoint principal
# ---------------------------------------------------------------------------

# Mapa de sector_name → función de fetch
_SECTOR_REGISTRY: dict[str, callable] = {
    "Banca":              fetch_banca_data,
    "Seguros":            fetch_seguros_data,
    "Telecomunicaciones": fetch_telecom_data,
    "Belleza":            fetch_belleza_data,
}


async def fetch_all_financial_data(
    sectors: list[str] | None = None,
    years: list[int] | None = None,
) -> list[SectorFinancialData]:
    """Obtiene datos financieros para los sectores indicados en paralelo.

    Args:
        sectors: Lista de nombres de sectores a obtener.
                 Si es None, obtiene todos los sectores disponibles.
                 Sectores sin datos financieros (Retail, Consumo Masivo, etc.)
                 son ignorados silenciosamente.
        years: Años a incluir para sectores con descarga dinámica (SBS).
               Default: [2022, 2023, 2024].

    Returns:
        Lista de SectorFinancialData, uno por sector disponible.
        El orden sigue el de ``sectors`` (o el orden del registro si sectors=None).
    """
    target_sectors = sectors or list(_SECTOR_REGISTRY.keys())
    unknown = [s for s in target_sectors if s not in _SECTOR_REGISTRY]
    if unknown:
        logger.warning(
            "Sectores sin datos financieros disponibles (se omiten): %s", unknown
        )

    tasks = []
    names = []
    for sector_name in target_sectors:
        fetcher = _SECTOR_REGISTRY.get(sector_name)
        if fetcher is None:
            continue
        # Pasar years solo a las funciones que lo aceptan (Banca, Seguros)
        if sector_name in ("Banca", "Seguros"):
            tasks.append(fetcher(years))
        else:
            tasks.append(fetcher())
        names.append(sector_name)

    results = await asyncio.gather(*tasks, return_exceptions=True)

    output = []
    for name, result in zip(names, results):
        if isinstance(result, Exception):
            logger.error("Error obteniendo datos para %s: %s", name, result)
        else:
            output.append(result)

    return output
