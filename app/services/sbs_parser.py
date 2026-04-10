"""
Fase 2 — Parser de archivos del Boletín Estadístico SBS.

Convierte bytes de XLS/XLSX → modelos Pydantic ``SectorFinancialData``.
Sin I/O, sin LLM. Todas las funciones son deterministas y unit-testeables.

Fuentes y formatos confirmados empíricamente (Diciembre 2024):
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
• B-2201  XLSX (ZIP con ext .XLS) → openpyxl vía BytesIO
  Hoja '2' = Estado de Ganancias y Pérdidas
  - Fila 6 : nombres de bancos en columnas (cada 4 cols, TOTAL = nombre_col + 2)
  - Fila 7 : subheaders MN / ME / TOTAL
  - Fila 9 : INGRESOS FINANCIEROS  → revenue
  - Fila 75: RESULTADO ANTES DE IMPUESTO A LA RENTA → profit

• S-203   XLS binario (Excel 97-2003) → xlrd
  Hoja 'P002' = Estado de Resultados por Empresa
  - Fila 5 : nombres de aseguradoras en columnas (TOTAL = nombre_col + 2)
  - Fila 17: PRIMAS GANADAS NETAS → revenue alternativo (En Miles de Soles)

• S-342   XLS binario (Excel 97-2003) → xlrd
  Hoja 'P005' = Ranking de Primas de Seguros Netas por Ramos
  - Filas 10+: col 0=rank, col 1=nombre, col 2=monto (Soles), col 4=participación (%)
  - Fila 28  : col 1='Total', col 2=total mercado (Soles)
  Nota: los montos de S-342 están en SOLES (no Miles); dividir /1000 para Miles.
  Usamos S-342 como fuente de datos de seguros (coincide con el Excel de referencia).
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Requiere: openpyxl>=3.1 (ya instalado), xlrd>=2.0
"""

from __future__ import annotations

import io
import logging
from typing import Any

import openpyxl
import xlrd

from app.models.sector import FinancialEntry, SectorFinancialData

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# URLs fuente
# ---------------------------------------------------------------------------

_SBS_BANCA_SOURCE = (
    "https://www.sbs.gob.pe/app/stats_net/stats/"
    "EstadisticaBoletinEstadistico.aspx?p=1#"
)
_SBS_SEGUROS_SOURCE = (
    "https://www.sbs.gob.pe/app/stats_net/stats/"
    "EstadisticaBoletinEstadistico.aspx?p=25#"
)

# ---------------------------------------------------------------------------
# Constantes B-2201 (XLSX, hoja '2') — offsets 1-indexados (fila real del Excel)
# ---------------------------------------------------------------------------

_B2201_SHEET = "2"
_B2201_BANK_ROW = 6    # Fila con nombres de bancos (1-indexed)
_B2201_SUB_ROW = 7     # Fila MN/ME/TOTAL
_B2201_REVENUE_ROW = 9  # INGRESOS FINANCIEROS
_B2201_PROFIT_ROW = 75  # RESULTADO ANTES DE IMPUESTO A LA RENTA
_B2201_TOTAL_OFFSET = 2  # total_col = bank_name_col + 2 (0-indexed cols)

# Palabras que identifican filas de totales del sistema (a excluir)
_B2201_SKIP = ("total", "sucursal")

# ---------------------------------------------------------------------------
# Constantes S-342 (XLS binario, hoja 'P005') — offsets 0-indexados
# ---------------------------------------------------------------------------

_S342_SHEET = "P005"
_S342_DATA_START = 10  # Primera fila de datos (0-indexed)
_S342_COL_NAME = 1     # Nombre de la empresa
_S342_COL_MONTO = 2    # Primas brutas en SOLES (÷1000 → Miles de Soles)
_S342_COL_PART = 4     # Participación de mercado en % (÷100 → decimal)
_S342_MONTO_DIV = 1000.0  # Factor para convertir Soles → Miles de Soles
_S342_TOTAL_LABEL = "total"  # Etiqueta de la fila de total del mercado

# ---------------------------------------------------------------------------
# Constantes S-203 (XLS binario, hoja 'P002') — offsets 0-indexados
# ---------------------------------------------------------------------------

_S203_SHEET = "P002"
_S203_COMPANY_ROW = 4   # Fila con nombres de aseguradoras (0-indexed)
_S203_PRIMAS_ROW = 16   # PRIMAS GANADAS NETAS (0-indexed)
_S203_TOTAL_OFFSET = 2  # total_col = company_name_col + 2

# ---------------------------------------------------------------------------
# Detección de formato
# ---------------------------------------------------------------------------


def _is_xlsx(xls_bytes: bytes) -> bool:
    """Retorna True si los bytes corresponden a formato XLSX (ZIP/PKZIP)."""
    return xls_bytes[:4] == b"PK\x03\x04"


def _to_float(value: Any) -> float | None:
    """Convierte un valor de celda a float, o None si es vacío/no numérico."""
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        v = float(value)
        return v if v != 0.0 else None
    try:
        v = float(str(value).replace(",", "").strip())
        return v if v != 0.0 else None
    except (ValueError, TypeError):
        return None


def _clean_name(value: Any) -> str:
    """Limpia y normaliza un nombre de empresa/banco."""
    return str(value or "").strip().replace("\n", " ")


# ---------------------------------------------------------------------------
# Parser B-2201 — Banca (XLSX via openpyxl)
# ---------------------------------------------------------------------------


def _read_b2201_sheet(xls_bytes: bytes) -> openpyxl.worksheet.worksheet.Worksheet:
    """Abre el XLSX del B-2201 desde bytes y retorna la hoja de G&P."""
    wb = openpyxl.load_workbook(io.BytesIO(xls_bytes), data_only=True, read_only=True)
    if _B2201_SHEET not in wb.sheetnames:
        raise ValueError(
            f"Hoja '{_B2201_SHEET}' no encontrada en B-2201. "
            f"Hojas disponibles: {wb.sheetnames}"
        )
    return wb[_B2201_SHEET]


def _extract_b2201_row(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    target_row: int,
    bank_cols: dict[str, int],
) -> dict[str, float | None]:
    """Extrae {nombre_banco: valor_total} de una fila específica del B-2201."""
    results = {}
    row_data = list(ws.iter_rows(min_row=target_row, max_row=target_row, values_only=True))
    if not row_data:
        return results

    cells = row_data[0]
    for bank_name, name_col in bank_cols.items():
        total_col = name_col + _B2201_TOTAL_OFFSET
        if total_col < len(cells):
            results[bank_name] = _to_float(cells[total_col])

    return results


def _get_bank_columns(ws: openpyxl.worksheet.worksheet.Worksheet) -> dict[str, int]:
    """Extrae {nombre_banco: col_index} de la fila de cabecera del B-2201.

    Los bancos de totales del sistema son excluidos.
    """
    bank_row = list(
        ws.iter_rows(min_row=_B2201_BANK_ROW, max_row=_B2201_BANK_ROW, values_only=True)
    )
    if not bank_row:
        return {}

    cells = bank_row[0]
    banks: dict[str, int] = {}
    for col_idx, cell in enumerate(cells):
        name = _clean_name(cell)
        if not name:
            continue
        name_lower = name.lower()
        if any(skip in name_lower for skip in _B2201_SKIP):
            logger.debug("Excluyendo banco total/sistema: %s", name)
            continue
        banks[name] = col_idx

    logger.debug("Bancos detectados en B-2201: %d", len(banks))
    return banks


def parse_banca_financial_data(
    xls_by_year: dict[int, bytes],
    *,
    max_banks: int = 8,
) -> SectorFinancialData:
    """Parsea XLS B-2201 (XLSX) → SectorFinancialData para Banca.

    Args:
        xls_by_year: {año: bytes_xlsx} de download_sbs_banca_xls().
        max_banks: Número máximo de bancos a incluir (top N por ingresos 2024).

    Returns:
        SectorFinancialData con revenue_table (ingresos) y profit_or_share_table (utilidades).
    """
    revenue_by_bank: dict[str, dict[int, float | None]] = {}
    profit_by_bank: dict[str, dict[int, float | None]] = {}

    # Año de referencia para el ranking final (el más reciente disponible)
    sort_year = max(xls_by_year) if xls_by_year else 2024

    for year, xls_bytes in sorted(xls_by_year.items()):
        if not _is_xlsx(xls_bytes):
            logger.warning(
                "B-2201 año %d: formato inesperado (esperaba XLSX). "
                "Verificar con scripts/inspect_sbs_xls.py",
                year,
            )
            continue
        try:
            ws = _read_b2201_sheet(xls_bytes)
            bank_cols = _get_bank_columns(ws)

            rev_row = _extract_b2201_row(ws, _B2201_REVENUE_ROW, bank_cols)
            prf_row = _extract_b2201_row(ws, _B2201_PROFIT_ROW, bank_cols)

            for bank, val in rev_row.items():
                revenue_by_bank.setdefault(bank, {})[year] = val
            for bank, val in prf_row.items():
                profit_by_bank.setdefault(bank, {})[year] = val

            logger.debug(
                "B-2201 año %d: %d bancos, revenue máx=%s",
                year,
                len(rev_row),
                max(rev_row.values(), key=lambda x: x or 0, default=None),
            )
        except Exception:
            logger.exception("Error parseando B-2201 para año %d", year)

    # Ordenar por ingresos del año de referencia y tomar top N
    top_banks = sorted(
        revenue_by_bank,
        key=lambda b: revenue_by_bank[b].get(sort_year) or 0,
        reverse=True,
    )[:max_banks]

    revenue_table = [
        FinancialEntry(
            name=b,
            year_2022=revenue_by_bank[b].get(2022),
            year_2023=revenue_by_bank[b].get(2023),
            year_2024=revenue_by_bank[b].get(2024),
        )
        for b in top_banks
    ]

    # Profit table: misma lista de bancos, ordenada por utilidades del año de referencia
    top_profit_banks = sorted(
        profit_by_bank,
        key=lambda b: profit_by_bank[b].get(sort_year) or 0,
        reverse=True,
    )[:max_banks]

    profit_table = [
        FinancialEntry(
            name=b,
            year_2022=profit_by_bank[b].get(2022),
            year_2023=profit_by_bank[b].get(2023),
            year_2024=profit_by_bank[b].get(2024),
        )
        for b in top_profit_banks
    ]

    return SectorFinancialData(
        sector_name="Banca",
        revenue_table=revenue_table,
        profit_or_share_table=profit_table,
        left_unit="Valor nominal (Miles Soles)",
        right_unit="Valor nominal (Miles Soles)",
        right_table_label="Utilidad previa a impuestos",
        source_url=_SBS_BANCA_SOURCE,
    )


# ---------------------------------------------------------------------------
# Parser S-342 — Seguros ranking (XLS binario via xlrd)
# ---------------------------------------------------------------------------


def _parse_s342(
    xls_bytes: bytes,
    *,
    max_companies: int = 10,
) -> tuple[list[tuple[str, float]], list[tuple[str, float]], float | None]:
    """Parsea S-342 y retorna (primas, participaciones, total_mercado).

    Returns:
        - primas: [(nombre, monto_miles_soles)]  ordenado por monto desc
        - participaciones: [(nombre, decimal)]    ordenado por participación desc
        - total_mercado: float en Miles de Soles o None
    """
    book = xlrd.open_workbook(file_contents=xls_bytes)
    ws = book.sheet_by_name(_S342_SHEET)

    primas: list[tuple[str, float]] = []
    participaciones: list[tuple[str, float]] = []
    total_mercado: float | None = None

    for ri in range(_S342_DATA_START, ws.nrows):
        name_raw = ws.cell_value(ri, _S342_COL_NAME)
        name = _clean_name(name_raw)
        if not name:
            continue

        monto_raw = ws.cell_value(ri, _S342_COL_MONTO)
        part_raw = ws.cell_value(ri, _S342_COL_PART)

        # Fila de total del mercado
        if name.lower() == _S342_TOTAL_LABEL:
            monto_val = _to_float(monto_raw)
            if monto_val is not None:
                total_mercado = monto_val / _S342_MONTO_DIV
            continue

        monto = _to_float(monto_raw)
        part = _to_float(part_raw)

        if monto is not None:
            primas.append((name, monto / _S342_MONTO_DIV))
        if part is not None:
            participaciones.append((name, part / 100.0))

    # Ya vienen ordenadas desc desde el SBS (es un ranking), tomar top N
    return primas[:max_companies], participaciones[:max_companies], total_mercado


def parse_seguros_financial_data(
    income_xls_by_year: dict[int, bytes],
    ranking_xls_by_year: dict[int, bytes],
    *,
    max_companies: int = 8,
) -> SectorFinancialData:
    """Parsea S-342 (ranking de primas) → SectorFinancialData para Seguros.

    Los datos de revenue y participación de mercado provienen de S-342,
    que coincide con el Excel de referencia del proyecto.
    El parámetro income_xls_by_year (S-203) se acepta por compatibilidad
    pero no se usa actualmente (S-342 ya tiene los montos correctos).

    Args:
        income_xls_by_year: {año: bytes} del S-203 (reservado para uso futuro).
        ranking_xls_by_year: {año: bytes} del S-342 (fuente principal).
        max_companies: Número máximo de compañías a incluir.

    Returns:
        SectorFinancialData con revenue_table, profit_or_share_table y market_total.
    """
    revenue_by_company: dict[str, dict[int, float | None]] = {}
    share_by_company: dict[str, dict[int, float | None]] = {}
    market_totals: dict[str, float] = {}

    sort_year = max(ranking_xls_by_year) if ranking_xls_by_year else 2024

    for year, xls_bytes in sorted(ranking_xls_by_year.items()):
        if _is_xlsx(xls_bytes):
            logger.warning(
                "S-342 año %d: formato XLSX inesperado (se esperaba XLS binario). "
                "El formato puede haber cambiado.",
                year,
            )
            continue
        try:
            primas, participaciones, total = _parse_s342(
                xls_bytes, max_companies=max_companies + 5  # margen para filtrar
            )

            for name, val in primas:
                revenue_by_company.setdefault(name, {})[year] = val
            for name, val in participaciones:
                share_by_company.setdefault(name, {})[year] = val
            if total is not None:
                market_totals[str(year)] = total

            logger.debug(
                "S-342 año %d: %d empresas, total mercado=%s",
                year,
                len(primas),
                total,
            )
        except Exception:
            logger.exception("Error parseando S-342 para año %d", year)

    # Tomar top N por monto del año de referencia
    top_revenue = sorted(
        revenue_by_company,
        key=lambda c: revenue_by_company[c].get(sort_year) or 0,
        reverse=True,
    )[:max_companies]

    top_share = sorted(
        share_by_company,
        key=lambda c: share_by_company[c].get(sort_year) or 0,
        reverse=True,
    )[:max_companies]

    revenue_table = [
        FinancialEntry(
            name=c,
            year_2022=revenue_by_company[c].get(2022),
            year_2023=revenue_by_company[c].get(2023),
            year_2024=revenue_by_company[c].get(2024),
        )
        for c in top_revenue
    ]

    share_table = [
        FinancialEntry(
            name=c,
            year_2022=share_by_company[c].get(2022),
            year_2023=share_by_company[c].get(2023),
            year_2024=share_by_company[c].get(2024),
        )
        for c in top_share
    ]

    return SectorFinancialData(
        sector_name="Seguros",
        revenue_table=revenue_table,
        profit_or_share_table=share_table,
        market_total=market_totals or None,
        left_unit="Valor nominal (Miles Soles)",
        right_unit="Participación de Mercado",
        right_table_label="Participación de Mercado",
        source_url=_SBS_SEGUROS_SOURCE,
    )
