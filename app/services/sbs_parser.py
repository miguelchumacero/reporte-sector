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
  - Fila 79: RESULTADO NETO DEL EJERCICIO → profit (utilidad neta)

• S-203   XLS binario (Excel 97-2003) → xlrd
  Hoja 'P002' = Estado de Resultados por Empresa
  - Fila 4 : nombres de aseguradoras en columnas (0-indexed; TOTAL = nombre_col + 2)
  - Fila 5 : subheaders MN / ME / TOTAL
  - Fila 16: PRIMAS GANADAS NETAS (0-indexed, En Miles de Soles)
  - Fila ~54-55: UTILIDAD (PERDIDA) NETA DEL EJERCICIO (varía por año; se busca por etiqueta)

• S-342   XLS binario (Excel 97-2003) → xlrd
  Hoja 'P005' = Ranking de Primas de Seguros Netas por Ramos
  - Filas 10+: col 0=rank, col 1=nombre, col 2=monto (Soles), col 4=participación (%)
  - Fila 28  : col 1='Total', col 2=total mercado (Soles)
  Nota: los montos de S-342 están en SOLES (no Miles); dividir /1000 para Miles.
  Usamos S-342 para revenue_table y S-203 para profit_or_share_table (utilidad neta).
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
_B2201_PROFIT_ROW = 79  # RESULTADO NETO DEL EJERCICIO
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
# Etiqueta de la fila de utilidad neta (buscada por texto, el índice varía por año)
_S203_UTILIDAD_LABEL = "UTILIDAD"
_S203_NETA_LABEL = "NETA"
_S203_ACCION_LABEL = "ACCI"  # Excluye "UTILIDAD POR ACCIÓN"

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


import re as _re

def _clean_name(value: Any) -> str:
    """Limpia y normaliza un nombre de empresa/banco.

    - Elimina espacios al inicio/fin y saltos de línea.
    - Elimina anotaciones de pie de página del SBS como '(1)', '(2)' al final del nombre.
      Ejemplo: 'Mapfre Perú (1)' → 'Mapfre Perú'
    """
    name = str(value or "").strip().replace("\n", " ")
    # Remover anotaciones tipo " (n)" o " (nn)" al final (notas al pie del SBS)
    name = _re.sub(r'\s*\(\d+\)\s*$', '', name).strip()
    return name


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

    years = sorted(xls_by_year.keys())

    revenue_table = [
        FinancialEntry(
            name=b,
            values={yr: revenue_by_bank[b].get(yr) for yr in years},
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
            values={yr: profit_by_bank[b].get(yr) for yr in years},
        )
        for b in top_profit_banks
    ]

    return SectorFinancialData(
        sector_name="Banca",
        years=years,
        revenue_table=revenue_table,
        profit_or_share_table=profit_table,
        left_unit="Valor nominal (Miles Soles)",
        right_unit="Valor nominal (Miles Soles)",
        right_table_label="Utilidad Neta del Ejercicio",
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

        # Fila de total del mercado — el S-342 tiene múltiples secciones (ramos generales,
        # ramos de vida, etc.) cada una con su propio 'Total'. La primera fila 'Total'
        # es el total consolidado del mercado asegurador; las siguientes son subtotales.
        # Se hace break para no sobreescribir el total correcto.
        if name.lower() == _S342_TOTAL_LABEL:
            monto_val = _to_float(monto_raw)
            if monto_val is not None:
                total_mercado = monto_val / _S342_MONTO_DIV
            break  # Stop at the grand total row; ignore subsequent ramo-level subtotals

        monto = _to_float(monto_raw)
        part = _to_float(part_raw)

        if monto is not None:
            primas.append((name, monto / _S342_MONTO_DIV))
        if part is not None:
            participaciones.append((name, part / 100.0))

    # Ya vienen ordenadas desc desde el SBS (es un ranking), tomar top N
    return primas[:max_companies], participaciones[:max_companies], total_mercado


def _parse_s203_utilidad(
    xls_bytes: bytes,
    *,
    max_companies: int = 20,
) -> list[tuple[str, float]]:
    """Parsea S-203 P002 → [(nombre, utilidad_neta_miles_soles)] ordenado desc.

    La fila de 'UTILIDAD NETA DEL EJERCICIO' se localiza por etiqueta porque
    su índice varía entre años (ej. fila 54 en 2022, fila 55 en 2023-2024).
    Los valores ya están en Miles de Soles (el SBS los reporta así en S-203).
    """
    book = xlrd.open_workbook(file_contents=xls_bytes)
    ws = book.sheet_by_name(_S203_SHEET)

    # Buscar fila de utilidad neta por etiqueta
    utilidad_row: int | None = None
    for ri in range(ws.nrows):
        label = str(ws.cell_value(ri, 0)).upper().strip()
        if (
            _S203_UTILIDAD_LABEL in label
            and _S203_NETA_LABEL in label
            and _S203_ACCION_LABEL not in label
        ):
            utilidad_row = ri
            break

    if utilidad_row is None:
        logger.warning(
            "S-203: no se encontró fila 'UTILIDAD NETA DEL EJERCICIO' en hoja %s",
            _S203_SHEET,
        )
        return []

    logger.debug("S-203: utilidad neta en fila %d", utilidad_row)

    results: list[tuple[str, float]] = []
    for ci in range(ws.ncols):
        name_raw = ws.cell_value(_S203_COMPANY_ROW, ci)
        name = _clean_name(name_raw)
        if not name or name.lower() == "concepto":
            continue
        if "total" in name.lower():
            continue
        total_ci = ci + _S203_TOTAL_OFFSET
        if total_ci >= ws.ncols:
            continue
        val = _to_float(ws.cell_value(utilidad_row, total_ci))
        if val is not None:
            results.append((name, val))

    results.sort(key=lambda x: x[1], reverse=True)
    return results[:max_companies]


def parse_seguros_financial_data(
    income_xls_by_year: dict[int, bytes],
    ranking_xls_by_year: dict[int, bytes],
    *,
    max_companies: int = 8,
) -> SectorFinancialData:
    """Parsea S-342 (ranking de primas) y S-203 (utilidad neta) → SectorFinancialData para Seguros.

    - revenue_table: primas ganadas netas por empresa, desde S-342.
    - profit_or_share_table: utilidad neta del ejercicio por empresa, desde S-203.
    - market_total: total del mercado asegurador (primas), desde S-342.

    Args:
        income_xls_by_year: {año: bytes} del S-203 (Estado de Resultados por Empresa).
        ranking_xls_by_year: {año: bytes} del S-342 (Ranking de Primas).
        max_companies: Número máximo de compañías a incluir en cada tabla.

    Returns:
        SectorFinancialData con revenue_table, profit_or_share_table y market_total.
    """
    revenue_by_company: dict[str, dict[int, float | None]] = {}
    profit_by_company: dict[str, dict[int, float | None]] = {}
    market_totals: dict[str, float] = {}

    sort_year = max(ranking_xls_by_year) if ranking_xls_by_year else 2024

    # --- S-342: revenue (primas ganadas netas) y market_total ---
    for year, xls_bytes in sorted(ranking_xls_by_year.items()):
        if _is_xlsx(xls_bytes):
            logger.warning(
                "S-342 año %d: formato XLSX inesperado (se esperaba XLS binario). "
                "El formato puede haber cambiado.",
                year,
            )
            continue
        try:
            primas, _participaciones, total = _parse_s342(
                xls_bytes, max_companies=max_companies + 5  # margen para filtrar
            )

            for name, val in primas:
                revenue_by_company.setdefault(name, {})[year] = val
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

    # --- S-203: profit (utilidad neta del ejercicio) ---
    profit_sort_year = max(income_xls_by_year) if income_xls_by_year else sort_year
    for year, xls_bytes in sorted(income_xls_by_year.items()):
        if _is_xlsx(xls_bytes):
            logger.warning(
                "S-203 año %d: formato XLSX inesperado (se esperaba XLS binario).",
                year,
            )
            continue
        try:
            utilidad_list = _parse_s203_utilidad(
                xls_bytes, max_companies=max_companies + 10
            )
            for name, val in utilidad_list:
                profit_by_company.setdefault(name, {})[year] = val
            logger.debug(
                "S-203 año %d: %d empresas con utilidad neta",
                year,
                len(utilidad_list),
            )
        except Exception:
            logger.exception("Error parseando S-203 para año %d", year)

    # Consolidar "La Positiva" + "La Positiva Vida" bajo "La Positiva"
    # (mismo criterio que en revenue_table desde S-342).
    _LP_VIDA = "La Positiva Vida"
    _LP_MAIN = "La Positiva"

    def _consolidate(table: dict[str, dict[int, float | None]], vida_key: str, main_key: str) -> None:
        vida_variants = [k for k in table if k.upper() == vida_key.upper()]
        main_variants = [k for k in table if k.upper() == main_key.upper()]
        if not vida_variants or not main_variants:
            return
        vida_k, main_k = vida_variants[0], main_variants[0]
        for year in set(table[vida_k]) | set(table[main_k]):
            vida_val = table[vida_k].get(year)
            if vida_val is not None:
                table[main_k][year] = (table[main_k].get(year) or 0.0) + vida_val
        del table[vida_k]

    _consolidate(revenue_by_company, _LP_VIDA, _LP_MAIN)
    _consolidate(profit_by_company, _LP_VIDA, _LP_MAIN)

    # Tomar top N por monto del año de referencia
    top_revenue = sorted(
        revenue_by_company,
        key=lambda c: revenue_by_company[c].get(sort_year) or 0,
        reverse=True,
    )[:max_companies]

    top_profit = sorted(
        profit_by_company,
        key=lambda c: profit_by_company[c].get(profit_sort_year) or 0,
        reverse=True,
    )[:max_companies]

    years = sorted(set(ranking_xls_by_year.keys()) | set(income_xls_by_year.keys()))

    revenue_table = [
        FinancialEntry(
            name=c,
            values={yr: revenue_by_company[c].get(yr) for yr in years},
        )
        for c in top_revenue
    ]

    profit_table = [
        FinancialEntry(
            name=c,
            values={yr: profit_by_company[c].get(yr) for yr in years},
        )
        for c in top_profit
    ]

    return SectorFinancialData(
        sector_name="Seguros",
        years=years,
        revenue_table=revenue_table,
        profit_or_share_table=profit_table,
        market_total={yr: market_totals[str(yr)] for yr in years if str(yr) in market_totals} or None,
        left_unit="Valor nominal (Miles Soles)",
        right_unit="Valor nominal (Miles Soles)",
        right_table_label="Utilidad Neta del Ejercicio",
        source_url=_SBS_SEGUROS_SOURCE,
    )
