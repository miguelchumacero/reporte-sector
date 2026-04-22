"""
Validación del pipeline Fase 2: XLS fixtures → SectorFinancialData → Excel.

Verifica que los datos parseados de los archivos XLS locales coincidan con
los valores del Excel de referencia 'Inteligencia comercial - sectores
priorizados Neo (act. 03_2025) (1).xlsx' (extraídos en sample_sector_data.py).

Genera: output/report_from_fixtures.xlsx

Uso:
    uv run python scripts/generate_report_from_fixtures.py

Requiere:
    tests/fixtures/sbs/  — archivos XLS del SBS descargados.
    Ejecutar primero: uv run python scripts/download_sbs_fixtures.py
"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).parent.parent
sys.path.insert(0, str(ROOT))

from app.models.sector import FinancialEntry, ReportData, SectorFinancialData
from app.services.sbs_parser import parse_banca_financial_data, parse_seguros_financial_data
from app.services.sector_data_service import build_banca_analysis, build_seguros_analysis
from app.templates.excel_template import ExcelTemplateBuilder
from tests.fixtures.sample_sector_data import BANCA_FINANCIAL, SEGUROS_FINANCIAL

FIXTURES_DIR = ROOT / "tests" / "fixtures" / "sbs"
OUTPUT_DIR = ROOT / "output"
OUTPUT_FILE = OUTPUT_DIR / "report_from_fixtures.xlsx"

YEARS = [2022, 2023, 2024]
FLOAT_TOL = 1.0        # Tolerancia para Miles de Soles
SHARE_TOL = 0.0005     # Tolerancia para participación de mercado (decimal)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _pass(msg: str) -> None:
    print(f"  [PASS] {msg}")


def _fail(msg: str) -> None:
    print(f"  [FAIL] {msg}")


def check_float(label: str, actual: float | None, expected: float | None, tol: float = FLOAT_TOL) -> bool:
    if actual is None and expected is None:
        _pass(f"{label} = None")
        return True
    if actual is None:
        _fail(f"{label}: got None, expected {expected:.4f}")
        return False
    if expected is None:
        _fail(f"{label}: got {actual:.4f}, expected None")
        return False
    if abs(actual - expected) <= tol:
        _pass(f"{label} = {actual:,.2f}  (diff={abs(actual-expected):.2f})")
        return True
    _fail(f"{label}: got {actual:,.2f}, expected {expected:,.2f}  (diff={abs(actual-expected):.2f})")
    return False


def find_entry_by_name(entries: list[FinancialEntry], name: str) -> FinancialEntry | None:
    """Busca entrada por nombre exacto o coincidencia parcial case-insensitive."""
    name_lower = name.lower()
    # Exacto
    for e in entries:
        if e.name.lower() == name_lower:
            return e
    # Parcial
    for e in entries:
        if name_lower in e.name.lower() or e.name.lower() in name_lower:
            return e
    return None


def compare_table(
    section: str,
    parsed: list[FinancialEntry],
    expected: list[FinancialEntry],
    tol: float = FLOAT_TOL,
) -> tuple[int, int]:
    """Compara dos tablas de FinancialEntry. Retorna (fallos, total)."""
    fails = 0
    total = 0

    print(f"\n  {section}  ({len(parsed)} filas parseadas / {len(expected)} esperadas)")

    for exp in expected:
        actual = find_entry_by_name(parsed, exp.name)
        if actual is None:
            _fail(f"'{exp.name}' no encontrado en datos parseados")
            # Contar como fallo para cada año
            fails += 3
            total += 3
            continue

        if actual.name != exp.name:
            print(f"         [WARN] Nombre: '{actual.name}' -> '{exp.name}' (coincidencia parcial)")

        for yr in YEARS:
            actual_val = actual.values.get(yr)
            exp_val = exp.values.get(yr)
            ok = check_float(f"    {exp.name} {yr}", actual_val, exp_val, tol)
            if not ok:
                fails += 1
            total += 1

    return fails, total


# ---------------------------------------------------------------------------
# Carga de fixtures XLS
# ---------------------------------------------------------------------------


def load_fixtures() -> tuple[dict[int, bytes], dict[int, bytes], dict[int, bytes]]:
    """Carga los bytes de los XLS locales. Aborta si no existen."""
    banca_xls: dict[int, bytes] = {}
    income_xls: dict[int, bytes] = {}
    ranking_xls: dict[int, bytes] = {}

    missing = []
    for year in YEARS:
        b = FIXTURES_DIR / f"B-2201-di{year}.XLS"
        i = FIXTURES_DIR / f"S-203-di{year}.XLS"
        r = FIXTURES_DIR / f"S-342-di{year}.XLS"
        for path in (b, i, r):
            if not path.exists():
                missing.append(str(path))
        if b.exists():
            banca_xls[year] = b.read_bytes()
        if i.exists():
            income_xls[year] = i.read_bytes()
        if r.exists():
            ranking_xls[year] = r.read_bytes()

    if missing:
        print("\n[ERROR] Fixtures no encontrados:")
        for m in missing:
            print(f"  {m}")
        print("\nEjecuta primero: uv run python scripts/download_sbs_fixtures.py")
        sys.exit(1)

    print(f"  OK: {len(banca_xls)+len(income_xls)+len(ranking_xls)} archivos XLS cargados")
    return banca_xls, income_xls, ranking_xls


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------


def main() -> int:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    print("=" * 65)
    print("Validacion pipeline Fase 2: XLS -> SectorFinancialData")
    print("=" * 65)

    # 1. Cargar fixtures
    print("\n[1] Cargando fixtures XLS...")
    banca_xls, income_xls, ranking_xls = load_fixtures()

    # 2. Parsear
    print("\n[2] Parseando datos...")
    banca_data = parse_banca_financial_data(banca_xls)
    seguros_data = parse_seguros_financial_data(income_xls, ranking_xls)
    print(f"  OK: Banca ({len(banca_data.revenue_table)} bancos) | "
          f"Seguros ({len(seguros_data.revenue_table)} aseguradoras)")

    total_checks = 0
    total_fails = 0

    # 3. Comparar Banca
    print("\n[3] Comparando Banca con datos de referencia...")

    f, t = compare_table(
        "Ingresos Financieros (revenue_table)",
        banca_data.revenue_table,
        BANCA_FINANCIAL.revenue_table,
        tol=FLOAT_TOL,
    )
    total_fails += f
    total_checks += t

    f, t = compare_table(
        "Utilidad Neta del Ejercicio (profit_or_share_table)",
        banca_data.profit_or_share_table,
        BANCA_FINANCIAL.profit_or_share_table,
        tol=FLOAT_TOL,
    )
    total_fails += f
    total_checks += t

    # 4. Comparar Seguros
    print("\n[4] Comparando Seguros con datos de referencia...")

    f, t = compare_table(
        "Primas Ganadas Netas (revenue_table)",
        seguros_data.revenue_table,
        SEGUROS_FINANCIAL.revenue_table,
        tol=FLOAT_TOL,
    )
    total_fails += f
    total_checks += t

    f, t = compare_table(
        "Utilidad Neta del Ejercicio (profit_or_share_table)",
        seguros_data.profit_or_share_table,
        SEGUROS_FINANCIAL.profit_or_share_table,
        tol=FLOAT_TOL,
    )
    total_fails += f
    total_checks += t

    # Market total
    print("\n  Primas totales del mercado asegurador:")
    exp_total = SEGUROS_FINANCIAL.market_total or {}
    act_total = seguros_data.market_total or {}
    for year_str in ["2022", "2023", "2024"]:
        ok = check_float(
            f"    Total mercado {year_str}",
            act_total.get(year_str),
            exp_total.get(year_str),
            tol=FLOAT_TOL,
        )
        if not ok:
            total_fails += 1
        total_checks += 1

    # 5. Generar Excel
    print("\n[5] Generando Excel con datos parseados...")
    banca_analysis = build_banca_analysis(banca_data)
    seguros_analysis = build_seguros_analysis(seguros_data)

    report = ReportData(
        sectors=[banca_analysis, seguros_analysis],
        financial_data=[banca_data, seguros_data],
    )

    ExcelTemplateBuilder().save(report, str(OUTPUT_FILE))
    print(f"  Excel guardado en: {OUTPUT_FILE}")

    # 6. Resumen
    passed = total_checks - total_fails
    print("\n" + "=" * 65)
    if total_fails == 0:
        print(f"RESULTADO: PASS — {passed}/{total_checks} checks correctos")
    else:
        print(f"RESULTADO: FAIL — {total_fails} fallos de {total_checks} checks")
    print("=" * 65)

    return 0 if total_fails == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
