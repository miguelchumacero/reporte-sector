"""
Datos de ejemplo para tests — extraídos del Excel de referencia
'Inteligencia comercial - sectores priorizados Neo (act. 03_2025) (1).xlsx'
"""

from app.models.sector import (
    FinancialEntry,
    ReportData,
    SectorAnalysis,
    SectorFinancialData,
)

# ---------------------------------------------------------------------------
# Financial data — Sheet 2
# ---------------------------------------------------------------------------

BANCA_FINANCIAL = SectorFinancialData(
    sector_name="Banca",
    years=[2022, 2023, 2024],
    left_unit="Valor nominal (Miles Soles)",
    right_unit="Valor nominal (Miles Soles)",
    right_table_label="Utilidad Neta del Ejercicio",
    source_url="https://www.sbs.gob.pe/app/stats_net/stats/EstadisticaBoletinEstadistico.aspx?p=1#",
    revenue_table=[
        FinancialEntry(name="Banco de Crédito del Perú", values={2022: 11925049.0, 2023: 14973314.0, 2024: 16000662.08}),
        FinancialEntry(name="Banco BBVA Perú",           values={2022: 6700144.0,  2023: 8376749.0,  2024: 8941858.0}),
        FinancialEntry(name="Interbank",                 values={2022: 5091063.0,  2023: 6368524.0,  2024: 6400054.0}),
        FinancialEntry(name="Scotiabank Perú",           values={2022: 5251139.0,  2023: 5670495.0,  2024: 5465611.0}),
        FinancialEntry(name="Mibanco",                   values={2022: 2807567.0,  2023: 3152224.0,  2024: 3146846.0}),
        FinancialEntry(name="Banco Interamericano de Finanzas", values={2022: 1129267.0, 2023: 1548068.0, 2024: 1697660.0}),
        FinancialEntry(name="Banco Falabella Perú",      values={2022: 1036954.0,  2023: 1223460.0,  2024: 1210101.0}),
        FinancialEntry(name="Banco Pichincha",           values={2022: 1058726.0,  2023: 1182324.0,  2024: 1062481.0}),
    ],
    # Fuente: B-2201 fila 79 "RESULTADO NETO DEL EJERCICIO" (after-tax profit).
    # Ranking por utilidad neta 2024 desc.
    profit_or_share_table=[
        FinancialEntry(name="Banco de Crédito del Perú", values={2022: 4484017.31, 2023: 4664508.05, 2024: 5216692.19}),
        FinancialEntry(name="Banco BBVA Perú",           values={2022: 1912566.84, 2023: 1869102.76, 2024: 1886404.60}),
        FinancialEntry(name="Scotiabank Perú",           values={2022: 1425515.77, 2023: 736925.02,  2024: 957612.85}),
        FinancialEntry(name="Interbank",                 values={2022: 1171698.44, 2023: 900497.96,  2024: 933669.75}),
        FinancialEntry(name="Citibank",                  values={2022: 252113.24,  2023: 423135.07,  2024: 421288.71}),
        FinancialEntry(name="Mibanco",                   values={2022: 438354.53,  2023: 265940.57,  2024: 311969.33}),
        FinancialEntry(name="Banco Santander Perú",      values={2022: 167284.97,  2023: 221271.14,  2024: 237722.68}),
        FinancialEntry(name="Banco Interamericano de Finanzas", values={2022: 179373.38, 2023: 179872.83, 2024: 200086.70}),
    ],
)

SEGUROS_FINANCIAL = SectorFinancialData(
    sector_name="Seguros",
    years=[2022, 2023, 2024],
    left_unit="Valor nominal (Miles Soles)",
    right_unit="Valor nominal (Miles Soles)",
    right_table_label="Utilidad Neta del Ejercicio",
    source_url="https://www.sbs.gob.pe/app/stats_net/stats/EstadisticaBoletinEstadistico.aspx?p=25#",
    # revenue_table: S-342 (Ranking de Primas de Seguros Netas por Ramos, Diciembre de cada año).
    # Notas:
    # - "La Positiva" consolida "La Positiva" + "La Positiva Vida" (dos filas en el S-342).
    # - Mapfre 2022 usa el valor "cedidos" (el S-342 lo marca con nota (1)); la diferencia
    #   con el Excel de referencia refleja el componente "absoluto" excluido.
    # - Los nombres usan los acentos del archivo XLS del SBS ("Rímac", no "Rimac").
    revenue_table=[
        FinancialEntry(name="Rímac",              values={2022: 5556372.0,  2023: 5949702.0,  2024: 6208642.0}),
        FinancialEntry(name="Pacífico Seguros",   values={2022: 4444905.0,  2023: 4910639.0,  2024: 5373255.0}),
        FinancialEntry(name="Mapfre Perú",        values={2022: 2022688.0,  2023: 2789754.0,  2024: 2892984.0}),
        FinancialEntry(name="La Positiva",        values={2022: 2282087.0,  2023: 2651379.0,  2024: 2875046.0}),
        FinancialEntry(name="Interseguro",        values={2022: 1208531.0,  2023: 1144028.0,  2024: 1352675.0}),
        FinancialEntry(name="Protecta",           values={2022: 594149.0,   2023: 544717.0,   2024: 682252.0}),
        FinancialEntry(name="Ohio National Vida", values={2022: 328439.0,   2023: 401894.0,   2024: 597693.0}),
        FinancialEntry(name="Cardif",             values={2022: 607784.0,   2023: 652961.0,   2024: 579675.0}),
    ],
    # profit_or_share_table: S-203 P002 "UTILIDAD (PERDIDA) NETA DEL EJERCICIO" (Miles Soles).
    # "La Positiva" consolida "LA POSITIVA" + "LA POSITIVA VIDA" del S-203.
    # Ranking por utilidad neta 2024 desc.
    profit_or_share_table=[
        FinancialEntry(name="PACÍFICO SEGUROS",   values={2022: 526212.97,  2023: 695311.17,  2024: 812328.22}),
        FinancialEntry(name="LA POSITIVA",        values={2022: 139600.09,  2023: 409489.26,  2024: 507140.38}),
        FinancialEntry(name="RIMAC",              values={2022: 310044.54,  2023: 424623.07,  2024: 447798.46}),
        FinancialEntry(name="INTERSEGURO",        values={2022: 202772.61,  2023: 315093.56,  2024: 376298.53}),
        FinancialEntry(name="MAPFRE PERU",        values={2022: 159882.72,  2023: 145290.92,  2024: 196628.51}),
        FinancialEntry(name="OHIO NATIONAL VIDA", values={2022: -5432.22,   2023: 62687.20,   2024: 145285.30}),
        FinancialEntry(name="VIVIR SEGUROS",      values={2022: -6552.07,   2023: -15274.66,  2024: 95626.92}),
        FinancialEntry(name="CARDIF",             values={2022: 18708.40,   2023: 33699.36,   2024: 71796.20}),
    ],
    market_total={2022: 18198840.0, 2023: 20265843.0, 2024: 22186102.0},
)

# ---------------------------------------------------------------------------
# Sector analysis — Sheet 1
# ---------------------------------------------------------------------------

SECTOR_LIST = [
    SectorAnalysis(
        nombre_sector="Banca",
        prioridad=1.0,
        periodo="2024-H2",
        ranking_ventas=(
            "1.        Banco de Crédito del Perú\n"
            "2.        Banco BBVA Perú\n"
            "3.        Interbank\n"
            "4.        Scotiabank Perú\n"
            "5.        Mibanco\n"
            "6.        Banco Interamericano de Finanzas\n"
            "7.        Banco Falabella Perú\n"
            "8.        Banco Pichincha"
        ),
        ranking_utilidades=(
            "1.        Banco de Crédito del Perú\n"
            "2.        Banco BBVA Perú\n"
            "3.        Interbank\n"
            "4.        Scotiabank Perú\n"
            "5.        Citibank\n"
            "6.        Mibanco\n"
            "7.        Banco Santander Perú\n"
            "8.        Banco Interamericano de Finanzas"
        ),
        competencia_futura="\nLigo\nNubank\nB89\niO (Credicorp)\nRevolut",
        retos_principales="",  # Se llenará con LLM en Fase 3
        tendencias="",          # Se llenará con LLM en Fase 3
        benchmark_global=(
            "- Monzo        Reino Unido\n"
            "- Nubank       Brasil\n"
            "- Revolut      Reino Unido\n"
            "- N26          Alemania\n"
            "- Chime        EE.UU."
        ),
        fuentes=(
            "1.  SBS (Estados Financieros Banca Multiple)\n"
            "https://www.sbs.gob.pe/app/stats_net/stats/EstadisticaBoletinEstadistico.aspx?p=1#"
        ),
    ),
    SectorAnalysis(
        nombre_sector="Seguros",
        prioridad=1.0,
        periodo="2024-H2",
        ranking_ventas=(
            "1. Rímac\n"
            "2. Pacífico Seguros\n"
            "3. Mapfre Perú\n"
            "4. La Positiva\n"
            "5. Interseguro\n"
            "6. Protecta\n"
            "7. Cardif"
        ),
        ranking_utilidades=(
            "1. Pacífico Seguros\n"
            "2. Rímac\n"
            "3. Interseguro\n"
            "4. La Positiva Vida\n"
            "5. Mapfre Perú\n"
            "6. La Positiva\n"
            "7. Cardif"
        ),
        competencia_futura=(
            "Betterfly Perú\n"
            "Seguro Simple\n"
            "Zuru Latam\n"
            "Mapsalud\n"
            "Insurama"
        ),
        retos_principales="",  # Se llenará con LLM en Fase 3
        tendencias="",          # Se llenará con LLM en Fase 3
        benchmark_global=(
            "1. Lemonade\n"
            "2. Next Insurance\n"
            "3. Ethos\n"
            "4. Bolttech\n"
            "5. Clearcover"
        ),
    ),
]


def get_sample_report_data() -> ReportData:
    """Retorna datos de ejemplo completos para generar el reporte."""
    return ReportData(
        sectors=SECTOR_LIST,
        financial_data=[BANCA_FINANCIAL, SEGUROS_FINANCIAL],
    )
