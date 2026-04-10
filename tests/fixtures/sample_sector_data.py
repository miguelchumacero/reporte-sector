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
    left_unit="Valor nominal (Miles Soles)",
    right_unit="Valor nominal (Miles Soles)",
    right_table_label="Utilidad previa a impuestos",
    source_url="https://www.sbs.gob.pe/app/stats_net/stats/EstadisticaBoletinEstadistico.aspx?p=1#",
    revenue_table=[
        FinancialEntry(name="Banco de Crédito del Perú", year_2022=11925049.0, year_2023=14973314.0, year_2024=16000662.08),
        FinancialEntry(name="Banco BBVA Perú",           year_2022=6700144.0,  year_2023=8376749.0,  year_2024=8941858.0),
        FinancialEntry(name="Interbank",                 year_2022=5091063.0,  year_2023=6368524.0,  year_2024=6400054.0),
        FinancialEntry(name="Scotiabank Perú",           year_2022=5251139.0,  year_2023=5670495.0,  year_2024=5465611.0),
        FinancialEntry(name="Mibanco",                   year_2022=2807567.0,  year_2023=3152224.0,  year_2024=3146846.0),
        FinancialEntry(name="Banco Interamericano de Finanzas", year_2022=1129267.0, year_2023=1548068.0, year_2024=1697660.0),
        FinancialEntry(name="Banco Falabella Perú",      year_2022=1036954.0,  year_2023=1223460.0,  year_2024=1210101.0),
        FinancialEntry(name="Banco Pichincha",           year_2022=1058726.0,  year_2023=1182324.0,  year_2024=1062481.0),
    ],
    profit_or_share_table=[
        FinancialEntry(name="Banco de Crédito del Perú", year_2022=5998332.0, year_2023=6173887.0, year_2024=6939815.0),
        FinancialEntry(name="Banco BBVA Perú",           year_2022=2646284.0, year_2023=2420131.0, year_2024=2418492.0),
        FinancialEntry(name="Interbank",                 year_2022=1490558.0, year_2023=1126523.0, year_2024=1156769.0),
        FinancialEntry(name="Scotiabank Perú",           year_2022=1901218.0, year_2023=1011389.0, year_2024=1138189.0),
        FinancialEntry(name="Citibank",                  year_2022=331999.0,  year_2023=534854.0,  year_2024=561388.0),
        FinancialEntry(name="Mibanco",                   year_2022=593616.0,  year_2023=274884.0,  year_2024=398952.0),
        FinancialEntry(name="Banco Santander Perú",      year_2022=239126.0,  year_2023=297140.0,  year_2024=310449.0),
        FinancialEntry(name="Banco Interamericano de Finanzas", year_2022=227170.0, year_2023=228135.0, year_2024=231382.0),
    ],
)

SEGUROS_FINANCIAL = SectorFinancialData(
    sector_name="Seguros",
    left_unit="Soles",
    right_unit="Participación de Mercado",
    right_table_label="Participación de Mercado",
    source_url="https://www.sbs.gob.pe/app/stats_net/stats/EstadisticaBoletinEstadistico.aspx?p=25#",
    revenue_table=[
        FinancialEntry(name="Rimac",           year_2022=5556372.0, year_2023=5949702.0, year_2024=6208642.0),
        FinancialEntry(name="Pacífico Seguros", year_2022=4444905.0, year_2023=4910639.0, year_2024=5373255.0),
        FinancialEntry(name="Mapfre Perú",     year_2022=2570126.0, year_2023=2789754.0, year_2024=2892984.0),
        FinancialEntry(name="La Positiva",     year_2022=2282087.0, year_2023=2651379.0, year_2024=2875084.0),
        FinancialEntry(name="Interseguro",     year_2022=1208531.0, year_2023=1144028.0, year_2024=1352675.0),
        FinancialEntry(name="Protecta",        year_2022=594149.0,  year_2023=544717.0,  year_2024=682252.0),
        FinancialEntry(name="Cardif",          year_2022=607784.0,  year_2023=652961.0,  year_2024=579675.0),
    ],
    profit_or_share_table=[
        FinancialEntry(name="Rimac",           year_2022=0.3054, year_2023=0.2936, year_2024=0.2798),
        FinancialEntry(name="Pacífico Seguros", year_2022=0.2442, year_2023=0.2423, year_2024=0.2422),
        FinancialEntry(name="Mapfre Perú",     year_2022=0.1111, year_2023=0.1377, year_2024=0.1304),
        FinancialEntry(name="La Positiva",     year_2022=0.1254, year_2023=0.1308, year_2024=0.1296),
        FinancialEntry(name="Interseguro",     year_2022=0.0664, year_2023=0.0565, year_2024=0.0610),
        FinancialEntry(name="Protecta",        year_2022=0.0326, year_2023=0.0269, year_2024=0.0308),
        FinancialEntry(name="Ohio National Vida", year_2022=0.0180, year_2023=0.0198, year_2024=0.0269),
        FinancialEntry(name="Cardif",          year_2022=0.0334, year_2023=0.0322, year_2024=0.0261),
    ],
    market_total={"2022": 18198840.0, "2023": 20265843.0, "2024": 22186102.0},
)

TELECOM_FINANCIAL = SectorFinancialData(
    sector_name="Telecomunicaciones",
    left_unit="Valor nominal (Miles Soles)",
    right_unit="Valor nominal (Miles Soles)",
    right_table_label="Utilidad previa a impuestos",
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

BELLEZA_FINANCIAL = SectorFinancialData(
    sector_name="Belleza",
    left_unit="Ingresos anuales (ventas netas)",
    right_unit="Participación de mercado",
    right_table_label="Participación de mercado",
    revenue_table=[
        FinancialEntry(name="Belcorp",   year_2022=1100000.0, year_2023=1150000.0, year_2024=1250000.0),
        FinancialEntry(name="Yanbal",    year_2022=900000.0,  year_2023=1080000.0, year_2024=1200000.0),
        FinancialEntry(name="Natura",    year_2022=800000.0,  year_2023=750000.0,  year_2024=900000.0),
        FinancialEntry(name="Oriflame",  year_2022=300000.0,  year_2023=320000.0,  year_2024=350000.0),
    ],
    profit_or_share_table=[
        FinancialEntry(name="Belcorp",  year_2022=0.130, year_2023=0.131, year_2024=0.134),
        FinancialEntry(name="Yanbal",   year_2022=0.112, year_2023=0.123, year_2024=0.130),
        FinancialEntry(name="Natura",   year_2022=0.100, year_2023=0.085, year_2024=0.095),
        FinancialEntry(name="Oriflame", year_2022=0.036, year_2023=0.036, year_2024=0.036),
    ],
)

# ---------------------------------------------------------------------------
# Sector analysis — Sheet 1
# ---------------------------------------------------------------------------

SECTOR_LIST = [
    SectorAnalysis(
        nombre_sector="Banca",
        prioridad=1.0,
        periodo="2025-03-13",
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
        periodo="1Q 2025",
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
        retos_principales=(
            "Crosseling de Seguros: Llevar a los clientes de seguros commodity a otros seguros\n"
            "Innovación tecnológica: Integrar tecnología en la evaluación de riesgos y experiencia del cliente\n"
            "Expansión de la cultura aseguradora en el Perú"
        ),
        tendencias=(
            "Digitalización de servicios: Adopción de plataformas digitales para la venta y gestión de pólizas\n"
            "Uso de IA en evaluación de riesgos y detección de fraudes\n"
            "Microseguros para segmentos no bancarizados"
        ),
        benchmark_global=(
            "1. Lemonade\n"
            "2. Next Insurance\n"
            "3. Ethos\n"
            "4. Bolttech\n"
            "5. Clearcover"
        ),
    ),
    SectorAnalysis(
        nombre_sector="Telecomunicaciones",
        prioridad=1.0,
        periodo="4Q 2025",
        ranking_ventas="1.- Claro\n2.-Telefonica\n3.-Entel\n4.-Viettel\n5.-WIN\n6.-WOW",
        ranking_utilidades="1.- Claro\n2.-Entel\n3.- Bitel\n4.- WIN\n5.- WOW\n6.- GIT",
        competencia_futura="1.- WIN\n2.- WOW\n3.- Starlink\n4.-GIT\n5.- Telecom",
        retos_principales=(
            "Alta Competencia y Guerra de Precios: Las operadoras están en constante batalla por captar clientes\n"
            "Expansión de infraestructura a zonas rurales\n"
            "Cumplimiento regulatorio ante OSIPTEL"
        ),
        tendencias=(
            "Consolidación del Internet de Fibra Óptica: Empresas como WIN y WOW están expandiendo sus redes\n"
            "Despliegue de 5G en Lima Metropolitana\n"
            "Convergencia de servicios (TV, internet, telefonía)"
        ),
        benchmark_global=(
            "AT&T (EE.UU.)\n"
            "Verizon (EE.UU.)\n"
            "China Mobile (China)\n"
            "Vodafone (Europa)\n"
            "Deutsche Telekom (Alemania)"
        ),
    ),
    SectorAnalysis(
        nombre_sector="Retail PE",
        prioridad=1.0,
        periodo="1Q 2025",
        ranking_ventas=(
            "1. Supermercados Peruanos: Plaza Vea, Vivanda, Makro, Mass, Economax\n"
            "2. Hipermercados Tottus: Tottus e Hiperbodega Precio Uno\n"
            "3. Cencosud (Wong, Metro)\n"
            "4. Grupo Falabella\n"
            "5. Ripley"
        ),
        ranking_utilidades=(
            "1. Supermercados Peruanos\n"
            "2. Hipermercados Tottus\n"
            "3. Cencosud\n"
            "4. Grupo Falabella\n"
            "5. Ripley"
        ),
        competencia_futura="1. Jústo | Freshmart\n2. JOKR\n3. Delivery Market: Rappi & PedidosYA",
        retos_principales=(
            "1. Crecimiento de formatos de proximidad y digitalización\n"
            "2. Presión en márgenes por inflación y costos logísticos\n"
            "3. Fidelización del cliente omnicanal"
        ),
        tendencias=(
            "- Omnicanalidad y digitalización del negocio\n"
            "- Expansión del e-commerce en provincias\n"
            "- Dark stores y entregas en menos de 30 minutos"
        ),
        benchmark_global="1. Walmart\n2. Amazon\n3. Costco",
    ),
    SectorAnalysis(
        nombre_sector="Belleza",
        prioridad=1.0,
        periodo="1Q 2025",
        ranking_ventas="1. Belcorp\n2. Yanbal\n3. Natura",
        ranking_utilidades="1. Belcorp\n2. Yanbal\n3. Natura",
        competencia_futura="1. Oriflame\n2. Fuxion\n3. Hinode",
        retos_principales=(
            "1. Adaptación del modelo de venta directa ante consumidores más digitales\n"
            "2. Diversificación hacia canales retail y e-commerce\n"
            "3. Sostenibilidad y productos eco-friendly"
        ),
        tendencias=(
            "- Digitalización de la belleza: uso de realidad aumentada\n"
            "- Redes sociales e influencers como canal de ventas\n"
            "- Demand de cosméticos naturales y orgánicos"
        ),
        benchmark_global="1. L'Oréal\n2. Unilever Beauty\n3. Estée Lauder\n4. Shiseido\n5. Coty",
    ),
    SectorAnalysis(
        nombre_sector="Consumo Masivo",
        prioridad=2.0,
        tendencias=(
            "1. Las ventas online tendrán un crecimiento anual promedio de 19% para el 2025 en la región latinoamericana\n"
            "2. Premiumización de productos en canales modernos"
        ),
    ),
    SectorAnalysis(
        nombre_sector="Laboratorios",
        prioridad=2.0,
        tendencias=(
            "1. La Inteligencia Artificial (IA) y Big Data serán las dos tecnologías de mayor impacto dentro de la "
            "industria farmacéutica\n"
            "2. Expansión de telemedicina y farmacias digitales"
        ),
    ),
    SectorAnalysis(
        nombre_sector="Educación",
        prioridad=3.0,
        periodo="1Q 2025",
        ranking_ventas=(
            "1. Corporación Educativa USIL\n"
            "2. Universidad de Lima\n"
            "3. Universidad César Vallejo (UCV)\n"
            "4. Universidad Tecnológica del Perú"
        ),
        ranking_utilidades=(
            "1. Corporación Educativa USIL\n"
            "2. Universidad de Lima\n"
            "3. Universidad César Vallejo (UCV)\n"
            "4. Universidad Tecnológica del Perú"
        ),
        competencia_futura="1. Crehana\n2. uDocz\n3. Crack The Code\n4. Musa\n5. Ipluton",
        retos_principales=(
            "1. Actualización constante del currículo para la incorporación de nuevas tecnologías\n"
            "2. Brecha digital entre Lima y provincias\n"
            "3. Acreditación y calidad educativa ante SUNEDU"
        ),
        tendencias=(
            "1. Enseñanza estratificada vía desarrollo de campus virtual en la nube\n"
            "2. Micro-credenciales y formación continua\n"
            "3. IA generativa en personalización del aprendizaje"
        ),
        benchmark_global="1. Cognita\n2. Nord Anglia Education\n3. GEMS Education\n4. Pearson\n5. Kaplan, Inc",
    ),
]


def get_sample_report_data() -> ReportData:
    """Retorna datos de ejemplo completos para generar el reporte."""
    return ReportData(
        sectors=SECTOR_LIST,
        financial_data=[
            BANCA_FINANCIAL,
            SEGUROS_FINANCIAL,
            TELECOM_FINANCIAL,
            BELLEZA_FINANCIAL,
        ],
    )
