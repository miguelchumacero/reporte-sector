from fastapi import FastAPI, Query
from fastapi.responses import Response

from app.core.config import settings
from app.models.sector import ReportData, SectorAnalysis
from app.services.sector_data_service import fetch_all_financial_data
from app.templates.excel_template import ExcelTemplateBuilder

app = FastAPI(title=settings.app_name, debug=settings.debug)


@app.get("/health")
async def health():
    return {"status": "ok"}


@app.post("/v1/reports/generate")
async def generate_report(data: ReportData):
    """
    Genera el informe Excel en formato fijo a partir de los datos proporcionados.

    Endpoint de Fase 1: recibe el ReportData completo en el body.
    Útil para testing y para override manual de datos.
    """
    builder = ExcelTemplateBuilder()
    excel_bytes = builder.to_bytes(data)
    return Response(
        content=excel_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="reporte_sectores.xlsx"'},
    )


@app.post("/v1/reports/generate-from-sources")
async def generate_report_from_sources(
    sectors: list[str] | None = Query(default=None),
    years: list[int] = Query(default=[2022, 2023, 2024]),
):
    """
    Fase 2: obtiene datos reales de SBS y genera el informe Excel.

    Descarga XLS del Boletín Estadístico SBS para Banca y Seguros.
    Los sectores no regulados (Telecom, Belleza) usan datos de fixtures.
    Las columnas de análisis LLM (Retos, Tendencias) quedan vacías hasta Fase 3.

    Args:
        sectors: Sectores a incluir (ej. ["Banca", "Seguros"]).
                 Si se omite, incluye todos los disponibles.
        years: Años de datos financieros. Default: [2022, 2023, 2024].
    """
    financial_data = await fetch_all_financial_data(sectors, years)

    report_data = ReportData(
        sectors=[
            SectorAnalysis(nombre_sector=fd.sector_name)
            for fd in financial_data
        ],
        financial_data=financial_data,
    )

    excel_bytes = ExcelTemplateBuilder().to_bytes(report_data)
    return Response(
        content=excel_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="reporte_sectores.xlsx"'},
    )
