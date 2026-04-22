import asyncio
import logging

from fastapi import FastAPI, HTTPException, Query
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response, StreamingResponse

from app.core.config import get_latest_semester, semester_to_years, settings
from app.models.job import AsyncJobResponse, JobStatus, JobStatusResponse
from app.models.sector import ReportData
from app.services.drive_uploader import upload_report_to_drive
from app.services.excel_builder import build_enriched_excel
from app.services.job_manager import job_manager
from app.services.report_generator import generate_full_report
from app.services.sector_data_service import (
    build_sector_analyses,
    fetch_all_financial_data,
)
from app.templates.excel_template import ExcelTemplateBuilder

logger = logging.getLogger(__name__)

app = FastAPI(title=settings.app_name, debug=settings.debug)

# CORS — necesario para que el frontend pueda conectarse desde otro origen
# Ajustar allow_origins en producción (reemplazar "*" por el dominio del frontend)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
)


# ---------------------------------------------------------------------------
# Health check
# ---------------------------------------------------------------------------


@app.get("/health")
async def health():
    return {"status": "ok"}


# ---------------------------------------------------------------------------
# Fase 1 — Generación directa desde ReportData
# ---------------------------------------------------------------------------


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


# ---------------------------------------------------------------------------
# Fases 2+3 — Generación síncrona (bloquea hasta completar)
# ---------------------------------------------------------------------------


@app.post("/v1/reports/generate-from-sources")
async def generate_report_from_sources(
    sectors: list[str] | None = Query(default=None),
    semestre: str | None = Query(
        default=None,
        description=(
            "Semestre de análisis. Formato: 'YYYY-H1' (mayo) o 'YYYY-H2' (noviembre). "
            "Ejemplo: '2024-H2'. Si se omite, se usa el último semestre publicado. "
            "Determina los 3 años del Excel y la edición del IESF/REF para el LLM."
        ),
    ),
    use_llm: bool = Query(
        default=True,
        description=(
            "Si True (default), enriquece columnas F/I/E/G/H con análisis Gemini "
            "(requiere GOOGLE_API_KEY). Si False, devuelve el reporte con esas columnas vacías."
        ),
    ),
):
    """
    Genera el informe Excel completo descargando datos reales del SBS y,
    opcionalmente, enriqueciendo el análisis cualitativo con Gemini (Fase 3).

    **Nota:** Este endpoint bloquea la conexión HTTP durante toda la generación
    (~90-180s con LLM). Para reportes con seguimiento de progreso en tiempo real,
    usar el endpoint asíncrono ``POST /v1/reports/generate-async``.

    Sheet 2 — tablas financieras: datos de SBS B-2201 (Banca) y S-342 (Seguros).
    Sheet 1 — análisis cualitativo:
      - Columnas D/E (rankings): derivados automáticamente de los datos financieros.
      - Columnas F/I (competencia, benchmark): Gemini Flash + Google Search.
      - Columnas G/H (retos, tendencias): Gemini Pro + PDFs regulatorios.
      - Columna M (fuentes): URLs reales de los PDFs descargados.
    """
    sem = semestre or get_latest_semester()
    years = semester_to_years(sem)
    report_data = await generate_full_report(sectors, years, semestre=sem, use_llm=use_llm)
    excel_bytes = build_enriched_excel(report_data)

    response_headers = {
        "Content-Disposition": 'attachment; filename="reporte_sectores.xlsx"',
    }
    drive_result = await upload_report_to_drive(excel_bytes, sem)
    if drive_result:
        response_headers["X-Drive-File-Url"] = drive_result[0]
        response_headers["X-Drive-Folder-Url"] = drive_result[1]

    return Response(
        content=excel_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers=response_headers,
    )


# ---------------------------------------------------------------------------
# Fases 2+3 — Generación asíncrona con progreso SSE (para frontend)
# ---------------------------------------------------------------------------


async def _run_report_job(
    job_id: str,
    sectors: list[str] | None,
    years: list[int],
    semestre: str,
    use_llm: bool,
) -> None:
    """Tarea de fondo: ejecuta el pipeline completo y almacena el resultado en el job."""
    try:
        async def _progress(step: str, message: str, pct: int) -> None:
            await job_manager.update_progress(job_id, step, message, pct)

        report_data = await generate_full_report(
            sectors,
            years,
            semestre=semestre,
            use_llm=use_llm,
            progress_callback=_progress,
        )
        excel_bytes = build_enriched_excel(report_data)

        # Subir a Drive ANTES de mark_done para que Cloud Run no termine la instancia
        drive_result = await upload_report_to_drive(excel_bytes, semestre)
        drive_file_url = drive_folder_url = None
        if drive_result:
            drive_file_url, drive_folder_url = drive_result

        await job_manager.mark_done(job_id, excel_bytes)
        if drive_file_url:
            job_manager.set_drive_info(job_id, drive_file_url, drive_folder_url)
    except Exception as exc:
        logger.error("Job %s falló: %s", job_id, exc, exc_info=True)
        await job_manager.mark_failed(job_id, str(exc))


@app.post("/v1/reports/generate-async", response_model=AsyncJobResponse)
async def generate_report_async(
    sectors: list[str] | None = Query(default=None),
    semestre: str | None = Query(default=None),
    use_llm: bool = Query(default=True),
) -> AsyncJobResponse:
    """
    Inicia la generación del reporte en segundo plano y retorna inmediatamente
    con un ``job_id`` para hacer seguimiento del progreso.

    Flujo recomendado para el frontend:
    1. ``POST /v1/reports/generate-async`` → recibir ``job_id`` + URLs
    2. Conectar al SSE: ``GET /v1/reports/{job_id}/events`` → stream de progreso
    3. Cuando el evento ``step="done"`` llega → descargar el reporte
    4. ``GET /v1/reports/{job_id}/download`` → archivo .xlsx

    También se puede usar ``GET /v1/reports/{job_id}/status`` para polling
    en lugar de SSE.
    """
    sem = semestre or get_latest_semester()
    years = semester_to_years(sem)
    job_id = job_manager.create_job()

    # Lanzar la tarea sin esperar — se ejecuta en el mismo event loop de FastAPI
    asyncio.create_task(
        _run_report_job(job_id, sectors, years, sem, use_llm),
        name=f"report-job-{job_id}",
    )

    base_url = f"/v1/reports/{job_id}"
    return AsyncJobResponse(
        job_id=job_id,
        status_url=f"{base_url}/status",
        events_url=f"{base_url}/events",
        download_url=f"{base_url}/download",
    )


@app.get("/v1/reports/{job_id}/status", response_model=JobStatusResponse)
async def get_job_status(job_id: str) -> JobStatusResponse:
    """
    Retorna el estado actual del job: pendiente, en proceso, completado o fallido.

    Útil para polling cuando SSE no está disponible.
    """
    state = job_manager.get_state(job_id)
    if state is None:
        raise HTTPException(status_code=404, detail="Job no encontrado o expirado")
    return JobStatusResponse(
        job_id=state.job_id,
        status=state.status,
        current_step=state.current_step,
        current_message=state.current_message,
        progress=state.progress,
        created_at=state.created_at,
        updated_at=state.updated_at,
        error=state.error,
        drive_file_url=state.drive_file_url,
        drive_folder_url=state.drive_folder_url,
    )


@app.get("/v1/reports/{job_id}/events")
async def get_job_events(job_id: str):
    """
    Stream SSE (Server-Sent Events) con los eventos de progreso del job.

    Cada evento es un JSON con los campos:
    ``{step, message, progress, timestamp}``

    Pasos posibles: ``init``, ``fetch_xls``, ``parse_xls``, ``fetch_pdfs``,
    ``cache_pdfs``, ``llm_web_banca``, ``llm_web_seguros``, ``llm_pdf_banca``,
    ``llm_pdf_seguros``, ``build_excel``, ``done``, ``failed``.

    El stream se cierra automáticamente al recibir ``step="done"`` o ``step="failed"``.
    Reconectarse es seguro: todos los eventos pasados se replican al reconectar.
    """
    state = job_manager.get_state(job_id)
    if state is None:
        raise HTTPException(status_code=404, detail="Job no encontrado o expirado")

    async def event_generator():
        sent = 0  # índice del próximo evento a enviar del historial
        try:
            while True:
                history = job_manager.get_history(job_id)
                # Enviar eventos pendientes del historial
                while sent < len(history):
                    event = history[sent]
                    yield f"data: {event.model_dump_json()}\n\n"
                    sent += 1

                # Si el job ya terminó y enviamos todos los eventos, cerrar el stream
                current = job_manager.get_state(job_id)
                if current is not None and current.status in (
                    JobStatus.DONE,
                    JobStatus.FAILED,
                ):
                    break

                # Esperar antes de verificar nuevos eventos (polling ligero)
                await asyncio.sleep(0.5)
        except asyncio.CancelledError:
            # El cliente se desconectó — terminar el generador limpiamente
            pass

    return StreamingResponse(
        event_generator(),
        media_type="text/event-stream",
        headers={
            "Cache-Control": "no-cache",
            "Connection": "keep-alive",
            "X-Accel-Buffering": "no",  # desactiva buffering en nginx
        },
    )


@app.get("/v1/reports/{job_id}/download")
async def download_job_result(job_id: str):
    """
    Descarga el Excel generado por el job una vez completado.

    Retorna 202 si el job aún está en proceso, 422 si falló, 200 con el
    archivo si está listo.
    """
    state = job_manager.get_state(job_id)
    if state is None:
        raise HTTPException(status_code=404, detail="Job no encontrado o expirado")
    if state.status == JobStatus.FAILED:
        raise HTTPException(
            status_code=422, detail=state.error or "El job falló sin mensaje de error"
        )
    if state.status != JobStatus.DONE:
        raise HTTPException(status_code=202, detail="El job aún no ha completado")

    result = job_manager.get_result(job_id)
    if result is None:
        raise HTTPException(status_code=500, detail="Resultado no encontrado")

    return Response(
        content=result,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f'attachment; filename="reporte_{job_id[:8]}.xlsx"'
        },
    )
