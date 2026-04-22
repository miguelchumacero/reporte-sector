"""
Fase 3 — Orquestador completo: datos SBS + análisis LLM + ReportData.

Flujo con LLM activo:
  1. fetch_all_financial_data()    → SectorFinancialData (Sheet 2, XLS SBS)
  2. build_sector_analyses()       → SectorAnalysis base (D/E Banca; F/I/E/G/H/M vacíos)
  3. _fetch_regulatory_pdfs()      → bytes de IESF-SBS y REF-BCRP + URLs reales
  4. create_pdf_cache()            → sube PDFs a la caché de Gemini (≈50% ahorro tokens)
  5. enrich_with_web_search()      → rellena F, I, E(Seguros) via Gemini Flash + grounding
  6. enrich_with_llm()             → rellena G/H via Gemini Pro + caché (o inline)
  7. delete_pdf_cache()            → limpia la caché de Gemini tras usarla
  8. Construye fuentes M dinámicamente desde URLs reales de IESF/REF
  9. Devuelve ReportData listo para ExcelTemplateBuilder

El paso 3-7 es opcional: si ``use_llm=False`` o si GOOGLE_API_KEY no está
configurada, las columnas F/I/E/G/H/M quedan vacías (comportamiento de Fase 2).

El parámetro ``progress_callback`` permite emitir eventos de progreso al frontend
via SSE durante una ejecución async (ver ``app/services/job_manager.py``).
"""

from __future__ import annotations

import asyncio
import logging
from collections.abc import Awaitable, Callable

import httpx

from app.models.sector import ReportData, SectorAnalysis, SectorFinancialData
from app.services.document_fetcher import (
    download_pdf,
    find_latest_bcrp_ref,
    find_latest_sbs_iesf,
)
from app.services.llm_analyzer import (
    SectorLLMOutput,
    analyze_sector,
    analyze_sector_web,
    create_pdf_cache,
    delete_pdf_cache,
)
from app.services.sector_data_service import (
    build_sector_analyses,
    fetch_all_financial_data,
)

# Tipo del callback de progreso: (step, message, pct) → awaitable
ProgressCb = Callable[[str, str, int], Awaitable[None]]

logger = logging.getLogger(__name__)

_PDF_MAGIC = b"%PDF"

# URLs del Boletín Estadístico SBS por sector
_SBS_STATS_URLS: dict[str, str] = {
    "Banca": (
        "https://www.sbs.gob.pe/app/stats_net/stats/"
        "EstadisticaBoletinEstadistico.aspx?p=1#"
    ),
    "Seguros": (
        "https://www.sbs.gob.pe/app/stats_net/stats/"
        "EstadisticaBoletinEstadistico.aspx?p=25#"
    ),
}


def _is_valid_pdf(data: bytes) -> bool:
    """Retorna True si los bytes parecen un PDF real (magic bytes %PDF)."""
    return data[:4] == _PDF_MAGIC


def _build_fuentes(
    sector_name: str,
    iesf_url: str | None = None,
    ref_url: str | None = None,
) -> str:
    """Construye la cadena de fuentes (columna M) con las URLs reales de los PDFs usados."""
    lines: list[str] = []
    idx = 1

    if iesf_url:
        lines.append(f"{idx}. SBS — IESF:\n{iesf_url}")
        idx += 1

    if ref_url:
        lines.append(f"{idx}. BCRP — REF:\n{ref_url}")
        idx += 1

    sbs_stats_url = _SBS_STATS_URLS.get(sector_name, _SBS_STATS_URLS["Banca"])
    sector_label = "B-2201" if sector_name == "Banca" else "S-342"
    lines.append(f"{idx}. SBS Boletín Estadístico ({sector_label}):\n{sbs_stats_url}")

    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Descarga de PDFs regulatorios
# ---------------------------------------------------------------------------


async def _fetch_regulatory_pdfs(
    semestre: str | None = None,
) -> tuple[list[tuple[str, bytes]], list[str]]:
    """Descarga los PDFs regulatorios (IESF-SBS y REF-BCRP) para el análisis LLM.

    Returns:
        Tupla ``(sources, urls)`` donde:
        - ``sources``: Lista de ``(nombre_legible, bytes_pdf)``.
        - ``urls``: Lista de URLs reales descargadas (para columna M).
        Ambas listas pueden estar vacías si los documentos no se encuentran.
    """
    sources: list[tuple[str, bytes]] = []
    urls: list[str] = []

    async with httpx.AsyncClient(
        timeout=httpx.Timeout(120.0, connect=15.0),
        follow_redirects=True,
    ) as client:
        # IESF — Informe de Estabilidad del Sistema Financiero (SBS)
        try:
            iesf_url = await find_latest_sbs_iesf(client, semestre=semestre)
            iesf_bytes = await download_pdf(iesf_url)
            if _is_valid_pdf(iesf_bytes):
                sources.append(("IESF-SBS.pdf", iesf_bytes))
                urls.append(iesf_url)
                logger.info("IESF descargado: %s (%d KB)", iesf_url, len(iesf_bytes) // 1024)
            else:
                logger.warning(
                    "IESF descargado pero no es un PDF válido (%s) — se omite.", iesf_url
                )
        except Exception as exc:
            logger.warning("No se pudo obtener IESF-SBS: %s", exc)

        # REF — Reporte de Estabilidad Financiera (BCRP)
        try:
            ref_url = await find_latest_bcrp_ref(client, semestre=semestre)
            ref_bytes = await download_pdf(ref_url)
            if _is_valid_pdf(ref_bytes):
                sources.append(("REF-BCRP.pdf", ref_bytes))
                urls.append(ref_url)
                logger.info("BCRP REF descargado: %s (%d KB)", ref_url, len(ref_bytes) // 1024)
            else:
                logger.warning(
                    "BCRP REF descargado pero no es un PDF válido (%s) — se omite.", ref_url
                )
        except Exception as exc:
            logger.warning("No se pudo obtener REF-BCRP: %s", exc)

    if not sources:
        logger.warning(
            "No se obtuvo ningún PDF regulatorio. "
            "Las columnas G/H quedarán sin análisis LLM."
        )

    return sources, urls


# ---------------------------------------------------------------------------
# Enriquecimiento web (F/I/E) — Gemini Flash + grounding
# ---------------------------------------------------------------------------


async def enrich_with_web_search(
    analyses: list[SectorAnalysis],
    *,
    progress_callback: ProgressCb | None = None,
) -> list[SectorAnalysis]:
    """Rellena competencia_futura, benchmark_global y ranking_utilidades (Seguros)
    via Gemini Flash con Google Search grounding.

    Procesa sectores en secuencia con una breve pausa entre ellos.
    Si el web search de un sector falla, se conserva el análisis base.

    Args:
        analyses: Lista de SectorAnalysis con F/I/E vacíos.
        progress_callback: Función async opcional ``(step, message, pct) → None``
            para emitir eventos de progreso al frontend vía SSE.

    Returns:
        Lista de SectorAnalysis con F/I/E rellenos donde fue posible.
    """
    # Distribuye los % entre 55 y 65 entre los sectores disponibles
    n = len(analyses)
    web_pcts = [55 + round(10 * i / max(n - 1, 1)) for i in range(n)]

    enriched: list[SectorAnalysis] = []
    for i, analysis in enumerate(analyses):
        if i > 0:
            await asyncio.sleep(5)  # breve pausa entre sectores

        if progress_callback:
            await progress_callback(
                f"llm_web_{analysis.nombre_sector.lower()}",
                f"Analizando {analysis.nombre_sector} — búsqueda web",
                web_pcts[i],
            )

        try:
            web_output = await analyze_sector_web(analysis.nombre_sector)

            update: dict = {
                "competencia_futura": web_output.competencia_futura,
                "benchmark_global": web_output.benchmark_global,
            }
            # ranking_utilidades solo se actualiza si web devolvió algo
            # (para Banca se deja el derivado del XLS)
            if web_output.ranking_utilidades:
                update["ranking_utilidades"] = web_output.ranking_utilidades

            enriched.append(analysis.model_copy(update=update))
            logger.info("Web search completado: %s", analysis.nombre_sector)
        except Exception as exc:
            logger.error(
                "Error en web search para '%s': %s — se usa análisis base.",
                analysis.nombre_sector,
                exc,
            )
            enriched.append(analysis)

    return enriched


# ---------------------------------------------------------------------------
# Enriquecimiento LLM (G/H) — Gemini Pro + PDFs
# ---------------------------------------------------------------------------


async def enrich_with_llm(
    analyses: list[SectorAnalysis],
    pdf_sources: list[tuple[str, bytes]],
    *,
    cached_content_name: str | None = None,
    progress_callback: ProgressCb | None = None,
) -> list[SectorAnalysis]:
    """Rellena retos_principales y tendencias en cada SectorAnalysis via Gemini Pro.

    Procesa los sectores en secuencia para no saturar la API de Gemini.
    Si el análisis de un sector falla, se conserva el análisis base (sin LLM).

    Args:
        analyses: Lista de SectorAnalysis con G/H vacíos.
        pdf_sources: PDFs regulatorios descargados (IESF + REF). Usados en modo
            inline cuando ``cached_content_name`` es None.
        cached_content_name: Nombre de caché Gemini. Si está disponible, los PDFs
            no se re-envían; solo se manda el prompt del sector (~50% tokens).
        progress_callback: Función async opcional ``(step, message, pct) → None``
            para emitir eventos de progreso al frontend vía SSE.

    Returns:
        Lista de SectorAnalysis con G/H rellenos donde fue posible.
    """
    if not pdf_sources and not cached_content_name:
        logger.warning("Sin PDFs de contexto: G/H quedarán vacíos para todos los sectores.")
        return analyses

    mode = "cache" if cached_content_name else "inline"
    logger.info("Análisis G/H modo: %s", mode)

    # Distribuye los % entre 68 y 82 entre los sectores disponibles
    n = len(analyses)
    pdf_pcts = [68 + round(14 * i / max(n - 1, 1)) for i in range(n)]

    enriched: list[SectorAnalysis] = []
    for i, analysis in enumerate(analyses):
        # Pausa entre sectores para no saturar la API con requests consecutivos grandes
        if i > 0:
            await asyncio.sleep(15)

        if progress_callback:
            await progress_callback(
                f"llm_pdf_{analysis.nombre_sector.lower()}",
                f"Analizando {analysis.nombre_sector} — documentos regulatorios",
                pdf_pcts[i],
            )

        try:
            llm_output: SectorLLMOutput = await analyze_sector(
                analysis.nombre_sector,
                pdf_sources,
                cached_content_name=cached_content_name,
            )
            enriched.append(
                analysis.model_copy(
                    update={
                        "retos_principales": llm_output.retos_principales,
                        "tendencias": llm_output.tendencias,
                        "notas": llm_output.resumen_ejecutivo,
                    }
                )
            )
            logger.info("LLM G/H completado: %s", analysis.nombre_sector)
        except Exception as exc:
            logger.error(
                "Error en análisis LLM para '%s': %s — se usa análisis base sin LLM.",
                analysis.nombre_sector,
                exc,
            )
            enriched.append(analysis)

    return enriched


# ---------------------------------------------------------------------------
# Entrypoint principal
# ---------------------------------------------------------------------------


async def generate_full_report(
    sectors: list[str] | None = None,
    years: list[int] | None = None,
    *,
    semestre: str | None = None,
    use_llm: bool = True,
    progress_callback: ProgressCb | None = None,
) -> ReportData:
    """Genera el ReportData completo con todos los datos financieros y análisis LLM.

    Combina los datos de Fase 2 (XLS SBS) con el análisis de Fase 3 (Gemini).

    Args:
        sectors:  Sectores a incluir. Si es None, incluye todos ("Banca", "Seguros").
        years:    Años de datos financieros. Si es None se deriva de ``semestre``.
        semestre: Semestre de análisis (ej. "2024-H2"). Controla qué edición del
                  IESF/REF se usa en LLM y qué periodo se muestra en la Sheet 1.
                  Si es None, se usa el último semestre publicado.
        use_llm:  Si True, enriquece F/I/E/G/H/M con Gemini (requiere GOOGLE_API_KEY).
                  Si False, devuelve datos con esas columnas vacías (equivalente a Fase 2).
        progress_callback: Función async ``(step, message, pct) → None`` para emitir
                  eventos de progreso al frontend vía SSE. Usado por los endpoints
                  async (/v1/reports/generate-async). Los endpoints síncronos lo dejan
                  en None y el reporte se genera sin emitir eventos.

    Returns:
        ``ReportData`` listo para ``ExcelTemplateBuilder``.
    """
    from app.core.config import get_latest_semester, semester_to_years, settings as _settings

    async def _cb(step: str, message: str, pct: int) -> None:
        if progress_callback is not None:
            await progress_callback(step, message, pct)

    await _cb("init", "Configurando parámetros", 5)

    # Resolver semestre y años de forma consistente en todo el flujo
    resolved_semestre = semestre or get_latest_semester()
    resolved_years    = years    or semester_to_years(resolved_semestre)

    # Fase 2: datos financieros del SBS
    await _cb("fetch_xls", "Descargando datos financieros SBS", 15)
    financial_data: list[SectorFinancialData] = await fetch_all_financial_data(
        sectors, resolved_years
    )
    await _cb("parse_xls", "Procesando datos financieros", 30)
    sector_analyses: list[SectorAnalysis] = build_sector_analyses(financial_data, resolved_semestre)

    # Fase 3: enriquecimiento LLM
    if use_llm:
        logger.info(
            "Iniciando análisis LLM (Pro: %s, Flash: %s)…",
            _settings.gemini_pro_model,
            _settings.gemini_model,
        )

        # Descargar PDFs y obtener URLs reales para columna M
        await _cb("fetch_pdfs", "Descargando PDFs regulatorios", 42)
        pdf_sources, pdf_urls = await _fetch_regulatory_pdfs(semestre=resolved_semestre)

        # Extraer URL de IESF (primera) y REF (segunda) si están disponibles
        iesf_url = pdf_urls[0] if len(pdf_urls) > 0 else None
        ref_url = pdf_urls[1] if len(pdf_urls) > 1 else None

        # Construir fuentes M para cada sector (dinámico desde URLs reales)
        sector_analyses = [
            a.model_copy(
                update={"fuentes": _build_fuentes(a.nombre_sector, iesf_url, ref_url)}
            )
            for a in sector_analyses
        ]

        # Intentar crear caché de contexto para los PDFs (≈50% ahorro en tokens de PDF)
        # Si falla (modelo no compatible, PDFs muy pequeños), se usa inline como fallback
        await _cb("cache_pdfs", "Preparando caché de documentos IA", 50)
        cache_name: str | None = await create_pdf_cache(pdf_sources)
        if cache_name:
            logger.info("Usando context cache para análisis G/H: %s", cache_name)
        else:
            logger.info("Context cache no disponible; usando PDFs inline.")

        try:
            # Enriquecimiento web (F/I/E) y de documentos (G/H) en secuencia
            sector_analyses = await enrich_with_web_search(
                sector_analyses, progress_callback=progress_callback
            )
            sector_analyses = await enrich_with_llm(
                sector_analyses,
                pdf_sources,
                cached_content_name=cache_name,
                progress_callback=progress_callback,
            )
        finally:
            # Siempre limpiar la caché de Gemini, incluso si hubo error
            if cache_name:
                await delete_pdf_cache(cache_name)

    else:
        logger.info("use_llm=False: columnas F/I/E/G/H/M vacías (modo Fase 2).")

    await _cb("build_excel", "Generando Excel", 92)

    return ReportData(
        sectors=sector_analyses,
        financial_data=financial_data,
    )


def _gemini_model_name() -> str:
    """Retorna el nombre del modelo Gemini Pro configurado (para logging)."""
    from app.core.config import settings

    return settings.gemini_pro_model
