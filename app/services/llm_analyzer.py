"""
Fase 3 — Análisis sectorial con Gemini.

Responsabilidades:
- Columnas G/H: Gemini Pro analiza PDFs regulatorios (IESF-SBS + REF-BCRP) y extrae
  retos_principales y tendencias con structured output.
- Columnas F/I/E(Seguros): Gemini Flash con Google Search grounding obtiene
  competencia_futura, benchmark_global y ranking_utilidades actualizados de la web.

Optimización de tokens (Context Caching):
  Los PDFs (especialmente el IESF ~500K tokens) se suben una sola vez a la caché de
  Gemini y se reutilizan para ambos sectores (Banca + Seguros). Esto reduce ~50% el
  consumo de tokens de PDF respecto a enviarlo inline en cada llamada.
  Si la caché no está disponible (modelo no compatible, PDFs muy pequeños, error de
  API), se vuelve automáticamente al modo inline sin interrumpir el flujo.

Funciones públicas:
  ``analyze_sector``      → SectorLLMOutput   (G/H desde PDFs, Pro model)
  ``analyze_sector_web``  → SectorWebOutput   (F/I/E desde web search, Flash model)
  ``create_pdf_cache``    → str | None        (nombre de caché Gemini; None si falla)
  ``delete_pdf_cache``    → None              (limpieza post-análisis)
"""

from __future__ import annotations

import asyncio
import logging
import re

from pydantic import BaseModel

from app.core.config import settings

logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Output schemas
# ---------------------------------------------------------------------------


class SectorLLMOutput(BaseModel):
    """Structured output del análisis LLM para un sector (columnas G, H y J)."""

    retos_principales: str
    """3-5 retos, cada uno en dos líneas: título (máx 12 palabras) + elaboración breve indentada.
    Ej:
    '1. Morosidad creciente en créditos de consumo presiona márgenes\n   → Ratio de mora subió al 4.2%, afectando rentabilidad del sistema.\n2. ...'"""

    tendencias: str
    """3-5 tendencias, cada una en dos líneas: título numerado (máx 12 palabras) + elaboración breve indentada.
    Ej:
    '1. Inteligencia artificial en evaluación crediticia y atención al cliente\n   → Bancos líderes ya despliegan modelos predictivos para scoring y cobranza.\n2. ...'"""

    resumen_ejecutivo: str
    """2-3 frases que sintetizan los hallazgos clave del sector: reto más crítico,
    tendencia dominante y perspectiva general. Máx 60 palabras en total."""


class SectorWebOutput(BaseModel):
    """Output del análisis web (Google Search grounding) para un sector."""

    competencia_futura: str = ""
    """Columna F — startups/fintechs/insurtechs compitiendo en Perú (2024-2025)."""

    benchmark_global: str = ""
    """Columna I — referentes globales del sector (fuera de Perú)."""

    ranking_utilidades: str = ""
    """Columna E — ranking de utilidades (solo Seguros; vacío para Banca)."""


# ---------------------------------------------------------------------------
# Prompts — documento-based (G/H) — Gemini Pro
# ---------------------------------------------------------------------------

_SYSTEM_PROMPT = (
    "Eres analista de inteligencia comercial para Neo, consultora peruana. "
    "Tu tarea es extraer puntos concisos de informes regulatorios para ejecutivos. "
    "REGLAS ESTRICTAS: "
    "· Responde en español. "
    "· Cada ítem tiene DOS líneas: (1) título de máx 12 palabras; "
    "(2) elaboración breve de máx 15 palabras comenzando con '   → '. "
    "· Sin comillas dentro del texto. "
    "· Basa cada punto exclusivamente en los documentos proporcionados; no inventes datos."
)

_SECTOR_PROMPTS: dict[str, str] = {
    "Banca": (
        "Basándote SOLO en los documentos adjuntos (IESF-SBS y REF-BCRP), "
        "extrae para el sector BANCARIO peruano:\n\n"
        "retos_principales: 3-5 retos actuales específicos. "
        "Cada reto ocupa DOS líneas: la primera es el título numerado (máx 12 palabras); "
        "la segunda es una elaboración breve que empieza con '   → ' (máx 15 palabras, indentada). "
        "Ejemplo de formato (no lo copies, usa datos reales del documento):\n"
        "\"1. Morosidad en créditos de consumo presiona márgenes financieros\n"
        "   → Ratio de mora subió al 4.2%, impactando rentabilidad del sistema.\n"
        "2. Ciberseguridad ante mayor digitalización de operaciones bancarias\n"
        "   → Incremento de ataques requiere inversión continua en infraestructura segura.\n"
        "3. Inclusión financiera limitada en zonas rurales con baja penetración\n"
        "   → Solo 35% de adultos rurales accede a servicios bancarios formales.\"\n\n"
        "tendencias: 3-5 tendencias que transforman la banca peruana. "
        "Cada tendencia ocupa DOS líneas: la primera es el título numerado (máx 12 palabras); "
        "la segunda empieza con '   → ' (máx 15 palabras). "
        "Ejemplo de formato (no lo copies, usa datos reales del documento):\n"
        "\"1. Inteligencia artificial en evaluación crediticia y atención al cliente\n"
        "   → Modelos predictivos reducen tiempos de aprobación y mejoran scoring.\n"
        "2. Expansión de canales digitales y reducción de agencias físicas\n"
        "   → Transacciones móviles crecieron 40% en el último año.\n"
        "3. Open banking e interoperabilidad entre entidades financieras\n"
        "   → Regulación SBS impulsa APIs abiertas para portabilidad de datos.\"\n\n"
        "resumen_ejecutivo: 2-3 frases que sintetizan el panorama del sector bancario peruano: "
        "el reto más crítico, la tendencia dominante y perspectiva general. Máx 60 palabras."
    ),
    "Seguros": (
        "Basándote SOLO en los documentos adjuntos (IESF-SBS y REF-BCRP), "
        "extrae para el sector ASEGURADOR peruano:\n\n"
        "retos_principales: 3-5 retos actuales específicos. "
        "Cada reto ocupa DOS líneas: la primera es el título numerado (máx 12 palabras); "
        "la segunda es una elaboración breve que empieza con '   → ' (máx 15 palabras, indentada). "
        "Ejemplo de formato (no lo copies, usa datos reales del documento):\n"
        "\"1. Baja penetración de seguros en segmentos informales y rurales\n"
        "   → Menos del 3% del PBI en primas, muy por debajo del promedio regional.\n"
        "2. Competencia de insurtechs con productos más accesibles y digitales\n"
        "   → Nuevos entrantes ofrecen microseguros sin fricción vía apps móviles.\n"
        "3. Gestión de riesgos climáticos en portafolios de seguros agrícolas\n"
        "   → Fenómenos como El Niño elevan siniestralidad y presionan reservas.\"\n\n"
        "tendencias: 3-5 tendencias que transforman el sector asegurador peruano. "
        "Cada tendencia ocupa DOS líneas: la primera es el título numerado (máx 12 palabras); "
        "la segunda empieza con '   → ' (máx 15 palabras). "
        "Ejemplo de formato (no lo copies, usa datos reales del documento):\n"
        "\"1. Microseguros digitales para segmentos no bancarizados de la población\n"
        "   → Productos desde S/1 al mes amplían acceso a protección financiera.\n"
        "2. Big data para pricing personalizado y detección temprana de fraude\n"
        "   → Aseguradoras líderes reducen ratio de siniestralidad con analítica avanzada.\n"
        "3. Seguros embebidos en plataformas de e-commerce y fintech peruanas\n"
        "   → Integración en el punto de venta digital aumenta conversión y penetración.\"\n\n"
        "resumen_ejecutivo: 2-3 frases que sintetizan el panorama del sector asegurador peruano: "
        "el reto más crítico, la tendencia dominante y perspectiva general. Máx 60 palabras."
    ),
}

# ---------------------------------------------------------------------------
# Prompts — web search (F/I/E) — Gemini Flash con grounding
# ---------------------------------------------------------------------------

_WEB_SYSTEM_PROMPT = (
    "Eres analista de mercado especializado en el sector financiero peruano. "
    "Usa Google Search para obtener información actualizada (2024-2025). "
    "Responde en español. Sé conciso y directo."
)

_SECTOR_WEB_PROMPTS: dict[str, str] = {
    "Banca": (
        "Busca en internet información actualizada (2024-2025) sobre el sector bancario peruano "
        "y responde EXACTAMENTE en este formato, con los encabezados de sección:\n\n"
        "### COMPETENCIA_FUTURA\n"
        "[Lista de 5-7 fintechs y neobancos que compiten o amenazan al sector bancario "
        "tradicional en Perú. Solo nombres de empresas, uno por línea, sin numeración.]\n\n"
        "### BENCHMARK_GLOBAL\n"
        "[5 bancos digitales o neobancos líderes a nivel global (fuera de Perú) que sirven "
        "como referente de innovación. Formato: '- NombreEmpresa     País', uno por línea.]\n\n"
        "Ejemplo de formato de respuesta (no copies estos datos, busca los reales):\n"
        "### COMPETENCIA_FUTURA\n"
        "Ligo\n"
        "Nubank\n"
        "B89\n\n"
        "### BENCHMARK_GLOBAL\n"
        "- Monzo     Reino Unido\n"
        "- Nubank    Brasil\n"
    ),
    "Seguros": (
        "Busca en internet información actualizada (2024-2025) sobre el sector asegurador peruano "
        "y responde EXACTAMENTE en este formato, con los encabezados de sección:\n\n"
        "### COMPETENCIA_FUTURA\n"
        "[Lista de 5-7 insurtechs y startups que compiten o amenazan al sector asegurador "
        "tradicional en Perú. Solo nombres de empresas, uno por línea, sin numeración.]\n\n"
        "### BENCHMARK_GLOBAL\n"
        "[5 insurtechs o aseguradoras digitales líderes a nivel global (fuera de Perú). "
        "Formato: '- NombreEmpresa     País', uno por línea.]\n\n"
        "### RANKING_UTILIDADES\n"
        "[Ranking de las 5-7 aseguradoras peruanas por utilidad neta en el último año "
        "disponible (2023 o 2024). Formato numerado: '1. Empresa', uno por línea.]\n\n"
        "Ejemplo de formato (no copies estos datos, busca los reales):\n"
        "### COMPETENCIA_FUTURA\n"
        "Betterfly\n"
        "Seguro Simple\n\n"
        "### BENCHMARK_GLOBAL\n"
        "- Lemonade     EE.UU.\n"
        "- Bolttech     Singapur\n\n"
        "### RANKING_UTILIDADES\n"
        "1. Pacífico Seguros\n"
        "2. Rímac\n"
    ),
}


# ---------------------------------------------------------------------------
# Cliente Gemini (singleton)
# ---------------------------------------------------------------------------

_client_instance = None


def _get_client():
    """Retorna el cliente Gemini (singleton). Lanza RuntimeError si falta la API key."""
    global _client_instance
    if _client_instance is None:
        if not settings.google_api_key:
            raise RuntimeError(
                "GOOGLE_API_KEY no configurado. "
                "Configura la variable de entorno o usa use_llm=false."
            )
        from google import genai  # import tardío para no romper si no está instalado

        _client_instance = genai.Client(api_key=settings.google_api_key)
    return _client_instance


# ---------------------------------------------------------------------------
# Context Caching — sube los PDFs una sola vez para reutilizar entre sectores
# ---------------------------------------------------------------------------


def _create_pdf_cache_sync(
    pdf_sources: list[tuple[str, bytes]],
) -> str | None:
    """Crea una caché de contexto Gemini con los PDFs regulatorios.

    Sube los PDFs al servidor de Gemini con TTL de 10 minutos. Retorna el
    ``cache.name`` (ej. ``cachedContents/abc123``) o ``None`` si la caché
    no está disponible para el modelo activo o si los PDFs son muy pequeños
    (< 32K tokens, límite mínimo de Gemini).
    """
    from google.genai import types

    client = _get_client()
    try:
        parts = [
            types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf")
            for _, pdf_bytes in pdf_sources
        ]
        cache = client.caches.create(
            model=settings.gemini_pro_model,
            config=types.CreateCachedContentConfig(
                contents=[types.Content(role="user", parts=parts)],
                ttl="600s",
                system_instruction=types.Content(
                    parts=[types.Part(text=_SYSTEM_PROMPT)]
                ),
            ),
        )
        total_kb = sum(len(b) for _, b in pdf_sources) // 1024
        logger.warning(
            "Context cache CREADO: %s (%d KB, TTL 10 min)", cache.name, total_kb
        )
        return cache.name
    except Exception as exc:
        # Fallos esperados: modelo no compatible, PDFs < 32K tokens, cuota
        logger.warning(
            "Context cache no disponible (%s) — se usarán PDFs inline.", exc
        )
        return None


async def create_pdf_cache(
    pdf_sources: list[tuple[str, bytes]],
) -> str | None:
    """Crea la caché de contexto de forma async. Retorna el nombre o ``None``."""
    if not pdf_sources:
        return None
    return await asyncio.to_thread(_create_pdf_cache_sync, pdf_sources)


def _delete_pdf_cache_sync(cache_name: str) -> None:
    client = _get_client()
    try:
        client.caches.delete(name=cache_name)
        logger.warning("Context cache ELIMINADO: %s", cache_name)
    except Exception as exc:
        logger.warning("No se pudo eliminar cache %s: %s", cache_name, exc)


async def delete_pdf_cache(cache_name: str) -> None:
    """Elimina la caché de contexto de Gemini tras usarla."""
    await asyncio.to_thread(_delete_pdf_cache_sync, cache_name)


# ---------------------------------------------------------------------------
# Análisis G/H — documento-based (Gemini Pro, structured output)
# ---------------------------------------------------------------------------


def _upload_pdfs_and_analyze(
    sector_name: str,
    pdf_sources: list[tuple[str, bytes]],
) -> SectorLLMOutput:
    """Envía PDFs a Gemini Pro (inline) y genera el análisis estructurado (G/H).

    Modo fallback cuando la caché de contexto no está disponible.
    Usa ``Part.from_bytes`` para pasar los PDFs directamente en el request.
    """
    from google.genai import types  # import tardío

    client = _get_client()
    prompt = _SECTOR_PROMPTS.get(sector_name, _SECTOR_PROMPTS["Banca"])

    file_parts: list = []
    for filename, pdf_bytes in pdf_sources:
        file_parts.append(
            types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf")
        )
        logger.info(
            "PDF '%s' incluido inline (%d KB)",
            filename,
            len(pdf_bytes) // 1024,
        )

    if not file_parts:
        logger.warning(
            "Sin PDFs de contexto para sector '%s'; análisis sin documentos.",
            sector_name,
        )

    contents = [*file_parts, prompt]

    response = client.models.generate_content(
        model=settings.gemini_pro_model,
        contents=contents,
        config=types.GenerateContentConfig(
            system_instruction=_SYSTEM_PROMPT,
            response_mime_type="application/json",
            response_schema=SectorLLMOutput,
        ),
    )

    result = SectorLLMOutput.model_validate_json(response.text)
    logger.warning(
        "Analisis G/H OK [INLINE]: %s (modelo: %s)", sector_name, settings.gemini_pro_model
    )
    return result


def _analyze_with_cache(
    sector_name: str,
    cached_content_name: str,
) -> SectorLLMOutput:
    """Analiza un sector referenciando la caché de contexto (no re-sube los PDFs).

    El system_instruction ya está embebido en la caché; no se repite aquí.
    Solo se envía el prompt específico del sector (~200 tokens vs ~500K tokens
    de los PDFs en modo inline).
    """
    from google.genai import types

    client = _get_client()
    prompt = _SECTOR_PROMPTS.get(sector_name, _SECTOR_PROMPTS["Banca"])

    response = client.models.generate_content(
        model=settings.gemini_pro_model,
        contents=[prompt],
        config=types.GenerateContentConfig(
            cached_content=cached_content_name,
            response_mime_type="application/json",
            response_schema=SectorLLMOutput,
        ),
    )

    result = SectorLLMOutput.model_validate_json(response.text)
    logger.warning(
        "Analisis G/H OK [CACHE]: %s (modelo: %s)", sector_name, settings.gemini_pro_model
    )
    return result


# ---------------------------------------------------------------------------
# Análisis F/I/E — web search (Gemini Flash + Google Search grounding)
# ---------------------------------------------------------------------------


def _parse_web_sections(text: str) -> dict[str, str]:
    """Parsea la respuesta de texto con secciones ### NOMBRE en un diccionario."""
    sections: dict[str, str] = {}
    current_key: str | None = None
    current_lines: list[str] = []

    for line in text.splitlines():
        stripped = line.strip()
        if stripped.startswith("### "):
            if current_key is not None:
                sections[current_key] = "\n".join(current_lines).strip()
            # Normalizar clave: remover espacios extra y caracteres no-alphanum/_
            raw_key = stripped[4:].strip()
            current_key = re.sub(r"[^A-Z_]", "", raw_key.upper())
            current_lines = []
        elif current_key is not None and stripped:
            current_lines.append(stripped)

    if current_key is not None:
        sections[current_key] = "\n".join(current_lines).strip()

    return sections


def _search_sector_web(sector_name: str) -> SectorWebOutput:
    """Llama a Gemini Flash con Google Search grounding para obtener F/I/E actualizados."""
    from google.genai import types  # import tardío

    client = _get_client()
    prompt = _SECTOR_WEB_PROMPTS.get(sector_name, _SECTOR_WEB_PROMPTS["Banca"])

    response = client.models.generate_content(
        model=settings.gemini_model,
        contents=[prompt],
        config=types.GenerateContentConfig(
            system_instruction=_WEB_SYSTEM_PROMPT,
            tools=[types.Tool(google_search=types.GoogleSearch())],
        ),
    )

    raw_text = response.text or ""
    logger.info(
        "Web search OK: %s (modelo: %s, chars: %d)",
        sector_name,
        settings.gemini_model,
        len(raw_text),
    )
    logger.debug("Web search raw response para '%s':\n%s", sector_name, raw_text)

    sections = _parse_web_sections(raw_text)

    return SectorWebOutput(
        competencia_futura=sections.get("COMPETENCIA_FUTURA", ""),
        benchmark_global=sections.get("BENCHMARK_GLOBAL", ""),
        ranking_utilidades=sections.get("RANKING_UTILIDADES", ""),
    )


# ---------------------------------------------------------------------------
# API pública
# ---------------------------------------------------------------------------


async def analyze_sector(
    sector_name: str,
    pdf_sources: list[tuple[str, bytes]],
    *,
    cached_content_name: str | None = None,
    max_retries: int = 5,
    retry_base_delay: float = 10.0,
) -> SectorLLMOutput:
    """Analiza un sector con Gemini Pro usando PDFs regulatorios como contexto (G/H).

    Ejecuta la llamada sincrónica al SDK en un thread pool para no bloquear FastAPI.
    Reintenta automáticamente en errores transitorios (503/429).

    Si ``cached_content_name`` está disponible, usa la caché de contexto (PDFs
    ya subidos previamente) en lugar de re-enviarlos inline. Esto reduce ~50%
    el consumo de tokens cuando se analizan múltiples sectores con los mismos PDFs.

    Args:
        sector_name: "Banca" o "Seguros".
        pdf_sources: Lista de ``(nombre_archivo, bytes_pdf)``. Solo se usa si
            ``cached_content_name`` es None (modo inline).
        cached_content_name: Nombre de caché Gemini (ej. "cachedContents/abc").
            Si se proporciona, se usa en lugar de ``pdf_sources``.
        max_retries: Número máximo de reintentos ante errores transitorios.
        retry_base_delay: Segundos base para backoff exponencial.

    Returns:
        ``SectorLLMOutput`` con ``retos_principales`` y ``tendencias``.

    Raises:
        RuntimeError: Si GOOGLE_API_KEY no está configurada.
        Exception: Si Gemini falla tras agotar todos los reintentos.
    """
    last_exc: Exception | None = None
    for attempt in range(1, max_retries + 1):
        try:
            if cached_content_name:
                return await asyncio.to_thread(
                    _analyze_with_cache, sector_name, cached_content_name
                )
            else:
                return await asyncio.to_thread(
                    _upload_pdfs_and_analyze, sector_name, pdf_sources
                )
        except Exception as exc:
            last_exc = exc
            error_str = str(exc)
            is_transient = any(
                code in error_str
                for code in ("503", "429", "UNAVAILABLE", "RESOURCE_EXHAUSTED")
            )
            if is_transient and attempt < max_retries:
                delay = retry_base_delay * (2 ** (attempt - 1))
                logger.warning(
                    "Gemini Pro transitorio (intento %d/%d) para '%s': %s. "
                    "Reintentando en %.0fs…",
                    attempt,
                    max_retries,
                    sector_name,
                    exc,
                    delay,
                )
                await asyncio.sleep(delay)
            else:
                raise

    raise last_exc  # type: ignore[misc]


async def analyze_sector_web(
    sector_name: str,
    *,
    max_retries: int = 3,
    retry_base_delay: float = 5.0,
) -> SectorWebOutput:
    """Obtiene competencia futura, benchmark global y utilidades via Google Search (F/I/E).

    Usa Gemini Flash con grounding para obtener información actualizada de la web.
    Como el grounding es incompatible con response_schema, el output es texto que
    se parsea con secciones ### NOMBRE.

    Args:
        sector_name: "Banca" o "Seguros".
        max_retries: Reintentos ante errores transitorios.
        retry_base_delay: Segundos base para backoff.

    Returns:
        ``SectorWebOutput`` con competencia_futura, benchmark_global y (para Seguros)
        ranking_utilidades.
    """
    last_exc: Exception | None = None
    for attempt in range(1, max_retries + 1):
        try:
            return await asyncio.to_thread(_search_sector_web, sector_name)
        except Exception as exc:
            last_exc = exc
            error_str = str(exc)
            is_transient = any(
                code in error_str
                for code in ("503", "429", "UNAVAILABLE", "RESOURCE_EXHAUSTED")
            )
            if is_transient and attempt < max_retries:
                delay = retry_base_delay * (2 ** (attempt - 1))
                logger.warning(
                    "Gemini Flash web transitorio (intento %d/%d) para '%s': %s. "
                    "Reintentando en %.0fs…",
                    attempt,
                    max_retries,
                    sector_name,
                    exc,
                    delay,
                )
                await asyncio.sleep(delay)
            else:
                raise

    raise last_exc  # type: ignore[misc]
