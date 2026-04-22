"""
Fase 2 — Descarga de documentos con caché local.

Responsabilidades:
- Descargar archivos XLS del Boletín Estadístico SBS (intranet2.sbs.gob.pe)
- Descargar PDFs del IESF (SBS) y REF (BCRP)
- Cachear localmente (con TTL) para evitar re-descargas en desarrollo
- Stub de upload a GCS para producción (Fase 3)

Constructores de URL: funciones puras sin I/O, fáciles de unit-testear.
Funciones HTTP: todas async con httpx.AsyncClient.
"""

from __future__ import annotations

import asyncio
import logging
import time
from datetime import datetime
from pathlib import Path

import httpx

from app.core.config import MONTH_MAP, settings

logger = logging.getLogger(__name__)

# User-Agent tipo browser para evitar rechazos por parte del servidor SBS
_BROWSER_UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)

_DEFAULT_HEADERS = {
    "User-Agent": _BROWSER_UA,
    "Referer": settings.sbs_base_url + "/",
    "Accept": "*/*",
}


# ---------------------------------------------------------------------------
# Caché local
# ---------------------------------------------------------------------------


class LocalCache:
    """Caché de archivos binarios en disco con TTL configurable.

    El ``key`` es el path de la URL sin esquema+host, de modo que la
    estructura del caché espeja la estructura remota. Ejemplo::

        key = "estadistica/financiera/2024/Diciembre/B-2201-di2024.XLS"
        → {cache_dir}/estadistica/financiera/2024/Diciembre/B-2201-di2024.XLS
    """

    def __init__(self, base_dir: Path, ttl_hours: int) -> None:
        self._base = base_dir
        self._ttl_seconds = ttl_hours * 3600

    def path_for(self, key: str) -> Path:
        # Normalizar separadores para garantizar compatibilidad cross-platform
        return self._base / Path(key.lstrip("/").replace("/", "/"))

    def is_fresh(self, key: str) -> bool:
        p = self.path_for(key)
        if not p.exists():
            return False
        age = time.time() - p.stat().st_mtime
        return age < self._ttl_seconds

    def is_stale(self, key: str) -> bool:
        """True si el archivo existe pero superó el TTL."""
        p = self.path_for(key)
        return p.exists() and not self.is_fresh(key)

    def read(self, key: str) -> bytes:
        return self.path_for(key).read_bytes()

    def write(self, key: str, data: bytes) -> None:
        p = self.path_for(key)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_bytes(data)


def _get_default_cache() -> LocalCache:
    """Retorna la instancia de caché local con la configuración global."""
    base = Path(settings.cache_dir)
    if not base.is_absolute():
        # Resolver relativo a la raíz del proyecto (dos niveles arriba de este archivo)
        base = Path(__file__).parent.parent.parent / base
    return LocalCache(base, settings.cache_ttl_hours)


# ---------------------------------------------------------------------------
# Stub GCS
# ---------------------------------------------------------------------------


async def _upload_to_gcs(key: str, data: bytes) -> None:
    """Sube el archivo a GCS en producción. En local (GCS_BUCKET vacío), es un no-op.

    Usa google-cloud-storage con Application Default Credentials (ADC).
    En Cloud Run las credenciales se inyectan automáticamente.
    En desarrollo local requiere GOOGLE_APPLICATION_CREDENTIALS o ``gcloud auth``.
    """
    if not settings.gcs_bucket:
        logger.debug("GCS_BUCKET no configurado; omitiendo upload de %s", key)
        return

    blob_name = f"{settings.gcs_pdf_prefix}{key}"

    def _do_upload() -> None:
        from google.cloud import storage  # import tardío para no romper sin el paquete

        client = storage.Client()
        bucket = client.bucket(settings.gcs_bucket)
        blob = bucket.blob(blob_name)
        blob.upload_from_string(data, content_type="application/octet-stream")
        logger.info(
            "GCS upload completado: gs://%s/%s (%d bytes)",
            settings.gcs_bucket,
            blob_name,
            len(data),
        )

    try:
        await asyncio.to_thread(_do_upload)
    except Exception as exc:
        # No interrumpir el flujo principal si GCS falla (caché local sigue disponible)
        logger.warning("Error al subir a GCS (%s): %s — se omite", blob_name, exc)


# ---------------------------------------------------------------------------
# Fetch con caché
# ---------------------------------------------------------------------------


async def fetch_with_cache(
    url: str,
    client: httpx.AsyncClient,
    cache: LocalCache,
    *,
    force_refresh: bool = False,
) -> bytes:
    """Descarga ``url`` usando la caché local para evitar re-descargas.

    Estrategia:
    1. Si la caché está fresca y no se forzó refresh → retornar caché.
    2. Intentar descarga. Si falla y existe caché vencida → retornar caché
       vencida con warning (degradación graceful).
    3. Si la descarga tiene éxito → guardar en caché + stub GCS.

    Raises:
        httpx.HTTPStatusError: Si el servidor retorna 4xx/5xx y no hay caché.
        httpx.RequestError: Si hay error de red y no hay caché de respaldo.
    """
    # Construir key desde el path de la URL
    parsed = httpx.URL(url)
    key = (parsed.path + ("?" + parsed.query if parsed.query else "")).lstrip("/")

    if not force_refresh and cache.is_fresh(key):
        logger.debug("Caché fresca: %s", key)
        return cache.read(key)

    try:
        logger.debug("Descargando: %s", url)
        resp = await client.get(url, headers=_DEFAULT_HEADERS)
        resp.raise_for_status()
        data = resp.content
    except (httpx.HTTPStatusError, httpx.RequestError) as exc:
        if cache.is_stale(key):
            logger.warning(
                "Error de red (%s); usando caché vencida para %s", exc, key
            )
            return cache.read(key)
        raise

    cache.write(key, data)
    await _upload_to_gcs(key, data)
    return data


# ---------------------------------------------------------------------------
# Constructores de URL (funciones puras — sin I/O)
# ---------------------------------------------------------------------------


def build_sbs_xls_url(code: str, year: int, month: int) -> str:
    """Construye la URL del XLS del Boletín Estadístico SBS.

    Ejemplo::

        build_sbs_xls_url("B-2201", 2024, 12)
        → "https://intranet2.sbs.gob.pe/estadistica/financiera/2024/Diciembre/B-2201-di2024.XLS"

    Args:
        code: Código del reporte SBS (ej. "B-2201", "S-203", "S-342").
        year: Año del reporte.
        month: Mes del reporte (1-12).
    """
    month_name, month_abbr = MONTH_MAP[month]
    return (
        f"{settings.sbs_intranet_url}/estadistica/financiera"
        f"/{year}/{month_name}/{code}-{month_abbr}{year}.XLS"
    )


def build_sbs_iesf_url(year: int, edition: int, suffix: str = "") -> str:
    """Construye la URL del Informe de Estabilidad del Sistema Financiero (IESF).

    Args:
        year: Año de publicación.
        edition: 1 para Mayo, 2 para Noviembre.
        suffix: Sufijo adicional, ej. "A" para ediciones revisadas (IESF-2024-2A.pdf).
    """
    return f"{settings.sbs_base_url}/Portals/0/IESF-{year}-{edition}{suffix}.pdf"


def build_bcrp_ref_url(year: int, mes: str) -> str:
    """Construye la URL del Reporte de Estabilidad Financiera del BCRP.

    Args:
        year: Año de publicación.
        mes: Nombre del mes en minúsculas, ej. "mayo" o "noviembre".
    """
    return (
        f"{settings.bcrp_base_url}/docs/Publicaciones"
        f"/Reporte-Estabilidad-Financiera/{year}/{mes}/ref-{mes}-{year}.pdf"
    )


# ---------------------------------------------------------------------------
# Descubrimiento del XLS/PDF más reciente (HEAD requests)
# ---------------------------------------------------------------------------


async def _head_ok(url: str, client: httpx.AsyncClient) -> bool:
    """Retorna True si el recurso existe (HTTP 200) usando HEAD o GET parcial."""
    try:
        resp = await client.head(url, headers=_DEFAULT_HEADERS)
        if resp.status_code == 405:
            # Servidor no soporta HEAD → intentar GET con stream
            async with client.stream("GET", url, headers=_DEFAULT_HEADERS) as r:
                return r.status_code == 200
        return resp.status_code == 200
    except httpx.RemoteProtocolError:
        # Servidor desconecta sin enviar respuesta (ej. bcrp.gob.pe) → GET sin redirect
        # No seguimos redirects: un 302 a la homepage significa que el recurso no existe.
        try:
            async with client.stream(
                "GET", url, headers=_DEFAULT_HEADERS, follow_redirects=False
            ) as r:
                return r.status_code == 200
        except httpx.RequestError:
            return False
    except httpx.RequestError:
        return False


async def find_latest_sbs_xls(
    code: str,
    client: httpx.AsyncClient,
    *,
    max_lookback_months: int = 4,
) -> tuple[str, int, int]:
    """Encuentra el XLS SBS más reciente disponible para un código de reporte.

    Prueba desde el mes actual hacia atrás usando HEAD requests (sin descarga).

    Returns:
        Tupla (url, year, month) del primer XLS disponible.

    Raises:
        RuntimeError: Si no se encontró ningún XLS en el período de búsqueda.
    """
    now = datetime.now()
    year, month = now.year, now.month

    for _ in range(max_lookback_months):
        url = build_sbs_xls_url(code, year, month)
        if await _head_ok(url, client):
            logger.info("XLS más reciente encontrado: %s", url)
            return url, year, month

        # Retroceder un mes
        month -= 1
        if month == 0:
            month = 12
            year -= 1

    raise RuntimeError(
        f"No se encontró XLS para código '{code}' en los últimos "
        f"{max_lookback_months} meses"
    )


async def find_latest_sbs_iesf(
    client: httpx.AsyncClient,
    *,
    semestre: str | None = None,
) -> str:
    """Encuentra la URL del IESF más reciente, o el del semestre indicado.

    Si ``semestre`` es None, prueba en orden: edición 2 (nov) → 2A → 1 (may) → 1A,
    retrocediendo hasta 3 años.  Si ``semestre`` está dado (ej. "2024-H2"),
    busca primero la edición correspondiente y usa fallback al comportamiento
    por defecto si no se encuentra.

    Args:
        semestre: "YYYY-H1" o "YYYY-H2". None = buscar el más reciente.

    Returns:
        URL del PDF encontrado.

    Raises:
        RuntimeError: Si no se encontró ningún IESF.
    """
    if semestre is not None:
        from app.core.config import semester_to_iesf_edition

        sem_year = int(semestre.split("-")[0])
        target_edition = semester_to_iesf_edition(semestre)
        other_edition = 1 if target_edition == 2 else 2

        for edition in (target_edition, other_edition):
            for suffix in ("", "A"):
                url = build_sbs_iesf_url(sem_year, edition, suffix)
                if await _head_ok(url, client):
                    logger.info("IESF para %s: %s", semestre, url)
                    return url

        raise RuntimeError(f"No se encontró IESF para semestre {semestre}")

    now = datetime.now()
    for year in range(now.year, now.year - 3, -1):
        for edition, suffix_variants in [(2, ["", "A"]), (1, ["", "A"])]:
            for suffix in suffix_variants:
                url = build_sbs_iesf_url(year, edition, suffix)
                if await _head_ok(url, client):
                    logger.info("IESF más reciente: %s", url)
                    return url

    raise RuntimeError("No se encontró ningún IESF disponible en los últimos 3 años")


async def find_latest_bcrp_ref(
    client: httpx.AsyncClient,
    *,
    semestre: str | None = None,
) -> str:
    """Encuentra la URL del REF-BCRP más reciente, o el del semestre indicado.

    Args:
        semestre: "YYYY-H1" o "YYYY-H2". None = buscar el más reciente.

    Returns:
        URL del PDF encontrado.

    Raises:
        RuntimeError: Si no se encontró ningún REF.
    """
    if semestre is not None:
        from app.core.config import semester_to_bcrp_month

        sem_year = int(semestre.split("-")[0])
        target_mes = semester_to_bcrp_month(semestre)
        other_mes = "mayo" if target_mes == "noviembre" else "noviembre"

        for mes in (target_mes, other_mes):
            url = build_bcrp_ref_url(sem_year, mes)
            if await _head_ok(url, client):
                logger.info("BCRP REF para %s: %s", semestre, url)
                return url

        raise RuntimeError(f"No se encontró REF-BCRP para semestre {semestre}")

    now = datetime.now()
    for year in range(now.year, now.year - 3, -1):
        for mes in ("noviembre", "mayo"):
            url = build_bcrp_ref_url(year, mes)
            if await _head_ok(url, client):
                logger.info("BCRP REF más reciente: %s", url)
                return url

    raise RuntimeError("No se encontró ningún BCRP REF disponible en los últimos 3 años")


# ---------------------------------------------------------------------------
# Helpers internos
# ---------------------------------------------------------------------------


def _make_client() -> httpx.AsyncClient:
    """Crea un AsyncClient httpx con configuración estándar."""
    return httpx.AsyncClient(
        timeout=httpx.Timeout(30.0, connect=10.0),
        follow_redirects=True,
        headers=_DEFAULT_HEADERS,
    )


async def _fetch_xls_for_years(
    code: str,
    years: list[int],
    *,
    cache: LocalCache | None = None,
) -> dict[int, bytes]:
    """Descarga XLS para los años indicados usando Diciembre (fallback: Noviembre).

    Returns:
        Diccionario {año: bytes_xls}. Los años sin datos disponibles se omiten.
    """
    if cache is None:
        cache = _get_default_cache()

    results: dict[int, bytes] = {}

    async with _make_client() as client:
        tasks = {year: _fetch_year(code, year, client, cache) for year in years}
        settled = await asyncio.gather(*tasks.values(), return_exceptions=True)

        for year, result in zip(tasks, settled):
            if isinstance(result, Exception):
                logger.warning("No se pudo obtener %s para %s: %s", code, year, result)
            else:
                results[year] = result

    return results


async def _fetch_year(
    code: str,
    year: int,
    client: httpx.AsyncClient,
    cache: LocalCache,
) -> bytes:
    """Descarga el XLS de Diciembre del año; si no existe, intenta Noviembre."""
    for month in (12, 11):
        url = build_sbs_xls_url(code, year, month)
        try:
            data = await fetch_with_cache(url, client, cache)
            logger.debug("XLS %s/%s obtenido (%d bytes)", code, year, len(data))
            return data
        except httpx.HTTPStatusError as exc:
            if exc.response.status_code == 404 and month == 12:
                logger.debug("Diciembre %s no disponible para %s, probando Noviembre", year, code)
                continue
            raise

    raise httpx.HTTPStatusError(
        f"XLS {code}/{year} no disponible en Dic ni Nov",
        request=httpx.Request("GET", build_sbs_xls_url(code, year, 11)),
        response=httpx.Response(404),
    )


# ---------------------------------------------------------------------------
# Entrypoints públicos
# ---------------------------------------------------------------------------


async def download_sbs_banca_xls(
    years: list[int] | None = None,
) -> dict[int, bytes]:
    """Descarga el XLS B-2201 (Balance General y Estado de Ganancias y Pérdidas — Banca).

    Returns:
        {año: bytes_xls} para los años disponibles.
    """
    return await _fetch_xls_for_years("B-2201", years or [2022, 2023, 2024])


async def download_sbs_seguros_income_xls(
    years: list[int] | None = None,
) -> dict[int, bytes]:
    """Descarga el XLS S-203 (Estado de Resultados por Empresa — Seguros).

    Contiene primas ganadas netas por compañía de seguros.

    Returns:
        {año: bytes_xls} para los años disponibles.
    """
    return await _fetch_xls_for_years("S-203", years or [2022, 2023, 2024])


async def download_sbs_seguros_ranking_xls(
    years: list[int] | None = None,
) -> dict[int, bytes]:
    """Descarga el XLS S-342 (Ranking de Primas por Ramos — participación de mercado).

    Returns:
        {año: bytes_xls} para los años disponibles.
    """
    return await _fetch_xls_for_years("S-342", years or [2022, 2023, 2024])


async def download_pdf(url: str, *, cache: LocalCache | None = None) -> bytes:
    """Descarga un PDF con caché local. Usado para IESF y BCRP REF.

    Args:
        url: URL completa del PDF.
        cache: Instancia de caché a usar (usa la default si es None).

    Returns:
        Bytes del PDF.
    """
    if cache is None:
        cache = _get_default_cache()

    async with _make_client() as client:
        return await fetch_with_cache(url, client, cache)
