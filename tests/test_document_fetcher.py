"""
Tests para app/services/document_fetcher.py

Tests unitarios (sin red): URL builders, caché local, fetch con mock httpx.
Tests de integración (con red real): marcados con @pytest.mark.integration.

Ejecutar solo unitarios:
    pytest tests/test_document_fetcher.py -v -m "not integration"

Ejecutar todos (requiere red):
    pytest tests/test_document_fetcher.py -v
"""

from __future__ import annotations

import time
from pathlib import Path

import httpx
import pytest
import respx

from app.core.config import MONTH_MAP
from app.services.document_fetcher import (
    LocalCache,
    _head_ok,
    build_bcrp_ref_url,
    build_sbs_iesf_url,
    build_sbs_xls_url,
    download_pdf,
    download_sbs_banca_xls,
    fetch_with_cache,
    find_latest_bcrp_ref,
    find_latest_sbs_iesf,
)


# ---------------------------------------------------------------------------
# Fixtures
# ---------------------------------------------------------------------------


@pytest.fixture
def cache(tmp_path: Path) -> LocalCache:
    return LocalCache(tmp_path / "cache", ttl_hours=1)


# ---------------------------------------------------------------------------
# Tests: URL builders (funciones puras — sin I/O)
# ---------------------------------------------------------------------------


class TestBuildSbsXlsUrl:
    def test_december_2024_banca(self):
        url = build_sbs_xls_url("B-2201", 2024, 12)
        assert url.endswith("/Diciembre/B-2201-di2024.XLS")
        assert "intranet2.sbs.gob.pe" in url

    def test_may_2025_seguros(self):
        url = build_sbs_xls_url("S-203", 2025, 5)
        assert url.endswith("/Mayo/S-203-my2025.XLS")

    def test_november_2023_ranking(self):
        url = build_sbs_xls_url("S-342", 2023, 11)
        assert url.endswith("/Noviembre/S-342-no2023.XLS")

    def test_all_12_months_produce_unique_urls(self):
        urls = {build_sbs_xls_url("B-2201", 2024, m) for m in range(1, 13)}
        assert len(urls) == 12, "Cada mes debe generar una URL única"

    def test_month_names_match_month_map(self):
        for month_num, (month_name, abbr) in MONTH_MAP.items():
            url = build_sbs_xls_url("B-2201", 2024, month_num)
            assert month_name in url, f"Mes {month_num}: '{month_name}' no está en la URL"
            assert abbr in url, f"Mes {month_num}: abreviatura '{abbr}' no está en la URL"

    def test_invalid_month_raises(self):
        with pytest.raises(KeyError):
            build_sbs_xls_url("B-2201", 2024, 13)


class TestBuildSbsIesfUrl:
    def test_may_edition(self):
        url = build_sbs_iesf_url(2025, 1)
        assert "IESF-2025-1.pdf" in url
        assert "sbs.gob.pe" in url

    def test_november_edition(self):
        url = build_sbs_iesf_url(2024, 2)
        assert "IESF-2024-2.pdf" in url

    def test_with_suffix_a(self):
        url = build_sbs_iesf_url(2024, 2, suffix="A")
        assert "IESF-2024-2A.pdf" in url

    def test_without_suffix_no_trailing_chars(self):
        url = build_sbs_iesf_url(2025, 1, suffix="")
        assert url.endswith("IESF-2025-1.pdf")


class TestBuildBcrpRefUrl:
    def test_mayo_2025(self):
        url = build_bcrp_ref_url(2025, "mayo")
        assert "ref-mayo-2025.pdf" in url
        assert "bcrp.gob.pe" in url

    def test_noviembre_2024(self):
        url = build_bcrp_ref_url(2024, "noviembre")
        assert "ref-noviembre-2024.pdf" in url
        assert "2024/noviembre" in url


# ---------------------------------------------------------------------------
# Tests: LocalCache
# ---------------------------------------------------------------------------


class TestLocalCache:
    def test_miss_on_empty_cache(self, cache: LocalCache):
        assert not cache.is_fresh("estadistica/test.XLS")

    def test_write_then_fresh(self, cache: LocalCache):
        key = "estadistica/financiera/2024/Diciembre/B-2201-di2024.XLS"
        cache.write(key, b"xls_data")
        assert cache.is_fresh(key)
        assert cache.read(key) == b"xls_data"

    def test_creates_subdirectories(self, cache: LocalCache):
        key = "deep/nested/path/file.XLS"
        cache.write(key, b"data")
        assert cache.path_for(key).exists()

    def test_stale_after_ttl(self, tmp_path: Path):
        # TTL de 0 horas → todo está vencido inmediatamente
        instant_cache = LocalCache(tmp_path / "instant", ttl_hours=0)
        key = "test/file.XLS"
        instant_cache.write(key, b"data")

        # Modificar mtime para simular archivo antiguo
        p = instant_cache.path_for(key)
        past_time = time.time() - 3600  # 1 hora atrás
        import os
        os.utime(p, (past_time, past_time))

        assert not instant_cache.is_fresh(key)
        assert instant_cache.is_stale(key)

    def test_is_stale_false_on_missing_file(self, cache: LocalCache):
        assert not cache.is_stale("nonexistent/file.XLS")

    def test_overwrite_updates_content(self, cache: LocalCache):
        key = "test/file.XLS"
        cache.write(key, b"old_data")
        cache.write(key, b"new_data")
        assert cache.read(key) == b"new_data"


# ---------------------------------------------------------------------------
# Tests: fetch_with_cache (mock httpx con respx)
# ---------------------------------------------------------------------------


@respx.mock
async def test_fetch_with_cache_downloads_on_miss(cache: LocalCache):
    url = "https://intranet2.sbs.gob.pe/estadistica/financiera/2024/Diciembre/B-2201-di2024.XLS"
    respx.get(url).mock(return_value=httpx.Response(200, content=b"xls_content"))

    async with httpx.AsyncClient() as client:
        result = await fetch_with_cache(url, client, cache)

    assert result == b"xls_content"


@respx.mock
async def test_fetch_with_cache_uses_cache_on_second_call(cache: LocalCache):
    url = "https://intranet2.sbs.gob.pe/estadistica/financiera/2024/Diciembre/B-2201-di2024.XLS"
    route = respx.get(url).mock(return_value=httpx.Response(200, content=b"data"))

    async with httpx.AsyncClient() as client:
        await fetch_with_cache(url, client, cache)
        # Segunda llamada — debe usar caché, no hacer request
        result = await fetch_with_cache(url, client, cache)

    assert result == b"data"
    assert route.call_count == 1, "La segunda llamada no debe tocar la red"


@respx.mock
async def test_fetch_with_cache_force_refresh_ignores_cache(cache: LocalCache):
    url = "https://intranet2.sbs.gob.pe/estadistica/financiera/2024/Diciembre/B-2201-di2024.XLS"
    route = respx.get(url).mock(return_value=httpx.Response(200, content=b"fresh"))

    async with httpx.AsyncClient() as client:
        await fetch_with_cache(url, client, cache)
        result = await fetch_with_cache(url, client, cache, force_refresh=True)

    assert result == b"fresh"
    assert route.call_count == 2, "force_refresh=True debe descargar siempre"


@respx.mock
async def test_fetch_with_cache_fallback_to_stale_on_network_error(
    tmp_path: Path,
):
    """Si la red falla pero hay caché vencida, debe retornar la caché con warning."""
    stale_cache = LocalCache(tmp_path / "stale", ttl_hours=0)
    url = "https://intranet2.sbs.gob.pe/estadistica/financiera/2024/Diciembre/B-2201-di2024.XLS"
    key = "estadistica/financiera/2024/Diciembre/B-2201-di2024.XLS"

    # Escribir caché vencida
    stale_cache.write(key, b"stale_data")
    p = stale_cache.path_for(key)
    import os
    os.utime(p, (time.time() - 7200, time.time() - 7200))  # 2 horas atrás

    respx.get(url).mock(side_effect=httpx.ConnectError("red caída"))

    async with httpx.AsyncClient() as client:
        result = await fetch_with_cache(url, client, stale_cache)

    assert result == b"stale_data"


@respx.mock
async def test_fetch_with_cache_raises_on_404_no_cache(cache: LocalCache):
    url = "https://intranet2.sbs.gob.pe/estadistica/financiera/2024/Diciembre/B-2201-di2024.XLS"
    respx.get(url).mock(return_value=httpx.Response(404))

    async with httpx.AsyncClient() as client:
        with pytest.raises(httpx.HTTPStatusError):
            await fetch_with_cache(url, client, cache)


# ---------------------------------------------------------------------------
# Tests: _head_ok (mock)
# ---------------------------------------------------------------------------


@respx.mock
async def test_head_ok_returns_true_on_200():
    url = "https://www.sbs.gob.pe/Portals/0/IESF-2025-1.pdf"
    respx.head(url).mock(return_value=httpx.Response(200))

    async with httpx.AsyncClient() as client:
        assert await _head_ok(url, client) is True


@respx.mock
async def test_head_ok_returns_false_on_404():
    url = "https://www.sbs.gob.pe/Portals/0/IESF-2025-1.pdf"
    respx.head(url).mock(return_value=httpx.Response(404))

    async with httpx.AsyncClient() as client:
        assert await _head_ok(url, client) is False


# ---------------------------------------------------------------------------
# Tests de integración (requieren red real)
# ---------------------------------------------------------------------------


@pytest.mark.integration
async def test_download_banca_xls_real_2024():
    """Descarga real del XLS B-2201 para 2024 desde intranet2.sbs.gob.pe."""
    result = await download_sbs_banca_xls([2024])
    assert 2024 in result
    assert len(result[2024]) > 10_000, "El XLS debe tener más de 10KB"


@pytest.mark.integration
async def test_find_latest_sbs_iesf_real():
    """Verifica que se puede encontrar la URL del IESF más reciente."""
    async with httpx.AsyncClient(timeout=15) as client:
        url = await find_latest_sbs_iesf(client)
    assert "IESF-" in url
    assert url.endswith(".pdf")


@pytest.mark.integration
async def test_find_latest_bcrp_ref_real():
    """Verifica que se puede encontrar la URL del BCRP REF más reciente."""
    async with httpx.AsyncClient(timeout=15) as client:
        url = await find_latest_bcrp_ref(client)
    assert "ref-" in url
    assert url.endswith(".pdf")


@pytest.mark.integration
async def test_download_pdf_real():
    """Descarga real de un PDF del IESF (puede tardar ~30s)."""
    url = build_sbs_iesf_url(2024, 2)
    data = await download_pdf(url)
    assert data[:4] == b"%PDF", "El contenido debe ser un PDF válido"
    assert len(data) > 100_000, "El PDF del IESF debe ser mayor a 100KB"
