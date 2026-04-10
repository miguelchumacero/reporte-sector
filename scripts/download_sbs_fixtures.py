"""
Script para descargar los archivos XLS del Boletín Estadístico SBS
y almacenarlos como fixtures de test en tests/fixtures/sbs/.

Ejecutar una sola vez antes de correr los tests de parser:
    python scripts/download_sbs_fixtures.py

Los fixtures descargados se deben commitear al repositorio para que
los tests del parser no requieran red.

Archivos descargados:
    tests/fixtures/sbs/B-2201-di{año}.XLS  — Banca (2022, 2023, 2024)
    tests/fixtures/sbs/S-203-di{año}.XLS   — Seguros ingresos
    tests/fixtures/sbs/S-342-di{año}.XLS   — Seguros ranking
"""

from __future__ import annotations

import asyncio
import sys
from pathlib import Path

# Agregar el directorio raíz al path para importar módulos del proyecto
sys.path.insert(0, str(Path(__file__).parent.parent))

import httpx

from app.services.document_fetcher import _BROWSER_UA, build_sbs_xls_url

FIXTURES_DIR = Path(__file__).parent.parent / "tests" / "fixtures" / "sbs"
YEARS = [2022, 2023, 2024]
CODES = ["B-2201", "S-203", "S-342"]


async def download_fixture(
    code: str,
    year: int,
    client: httpx.AsyncClient,
) -> tuple[str, bool, str]:
    """Descarga un XLS y lo guarda en fixtures. Retorna (filename, ok, mensaje)."""
    filename = f"{code}-di{year}.XLS"
    dest = FIXTURES_DIR / filename

    if dest.exists():
        return filename, True, f"Ya existe ({dest.stat().st_size:,} bytes)"

    # Intentar Diciembre, luego Noviembre
    for month in (12, 11):
        url = build_sbs_xls_url(code, year, month)
        suffix = "Dic" if month == 12 else "Nov"
        try:
            resp = await client.get(
                url,
                headers={
                    "User-Agent": _BROWSER_UA,
                    "Referer": "https://www.sbs.gob.pe/",
                },
                timeout=30.0,
                follow_redirects=True,
            )
            if resp.status_code == 200:
                FIXTURES_DIR.mkdir(parents=True, exist_ok=True)
                dest.write_bytes(resp.content)
                return filename, True, f"Descargado ({suffix}, {len(resp.content):,} bytes)"
            elif resp.status_code == 404 and month == 12:
                continue
            else:
                return filename, False, f"HTTP {resp.status_code} en {url}"
        except httpx.RequestError as exc:
            if month == 11:
                return filename, False, f"Error de red: {exc}"

    return filename, False, "No disponible en Dic ni Nov"


async def main() -> None:
    print("=" * 60)
    print("Descargando fixtures XLS del Boletín Estadístico SBS")
    print(f"Destino: {FIXTURES_DIR}")
    print("=" * 60)

    results = []
    async with httpx.AsyncClient() as client:
        tasks = [
            download_fixture(code, year, client)
            for code in CODES
            for year in YEARS
        ]
        results = await asyncio.gather(*tasks)

    print()
    ok_count = 0
    for filename, ok, msg in results:
        status = "✓" if ok else "✗"
        print(f"  {status} {filename:35s} {msg}")
        if ok:
            ok_count += 1

    print()
    print(f"Resultado: {ok_count}/{len(results)} archivos disponibles")

    if ok_count == 0:
        print()
        print("ADVERTENCIA: No se descargó ningún archivo.")
        print("Posibles causas:")
        print("  - Sin conexión a Internet")
        print("  - intranet2.sbs.gob.pe no accesible desde tu red")
        print("  - El servidor SBS requiere VPN o acceso institucional")
        sys.exit(1)
    elif ok_count < len(results):
        print()
        print("NOTA: Algunos archivos no se descargaron.")
        print("Los tests de parser usarán solo los fixtures disponibles.")


if __name__ == "__main__":
    asyncio.run(main())
