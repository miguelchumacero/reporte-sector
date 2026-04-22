from __future__ import annotations

from datetime import date

from pydantic_settings import BaseSettings, SettingsConfigDict

# Mapa de meses: número → (nombre completo SBS, abreviatura SBS)
# Las abreviaturas siguen el patrón usado en los XLS del Boletín Estadístico SBS.
# Ejemplo: B-2201-di2024.XLS (Diciembre 2024), S-203-my2025.XLS (Mayo 2025)
MONTH_MAP: dict[int, tuple[str, str]] = {
    1:  ("Enero",      "en"),
    2:  ("Febrero",    "fe"),
    3:  ("Marzo",      "ma"),
    4:  ("Abril",      "ab"),
    5:  ("Mayo",       "my"),
    6:  ("Junio",      "jn"),
    7:  ("Julio",      "jl"),
    8:  ("Agosto",     "ag"),
    9:  ("Setiembre",  "se"),  # SBS usa "Setiembre", no "Septiembre"
    10: ("Octubre",    "oc"),
    11: ("Noviembre",  "no"),
    12: ("Diciembre",  "di"),
}


class Settings(BaseSettings):
    model_config = SettingsConfigDict(env_file=".env", extra="ignore")

    # App
    app_name: str = "Reporte Sector API"
    debug: bool = False

    # Google Cloud / Gemini (Fase 3)
    google_api_key: str = ""
    gemini_model: str = "gemini-2.5-flash"      # Flash: web search + grounding (F/I/E)
    gemini_pro_model: str = "gemini-2.5-pro"    # Pro: análisis profundo de PDFs (G/H)

    # Google Cloud Storage (Fase 3)
    gcs_bucket: str = ""
    gcs_pdf_prefix: str = "pdfs/"

    # Document sources (Fase 2)
    sbs_base_url: str = "https://www.sbs.gob.pe"
    bcrp_base_url: str = "https://www.bcrp.gob.pe"

    # Host real de los archivos XLS del Boletín Estadístico SBS (distinto de sbs_base_url)
    sbs_intranet_url: str = "https://intranet2.sbs.gob.pe"

    # Caché local de archivos descargados (PDFs y XLS)
    # Fallback cuando GCS_BUCKET está vacío (desarrollo local)
    cache_dir: str = ".cache/sbs"
    cache_ttl_hours: int = 24

    # Google Drive (subida de reportes finalizados)
    # Si google_drive_folder_id está vacío, la subida se omite silenciosamente.
    google_drive_folder_id: str = ""
    google_drive_credentials_json: str = ""  # JSON del service account en una línea


settings = Settings()


# ---------------------------------------------------------------------------
# Utilidades de semestre (H1 = mayo, H2 = noviembre)
# ---------------------------------------------------------------------------


def get_latest_semester() -> str:
    """Retorna el último semestre publicado basado en la fecha actual.

    Los informes se publican en mayo (H1) y noviembre (H2).
    Si todavía no se publicó el H1 del año en curso (antes de mayo),
    se retorna el H2 del año anterior.

    Ejemplos (2026-04-11 → 2025-H2):
        mes < 5   → H2 del año anterior
        5 ≤ mes < 11 → H1 del año actual
        mes ≥ 11  → H2 del año actual
    """
    today = date.today()
    if today.month >= 11:
        return f"{today.year}-H2"
    elif today.month >= 5:
        return f"{today.year}-H1"
    else:
        return f"{today.year - 1}-H2"


def semester_to_years(semestre: str) -> list[int]:
    """Retorna los 3 años diciembre a mostrar en el Excel dado un semestre.

    Args:
        semestre: Cadena en formato "YYYY-H1" o "YYYY-H2".

    Returns:
        Lista de 3 años enteros ordenados ascendentemente.
        - H2 YYYY → [YYYY-2, YYYY-1, YYYY]   (el año ya tiene cierre dic)
        - H1 YYYY → [YYYY-3, YYYY-2, YYYY-1] (el año aún no tiene cierre dic)

    Ejemplos:
        semester_to_years("2024-H2") → [2022, 2023, 2024]
        semester_to_years("2025-H1") → [2022, 2023, 2024]
        semester_to_years("2025-H2") → [2023, 2024, 2025]
    """
    year_str, half = semestre.split("-")
    y = int(year_str)
    return [y - 2, y - 1, y] if half == "H2" else [y - 3, y - 2, y - 1]


def semester_to_iesf_edition(semestre: str) -> int:
    """Retorna la edición del IESF correspondiente al semestre.

    H1 → edición 1 (mayo), H2 → edición 2 (noviembre).
    """
    return 2 if semestre.endswith("H2") else 1


def semester_to_bcrp_month(semestre: str) -> str:
    """Retorna el mes del REF-BCRP correspondiente al semestre.

    H1 → "mayo", H2 → "noviembre".
    """
    return "noviembre" if semestre.endswith("H2") else "mayo"
