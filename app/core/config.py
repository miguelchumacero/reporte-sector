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
    gemini_model: str = "gemini-2.5-pro"  # Modelo recomendado a Abril 2026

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


settings = Settings()
