"""
Subida de reportes Excel a Google Drive.

Al completarse un reporte, se sube a la carpeta configurada con el nombre
"Reporte por Sectores {semestre}.xlsx". Si ya existe un archivo con ese nombre,
se sobreescribe en lugar de crear uno nuevo.

Modos de autenticación (en orden de prioridad):
  1. ADC (Application Default Credentials) — Cloud Run autentica el service account
     del runtime automáticamente. Solo requiere compartir la carpeta de Drive con
     el email del service account (ej. 123-compute@developer.gserviceaccount.com).
     En local funciona con: gcloud auth application-default login
  2. GOOGLE_DRIVE_CREDENTIALS_JSON — JSON de service account en .env (alternativa explícita)
  3. drive_token.json en la raíz del proyecto — OAuth usuario (dev local, generado por
     scripts/authorize_drive.py)
  4. Ninguno → subida omitida silenciosamente

Requerido siempre:
  GOOGLE_DRIVE_FOLDER_ID — ID de la carpeta de Drive destino
"""

from __future__ import annotations

import asyncio
import io
import json
import logging
from functools import partial
from pathlib import Path

from app.core.config import settings

logger = logging.getLogger(__name__)

_MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
# drive: necesario para escribir en carpetas compartidas creadas por otros usuarios
_DRIVE_SCOPE = "https://www.googleapis.com/auth/drive"
_TOKEN_FILE = Path(__file__).parent.parent.parent / "drive_token.json"


def _build_drive_service():
    """
    Construye el cliente Drive API.

    Prioridad:
    1. ADC — Cloud Run service account (o gcloud ADC en local). Sin credenciales en env.
    2. Service account JSON (GOOGLE_DRIVE_CREDENTIALS_JSON en .env)
    3. OAuth token file (drive_token.json) — desarrollo local
    """
    from googleapiclient.discovery import build

    # --- Opción 1: ADC (Application Default Credentials) ---
    # En Cloud Run el metadata server provee las credenciales automáticamente.
    # En local requiere: gcloud auth application-default login
    if not settings.google_drive_credentials_json and not _TOKEN_FILE.exists():
        try:
            import google.auth

            creds, _ = google.auth.default(scopes=[_DRIVE_SCOPE])
            logger.debug("Drive: usando ADC (service account del runtime o gcloud local)")
            return build("drive", "v3", credentials=creds, cache_discovery=False)
        except Exception as exc:
            logger.debug("Drive ADC no disponible (%s) — probando siguiente opción.", exc)

    # --- Opción 2: service account JSON explícito ---
    if settings.google_drive_credentials_json:
        from google.oauth2.service_account import Credentials

        creds_info = json.loads(settings.google_drive_credentials_json)
        creds = Credentials.from_service_account_info(creds_info, scopes=[_DRIVE_SCOPE])
        logger.debug("Drive: usando service account JSON (env var)")
        return build("drive", "v3", credentials=creds, cache_discovery=False)

    # --- Opción 3: OAuth token local ---
    from google.oauth2.credentials import Credentials

    token_data = json.loads(_TOKEN_FILE.read_text())
    creds = Credentials(
        token=token_data.get("token"),
        refresh_token=token_data["refresh_token"],
        token_uri=token_data["token_uri"],
        client_id=token_data["client_id"],
        client_secret=token_data["client_secret"],
        scopes=token_data.get("scopes", [_DRIVE_SCOPE]),
    )
    logger.debug("Drive: usando OAuth token local (drive_token.json)")
    return build("drive", "v3", credentials=creds, cache_discovery=False)


def _upload_sync(excel_bytes: bytes, semestre: str) -> tuple[str, str]:
    """
    Lógica síncrona de subida (se ejecuta en thread pool).

    Busca archivo existente por nombre en la carpeta → sobreescribe si existe,
    crea nuevo si no. Retorna (file_url, folder_url).
    """
    from googleapiclient.http import MediaIoBaseUpload

    folder_id = settings.google_drive_folder_id
    file_name = f"Reporte por Sectores {semestre}.xlsx"
    service = _build_drive_service()

    # Verificar acceso a la carpeta y obtener driveId (Unidad Compartida)
    drive_id = None
    try:
        folder_meta = service.files().get(
            fileId=folder_id,
            fields="id,name,driveId",
            supportsAllDrives=True,
        ).execute()
        drive_id = folder_meta.get("driveId")
        logger.info(
            "Drive: carpeta '%s' accesible — driveId=%s",
            folder_meta.get("name"),
            drive_id or "My Drive",
        )
    except Exception as exc:
        logger.error("Drive: carpeta NO accesible (id=%s): %s", folder_id, exc)
        raise

    # Buscar archivo existente (con driveId para Unidades Compartidas)
    list_kwargs: dict = dict(
        q=f"name='{file_name}' and '{folder_id}' in parents and trashed=false",
        fields="files(id, name)",
        spaces="drive",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
    )
    if drive_id:
        list_kwargs["corpora"] = "drive"
        list_kwargs["driveId"] = drive_id

    results = service.files().list(**list_kwargs).execute()
    existing = results.get("files", [])
    logger.info("Drive: archivos existentes con ese nombre: %d", len(existing))

    media = MediaIoBaseUpload(
        io.BytesIO(excel_bytes),
        mimetype=_MIME_XLSX,
        resumable=False,
    )

    if existing:
        file_id = existing[0]["id"]
        service.files().update(
            fileId=file_id,
            media_body=media,
            supportsAllDrives=True,
        ).execute()
        logger.info("Drive: sobreescrito — %s (id=%s)", file_name, file_id)
    else:
        file_metadata = {"name": file_name, "parents": [folder_id]}
        created = (
            service.files()
            .create(
                body=file_metadata,
                media_body=media,
                fields="id",
                supportsAllDrives=True,
            )
            .execute()
        )
        file_id = created["id"]
        logger.info("Drive: creado — %s (id=%s)", file_name, file_id)

    return (
        f"https://drive.google.com/file/d/{file_id}/view",
        f"https://drive.google.com/drive/folders/{folder_id}",
    )


def _is_drive_configured() -> bool:
    """Retorna True si hay folder ID y algún método de auth disponible."""
    if not settings.google_drive_folder_id:
        return False
    # ADC siempre disponible como fallback en Cloud Run; en local depende de gcloud
    return True


async def upload_report_to_drive(
    excel_bytes: bytes,
    semestre: str,
) -> tuple[str, str] | None:
    """
    Sube el reporte a Google Drive de forma asíncrona.

    Retorna (file_url, folder_url) si exitoso, None si no está configurado o falla.
    """
    if not settings.google_drive_folder_id:
        logger.debug("GOOGLE_DRIVE_FOLDER_ID no configurado — omitiendo subida a Drive")
        return None

    try:
        loop = asyncio.get_event_loop()
        result = await loop.run_in_executor(
            None,
            partial(_upload_sync, excel_bytes, semestre),
        )
        file_url, folder_url = result
        logger.info("Drive: subida exitosa → %s", file_url)
        return file_url, folder_url
    except Exception as exc:
        logger.error("Drive: error al subir (%s): %s", semestre, exc, exc_info=True)
        return None
