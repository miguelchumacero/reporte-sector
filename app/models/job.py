"""
Modelos para el sistema de jobs asíncronos.

Permite al frontend conectarse vía SSE para recibir el progreso del reporte
en tiempo real, sin necesidad de bloquear en la llamada HTTP inicial.
"""

from __future__ import annotations

from datetime import UTC, datetime
from enum import Enum

from pydantic import BaseModel, Field


class JobStatus(str, Enum):
    PENDING = "pending"
    RUNNING = "running"
    DONE = "done"
    FAILED = "failed"


class JobProgress(BaseModel):
    """Evento de progreso — se serializa como ``data:`` en SSE."""

    step: str
    """Identificador de paso: init, fetch_xls, parse_xls, fetch_pdfs,
    cache_pdfs, llm_web_banca, llm_pdf_banca, …, build_excel, done, failed."""

    message: str
    """Mensaje legible para mostrar en el frontend."""

    progress: int
    """Porcentaje 0–100."""

    timestamp: datetime = Field(default_factory=lambda: datetime.now(UTC))


class JobState(BaseModel):
    """Estado completo de un job almacenado en memoria."""

    job_id: str
    status: JobStatus = JobStatus.PENDING
    created_at: datetime = Field(default_factory=lambda: datetime.now(UTC))
    updated_at: datetime = Field(default_factory=lambda: datetime.now(UTC))
    current_step: str = ""
    current_message: str = ""
    progress: int = 0
    error: str | None = None
    drive_file_url: str | None = None
    drive_folder_url: str | None = None


class AsyncJobResponse(BaseModel):
    """Respuesta inmediata del endpoint POST generate-async."""

    job_id: str
    status_url: str
    events_url: str
    download_url: str


class JobStatusResponse(BaseModel):
    """Respuesta del endpoint GET /{job_id}/status."""

    job_id: str
    status: JobStatus
    current_step: str
    current_message: str
    progress: int
    created_at: datetime
    updated_at: datetime
    error: str | None = None
    drive_file_url: str | None = None
    drive_folder_url: str | None = None
