"""
Gestor de jobs asíncronos en memoria.

Almacena el estado, historial de eventos y resultado de cada job.
El frontend puede reconectarse al stream SSE en cualquier momento:
el historial completo se envía antes de esperar nuevos eventos.

Limitación conocida: en-memory → no persiste entre reinicios ni se
comparte entre múltiples workers. Para producción multi-instancia,
usar Redis pub/sub como backend.
"""

from __future__ import annotations

import logging
import secrets
from datetime import UTC, datetime

from app.models.job import JobProgress, JobState, JobStatus

logger = logging.getLogger(__name__)

_EXPIRY_SECONDS = 2 * 3600  # 2 horas


class JobManager:
    """Almacén en memoria de jobs: estado, historial SSE y bytes del resultado."""

    def __init__(self) -> None:
        self._states: dict[str, JobState] = {}
        self._results: dict[str, bytes] = {}
        self._history: dict[str, list[JobProgress]] = {}

    # ------------------------------------------------------------------
    # Ciclo de vida
    # ------------------------------------------------------------------

    def create_job(self) -> str:
        """Crea un nuevo job y retorna su job_id."""
        job_id = secrets.token_urlsafe(16)
        self._states[job_id] = JobState(job_id=job_id)
        self._history[job_id] = []
        self._cleanup_expired()
        return job_id

    # ------------------------------------------------------------------
    # Lecturas
    # ------------------------------------------------------------------

    def get_state(self, job_id: str) -> JobState | None:
        return self._states.get(job_id)

    def get_result(self, job_id: str) -> bytes | None:
        return self._results.get(job_id)

    def get_history(self, job_id: str) -> list[JobProgress]:
        """Retorna todos los eventos emitidos hasta ahora (para replay en SSE)."""
        return self._history.get(job_id, [])

    # ------------------------------------------------------------------
    # Actualizaciones (async para que el caller pueda hacer ``await``)
    # ------------------------------------------------------------------

    async def update_progress(
        self, job_id: str, step: str, message: str, pct: int
    ) -> None:
        """Actualiza el estado y agrega un evento al historial SSE."""
        state = self._states.get(job_id)
        if state is None:
            return
        state.status = JobStatus.RUNNING
        state.current_step = step
        state.current_message = message
        state.progress = pct
        state.updated_at = datetime.now(UTC)

        history = self._history.get(job_id)
        if history is not None:
            history.append(JobProgress(step=step, message=message, progress=pct))

    async def mark_done(self, job_id: str, result_bytes: bytes) -> None:
        """Marca el job como completado y almacena el Excel generado."""
        state = self._states.get(job_id)
        if state is None:
            return
        state.status = JobStatus.DONE
        state.current_step = "done"
        state.current_message = "Reporte generado"
        state.progress = 100
        state.updated_at = datetime.now(UTC)
        self._results[job_id] = result_bytes

        history = self._history.get(job_id)
        if history is not None:
            history.append(
                JobProgress(step="done", message="Reporte generado", progress=100)
            )

    async def mark_failed(self, job_id: str, error: str) -> None:
        """Marca el job como fallido con el mensaje de error."""
        state = self._states.get(job_id)
        if state is None:
            return
        state.status = JobStatus.FAILED
        state.current_step = "failed"
        state.error = error
        state.updated_at = datetime.now(UTC)

        history = self._history.get(job_id)
        if history is not None:
            history.append(
                JobProgress(step="failed", message=error, progress=state.progress)
            )

    def set_drive_info(self, job_id: str, file_url: str, folder_url: str) -> None:
        """Almacena las URLs de Drive una vez completada la subida."""
        state = self._states.get(job_id)
        if state is not None:
            state.drive_file_url = file_url
            state.drive_folder_url = folder_url

    # ------------------------------------------------------------------
    # Limpieza
    # ------------------------------------------------------------------

    def _cleanup_expired(self) -> None:
        """Elimina jobs con más de 2 horas de antigüedad."""
        now = datetime.now(UTC)
        expired = [
            jid
            for jid, state in self._states.items()
            if (now - state.created_at).total_seconds() > _EXPIRY_SECONDS
        ]
        for jid in expired:
            self._states.pop(jid, None)
            self._results.pop(jid, None)
            self._history.pop(jid, None)
        if expired:
            logger.info("Jobs expirados eliminados: %d", len(expired))


# Singleton de módulo — compartido por todos los endpoints de la aplicación
job_manager = JobManager()
