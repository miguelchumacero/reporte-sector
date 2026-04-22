FROM python:3.12-slim

WORKDIR /app

# Instalar uv (gestor de paquetes del proyecto)
RUN pip install --no-cache-dir uv

# Copiar dependencias primero para aprovechar la caché de capas Docker
COPY requirements.txt .
RUN uv pip install --system --no-cache -r requirements.txt

# Copiar código fuente
COPY app/ app/

# Usuario no-root para seguridad en producción
RUN useradd --no-create-home --shell /bin/false appuser && \
    mkdir -p /app/.cache && \
    chown -R appuser:appuser /app/.cache
USER appuser

ENV PORT=8080
EXPOSE 8080

CMD ["uvicorn", "app.main:app", "--host", "0.0.0.0", "--port", "8080"]
