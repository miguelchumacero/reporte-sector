# API Reference — Reporte Sector

Guía de integración para el frontend. El backend genera un informe Excel con inteligencia
comercial de los sectores Banca y Seguros (datos regulatorios del SBS + análisis con Gemini).

**Base URL:** `https://reporte-sector-421322092403.us-east1.run.app`

---

## Flujo recomendado

El flujo asíncrono es el correcto para el frontend. El reporte tarda **2–5 minutos** con LLM.

```
1. POST /v1/reports/generate-async   → recibe job_id
2. GET  /v1/reports/{job_id}/events  → stream SSE con progreso en tiempo real
3. GET  /v1/reports/{job_id}/download → descarga el .xlsx cuando step="done"
```

---

## Endpoints

### `GET /health`

Verificación de disponibilidad del servidor.

**Response `200`**
```json
{ "status": "ok" }
```

---

### `POST /v1/reports/generate`

Genera el reporte a partir de datos `ReportData` pasados directamente en el body. **Solo para testing de la plantilla Excel (Fase 1)** — no descarga datos del SBS ni llama a Gemini.

**Response `200`**  
`Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`

---

### `POST /v1/reports/generate-async`

Inicia la generación del reporte en background y retorna de inmediato.

**Query params**

| Parámetro | Tipo | Default | Descripción |
|-----------|------|---------|-------------|
| `sectors` | `string[]` | `["Banca", "Seguros"]` | Sectores a incluir. Repetir el param para múltiples: `?sectors=Banca&sectors=Seguros` |
| `semestre` | `string` | auto-detectado | Período de análisis. Formato: `YYYY-H1` o `YYYY-H2`. Ej: `2024-H2` |
| `use_llm` | `boolean` | `true` | `false` para omitir análisis Gemini (más rápido, columnas cualitativas vacías) |

**Response `200`**
```json
{
  "job_id": "a3f8c1d2-...",
  "status_url": "/v1/reports/a3f8c1d2-.../status",
  "events_url": "/v1/reports/a3f8c1d2-.../events",
  "download_url": "/v1/reports/a3f8c1d2-.../download"
}
```

---

### `GET /v1/reports/{job_id}/events`

Stream SSE con el progreso del job. **Usar este endpoint para mostrar barra de progreso.**

**Cómo conectarse**
```js
const source = new EventSource(`${BASE_URL}/v1/reports/${jobId}/events`);

source.onmessage = (e) => {
  const { step, message, progress } = JSON.parse(e.data);
  // progress: 0–100
  // step: ver tabla abajo
  if (step === "done") {
    source.close();
    // habilitar botón de descarga
  }
  if (step === "failed") {
    source.close();
    // mostrar error: message
  }
};
```

**Estructura de cada evento**
```json
{
  "step": "llm_pdf_banca",
  "message": "Analizando PDFs con Gemini Pro — Banca",
  "progress": 70,
  "timestamp": "2024-11-15T14:32:10Z"
}
```

**Secuencia de pasos**

| `step` | `progress` | Descripción |
|--------|-----------|-------------|
| `init` | 5 | Job iniciado, resolviendo semestre |
| `fetch_xls` | 15 | Descargando datos XLS del SBS |
| `parse_xls` | 30 | Procesando tablas financieras |
| `fetch_pdfs` | 42 | Descargando PDFs regulatorios (IESF / REF-BCRP) |
| `cache_pdfs` | 50 | Subiendo PDFs a caché Gemini |
| `llm_web_banca` | 55 | Búsqueda web con Gemini Flash — Banca (cols F/I/E) |
| `llm_web_seguros` | 65 | Búsqueda web con Gemini Flash — Seguros (cols F/I/E) |
| `llm_pdf_banca` | 68 | Análisis de PDFs con Gemini Pro — Banca (cols G/H) |
| `llm_pdf_seguros` | 82 | Análisis de PDFs con Gemini Pro — Seguros (cols G/H) |
| `build_excel` | 92 | Construyendo archivo Excel |
| `done` | 100 | Completado — listo para descargar |
| `failed` | — | Error — ver campo `message` |

> **Reconexión segura:** si el cliente se desconecta y reconecta, el servidor replica
> todos los eventos anteriores desde el inicio.

---

### `GET /v1/reports/{job_id}/status`

Alternativa a SSE para polling manual del estado.

**Response `200`**
```json
{
  "job_id": "a3f8c1d2-...",
  "status": "running",
  "current_step": "llm_pdf_banca",
  "current_message": "Analizando PDFs con Gemini Pro — Banca",
  "progress": 70,
  "created_at": "2024-11-15T14:30:00Z",
  "updated_at": "2024-11-15T14:32:10Z",
  "error": null,
  "drive_file_url": null,
  "drive_folder_url": null
}
```

**Valores de `status`**

| Valor | Descripción |
|-------|-------------|
| `pending` | Job creado, aún no comenzó |
| `running` | En proceso |
| `done` | Completado — disponible para descarga. `drive_file_url` y `drive_folder_url` se populan si Drive está configurado. |
| `failed` | Error — ver campo `error` |

---

### `GET /v1/reports/{job_id}/download`

Descarga el archivo Excel generado.

**Response `200`**  
`Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`  
Body: bytes del archivo `.xlsx`

**Otros códigos**

| Código | Situación |
|--------|-----------|
| `202` | El job aún no terminó |
| `404` | Job no existe o expiró (los jobs expiran a las 2 horas) |
| `422` | El job falló — ver `detail` para el mensaje de error |

---

## Ejemplo completo en JavaScript

```js
const BASE_URL = "https://reporte-sector-421322092403.us-east1.run.app";

async function generarReporte({ semestre, usarLLM = true } = {}) {
  // 1. Iniciar job
  const params = new URLSearchParams({ use_llm: usarLLM });
  if (semestre) params.set("semestre", semestre);

  const res = await fetch(`${BASE_URL}/v1/reports/generate-async?${params}`, {
    method: "POST",
  });
  const { job_id, events_url, download_url } = await res.json();

  // 2. Seguir progreso con SSE
  await new Promise((resolve, reject) => {
    const source = new EventSource(`${BASE_URL}${events_url}`);

    source.onmessage = (e) => {
      const { step, message, progress } = JSON.parse(e.data);
      console.log(`[${progress}%] ${message}`);

      if (step === "done") {
        source.close();
        resolve();
      }
      if (step === "failed") {
        source.close();
        reject(new Error(message));
      }
    };

    source.onerror = () => {
      source.close();
      reject(new Error("SSE connection error"));
    };
  });

  // 3. Descargar Excel
  const file = await fetch(`${BASE_URL}${download_url}`);
  const blob = await file.blob();
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "reporte_sectores.xlsx";
  a.click();
  URL.revokeObjectURL(url);
}
```

---

## Errores comunes

| Situación | Comportamiento |
|-----------|---------------|
| Gemini no disponible (503/429) | El backend reintenta automáticamente (hasta 5 veces). Si todos fallan, las columnas cualitativas quedan vacías pero el Excel se genera igual. El job termina en `done`, no en `failed`. |
| PDFs regulatorios no disponibles | El análisis de PDFs se omite; la búsqueda web sigue funcionando. |
| `use_llm=false` | Genera el Excel solo con datos del SBS (~15s). Columnas F/G/H/I/E vacías. Útil para testing. |
| Job expirado (>2h) | El endpoint devuelve `404`. Crear un nuevo job. |

---

## CORS

El servidor acepta peticiones desde cualquier origen (`*`). Si el frontend está en producción,
pedir al backend que restrinja `allow_origins` al dominio específico.

---

## Notas sobre el Excel generado

El archivo tiene 2 hojas:

- **Sheet 1 — Análisis cualitativo:** rankings de empresas (cols D/E), análisis LLM (cols F/G/H/I), benchmarks globales (col E), fuentes (col M)
- **Sheet 2 — Datos financieros:** tablas de ingresos/primas de los últimos 3 años por empresa, en formato fijo

Los 3 años del Excel dependen del semestre seleccionado:
- `2024-H2` → datos de 2022, 2023, 2024
- `2025-H1` → datos de 2022, 2023, 2024
- `2025-H2` → datos de 2023, 2024, 2025
