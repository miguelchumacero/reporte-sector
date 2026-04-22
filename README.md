# Reporte Sector

Automatización de inteligencia comercial por sectores para Neo. Genera un informe Excel en formato fijo analizando datos financieros regulatorios del Perú (SBS, BCRP) con IA generativa (Gemini), complementado con búsqueda web.

**Sectores cubiertos:** Banca y Seguros (únicos con datos machine-readable estables del SBS).

## Stack Técnico

| Componente | Tecnología | Versión |
|-----------|-----------|---------|
| API | FastAPI + uvicorn | ≥0.115 / ≥0.30 |
| Modelos | Pydantic v2 + pydantic-settings | ≥2.7 |
| Excel | openpyxl | ≥3.1 |
| HTTP client | httpx (async) | ≥0.27 |
| PDF | PyMuPDF + pymupdf4llm | ≥1.24 / ≥0.0.17 |
| XLS | xlrd | ≥2.0 |
| LLM | google-genai SDK | ≥1.0 |
| GCS | google-cloud-storage | ≥2.16 |
| Tests | pytest + respx | ≥8.0 / ≥0.21 |
| Gestor de paquetes | **uv** | ≥0.11 |
| Deploy | Google Cloud Run | — |

## Setup Local

### 1. Crear entorno virtual con uv

```bash
uv venv
```

Activa según tu sistema:
- **Windows:** `.venv\Scripts\activate`
- **Linux/macOS:** `source .venv/bin/activate`

> **Nota:** En Windows, evita usar Python de la Microsoft Store; `uv venv` crea un entorno limpio sin problemas de DLL (relevante para PyMuPDF).

### 2. Instalar dependencias

```bash
uv pip install -r requirements.txt
```

### 3. Configurar variables de entorno

```bash
cp .env.example .env
```

Edita `.env` con al menos:
- `GOOGLE_API_KEY` — API key de Google AI Studio (requerida para LLM)

El resto tiene defaults razonables. Ver tabla de variables más abajo.

### 4. Correr servidor de desarrollo

```bash
uv run uvicorn app.main:app --reload
```

La API estará disponible en `http://localhost:8000` (Swagger UI en `/docs`).

### 5. Verificación rápida

```bash
# Fase 1 — Plantilla Excel (64 checks)
uv run python scripts/generate_test_template.py

# Fase 2 — Datos SBS (99/99 checks, sin LLM)
uv run python scripts/generate_report_from_fixtures.py

# Tests unitarios (sin red)
uv run pytest tests/ -v -m "not integration"   # → 78 PASS
```

### 6. Generar un reporte completo

```bash
# Síncrono — bloquea hasta completar (~2-4 min con LLM)
curl -X POST "http://localhost:8000/v1/reports/generate-from-sources?use_llm=true" \
  --output output/reporte.xlsx

# Asíncrono — retorna job_id inmediatamente
curl -s -X POST "http://localhost:8000/v1/reports/generate-async?use_llm=true"
# → {"job_id":"...", "events_url":"...", "download_url":"..."}

curl -N "http://localhost:8000/v1/reports/{job_id}/events"   # SSE stream
curl "http://localhost:8000/v1/reports/{job_id}/download" --output output/reporte.xlsx
```

## Arquitectura

```
reporte-sector/
├── app/
│   ├── main.py                        # FastAPI — sync + async endpoints + SSE + CORS
│   ├── core/config.py                 # Settings (pydantic-settings) + MONTH_MAP
│   ├── models/
│   │   ├── sector.py                  # SectorAnalysis, SectorFinancialData, ReportData
│   │   └── job.py                     # JobStatus, JobState, AsyncJobResponse
│   ├── templates/
│   │   └── excel_template.py          # ExcelTemplateBuilder — determinista, sin LLM
│   └── services/
│       ├── document_fetcher.py        # XLS/PDFs SBS+BCRP, caché local, GCS upload
│       ├── sbs_parser.py              # XLS bytes → SectorFinancialData (xlrd/openpyxl)
│       ├── sector_data_service.py     # Fetch + parse + build_*_analysis()
│       ├── llm_analyzer.py            # Gemini: context cache + retries + structured output
│       ├── report_generator.py        # Orquestador: datos + caché + LLM + progress_callback
│       ├── excel_builder.py           # Wrapper ExcelTemplateBuilder con validación G/H
│       ├── job_manager.py             # Jobs en memoria + historial SSE
│       └── drive_uploader.py          # Subida a Google Drive (service account)
├── tests/
│   ├── test_excel_template.py         # 19 tests — estructura + estilos
│   ├── test_sbs_parser.py             # 34 tests — parser con fixtures XLS reales
│   └── fixtures/
│       ├── sample_sector_data.py      # Datos de referencia: BANCA_FINANCIAL, SEGUROS_FINANCIAL
│       └── sbs/                       # XLS reales B-2201, S-203, S-342 × 2022-2024 (gitignore)
├── scripts/
│   ├── generate_test_template.py      # output/test_template.xlsx + 64 checks
│   ├── generate_report_from_fixtures.py  # Validación end-to-end: 99/99 checks
│   ├── download_sbs_fixtures.py       # Descarga XLS → tests/fixtures/sbs/
│   ├── authorize_drive.py             # Genera drive_token.json para OAuth local
│   └── inspect_sbs_xls.py             # Inspecciona estructura de un XLS del SBS
└── output/                            # Archivos generados (gitignore)
```

## Fases de Implementación

| Fase | Estado | Descripción |
|------|--------|-------------|
| **1 — Plantilla Excel** | ✅ | ExcelTemplateBuilder determinista, 19 tests |
| **2 — Adquisición de Datos** | ✅ | XLS SBS → Sheet 2 + rankings auto, 99/99 checks |
| **3 — Análisis LLM** | ✅ | Gemini Pro (G/H) + Flash web search (F/I/E) |
| **4 — API Async + SSE** | ✅ | Jobs en memoria, SSE progress, frontend-ready |
| **5 — Context Caching** | ✅ | PDFs subidos 1 vez, ~50% ahorro tokens PDF |

## Variables de Entorno

| Variable | Descripción | Requerida | Default |
|---------|------------|---------|---------|
| `GOOGLE_API_KEY` | API key de Google AI Studio | Sí (con LLM) | — |
| `GEMINI_MODEL` | Gemini Flash — web search (cols F/I/E) | No | `gemini-2.5-flash` |
| `GEMINI_PRO_MODEL` | Gemini Pro — análisis PDFs (cols G/H) | No | `gemini-2.5-pro` |
| `GCS_BUCKET` | Bucket GCS para caché compartida en Cloud Run | No | — (caché local) |
| `GOOGLE_DRIVE_FOLDER_ID` | ID de la carpeta Drive destino | No | — |
| `GOOGLE_DRIVE_CREDENTIALS_JSON` | JSON del service account para Drive | No* | — |
| `CACHE_DIR` | Directorio caché local | No | `.cache/sbs` |
| `CACHE_TTL_HOURS` | TTL caché local en horas | No | `24` |
| `DEBUG` | Modo debug FastAPI | No | `false` |

> `GOOGLE_DRIVE_CREDENTIALS_JSON` es requerido si `GOOGLE_DRIVE_FOLDER_ID` está configurado.
> Las credenciales ADC de Cloud Run no cubren Google Workspace APIs.

## Endpoints

```
GET  /health
POST /v1/reports/generate                       # Fase 1: ReportData manual en body (testing)
POST /v1/reports/generate-from-sources          # Fases 2+3: síncrono, bloquea hasta fin
     ?sectors=Banca&sectors=Seguros             #   (default: ambos)
     &semestre=2024-H2                          #   (default: último publicado)
     &use_llm=true                              #   false → sin Gemini
POST /v1/reports/generate-async                 # Fases 2+3: asíncrono, retorna job_id
GET  /v1/reports/{job_id}/status                # Estado del job (polling)
GET  /v1/reports/{job_id}/events                # Stream SSE de progreso
GET  /v1/reports/{job_id}/download              # Descarga el Excel cuando status=done
```

Ver `API.md` para la referencia completa de integración frontend.

## Requisitos del Sistema

- **Python:** 3.10+
- **Windows:** Visual C++ Redistributable 2022 x64 (para PyMuPDF)
  ```bash
  winget install --id Microsoft.VCRedist.2015+.x64
  ```

## Deploy

Ver `DEPLOY.md` para la guía completa paso a paso en Google Cloud Run.

**Proyecto GCP:** `automatizacion-cliente` · **Región:** `us-east1`  
**URL:** `https://reporte-sector-421322092403.us-east1.run.app`

```powershell
# Redeploy rápido (mantiene secretos y env vars existentes)
gcloud run deploy reporte-sector --source . --region us-east1
```

## Licencia

Privado — Neo
