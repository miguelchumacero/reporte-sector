# Reporte Sector

Automatización de inteligencia comercial por sectores para Neo. Genera un informe Excel en formato fijo analizando documentos regulatorios financieros del Perú (SBS, BCRP) con IA generativa (Gemini), complementado con búsqueda web para sectores no financieros.

## Stack Técnico

| Componente | Tecnología | Versión |
|-----------|-----------|---------|
| API | FastAPI + uvicorn | ≥0.115 / ≥0.30 |
| Modelos | Pydantic v2 + pydantic-settings | ≥2.7 |
| Excel | openpyxl | ≥3.1 |
| HTTP client | httpx (async) | ≥0.27 |
| PDF (Fase 2) | PyMuPDF (fitz) | ≥1.24 |
| XLS (Fase 2) | xlrd | ≥2.0 |
| LLM (Fase 3) | google-genai SDK | ≥1.0 |
| GCS (Fase 3) | google-cloud-storage | ≥2.16 |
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

> **Nota:** En Windows, evita usar Python de la Microsoft Store; `uv venv` crea un entorno limpio sin problemas de DLL.

### 2. Instalar dependencias

```bash
uv pip install -r requirements.txt
```

### 3. Configurar variables de entorno

```bash
cp .env.example .env
```

Edita `.env` con:
- `GOOGLE_API_KEY` — API key de Google AI Studio (Fase 3)
- `GCS_BUCKET` — Bucket GCS para cachear PDFs (Fase 3)
- `DEBUG` — Modo debug FastAPI (opcional)
- `CACHE_DIR` — Directorio caché local (default: `.cache/sbs`)
- `CACHE_TTL_HOURS` — TTL del caché en horas (default: 24)

### 4. Correr servidor de desarrollo

```bash
uv run uvicorn app.main:app --reload
```

La API estará disponible en `http://localhost:8000` (Swagger UI en `/docs`).

### 5. Ejecutar tests

```bash
# Tests unitarios (sin red)
uv run pytest tests/ -v -m "not integration"

# Tests de integración (requiere red + fixtures)
uv run pytest tests/ -v -m integration
```

### 6. Scripts útiles

```bash
# Generar plantilla de prueba (Fase 1)
uv run python scripts/generate_test_template.py

# Descargar fixtures XLS reales del SBS (una sola vez)
uv run python scripts/download_sbs_fixtures.py

# Inspeccionar estructura interna de XLS
uv run python scripts/inspect_sbs_xls.py output/archivo.XLS
```

## Arquitectura

```
reporte-sector/
├── app/
│   ├── main.py                        # FastAPI — endpoints /v1/reports/*
│   ├── core/config.py                 # Settings (pydantic-settings) + MONTH_MAP
│   ├── models/
│   │   ├── sector.py                  # SectorAnalysis, SectorFinancialData, ReportData
│   │   └── report.py                  # GenerateReportRequest (Fase 3)
│   ├── templates/
│   │   └── excel_template.py          # ExcelTemplateBuilder — determinista
│   └── services/
│       ├── document_fetcher.py        # (Fase 2) Descarga XLS/PDFs + caché
│       ├── pdf_processor.py           # (Fase 2) Extracción texto/tablas con PyMuPDF
│       ├── sbs_parser.py              # (Fase 2) XLS bytes → SectorFinancialData
│       ├── sector_data_service.py     # (Fase 2) Orquestador por sector
│       ├── llm_analyzer.py            # (Fase 3) Análisis con Gemini
│       ├── report_generator.py        # (Fase 3) Orquestador completo
│       └── excel_builder.py           # (Fase 3) Rellena columnas con LLM
├── tests/
│   ├── test_excel_template.py         # 19 tests: estructura + estilos
│   ├── test_document_fetcher.py       # 25 tests: URLs, caché, mock fetch
│   ├── test_pdf_processor.py          # 11 tests (skip si falta VC++ Runtime)
│   ├── test_sbs_parser.py             # 34 tests: parser XLS con fixtures
│   └── fixtures/
│       ├── sample_sector_data.py      # Datos de ejemplo reales
│       └── sbs/                       # XLS descargados (gitignore)
├── scripts/
│   ├── generate_test_template.py      # Genera output/test_template.xlsx
│   ├── download_sbs_fixtures.py       # Descarga XLS del SBS
│   └── inspect_sbs_xls.py             # Inspecciona XLS
├── output/                            # Archivos generados (gitignore)
└── .cache/                            # Caché local (gitignore)
```

## Fases de Implementación

### ✓ Fase 1 — Plantilla Excel (COMPLETADA)

Estructura del proyecto + plantilla Excel determinista.

**Verificación:**
```bash
uv run pytest tests/test_excel_template.py -v   # → 19 PASS
```

### ✓ Fase 2 — Adquisición de Datos (COMPLETADA)

Descarga y parseo de datos reales del Boletín Estadístico SBS, IESF y REF.

**Fuentes:**
- **SBS Boletín Estadístico:** `intranet2.sbs.gob.pe` (B-2201, S-203, S-342)
- **SBS IESF:** Informe de Estabilidad Financiera (PDF)
- **BCRP REF:** Reporte de Estabilidad Financiera (PDF)

**Verificación:**
```bash
uv run pytest tests/ -v -m "not integration"    # → 92 PASS (sin red)
```

### ⏳ Fase 3 — Análisis LLM (EN DESARROLLO)

Análisis con Gemini para rellenar columnas G (Retos) y H (Tendencias).

**Modelos recomendados:**
- `gemini-2.5-pro` — análisis profundo, máxima calidad (1M context)
- `gemini-2.0-flash` — iteración rápida, costo reducido

**Endpoints:**
```
POST /v1/reports/generate?periodo=2025-11&sectors=Banca
→ output/reporte_{periodo}_{timestamp}.xlsx
```

## Variables de Entorno

| Variable | Descripción | Requerida | Default |
|---------|------------|---------|---------|
| `GOOGLE_API_KEY` | API key Google AI Studio | Fase 3 | — |
| `GEMINI_MODEL` | Modelo Gemini | No | `gemini-2.5-pro` |
| `GCS_BUCKET` | Bucket GCS para caché | Fase 3 | — |
| `DEBUG` | Modo debug FastAPI | No | `False` |
| `CACHE_DIR` | Directorio caché local | No | `.cache/sbs` |
| `CACHE_TTL_HOURS` | TTL caché en horas | No | `24` |
| `SBS_INTRANET_URL` | URL base SBS | No | configurado |

## Requisitos del Sistema

- **Python:** 3.10+
- **Windows:** Visual C++ Redistributable 2022 x64 (para PyMuPDF)
  ```bash
  winget install --id Microsoft.VCRedist.2015+.x64
  ```

## Deploy en Google Cloud Run

```bash
# Build e push de imagen
gcloud builds submit --tag gcr.io/{PROJECT_ID}/reporte-sector

# Deploy
gcloud run deploy reporte-sector \
  --image gcr.io/{PROJECT_ID}/reporte-sector \
  --platform managed \
  --region us-central1 \
  --set-env-vars GOOGLE_API_KEY={KEY},GCS_BUCKET={BUCKET}
```

## Notas Importantes

- Los informes SBS y BCRP se publican en **mayo y noviembre** de cada año
- El Boletín Estadístico SBS se actualiza mensualmente
- Los datos de **Diciembre** de cada año son el snapshot anual de referencia
- El parser XLS usa offsets fijos confirmados empíricamente. Si SBS cambia el layout, ejecuta `scripts/inspect_sbs_xls.py`
- Para sectores no regulados (Telecom, Retail, Belleza): datos de fixtures con fuentes documentadas

## Licencia

Privado — Neo
