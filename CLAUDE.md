# Reporte Sector — Documentación del Proyecto

## Descripción

Automatización de inteligencia comercial para Neo. Genera un informe Excel en formato fijo
analizando datos financieros regulatorios del Perú (SBS) con IA generativa (Gemini).

**Sectores:** Banca y Seguros (regulados por SBS, únicos con datos machine-readable estables).
**Referencia:** `Inteligencia comercial - sectores priorizados Neo (act. 03_2025) (1).xlsx`

---

## Arquitectura

```
reporte-sector/
├── app/
│   ├── main.py                        # FastAPI — sync + async endpoints + SSE + CORS
│   ├── core/config.py                 # Settings (pydantic-settings) + MONTH_MAP
│   ├── models/
│   │   ├── sector.py                  # SectorAnalysis, SectorFinancialData, ReportData
│   │   └── job.py                     # JobStatus, JobState, AsyncJobResponse (async API)
│   ├── templates/excel_template.py    # ExcelTemplateBuilder — determinista, sin LLM
│   └── services/
│       ├── document_fetcher.py        # XLS/PDFs SBS+BCRP, caché local, GCS upload
│       ├── sbs_parser.py              # XLS bytes → SectorFinancialData (xlrd/openpyxl)
│       ├── sector_data_service.py     # Fetch + parse + build_*_analysis()
│       ├── drive_uploader.py          # Subida a Google Drive (service account u OAuth)
│       ├── job_manager.py             # Jobs en memoria + historial SSE (async API)
│       ├── llm_analyzer.py            # Gemini: context cache + retries + structured output
│       ├── report_generator.py        # Orquestador: datos + cache + LLM + progress_callback
│       └── excel_builder.py           # Wrapper ExcelTemplateBuilder con validación G/H
├── tests/
│   ├── test_excel_template.py         # 19 tests — estructura + estilos
│   ├── test_document_fetcher.py       # 25 tests — URL builders, caché, fetch mock
│   ├── test_sbs_parser.py             # 34 tests — parser con fixtures XLS reales
│   └── fixtures/
│       ├── sample_sector_data.py      # Datos de referencia: BANCA_FINANCIAL, SEGUROS_FINANCIAL
│       └── sbs/                       # XLS reales (B-2201, S-203, S-342 × 2022-2024)
├── scripts/
│   ├── generate_test_template.py      # output/test_template.xlsx + 64 checks
│   ├── generate_report_from_fixtures.py  # Validación end-to-end: 99/99 checks
│   ├── authorize_drive.py             # Genera drive_token.json para OAuth local
│   ├── download_sbs_fixtures.py       # Descarga XLS → tests/fixtures/sbs/
│   └── inspect_sbs_xls.py            # Inspecciona estructura de un XLS del SBS
└── output/                            # Archivos generados (gitignore)
```

---

## Stack

| Componente | Tecnología | Versión |
|-----------|-----------|---------|
| API | FastAPI + uvicorn | ≥0.115 / ≥0.30 |
| Modelos | Pydantic v2 + pydantic-settings | ≥2.7 |
| Excel | openpyxl | ≥3.1 |
| HTTP | httpx (async) | ≥0.27 |
| PDF | PyMuPDF + pymupdf4llm | ≥1.24 |
| XLS | xlrd | ≥2.0 |
| LLM | google-genai SDK | ≥1.0 |
| GCS | google-cloud-storage | ≥2.16 |
| Deploy | Google Cloud Run | — |
| Tests | pytest + respx | ≥8.0 / ≥0.21 |
| Paquetes | **uv** | ≥0.11 |

---

## Setup Local

```bash
uv venv && .venv\Scripts\activate     # Windows
uv pip install -r requirements.txt
cp .env.example .env                  # Añadir GOOGLE_API_KEY

uv run uvicorn app.main:app --reload  # Servidor dev

# Verificación rápida de cada fase:
uv run python scripts/generate_test_template.py       # Fase 1: 64 PASS
uv run python scripts/generate_report_from_fixtures.py # Fase 2: 99/99 PASS
uv run pytest tests/ -v -m "not integration"          # 78 PASS (sin red)

# Reporte completo con LLM (síncrono):
curl -X POST "http://localhost:8000/v1/reports/generate-from-sources?use_llm=true" \
  --output output/reporte.xlsx

# Reporte asíncrono (con seguimiento de progreso):
curl -s -X POST "http://localhost:8000/v1/reports/generate-async?use_llm=true"
# → {"job_id":"...", "status_url":"/v1/reports/.../status", ...}
curl -N "http://localhost:8000/v1/reports/{job_id}/events"  # SSE stream
curl "http://localhost:8000/v1/reports/{job_id}/download" --output output/reporte.xlsx
```

> **Windows:** PyMuPDF requiere VC++ Redistributable 2022 x64.
> `winget install --id Microsoft.VCRedist.2015+.x64`

---

## Variables de Entorno

| Variable | Descripción | Default |
|---------|------------|---------|
| `GOOGLE_API_KEY` | API key de Google AI Studio | — (requerida para LLM) |
| `GEMINI_MODEL` | Gemini Flash: web search F/I/E | `gemini-2.5-flash` |
| `GEMINI_PRO_MODEL` | Gemini Pro: análisis documental G/H | `gemini-2.5-pro` |
| `GCS_BUCKET` | Bucket GCS para caché en Cloud Run | — (opcional; caché local si vacío) |
| `GOOGLE_DRIVE_FOLDER_ID` | ID de la carpeta de Drive destino | — (opcional) |
| `GOOGLE_DRIVE_CREDENTIALS_JSON` | JSON del service account para Drive | — (requerido si Drive activo) |
| `CACHE_DIR` | Directorio caché local | `.cache/sbs` |
| `CACHE_TTL_HOURS` | TTL caché local | `24` |
| `DEBUG` | Modo debug FastAPI | `false` |

> Drive requiere un service account **dedicado** (`drive-uploader@...`). Las credenciales ADC del
> runtime de Cloud Run no cubren Google Workspace APIs. Ver DEPLOY.md para el setup completo.

---

## Estado de Implementación

| Fase | Estado | Descripción |
|------|--------|-------------|
| **1 — Plantilla Excel** | ✅ COMPLETADA | ExcelTemplateBuilder determinista, 19 tests |
| **2 — Adquisición de Datos** | ✅ COMPLETADA | XLS SBS → Sheet 2 + rankings auto, 99/99 checks |
| **3 — Análisis LLM** | ✅ COMPLETADA | Gemini Pro (G/H) + Flash web search (F/I/E) |
| **4 — API Async + SSE** | ✅ COMPLETADA | Jobs en memoria, SSE progress, frontend-ready |
| **5 — Context Caching** | ✅ COMPLETADA | PDFs subidos 1 vez, ~50% ahorro tokens PDF |

### Endpoints

```
GET  /health
POST /v1/reports/generate                       # Fase 1: ReportData manual en body
POST /v1/reports/generate-from-sources          # Fases 2+3: síncrono, bloquea hasta fin
     ?sectors=Banca&sectors=Seguros             #   (default: ambos)
     &semestre=2024-H2                          #   (default: último publicado)
     &use_llm=true                              #   false → sin Gemini (modo Fase 2)

POST /v1/reports/generate-async                 # Fases 2+3: asíncrono, retorna job_id
GET  /v1/reports/{job_id}/status                # Estado del job (polling)
GET  /v1/reports/{job_id}/events                # Stream SSE de progreso (frontend)
GET  /v1/reports/{job_id}/download              # Descarga el Excel cuando status=done
```

**Lógica del parámetro `semestre`:**
- Formato: `YYYY-H1` (mayo) o `YYYY-H2` (noviembre)
- Default: auto-detectado por fecha (`app/core/config.get_latest_semester()`)
  - mes < 5 → H2 del año anterior
  - 5 ≤ mes < 11 → H1 del año actual
  - mes ≥ 11 → H2 del año actual
- Deriva los 3 años diciembre para el Excel: `H2 YYYY → [YYYY-2, YYYY-1, YYYY]`; `H1 YYYY → [YYYY-3, YYYY-2, YYYY-1]`
- Selecciona la edición del IESF/REF para el análisis LLM: H1→edición 1 (mayo), H2→edición 2 (noviembre)

### Flujo Fases 3–5

```
fetch_all_financial_data()          → SectorFinancialData   (XLS SBS)
build_sector_analyses()             → SectorAnalysis base   (rankings)
_fetch_regulatory_pdfs()            → [(nombre, bytes)]     (IESF-SBS + REF-BCRP)
create_pdf_cache()                  → cache_name | None     (Gemini context cache)
enrich_with_web_search()            → SectorAnalysis + F/I/E (Gemini Flash + Search)
enrich_with_llm(cached_content_name)→ SectorAnalysis + G/H  (Gemini Pro + caché)
delete_pdf_cache()                  →                       (cleanup)
ExcelTemplateBuilder.to_bytes()     → bytes xlsx
```

**Modelos activos:**
- Gemini Pro (`gemini-2.5-pro`): análisis documental PDFs → columnas G/H
- Gemini Flash (`gemini-2.5-flash`): búsqueda web Google Search → columnas F/I/E

**Context Caching:**
Los PDFs regulatorios (IESF ~2.5MB ≈ 500K tokens) se suben una sola vez a la caché
de Gemini antes de analizar ambos sectores. El segundo sector usa la caché sin re-subir
los PDFs, reduciendo ~50% el consumo de tokens de PDF.
- TTL: 10 minutos (cubre ambos sectores + pausa de 15s)
- Fallback automático a modo inline si el modelo no soporta context caching

**PDFs de contexto:**
- IESF — `sbs.gob.pe/Portals/0/IESF-{año}-{ed}[A].pdf` (ed 1=mayo, 2=noviembre)
- REF — `bcrp.gob.pe/docs/.../ref-{mes}-{año}.pdf` (mes=mayo/noviembre)

> El REF del BCRP solo está disponible desde mayo; entre enero–abril solo se usa el IESF.
> Ambos fetchers prueban variantes de URL; `_is_valid_pdf()` descarta respuestas HTML con 200.

**Eventos SSE (`GET /v1/reports/{job_id}/events`):**
```
init → fetch_xls → parse_xls → fetch_pdfs → cache_pdfs
→ llm_web_banca → llm_web_seguros
→ llm_pdf_banca → llm_pdf_seguros
→ build_excel → done (ó failed)
```
Cada evento: `data: {"step":"...", "message":"...", "progress":N, "timestamp":"..."}\n\n`
Al reconectar, el historial completo se replica desde el inicio.

---

## Datos SBS — Referencia Técnica

### URLs del Boletín Estadístico

```
https://intranet2.sbs.gob.pe/estadistica/financiera/{año}/{mes_es}/{código}-{abrev}{año}.XLS
```

| Código | Contenido | Uso |
|--------|-----------|-----|
| `B-2201` | Balance General + G&P | Banca (fuente principal) |
| `S-342` | Ranking de Primas por Ramos | Seguros — `revenue_table` (primas ganadas netas) |
| `S-203` | Resultados por Empresa | Seguros — `profit_or_share_table` (utilidad neta del ejercicio) |

**MONTH_MAP** en `config.py`: SBS usa "Setiembre" (no "Septiembre"), abrev "se".
El fetcher intenta Diciembre primero, fallback a Noviembre.

### Quirks del Parser (críticos)

**B-2201** — extensión `.XLS` pero es XLSX (ZIP); detectar con magic bytes `PK\x03\x04`.
Offsets fijos: fila 6=bancos, fila 9=INGRESOS FINANCIEROS, fila 79=RESULTADO NETO DEL EJERCICIO.

**S-342** — XLS binario real (xlrd). Hoja `P005`, filas desde 10. Montos en **Soles** → `/1000`.
Quirks:
1. `break` al primer "Total" (evita subtotales de ramos que sobrescriben el total de mercado)
2. `_clean_name()` elimina anotaciones `(n)` de pie de página (ej. "Mapfre Perú (1)")
3. "La Positiva" + "La Positiva Vida" se consolidan bajo un solo nombre (post-procesamiento)
4. Mapfre 2022: el parser toma solo el valor principal de la tabla (diff ~547K vs referencia; documentado en `sample_sector_data.py`)

**S-203** — XLS binario real (xlrd). Hoja `P002`. Búsqueda de fila por label (no offset fijo):
busca "UTILIDAD" + "NETA" en columna A; extrae valores en columna `company_col + 2` (TOTAL).
"La Positiva" consolida "LA POSITIVA" + "LA POSITIVA VIDA" sumando ambas filas.

Si el SBS cambia el layout: `uv run python scripts/inspect_sbs_xls.py` para rediagnosticar.

### Columnas Sheet 1

| Col | Origen |
|-----|--------|
| D — Ranking Ventas | Auto desde `revenue_table` (sort 2024 desc) |
| E — Ranking Utilidades | Banca: auto desde `profit_or_share_table`. Seguros: fixture fijo |
| F — Competencia Futura | **Gemini Flash** + Google Search |
| G — Retos Principales | **Gemini Pro** (IESF + REF vía context cache) |
| H — Tendencias | **Gemini Pro** (IESF + REF vía context cache) |
| I — Benchmark Global | **Gemini Flash** + Google Search |
| M — Fuentes | URLs reales de los PDFs descargados |

### Sheet 2 — Detalle Excel

Estructura por sector (Banca y Seguros):
- **Fila 1**: título izquierdo + título derecho + hipervínculo "Fuente: SBS" en col N (texto pequeño azul)
- **Fila 2**: unidad de medida izquierda y derecha ("Valor nominal (Miles Soles)")
- **Fila 3**: encabezados de tabla (fill azul oscuro `#0A29CD`, fuente blanca)
- **Filas 4+**: datos de empresas — hasta 8 por tabla; columna F/M = sparkline (inyectado vía XML)

Ambas tablas (izquierda y derecha) usan formato `#,##0` (Miles Soles enteros).
- **Banca izq.**: Ingresos Financieros (B-2201 fila 9)
- **Banca der.**: Utilidad Neta del Ejercicio — RESULTADO NETO DEL EJERCICIO (B-2201 fila 79)
- **Seguros izq.**: Primas Ganadas Netas (S-342)
- **Seguros der.**: Utilidad Neta del Ejercicio (S-203 P002)

---

## Comportamiento LLM en Producción

- **Context Cache**: los PDFs se suben UNA VEZ a la caché de Gemini antes del primer sector; el segundo sector los referencia sin re-subir (~50% ahorro en tokens de PDF)
- **Fallback inline**: si el modelo no soporta context caching, se usa `Part.from_bytes()` por sector
- **Web search**: Gemini Flash con grounding → no usa response_schema (incompatible); el output se parsea con secciones `### NOMBRE`
- **Retries Pro**: 5 intentos, backoff exponencial desde 10s (cubre spikes 503/429)
- **Retries Flash**: 3 intentos, backoff exponencial desde 5s
- **Pausa entre sectores**: 15s (Pro) / 5s (Flash) para no saturar la API
- **Degradación graceful**: si LLM falla tras reintentos, las columnas afectadas quedan vacías; el Excel se genera igual
- **SSE polling**: el stream SSE usa polling de historial a 500ms; reconexión segura (replay completo)
- **GCS_BUCKET vacío**: caché local `.cache/sbs/` con TTL 24h. En Cloud Run, configurar GCS para caché compartida entre instancias.

---

## Mejoras Identificadas

### Alta prioridad

1. **BCRP REF false-positive en fetcher** — `find_latest_bcrp_ref()` usa HEAD/GET; el servidor BCRP devuelve 200 con HTML para URLs inexistentes. Mitigado con `_is_valid_pdf()` en `report_generator.py`, pero el fix correcto es verificar `Content-Type: application/pdf` en la respuesta HEAD antes de cachear.

2. **Tests para Fase 3** — `llm_analyzer.py`, `report_generator.py`, `excel_builder.py`, `job_manager.py` no tienen tests. Añadir mocks de `google.genai` para cubrir: structured output correcto, manejo de 503, degradación sin PDFs, context caching fallback, eventos SSE.

### Media prioridad

4. **JobManager multi-instancia** — El almacenamiento en-memory no se comparte entre workers de uvicorn. Para producción multi-instancia usar Redis pub/sub como backend del `job_manager`.

5. **Seguros ranking_utilidades desde XLS** — La columna E de Seguros (Sheet 1) actualmente viene de Gemini Flash web search. El S-203 ya se usa para `profit_or_share_table` en Sheet 2; evaluar derivar el ranking E directamente de ese dato sin depender de búsqueda web.

6. **test_download_pdf_real desactualizado** — El test de integración usa `build_sbs_iesf_url(2024, 2)` directamente; la URL real es `IESF-2024-2A.pdf` (con sufijo A). Actualizar para usar `find_latest_sbs_iesf()`.

7. **Fallback a REF del año anterior** — Entre enero y abril el REF más reciente es del año anterior. `find_latest_bcrp_ref()` ya retrocede años, pero el log muestra que la búsqueda termina encontrando HTML. Añadir test de integración que verifique qué PDF real se usa.

### Baja prioridad

8. **Caché de análisis LLM** — Si el mismo par (sector + versión de PDF) ya fue analizado, devolver resultado cacheado sin re-llamar a Gemini.

9. **Parámetro `periodo`** — Añadir parámetro de mes/año explícito (ej. `2025-11`) sin inferir desde "el más reciente".

10. **Logging estructurado** — Cambiar a JSON logs para Cloud Logging (facilita alertas y dashboards en GCP).

---

## Deploy en Cloud Run

**Proyecto:** `automatizacion-cliente` · **Región:** `us-east1`  
**URL:** `https://reporte-sector-421322092403.us-east1.run.app`

```powershell
# Deploy / redeploy (mantiene env vars y secretos existentes)
gcloud run deploy reporte-sector --source . --region us-east1

# Secretos activos (siempre pasar TODOS juntos con --set-secrets)
# GOOGLE_API_KEY         → Secret Manager: google-api-key
# GOOGLE_DRIVE_CREDENTIALS_JSON → Secret Manager: drive-sa-key

# Drive: carpeta configurada
# GOOGLE_DRIVE_FOLDER_ID = 1kk-AK274iFCRsDEAfL3cdLE-h2LJkjzb
# SA: drive-uploader@automatizacion-cliente.iam.gserviceaccount.com
#     miembro de la Unidad Compartida "PROYECTOS CLIENTES" con rol Gestor de contenido
```

Ver `DEPLOY.md` para la guía completa paso a paso.

> Sin `GCS_BUCKET`, cada instancia de Cloud Run tiene caché independiente → re-downloads en frío.  
> Con `max-instances 1` (configuración actual) no es problema.
