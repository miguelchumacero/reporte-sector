# Flujo completo de automatización — Reporte Sector Neo

## Qué hace el sistema

Genera un archivo Excel (`reporte_sectores.xlsx`) con inteligencia comercial sobre los sectores **Banca** y **Seguros** en Perú, combinando:

- **Datos financieros reales** del SBS (descargados automáticamente)
- **Análisis cualitativo** generado por Gemini a partir de informes regulatorios (IESF + REF)
- **Búsqueda web** via Gemini Flash + Google Search para competencia y benchmarks

El Excel tiene 2 hojas:
- **Sheet 1 "Sector"** — resumen por sector: rankings, retos, tendencias, benchmark, competencia futura
- **Sheet 2 "Detalle Excel"** — tablas financieras de los últimos 3 años (diciembre)

---

## Endpoints disponibles

### Síncrono (bloquea hasta completar)
```
POST /v1/reports/generate-from-sources
     ?semestre=2024-H2   ← opcional (default: último publicado)
     &sectors=Banca      ← opcional (default: Banca + Seguros)
     &use_llm=true       ← opcional (default: true)
```
Retorna el archivo `.xlsx` directamente. Demora ~90–180s con LLM.

### Asíncrono + SSE (recomendado para frontend)
```
POST /v1/reports/generate-async
     ?semestre=2024-H2&use_llm=true
→ {job_id, status_url, events_url, download_url}

GET  /v1/reports/{job_id}/events     ← stream SSE de progreso
GET  /v1/reports/{job_id}/status     ← polling JSON del estado
GET  /v1/reports/{job_id}/download   ← descarga .xlsx cuando done
```

**Flujo recomendado para el frontend:**
1. `POST generate-async` → recibir `job_id`
2. Conectar al SSE `GET /events` → mostrar barra de progreso
3. Al recibir evento `step="done"` → habilitar botón de descarga
4. `GET /download` → descargar el Excel

---

## Determinación del semestre

**`app/core/config.get_latest_semester()`**:

| Fecha actual | Semestre default |
|---|---|
| enero–abril | H2 del año anterior (ej. 2025-H2 si estamos en ene–abr 2026) |
| mayo–octubre | H1 del año actual |
| noviembre–diciembre | H2 del año actual |

**`semester_to_years()`**:

| Semestre | Años Excel |
|---|---|
| `YYYY-H2` | `[YYYY-2, YYYY-1, YYYY]` |
| `YYYY-H1` | `[YYYY-3, YYYY-2, YYYY-1]` |

Ejemplo: `2024-H2` → años `[2022, 2023, 2024]`

---

## Flujo paso a paso

```
POST /generate-async  ó  /generate-from-sources
        │
        ▼  (async: retorna job_id inmediatamente y lanza _run_report_job)
┌──────────────────────┐
│  1. init             │  Resolución de semestre y años  [5%]
└──────────┬───────────┘
           │
           ▼
┌──────────────────────┐
│  2. fetch_xls        │  Descarga XLS SBS en paralelo  [15%]
│  document_fetcher.py │  B-2201 (Banca) + S-342/S-203 (Seguros) × 3 años
└──────────┬───────────┘
           │
           ▼
┌──────────────────────┐
│  3. parse_xls        │  sbs_parser.py → SectorFinancialData  [30%]
└──────────┬───────────┘  + sector_data_service.py → SectorAnalysis base
           │
     use_llm=true?
           │
        ┌──┴──┐
       SÍ     NO
        │      └──────────────────────────────┐
        ▼                                     │
┌──────────────────────┐                     │
│  4. fetch_pdfs       │  IESF-SBS + REF-BCRP [42%]
│  report_generator.py │  validados con magic bytes %PDF
└──────────┬───────────┘
           │
           ▼
┌──────────────────────┐
│  5. cache_pdfs       │  Context Cache Gemini  [50%]
│  llm_analyzer.py     │  Sube los PDFs UNA VEZ para ambos sectores
│                      │  → ~50% ahorro en tokens de PDF
│                      │  Fallback: inline si modelo no soporta caché
└──────────┬───────────┘
           │
           ▼
┌──────────────────────┐
│  6. llm_web_*        │  Gemini Flash + Google Search  [55–65%]
│  llm_analyzer.py     │  Columnas F (competencia) + I (benchmark)
│                      │  + E Seguros (ranking utilidades)
│                      │  Procesamiento secuencial con 5s de pausa
└──────────┬───────────┘
           │
           ▼
┌──────────────────────┐
│  7. llm_pdf_*        │  Gemini Pro + caché de contexto  [68–82%]
│  llm_analyzer.py     │  Columnas G (retos) + H (tendencias)
│                      │  Procesamiento secuencial con 15s de pausa
│                      │  Cleanup automático de caché al finalizar
└──────────┬───────────┘
           │
           └───────────┬───────────┘
                       │
                       ▼
        ┌──────────────────────┐
        │  8. build_excel      │  ExcelTemplateBuilder  [92%]
        │  excel_template.py   │  Sheet 1 + Sheet 2
        └──────────┬───────────┘
                   │
                   ▼
           job.status = DONE   →   GET /download → bytes .xlsx
```

---

## Paso 2: Descarga de XLS del SBS

**Archivo:** `app/services/document_fetcher.py`

Para cada sector y cada año:

```
URL: https://intranet2.sbs.gob.pe/estadistica/financiera/{año}/{Mes}/{código}-{abrev}{año}.XLS

Códigos:
  B-2201  → Banca: revenue (ingresos financieros) + profit (utilidad neta)
  S-342   → Seguros: revenue (primas ganadas netas)
  S-203   → Seguros: profit (utilidad neta del ejercicio)

Estrategia de mes:
  1. Intenta Diciembre  (mes 12)
  2. Si 404 → fallback a Noviembre (mes 11)
```

**Caché:** Los archivos se guardan en `.cache/sbs/` (local) o GCS (producción).
TTL: 24 horas. En la segunda solicitud del mismo día, se usa caché directo.

---

## Paso 3: Parseo de XLS → modelo

**Archivo:** `app/services/sbs_parser.py`

### Banca (B-2201)

El archivo tiene extensión `.XLS` pero es formato XLSX (ZIP). Se detecta por magic bytes `PK\x03\x04`.

```
Hoja '2' (Estado de Ganancias y Pérdidas):
  Fila 6  → nombres de bancos
  Fila 9  → INGRESOS FINANCIEROS          → revenue_table
  Fila 79 → RESULTADO NETO DEL EJERCICIO  → profit_or_share_table
  Cada banco ocupa columnas cada 4; la columna TOTAL = nombre_col + 2
```

### Seguros — S-342 (revenue) + S-203 (profit)

Archivos XLS binarios (Excel 97-2003). Se leen con `xlrd`.

**S-342** — Primas ganadas netas → `revenue_table`:
```
Hoja 'P005' (Ranking de Primas Netas):
  Filas desde 10:
    col 1 → nombre aseguradora
    col 2 → monto en SOLES → ÷1000 = Miles Soles  → revenue_table
  Primera fila "Total" → total del mercado asegurador
  Break al primer Total (evita subtotales de ramos)
```

**S-203** — Utilidad neta del ejercicio → `profit_or_share_table`:
```
Hoja 'P002' (Estado de Resultados por Empresa):
  Fila buscada por etiqueta "UTILIDAD NETA DEL EJERCICIO" (no offset fijo)
    col company_col + 2 → valor TOTAL de cada aseguradora
  Consolidar La Positiva + La Positiva Vida (suma de ambas filas)
```

---

## Paso 4: Análisis base (Sheet 1)

**Archivo:** `app/services/sector_data_service.py`

| Columna | Origen |
|---|---|
| **C — Periodo** | Semestre seleccionado |
| **D — Ranking Ventas** | Auto: sort por revenue del año más reciente |
| **E — Ranking Utilidades** | Banca: auto desde profit_table · Seguros: web search Gemini |
| **F — Competencia Futura** | Gemini Flash + Google Search |
| **G — Retos Principales** | Gemini Pro + PDFs regulatorios |
| **H — Tendencias** | Gemini Pro + PDFs regulatorios |
| **I — Benchmark Global** | Gemini Flash + Google Search |
| **M — Fuentes** | URLs reales de los PDFs descargados |

---

## Paso 5: Context Cache de PDFs (optimización de tokens)

**Archivo:** `app/services/llm_analyzer.py` — `create_pdf_cache()`

Los PDFs regulatorios (IESF ~2.5MB ≈ 500K tokens) se suben **una sola vez** a la
caché de contexto de Gemini antes de analizar ambos sectores.

```
Sin caché:   2 llamadas × 500K tokens PDF = 1M tokens de PDF
Con caché:   1 upload + 2 llamadas × 0 tokens PDF = ~50% ahorro
```

- TTL de la caché: 10 minutos (cubre ambos sectores + pausa de 15s entre ellos)
- Si el modelo activo no soporta context caching → fallback automático a inline
- La caché se elimina con `delete_pdf_cache()` al finalizar (en bloque `finally`)

---

## Paso 6: Análisis web (F/I/E) — Gemini Flash

**Archivo:** `app/services/llm_analyzer.py` — `analyze_sector_web()`

```python
# Para cada sector (Banca, luego Seguros con 5s de pausa):
response = client.models.generate_content(
    model="gemini-2.5-flash",
    contents=[prompt_del_sector],
    config=GenerateContentConfig(
        system_instruction="...",
        tools=[Tool(google_search=GoogleSearch())],
    ),
)
# Output: texto con secciones ### NOMBRE parseadas por _parse_web_sections()
```

**Resiliencia:** 3 reintentos con backoff exponencial (5s, 10s…) para 503/429.

---

## Paso 7: Análisis documental (G/H) — Gemini Pro

**Archivo:** `app/services/llm_analyzer.py` — `analyze_sector()`

```python
# Modo caché (preferido):
response = client.models.generate_content(
    model="gemini-2.5-pro",
    contents=[prompt_del_sector],       # solo el prompt, sin PDFs
    config=GenerateContentConfig(
        cached_content=cache.name,       # PDFs ya en caché
        response_mime_type="application/json",
        response_schema=SectorLLMOutput,
    ),
)

# Modo inline (fallback si caché no disponible):
contents = [Part.from_bytes(iesf), Part.from_bytes(ref), prompt]
response = client.models.generate_content(
    model="gemini-2.5-pro",
    contents=contents,
    config=GenerateContentConfig(
        system_instruction="...",
        response_mime_type="application/json",
        response_schema=SectorLLMOutput,
    ),
)
```

**Output estructurado:**
```json
{
  "retos_principales": "1. Morosidad creciente...\n2. ...\n3. ...",
  "tendencias": "- Digitalización...\n- ..."
}
```

**Resiliencia:**
- 5 reintentos con backoff exponencial (10s, 20s, 40s…) para 503/429
- 15s de pausa entre sectores para no saturar la API
- Si falla tras todos los reintentos: G/H vacíos, el Excel se genera igual

---

## Paso 8: Generación del Excel

**Archivo:** `app/templates/excel_template.py`

### Sheet 1 — "Sector"

```
Fila 1: headers (fondo gris, negrita)
Fila 2: Banca   (color azul en columna A)
Fila 3: Seguros (color verde en columna A)
Fila 5+: Glosario
```

### Sheet 2 — "Detalle Excel"

```
Sección Banca (col B-F, I-M):
  Tabla izquierda: Ingresos Financieros   → formato #,##0
  Tabla derecha:   Utilidades             → formato #,##0

Sección Seguros:
  Tabla izquierda: Primas Ganadas Netas   → formato #,##0
  Tabla derecha:   Participación Mercado  → formato 0.00%
  Bloque O-Q:      Total asegurador       → formato moneda PEN
```

Los **años de columna son dinámicos** según el semestre seleccionado.

---

## Sistema de Jobs Asíncronos

**Archivo:** `app/services/job_manager.py`

Estado en memoria por job:

| Campo | Descripción |
|---|---|
| `job_id` | Token URL-safe de 16 bytes |
| `status` | `pending` → `running` → `done` ó `failed` |
| `current_step` | Clave del paso actual (ej. `llm_pdf_banca`) |
| `current_message` | Texto legible para el frontend |
| `progress` | Entero 0–100 |
| `error` | Mensaje de error si `status=failed` |

**Historial:** Todos los eventos se guardan en `_history[job_id]`. Al reconectar el
SSE se replican desde el inicio, garantizando que el frontend no pierda progreso.

**Expiración:** Los jobs expiran automáticamente a las 2 horas. La limpieza se
dispara de forma oportunista al crear un nuevo job.

**Limitación conocida:** Almacenamiento en-memory → no se comparte entre múltiples
workers de uvicorn. Para producción multi-instancia, usar Redis pub/sub como backend.

---

## Caché y performance

```
Primera ejecución del día:
  XLS SBS:  ~18 HTTP requests (3 años × 2 sectores × intentos)
  PDFs:     ~2-4 HEAD + 2 GET requests para encontrar URLs
  Gemini:   1 upload caché + 2 llamadas Flash + 2 llamadas Pro
  Tiempo total: ~90-180s (dominado por Gemini Pro)

Siguientes ejecuciones (mismo día):
  XLS SBS:  0 HTTP requests (caché local TTL 24h)
  PDFs:     0 HTTP requests (caché local TTL 24h)
  Gemini:   2 llamadas Flash + 1 upload + 2 llamadas Pro (con cache)
  Tiempo total: ~60-120s
```

---

## Archivos clave por responsabilidad

| Responsabilidad | Archivo |
|---|---|
| Endpoints FastAPI (sync + async) | `app/main.py` |
| Orquestador principal + progress | `app/services/report_generator.py` |
| Jobs asíncronos + SSE en memoria | `app/services/job_manager.py` |
| Modelos de jobs (Pydantic) | `app/models/job.py` |
| Context Cache + retries Gemini | `app/services/llm_analyzer.py` |
| Descarga XLS y PDFs con caché | `app/services/document_fetcher.py` |
| Parseo XLS → modelos Pydantic | `app/services/sbs_parser.py` |
| Rankings + fixtures Sheet 1 | `app/services/sector_data_service.py` |
| Construcción Excel | `app/templates/excel_template.py` |
| Wrapper Excel con validación G/H | `app/services/excel_builder.py` |
| Modelos de datos del reporte | `app/models/sector.py` |
| Parámetro `semestre`, derivar años | `app/core/config.py` |

---

## Variables de entorno

| Variable | Requerida | Descripción |
|---|---|---|
| `GOOGLE_API_KEY` | Sí (si use_llm=true) | API key de Google AI Studio |
| `GEMINI_MODEL` | No | Default: `gemini-2.5-flash` (web search F/I/E) |
| `GEMINI_PRO_MODEL` | No | Default: `gemini-2.5-pro` (análisis documental G/H) |
| `GCS_BUCKET` | No (solo Cloud Run) | Bucket GCS para caché compartida entre instancias |
| `CACHE_DIR` | No | Default: `.cache/sbs` |
| `CACHE_TTL_HOURS` | No | Default: `24` |

---

## Ejemplos de uso

```bash
# --- Modo síncrono (simple) ---

# Reporte completo con Gemini (default: último semestre publicado)
curl -X POST "http://localhost:8000/v1/reports/generate-from-sources?use_llm=true" \
  --output output/reporte.xlsx

# Solo Banca, sin LLM (rápido, sin API key)
curl -X POST "http://localhost:8000/v1/reports/generate-from-sources?semestre=2024-H2&sectors=Banca&use_llm=false" \
  --output output/banca_2024h2.xlsx


# --- Modo asíncrono (para frontend) ---

# 1. Iniciar job
JOB=$(curl -s -X POST "http://localhost:8000/v1/reports/generate-async?use_llm=true" | python -c "import sys,json; print(json.load(sys.stdin)['job_id'])")

# 2. Seguir progreso (SSE)
curl -N "http://localhost:8000/v1/reports/$JOB/events"

# 3. Verificar estado (polling alternativo)
curl "http://localhost:8000/v1/reports/$JOB/status"

# 4. Descargar cuando status=done
curl "http://localhost:8000/v1/reports/$JOB/download" --output output/reporte_async.xlsx
```
