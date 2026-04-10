# Reporte Sector — Documentación del Proyecto

## Descripción

Automatización de inteligencia comercial por sectores para Neo. Genera un informe Excel
en formato fijo analizando documentos regulatorios financieros del Perú (SBS, BCRP) con
IA generativa (Gemini), complementado con búsqueda web para sectores no financieros.

**Excel de referencia:** `Inteligencia comercial - sectores priorizados Neo (act. 03_2025) (1).xlsx`

---

## Arquitectura

```
reporte-sector/
├── app/
│   ├── main.py                        # FastAPI — POST /v1/reports/generate
│   │                                  #           POST /v1/reports/generate-from-sources (Fase 2)
│   ├── core/config.py                 # Settings (pydantic-settings) + MONTH_MAP
│   ├── models/
│   │   ├── sector.py                  # SectorAnalysis, SectorFinancialData, ReportData
│   │   └── report.py                  # GenerateReportRequest (Fase 3)
│   ├── templates/
│   │   └── excel_template.py          # ExcelTemplateBuilder — determinista, sin LLM
│   └── services/
│       ├── document_fetcher.py        # (Fase 2) Descarga XLS/PDFs SBS/BCRP + caché local
│       ├── pdf_processor.py           # (Fase 2) Extracción texto/tablas con PyMuPDF
│       ├── sbs_parser.py              # (Fase 2) XLS bytes → SectorFinancialData (xlrd)
│       ├── sector_data_service.py     # (Fase 2) Orquestador por sector (fetcher + parser)
│       ├── llm_analyzer.py            # (Fase 3) Análisis con Gemini
│       ├── report_generator.py        # (Fase 3) Orquestador completo (datos + LLM)
│       └── excel_builder.py           # (Fase 3) Rellena columnas G/H con output LLM
├── tests/
│   ├── test_excel_template.py         # pytest: estructura + estilos del Excel (19 tests)
│   ├── test_document_fetcher.py       # pytest: URL builders, caché, fetch mock (25 tests)
│   ├── test_pdf_processor.py          # pytest: extracción PDF (skip si falta VC++ Runtime)
│   ├── test_sbs_parser.py             # pytest: parser XLS (skip si faltan fixtures)
│   └── fixtures/
│       ├── sample_sector_data.py      # Datos reales extraídos del Excel de referencia
│       └── sbs/                       # XLS reales descargados (gitignore o LFS)
│           ├── B-2201-di{año}.XLS     # Banca — Estado de Ganancias y Pérdidas
│           ├── S-203-di{año}.XLS      # Seguros — Primas ganadas netas
│           └── S-342-di{año}.XLS      # Seguros — Ranking de primas (participación mercado)
├── scripts/
│   ├── generate_test_template.py      # Genera output/test_template.xlsx + PASS/FAIL
│   ├── download_sbs_fixtures.py       # Descarga XLS reales → tests/fixtures/sbs/
│   └── inspect_sbs_xls.py            # Inspecciona estructura interna de un XLS del SBS
└── output/                            # Archivos generados (gitignore)
```

---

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
| Deploy | Google Cloud Run | — |
| Tests | pytest + respx | ≥8.0 / ≥0.21 |
| Gestor de paquetes | **uv** | ≥0.11 |

---

## Setup Local

```bash
# 1. Crear entorno virtual con uv (evita problemas de DLL con Python de Windows Store)
uv venv
# Windows: .venv\Scripts\activate  |  Linux/Mac: source .venv/bin/activate

# 2. Instalar dependencias
uv pip install -r requirements.txt

# 3. Configurar variables de entorno
cp .env.example .env
# Editar .env con GOOGLE_API_KEY, GCS_BUCKET, etc.

# 4. Correr servidor de desarrollo
uv run uvicorn app.main:app --reload

# 5. Generar plantilla de prueba (Fase 1)
uv run python scripts/generate_test_template.py

# 6. Descargar fixtures XLS del SBS (Fase 2 — una sola vez)
uv run python scripts/download_sbs_fixtures.py

# 7. Ejecutar tests unitarios (sin red)
uv run pytest tests/ -v -m "not integration"

# 8. Ejecutar tests de integración (requiere red + fixtures)
uv run pytest tests/ -v -m integration
```

> **Nota Windows:** PyMuPDF requiere el Visual C++ Redistributable 2022 x64.
> Instalarlo con: `winget install --id Microsoft.VCRedist.2015+.x64`
> Sin él, los tests de pdf_processor se marcan como SKIP automáticamente.

---

## Variables de Entorno

| Variable | Descripción | Requerida |
|---------|------------|---------|
| `GOOGLE_API_KEY` | API key de Google AI Studio | Fase 3 |
| `GEMINI_MODEL` | Modelo Gemini a usar | No (default: gemini-2.5-pro) |
| `GCS_BUCKET` | Bucket GCS para cachear PDFs | Fase 3 |
| `DEBUG` | Modo debug FastAPI | No |
| `CACHE_DIR` | Directorio caché local para XLS/PDFs | No (default: `.cache/sbs`) |
| `CACHE_TTL_HOURS` | TTL del caché local en horas | No (default: 24) |
| `SBS_INTRANET_URL` | URL base del intranet SBS | No (default configurado) |

---

## Fases de Implementación

### Fase 1 — Plantilla Excel (COMPLETADA ✓)

**Objetivo:** Estructura del proyecto + plantilla Excel determinista.

**Entregables completados:**
- `app/templates/excel_template.py` — `ExcelTemplateBuilder`
- `app/models/sector.py` — modelos Pydantic
- `tests/test_excel_template.py` — 19 tests, todos PASS
- `scripts/generate_test_template.py` — script de generación y verificación

**Verificación:**
```bash
uv run python scripts/generate_test_template.py   # → PASS + output/test_template.xlsx
uv run pytest tests/test_excel_template.py -v     # → 19 PASS
```

---

### Fase 2 — Adquisición de Datos (COMPLETADA ✓)

**Objetivo:** Descargar y parsear datos reales de SBS/BCRP para poblar el Excel.

#### Descubrimiento clave
Los datos del Boletín Estadístico SBS **no requieren scraping de páginas ASP.NET**.
Están disponibles como archivos `.XLS` con URLs deterministas en `intranet2.sbs.gob.pe`:

```
https://intranet2.sbs.gob.pe/estadistica/financiera/{año}/{mes_es}/{código}-{abrev}{año}.XLS
```

| Código | Contenido | Sector |
|--------|-----------|--------|
| `B-2201` | Balance General y Estado de G&P | Banca |
| `S-203` | Estado de Resultados por Empresa | Seguros (primas) |
| `S-342` | Ranking de Primas por Ramos | Seguros (market share) |

**MONTH_MAP** (en `app/core/config.py`): mapea mes (1-12) → (nombre_es, abreviatura_sbs).
Ejemplo: `5 → ("Mayo", "my")`, `12 → ("Diciembre", "di")`.
SBS usa "Setiembre" (no "Septiembre").

#### Documentos PDF para Fase 3
| Fuente | URL Base | Patrón |
|--------|----------|--------|
| SBS — IESF | `sbs.gob.pe/Portals/0/` | `IESF-{año}-{edición}[A].pdf` (edición 1=may, 2=nov) |
| BCRP — REF | `bcrp.gob.pe/docs/Publicaciones/REF/` | `ref-{mes}-{año}.pdf` (mes=mayo/noviembre) |

Algunos IESF tienen sufijo "A" (ej. `IESF-2024-2A.pdf`). El fetcher prueba ambas variantes.

#### Cobertura sectorial
- SBS IESF: cubre **Banca, Seguros, AFP**
- BCRP REF: cubre **sistema financiero general, mercado de capitales**
- **Sectores no regulados** (Telecom, Retail, Belleza, etc.): datos de fixtures con fuente documentada.
  Telecom → fuente OSIPTEL (actualización manual). Belleza → Euromonitor/memorias anuales.

#### Entregables completados
- `app/services/document_fetcher.py` — `LocalCache`, URL builders, httpx async, stub GCS
- `app/services/pdf_processor.py` — PyMuPDF: texto con marcadores de página + tablas
- `app/services/sbs_parser.py` — XLS bytes → `SectorFinancialData` (xlrd)
- `app/services/sector_data_service.py` — orquestador por sector + `fetch_all_financial_data()`
- `app/main.py` — nuevo endpoint `POST /v1/reports/generate-from-sources`
- `tests/test_document_fetcher.py` — 25 tests (URL builders, caché, fetch mock con respx)
- `tests/test_sbs_parser.py` — 34 tests (helpers + parser con fixtures XLS reales)
- `tests/test_pdf_processor.py` — 11 tests con skip automático si falta VC++ Runtime
- `scripts/download_sbs_fixtures.py` — descarga XLS reales para activar tests del parser
- `scripts/inspect_sbs_xls.py` — inspecciona estructura de XLS para ajustar parser
- `tests/fixtures/sbs/` — 9 archivos XLS reales (B-2201, S-203, S-342 × años 2022-2024)

#### Hallazgos empíricos del parser (confirmados con fixtures reales)
- **B-2201** tiene extensión `.XLS` pero es formato **XLSX (ZIP)** → requiere `openpyxl` vía `io.BytesIO()`
- **S-203 y S-342** son **XLS binario** (Excel 97-2003) → requieren `xlrd`
- **S-342 es la fuente correcta** para datos de Seguros (coincide con Excel de referencia). S-203 da valores post-cesión que no coinciden.
- **S-342 montos en SOLES** (no Miles): dividir `/1000` para obtener Miles de Soles
- Offsets confirmados B-2201: fila 6=bancos, fila 9=INGRESOS FINANCIEROS, fila 75=RESULTADO ANTES DE IMPUESTO; TOTAL = nombre_col + 2
- Offsets confirmados S-342: hoja `P005`, filas desde 10, col 1=nombre, col 2=monto (Soles), col 4=participación (%)
- Valores validados: BCP 2024 = 16,000,662.08 Miles S/ ✓ | Rímac 2024 = 6,208,642 Miles S/ ✓

**Verificación:**
```bash
uv run pytest tests/ -v -m "not integration"     # → 92 PASS (sin red)
uv run pytest tests/ -v -m integration           # → requiere red y fixtures
# Probar endpoint:
curl -X POST "http://localhost:8000/v1/reports/generate-from-sources?sectors=Banca&sectors=Seguros" \
  --output output/reporte_real.xlsx
```

---

### Fase 3 — Análisis LLM con Gemini (PENDIENTE)

**Objetivo:** Rellenar columnas G (3 Retos Principales) y H (Tendencias) con Gemini.

**Modelo recomendado (Abril 2026):**

| Modelo | Context | Uso |
|--------|---------|-----|
| **gemini-2.5-pro** | 1M tokens | Análisis profundo, máxima calidad |
| **gemini-2.0-flash** | 1M tokens | Iteración y desarrollo, costo reducido |

Un PDF de ~100 páginas ≈ 25,800 tokens → cabe completo en 1M context.
**No se necesita chunking ni RAG para estos documentos.**

**Estrategia de análisis:**
1. Descargar PDF via `document_fetcher.download_pdf()` (ya implementado en Fase 2)
2. Subir a **Gemini File API** (hasta 50MB / 1000 páginas)
   - Alternativa: pasar URL pública directamente (disponible en gemini-2.5-flash+)
3. Usar **Structured Output (JSON Schema)** para extraer `retos_principales` + `tendencias`
4. Activar **Context Caching** si el mismo PDF se analiza múltiples veces (~75% reducción costo)
5. Para sectores no cubiertos (Telecom, Retail, etc.): usar **Gemini con búsqueda Google** integrada

**Prompts base:**
```
Analiza el siguiente documento (Informe de Estabilidad del Sistema Financiero - SBS/BCRP)
y extrae para el sector bancario peruano:
1. Los 3 principales retos/desafíos actuales (con fuente y página)
2. Las principales tendencias que están cambiando el sector

Formato de salida: JSON con campos "retos_principales" y "tendencias".
```

**SDK a usar:**
```python
from google import genai
client = genai.Client(api_key=settings.google_api_key)
```
> Usar `google-genai` (SDK unificado), NO `google-generativeai` (deprecated).

**Archivos a crear:**
- `app/services/llm_analyzer.py` — cliente Gemini + prompts estructurados por sector
- `app/services/report_generator.py` — orquestador completo: datos financieros + LLM + Excel
- `app/services/excel_builder.py` — rellena columnas G/H del template con output LLM
- Activar `google-genai` y `google-cloud-storage` en `requirements.txt`
- Activar GCS upload en `document_fetcher._upload_to_gcs()` (stub actual)

**Endpoint final (sustituye generate-from-sources):**
```python
POST /v1/reports/generate-from-sources?periodo=2025-11&sectors=Banca&sectors=Seguros
```

---

## Decisiones de Diseño

1. **ExcelTemplateBuilder separado de los servicios de datos** — la plantilla es determinista
   y no depende de LLM. Facilita testing y cambios de formato independientes del análisis.

2. **Modelos Pydantic en `app/models/`** — single source of truth para la estructura de datos.
   El mismo modelo se usa para la API, el template builder y los tests.

3. **No chunking de PDFs** — los modelos Gemini 2.5 Pro y 2.0 Flash tienen 1M tokens de
   contexto. Un PDF de 100 páginas usa ~25K tokens. Se envía el documento completo.

4. **Sheet 2 sin LLM** — los datos financieros de Banca y Seguros vienen directamente del
   Boletín Estadístico SBS (XLS en `intranet2.sbs.gob.pe`), no del análisis de PDFs.
   Los PDFs (IESF, REF) solo se usan para alimentar el LLM en Fase 3.

5. **XLS vs XLSX mixto** — B-2201 tiene extensión `.XLS` pero es XLSX (ZIP). S-203/S-342 son
   XLS binario genuino. Se detecta el formato por magic bytes (`b"PK\x03\x04"` = XLSX) y se
   usa `openpyxl` vía `BytesIO` para XLSX o `xlrd` para XLS binario.

6. **Caché local en desarrollo** — cuando `GCS_BUCKET` está vacío, `LocalCache` persiste
   los XLS/PDFs en `.cache/sbs/` con TTL configurable. Mismo comportamiento en prod pero
   con GCS como capa de persistencia.

7. **Sectores no regulados como fixtures** — Telecom (OSIPTEL), Belleza (Euromonitor) y
   otros sectores sin fuente machine-readable estable devuelven datos de fixtures con la
   fuente documentada. Diseñados para ser reemplazados en fases futuras.

8. **Colores de sector en la plantilla** — están hardcodeados en `SECTOR_COLORS` para
   garantizar consistencia visual. El color de "Seguros" usa RGB aproximado al theme
   original (theme 6 del Office default ≈ `FF70AD47`).

9. **FastAPI en Cloud Run** — sin estado. Cada request es independiente. Los PDFs/XLS se
   cachean en GCS para evitar downloads repetidos en producción.

---

## Deploy en Google Cloud Run

```bash
# Build y push de imagen
gcloud builds submit --tag gcr.io/{PROJECT_ID}/reporte-sector

# Deploy
gcloud run deploy reporte-sector \
  --image gcr.io/{PROJECT_ID}/reporte-sector \
  --platform managed \
  --region us-central1 \
  --set-env-vars GOOGLE_API_KEY={KEY},GCS_BUCKET={BUCKET}
```

---

## Notas Adicionales

- Los informes SBS y BCRP se publican **en mayo y noviembre** de cada año.
- El Boletín Estadístico SBS (`intranet2.sbs.gob.pe`) se actualiza mensualmente.
  Los datos de Diciembre de cada año son el snapshot anual que se usa como referencia.
- Para sectores no regulados por SBS/BCRP: OSIPTEL (telecom), Cámara de Comercio,
  INEI, reportes de consultoras (EY, Deloitte, Euromonitor).
- El parser XLS (`sbs_parser.py`) usa offsets fijos confirmados empíricamente con los fixtures
  reales. Si el SBS cambia el layout, ejecutar `scripts/inspect_sbs_xls.py` para rediagnosticar
  y actualizar las constantes `_B2201_*` / `_S342_*` en el parser.
