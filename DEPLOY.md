# Despliegue en Google Cloud Run

Guía paso a paso para Windows (PowerShell). Copia y pega los comandos en orden.

---

## Antes de empezar

Necesitas tener instalado el [Google Cloud SDK](https://cloud.google.com/sdk/docs/install)
y un proyecto GCP con facturación activa.

Define tu proyecto una sola vez al inicio de la sesión de PowerShell:

```powershell
$PROJECT_ID = "automatizacion-cliente"
$REGION     = "us-east1"
```

---

## Paso 1 — Autenticarse y configurar el proyecto

```powershell
gcloud auth login
gcloud config set project $PROJECT_ID

gcloud services enable `
  run.googleapis.com `
  cloudbuild.googleapis.com `
  artifactregistry.googleapis.com
```

---

## Paso 2 — Guardar la API Key de Gemini en Secret Manager

Obtén tu clave en [aistudio.google.com/apikey](https://aistudio.google.com/apikey).

```powershell
# Pega tu clave entre las comillas
$API_KEY = "TU_GOOGLE_API_KEY"
$API_KEY | Out-File -Encoding ascii -NoNewline -FilePath "$env:TEMP\apikey.txt"
gcloud secrets create google-api-key --data-file="$env:TEMP\apikey.txt"
Remove-Item "$env:TEMP\apikey.txt"
```

Si el secreto ya existe y quieres actualizarlo:

```powershell
$API_KEY = "TU_GOOGLE_API_KEY"
$API_KEY | Out-File -Encoding ascii -NoNewline -FilePath "$env:TEMP\apikey.txt"
gcloud secrets versions add google-api-key --data-file="$env:TEMP\apikey.txt"
Remove-Item "$env:TEMP\apikey.txt"
```

> Secret Manager guarda la clave de forma segura — nunca queda en texto plano
> en las variables de entorno del servicio.

---

## Paso 3 — Construir y desplegar

Ejecuta esto desde la raíz del proyecto (donde está el `Dockerfile`):

```powershell
gcloud run deploy reporte-sector `
  --source . `
  --region $REGION `
  --platform managed `
  --allow-unauthenticated `
  --timeout 600 `
  --memory 1Gi `
  --cpu 1 `
  --max-instances 1 `
  --set-secrets GOOGLE_API_KEY=google-api-key:latest
```

> `--source .` hace el build automáticamente con Cloud Build — no necesitas
> Docker instalado localmente. El proceso tarda ~3-5 minutos la primera vez.

> **`--max-instances 1`** es requerido con la configuración actual: los jobs asíncronos se
> almacenan en memoria y no se comparten entre instancias. Para escalar horizontalmente
> se necesita un backend Redis como almacenamiento compartido.

> **IMPORTANTE — `--set-secrets` reemplaza todos los secretos.** Si luego agregas
> más secretos con `--set-secrets`, incluye TODOS en el mismo comando separados
> por comas (ej. `--set-secrets KEY1=s1:latest,KEY2=s2:latest`), de lo contrario
> los anteriores se pierden.

El servicio está desplegado en:

```
https://reporte-sector-421322092403.us-east1.run.app
```

```powershell
$SERVICE_URL = "https://reporte-sector-421322092403.us-east1.run.app"
```

---

## Paso 4 — Verificar que funciona

```powershell
# Health check (debe responder {"status":"ok"})
curl.exe "$SERVICE_URL/health"

# Reporte rápido sin LLM — solo datos del SBS (~10s)
curl.exe -X POST "$SERVICE_URL/v1/reports/generate-from-sources?use_llm=false" `
  --output reporte_test.xlsx
```

Para el reporte completo con LLM (~3-5 min), usa el endpoint asíncrono:

```powershell
# 1. Iniciar el job
$RESPONSE = curl.exe -s -X POST "$SERVICE_URL/v1/reports/generate-async?use_llm=true" -H "Content-Length: 0"
$JOB_ID = ($RESPONSE | ConvertFrom-Json).job_id
Write-Host "Job iniciado: $JOB_ID"

# 2. Ver progreso (Ctrl+C para salir cuando veas "done")
curl.exe -N "$SERVICE_URL/v1/reports/$JOB_ID/events"

# 3. Descargar el Excel
curl.exe "$SERVICE_URL/v1/reports/$JOB_ID/download" --output reporte.xlsx
```

Con esto el servicio ya está funcionando. Los pasos siguientes son opcionales.

---

## Opcional — Caché GCS (evita re-descargar archivos en cada arranque)

Sin esto el servicio descarga los XLS y PDFs del SBS en cada cold start (~5-10s extra).
Con una sola instancia es tolerable; con varias instancias conviene activarlo.

```powershell
# Crear el bucket
gsutil mb -l $REGION gs://$PROJECT_ID-reporte-cache
gsutil uniformbucketlevelaccess set on gs://$PROJECT_ID-reporte-cache

# Obtener el service account de Cloud Run y darle acceso al bucket
$PROJECT_NUMBER = $(gcloud projects describe $PROJECT_ID --format="value(projectNumber)")
$SA_EMAIL       = "$PROJECT_NUMBER-compute@developer.gserviceaccount.com"

gsutil iam ch serviceAccount:${SA_EMAIL}:roles/storage.objectAdmin `
  gs://$PROJECT_ID-reporte-cache

# Activar la caché en el servicio
gcloud run services update reporte-sector `
  --region $REGION `
  --update-env-vars GCS_BUCKET=$PROJECT_ID-reporte-cache
```

---

## Opcional — Subida automática a Google Drive

Cuando está configurado, cada reporte generado se sube automáticamente a la carpeta
de Drive configurada. La respuesta del job incluye `drive_file_url` con el enlace directo.

> La API de Google Drive requiere un service account dedicado — las credenciales
> automáticas de Cloud Run (ADC) **no** funcionan para Google Workspace.

### 1. Crear un service account dedicado para Drive

```powershell
gcloud iam service-accounts create drive-uploader `
  --display-name "Drive Uploader" `
  --project $PROJECT_ID

$SA_EMAIL = "drive-uploader@$PROJECT_ID.iam.gserviceaccount.com"
Write-Host "Email del service account: $SA_EMAIL"
```

### 2. Generar y guardar la clave JSON en Secret Manager

```powershell
gcloud iam service-accounts keys create "$env:TEMP\drive-sa-key.json" `
  --iam-account $SA_EMAIL

gcloud secrets create drive-sa-key `
  --data-file="$env:TEMP\drive-sa-key.json"

Remove-Item "$env:TEMP\drive-sa-key.json"
```

### 3. Dar acceso al service account en la carpeta de Drive

**Si la carpeta está en una Unidad Compartida (Shared Drive):**
1. En Drive, clic derecho en la Unidad Compartida (en el panel izquierdo) → **Administrar miembros**
2. Agrega `$SA_EMAIL` con rol **Gestor de contenido** o **Colaborador**
3. (Opcional) También compartir la carpeta específica con el mismo email

**Si la carpeta está en Mi Unidad:**
1. Clic derecho en la carpeta → **Compartir**
2. Agrega `$SA_EMAIL` con rol **Editor**

Copia el ID de la carpeta desde su URL:
`drive.google.com/drive/folders/`**`ESTE_ES_EL_ID`**

### 4. Configurar en Cloud Run

Al configurar `--set-secrets`, incluye TODOS los secretos en un solo comando:

```powershell
gcloud run services update reporte-sector `
  --region $REGION `
  --set-secrets "GOOGLE_API_KEY=google-api-key:latest,GOOGLE_DRIVE_CREDENTIALS_JSON=drive-sa-key:latest" `
  --update-env-vars GOOGLE_DRIVE_FOLDER_ID=PEGA_EL_ID_AQUI
```

### 5. Verificar

```powershell
# Debe retornar un header x-drive-file-url con la URL del archivo en Drive
curl.exe -X POST "$SERVICE_URL/v1/reports/generate-from-sources?use_llm=false" `
  -H "Content-Length: 0" -D - --output NUL
```

---

## Actualizar el servicio tras cambios en el código

```powershell
gcloud run deploy reporte-sector `
  --source . `
  --region $REGION
```

Cloud Run mantiene todas las variables de entorno y secretos del deploy anterior.

> `--source .` con `gcloud run deploy` SÍ mantiene los secretos/env vars existentes.
> Solo `--set-secrets` y `--set-env-vars` reemplazan (a diferencia de `--update-*`
> que agrega/modifica sin borrar los demás).

---

## Referencia de variables de entorno

| Variable | Descripción | Default |
|----------|-------------|---------|
| `GOOGLE_API_KEY` | API Key de Google AI Studio (Gemini) — **requerida** | — |
| `GEMINI_MODEL` | Gemini Flash — búsqueda web Google Search (cols F/I/E) | `gemini-2.5-flash` |
| `GEMINI_PRO_MODEL` | Gemini Pro — análisis documental PDFs IESF+REF (cols G/H) | `gemini-2.5-pro` |
| `GCS_BUCKET` | Bucket GCS para caché compartida entre instancias | — opcional |
| `GOOGLE_DRIVE_FOLDER_ID` | ID carpeta de Drive destino | — opcional |
| `GOOGLE_DRIVE_CREDENTIALS_JSON` | JSON del service account dedicado a Drive — **requerido para Drive** | — opcional |
| `CACHE_TTL_HOURS` | TTL de caché local en horas | `24` |

> `GOOGLE_DRIVE_CREDENTIALS_JSON` es obligatorio si usas Drive. Las credenciales ADC
> de Cloud Run no tienen acceso a Google Workspace APIs.

---

## Costos estimados por reporte completo

| Componente | Costo aprox. |
|------------|-------------|
| Gemini Pro — análisis PDFs (~500K tokens × 2 sectores) | ~$2.50–$4.00 |
| Gemini Flash — búsqueda web (3 llamadas) | ~$0.10–$0.20 |
| Cloud Run — CPU/memoria (~3-5 min) | < $0.01 |
| GCS — XLS + PDFs (~5 MB) | < $0.01 |

> Context caching activo: el segundo sector reutiliza los PDFs → ~50% ahorro en tokens Pro.
