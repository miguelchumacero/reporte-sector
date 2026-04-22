# Extracción de Datos del Boletín Estadístico SBS

Documentación técnica sobre cómo se descargan y parsean los archivos XLS del Boletín Estadístico de la SBS para construir la Hoja 2 del reporte Excel. Sin LLM, completamente determinista.

---

## 1. Fuentes de Datos

### URLs de descarga

**Host de los archivos XLS:**
```
https://intranet2.sbs.gob.pe
```

**Patrón de URL:**
```
https://intranet2.sbs.gob.pe/estadistica/financiera/{año}/{MesNombre}/{CÓDIGO}-{abrev}{año}.XLS
```

**Ejemplos:**
```
https://intranet2.sbs.gob.pe/estadistica/financiera/2024/Diciembre/B-2201-di2024.XLS
https://intranet2.sbs.gob.pe/estadistica/financiera/2024/Diciembre/S-342-di2024.XLS
https://intranet2.sbs.gob.pe/estadistica/financiera/2024/Noviembre/B-2201-no2024.XLS
```

### Mapeo de meses (MONTH_MAP)

| N° | Nombre carpeta SBS | Abreviatura URL |
|----|--------------------|-----------------|
| 1  | Enero              | en              |
| 2  | Febrero            | fe              |
| 3  | Marzo              | ma              |
| 4  | Abril              | ab              |
| 5  | Mayo               | my              |
| 6  | Junio              | jn              |
| 7  | Julio              | jl              |
| 8  | Agosto             | ag              |
| 9  | **Setiembre**      | se              |
| 10 | Octubre            | oc              |
| 11 | Noviembre          | no              |
| 12 | Diciembre          | di              |

> **Crítico:** El SBS usa `Setiembre` (no `Septiembre`). Nombre incorrecto → 404.

### Códigos de reporte

| Código   | Contenido                                        | Sector  | Usado |
|----------|--------------------------------------------------|---------|-------|
| `B-2201` | Balance General + Estado de Ganancias y Pérdidas | Banca   | ✅ revenue (ingresos financieros) + profit (utilidad neta) |
| `S-342`  | Ranking de Primas de Seguros Netas por Ramos     | Seguros | ✅ revenue (primas ganadas netas) |
| `S-203`  | Estado de Resultados por Empresa (Seguros)       | Seguros | ✅ profit (utilidad neta del ejercicio) |

### Página web fuente (para link en el reporte)
```
Banca:   https://www.sbs.gob.pe/app/stats_net/stats/EstadisticaBoletinEstadistico.aspx?p=1#
Seguros: https://www.sbs.gob.pe/app/stats_net/stats/EstadisticaBoletinEstadistico.aspx?p=25#
```

---

## 2. Descarga y Caché

### Estrategia de descarga

Para cada año se intenta primero **Diciembre**, con fallback a **Noviembre** si devuelve 404:

```python
for month in (12, 11):
    url = build_sbs_xls_url(code, year, month)
    try:
        data = await fetch_with_cache(url, client, cache)
        return data
    except httpx.HTTPStatusError as exc:
        if exc.response.status_code == 404 and month == 12:
            continue  # Probar Noviembre
        raise
```

Los 3 años a descargar se derivan del semestre del reporte:

| Semestre  | Años descargados        |
|-----------|-------------------------|
| `2024-H2` | `[2022, 2023, 2024]`    |
| `2025-H1` | `[2022, 2023, 2024]`    |
| `2025-H2` | `[2023, 2024, 2025]`    |

Regla: `H2 YYYY → [Y-2, Y-1, Y]` / `H1 YYYY → [Y-3, Y-2, Y-1]`

### Caché local

- **Directorio:** `.cache/sbs/` (env: `CACHE_DIR`)
- **TTL:** 24 horas (env: `CACHE_TTL_HOURS`)
- **Estructura:** espeja el path de la URL en disco:
  ```
  .cache/sbs/estadistica/financiera/2024/Diciembre/B-2201-di2024.XLS
  ```
- **Degradación graceful:** si el archivo existe pero venció el TTL y la red falla, se usa la versión vencida con `WARNING` en logs.

### Headers HTTP requeridos

El servidor SBS rechaza requests sin User-Agent tipo browser:

```python
headers = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 ...",
    "Referer": "https://intranet2.sbs.gob.pe/",
    "Accept": "*/*",
}
```

---

## 3. Formato de los Archivos

### Detección de formato

El B-2201 tiene extensión `.XLS` pero **en realidad es XLSX** (ZIP). Se detecta por magic bytes:

```python
def _is_xlsx(data: bytes) -> bool:
    return data[:4] == b"PK\x03\x04"  # Magic bytes ZIP/PKZIP
```

| Código   | Extensión | Formato real   | Librería  |
|----------|-----------|----------------|-----------|
| `B-2201` | `.XLS`    | XLSX (ZIP)     | `openpyxl` |
| `S-342`  | `.XLS`    | XLS binario    | `xlrd`    |
| `S-203`  | `.XLS`    | XLS binario    | `xlrd`    |

---

## 4. Parser B-2201 — Banca

### Estructura de la hoja

**Hoja:** `'2'` (Estado de Ganancias y Pérdidas)

```
Fila 6:  Nombres de bancos (distribuidos en columnas)
Fila 7:  Subheaders por banco → MN / ME / TOTAL
Fila 9:  INGRESOS FINANCIEROS          → revenue
Fila 79: RESULTADO NETO DEL EJERCICIO  → profit
```

### Layout de columnas

Cada banco ocupa un grupo de 3 columnas. El valor que se extrae es siempre **col_nombre + 2** (columna TOTAL):

```
col N    → nombre banco  (ej. "BCP")
col N+1  → valor MN
col N+2  → valor TOTAL   ← se extrae este
col N+3  → (vacío / siguiente banco)
```

### Exclusiones

Columnas cuyo nombre contiene `"total"` o `"sucursal"` se saltan (son agregados del sistema).

### Algoritmo

```python
# 1. Fila 6 → detectar columnas de cada banco
bank_cols = {}  # {"BCP": 5, "BBVA": 9, ...}
for col_idx, cell in enumerate(row_6):
    name = clean_name(cell)
    if name and "total" not in name.lower():
        bank_cols[name] = col_idx

# 2. Por cada banco extraer fila 9 y fila 79
for bank, name_col in bank_cols.items():
    total_col = name_col + 2
    revenue[bank] = row_9[total_col]
    profit[bank]  = row_79[total_col]

# 3. Top 8 ordenado por ingresos del año más reciente
```

### Unidades

Los valores vienen en **Miles de Soles** directamente (sin conversión).

---

## 5. Parser S-342 — Seguros

### Estructura de la hoja

**Hoja:** `'P005'` (Ranking de Primas de Seguros Netas por Ramos)

```
Filas 0-9:  Cabeceras / títulos (ignorar)
Fila 10+:   Datos de empresas
  col 0: Rank
  col 1: Nombre de empresa
  col 2: Monto primas brutas (en SOLES — dividir /1000)
  col 4: Participación de mercado (en %, ej. 18.5 — dividir /100)

Fila ~28:   "Total" → total consolidado del mercado (break aquí)
```

### Quirks críticos

**1. Stop en primer "Total"**

El S-342 tiene múltiples secciones (ramos generales, vida, etc.), cada una con su propio `Total`. La **primera** fila `Total` es el total consolidado correcto. Se hace `break` para no sobreescribirlo con subtotales:

```python
if name.lower() == "total":
    total_mercado = monto / 1000
    break  # ← crítico
```

**2. Anotaciones de pie de página**

El SBS añade notas como `(1)`, `(2)` al final de los nombres en algunos años. Se eliminan con regex:

```python
# "Mapfre Perú (1)"  →  "Mapfre Perú"
name = re.sub(r'\s*\(\d+\)\s*$', '', name)
```

**3. Consolidación "La Positiva"**

`La Positiva` y `La Positiva Vida` aparecen como filas separadas, pero el Excel de referencia las reporta como un solo grupo. Se suman post-parseo:

```python
if "La Positiva Vida" in data and "La Positiva" in data:
    for year in all_years:
        data["La Positiva"][year] += data["La Positiva Vida"].get(year, 0)
    del data["La Positiva Vida"]
```

**4. Mapfre 2022**

Existe una diferencia documentada de ~547K respecto al Excel de referencia. El parser toma el valor principal de la tabla sin ajuste.

### Conversión de unidades

```python
monto_miles    = monto_soles / 1000.0   # S-342 reporta en Soles → Miles
participacion  = porcentaje / 100.0     # S-342 reporta 18.5 → se guarda 0.185
```

---

## 6. Parser S-203 — Seguros (Utilidad Neta)

### Estructura de la hoja

**Hoja:** `'P002'` (Estado de Resultados por Empresa)

```
Fila 4 (0-indexed): Nombres de aseguradoras
Fila variable:      UTILIDAD NETA DEL EJERCICIO — buscada por etiqueta, no por offset fijo
  col company_col + 2 → valor TOTAL de cada aseguradora
```

> A diferencia del B-2201, la fila de utilidad **no tiene offset fijo**. El parser busca
> en columna A la primera fila que contenga "UTILIDAD" y "NETA" (case-insensitive), excluyendo
> variantes como "UTILIDAD NETA POR ACCIÓN".

### Quirks críticos

**Consolidación "La Positiva"**

Igual que en S-342, "LA POSITIVA" y "LA POSITIVA VIDA" aparecen como filas separadas
y se suman post-parseo:

```python
if "LA POSITIVA VIDA" in data and "LA POSITIVA" in data:
    data["LA POSITIVA"] += data["LA POSITIVA VIDA"]
    del data["LA POSITIVA VIDA"]
```

### Uso

S-203 alimenta `profit_or_share_table` de Seguros (utilidad neta del ejercicio en Miles Soles).
S-342 alimenta `revenue_table` de Seguros (primas ganadas netas en Miles Soles).

### Unidades

Los valores vienen en **Miles de Soles** directamente (sin conversión).

---

## 7. Modelos de Datos Resultantes

```python
class FinancialEntry(BaseModel):
    name: str                           # "BCP", "Rimac", etc.
    values: Dict[int, Optional[float]]  # {2022: 1234.5, 2023: 1456.0, 2024: 1678.2}

class SectorFinancialData(BaseModel):
    sector_name: str              # "Banca" o "Seguros"
    years: List[int]              # [2022, 2023, 2024]
    revenue_table: List[FinancialEntry]          # Tabla izquierda (ingresos / primas)
    profit_or_share_table: List[FinancialEntry]  # Tabla derecha (utilidad / participación)
    market_total: Optional[Dict[int, float]]     # Solo Seguros: total del mercado por año
    left_unit: str                # "Valor nominal (Miles Soles)"
    right_unit: str               # "Valor nominal (Miles Soles)" / "Participación de Mercado"
    right_table_label: str        # "Utilidad previa a impuestos" / "Participación de Mercado"
    source_url: str               # Link al boletín SBS
```

---

## 8. Flujo Completo

```
1. Determinar semestre → años [Y-2, Y-1, Y]
         ↓
2. Descargar para cada año (paralelo con asyncio.gather):
   - B-2201: GET .../B-2201-di{año}.XLS  (fallback: Noviembre si 404)  → Banca
   - S-342:  GET .../S-342-di{año}.XLS   (fallback: Noviembre si 404)  → Seguros revenue
   - S-203:  GET .../S-203-di{año}.XLS   (fallback: Noviembre si 404)  → Seguros profit
   Caché local con TTL 24h
         ↓
3. Detectar formato (magic bytes PK\x03\x04 → XLSX, sino XLS binario)
         ↓
4. Parsear B-2201 con openpyxl:
   - Hoja '2'
   - Fila 6  → detectar bancos y columnas (excluir "total"/"sucursal")
   - Fila 9  → ingresos financieros (col_nombre + 2)
   - Fila 79 → resultado neto del ejercicio (col_nombre + 2)
   - Top 8 por ingresos del año más reciente
         ↓
5. Parsear S-342 con xlrd:
   - Hoja 'P005', desde fila 10
   - Limpiar anotaciones (n) de nombres
   - Break en primer "Total" → total mercado
   - Consolidar La Positiva + La Positiva Vida
   - Convertir: Soles → Miles (/1000), % → decimal (/100)
   - Top 8 por primas del año más reciente
         ↓
6. Parsear S-203 con xlrd:
   - Hoja 'P002'
   - Buscar fila "UTILIDAD NETA DEL EJERCICIO" por etiqueta (no offset fijo)
   - Consolidar La Positiva + La Positiva Vida
   - Top 8 por utilidad del año más reciente
         ↓
7. Retornar SectorFinancialData → alimenta Hoja 2 del Excel
```

---

## 9. Dependencias

```
httpx>=0.27     # HTTP async con caché
openpyxl>=3.1   # Leer XLSX (B-2201)
xlrd>=2.0       # Leer XLS binario (S-342)
```

---

## 10. Diagnóstico

Si el SBS cambia el layout de algún XLS:

```bash
uv run python scripts/inspect_sbs_xls.py
```

Muestra hojas disponibles, primeras filas y estructura de columnas para rediagnosticar los offsets.
