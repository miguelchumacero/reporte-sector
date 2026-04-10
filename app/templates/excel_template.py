"""
Plantilla Excel determinista para el reporte de sectores.

Reproduce fielmente el formato de las 2 primeras hojas del Excel de referencia:
- Sheet 1: "Sector"   — análisis cualitativo por sector
- Sheet 2: "Detalle Excel" — tablas financieras por sector

El formato es fijo; solo cambian los datos.
"""

from __future__ import annotations

from io import BytesIO
from typing import Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from app.models.sector import ReportData, SectorFinancialData

# ---------------------------------------------------------------------------
# Constantes de estilo
# ---------------------------------------------------------------------------

# Header Sheet 1
HEADER_FILL = PatternFill(fill_type="solid", fgColor="FFD9D9D9")
HEADER_FONT = Font(bold=True, size=9)
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
HEADER_ROW_HEIGHT = 46.5

# Fuente estándar para celdas de datos
DATA_FONT = Font(size=9)
DATA_ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
DATA_ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Colores de sector — columna A de Sheet 1
SECTOR_COLORS = {
    "Banca":               {"fill": "FF0000FF", "font_color": "FFFFFFFF", "bold": True},
    "Seguros":             {"fill": "FF70AD47", "font_color": None,        "bold": True},
    "Telecomunicaciones":  {"fill": "FFD0E0E3", "font_color": None,        "bold": True},
    "Retail PE":           {"fill": "FF93C47D", "font_color": None,        "bold": True},
    "Belleza":             {"fill": "FFC27BA0", "font_color": None,        "bold": True},
    "Consumo Masivo":      {"fill": None,        "font_color": None,        "bold": False},
    "Laboratorios":        {"fill": None,        "font_color": None,        "bold": False},
    "Educación":           {"fill": "FFE69138", "font_color": None,        "bold": True},
}

# ---------------------------------------------------------------------------
# Columnas Sheet 1
# ---------------------------------------------------------------------------

SECTOR_COLUMNS = [
    # (letter, header_text, width)
    ("A", "Nombre Sector",                                              17.75),
    ("B", "Prioridad",                                                  10.88),
    ("C", "Periodo",                                                    15.88),
    ("D", "8 empresas Ranking del Sector Ventas",                       35.0),
    ("E", "8 empresas Ranking del Sector Utilidades",                   13.0),
    ("F", "5 empresas Competencia Futura \n(Startups, otras empresas)", 28.75),
    ("G", "3 Retos Principales",                                        46.38),
    ("H", "Tendencias que están cambiando el sector",                   45.5),
    ("I", "Benchmark ( 5 empresas líderes globales) / No competencia",  34.88),
    ("J", "Notas",                                                      36.25),
    ("K", "",                                                           13.0),
    ("L", "",                                                           13.0),
    ("M", "Fuentes",                                                    13.0),
]

# ---------------------------------------------------------------------------
# Columnas Sheet 2
# ---------------------------------------------------------------------------

DETAIL_COLUMN_WIDTHS = {
    "A": 4.38,
    "B": 22.75,
    "C": 12.25,
    "D": 13.0,
    "E": 13.0,
    "F": 13.0,
    "G": 5.0,
    "H": 4.38,
    "I": 26.88,
    "J": 13.5,
    "K": 13.0,
    "L": 13.0,
    "M": 13.0,
    "N": 14.88,
    "O": 15.13,
    "P": 13.0,
    "Q": 13.0,
}

# ---------------------------------------------------------------------------
# Builder
# ---------------------------------------------------------------------------


class ExcelTemplateBuilder:
    """Construye el archivo Excel de reporte en formato fijo."""

    def build(self, data: ReportData) -> Workbook:
        wb = Workbook()
        # openpyxl crea una hoja por defecto; la renombramos
        ws_sector = wb.active
        ws_sector.title = "Sector"

        ws_detail = wb.create_sheet("Detalle Excel")

        self._build_sector_sheet(ws_sector, data)
        self._build_detail_sheet(ws_detail, data)

        return wb

    def save(self, data: ReportData, path: str) -> None:
        wb = self.build(data)
        wb.save(path)

    def to_bytes(self, data: ReportData) -> bytes:
        wb = self.build(data)
        buf = BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf.read()

    # ------------------------------------------------------------------
    # Sheet 1: Sector
    # ------------------------------------------------------------------

    def _build_sector_sheet(self, ws, data: ReportData) -> None:
        # Anchos de columna
        for col_letter, _, width in SECTOR_COLUMNS:
            ws.column_dimensions[col_letter].width = width

        # Fila de encabezados (row 1)
        ws.row_dimensions[1].height = HEADER_ROW_HEIGHT
        for col_letter, header_text, _ in SECTOR_COLUMNS:
            if not header_text:
                continue
            cell = ws[f"{col_letter}1"]
            cell.value = header_text
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = HEADER_ALIGN

        # Filas de datos (una por sector)
        for row_idx, sector in enumerate(data.sectors, start=2):
            self._write_sector_row(ws, row_idx, sector)

        # Sección glosario (después de los sectores, separada por fila vacía)
        glosario_row = len(data.sectors) + 3
        ws[f"A{glosario_row}"].value = "Glosario "
        ws[f"A{glosario_row}"].font = Font(bold=True, size=9)
        ws[f"A{glosario_row + 1}"].value = "(1) Neo Banco"
        ws[f"D{glosario_row + 1}"].value = (
            "Empresas que ofrecen servicios financieros a través de canales digitales, "
            "en alianza con una entidad financiera tradicional."
        )
        ws[f"A{glosario_row + 2}"].value = "(2) GAFA"
        ws[f"D{glosario_row + 2}"].value = "Google Amazon Facebook y Apple"

    def _write_sector_row(self, ws, row: int, sector) -> None:
        color_cfg = SECTOR_COLORS.get(sector.nombre_sector, {})

        # Columna A — nombre del sector con color
        cell_a = ws[f"A{row}"]
        cell_a.value = sector.nombre_sector
        cell_a.alignment = DATA_ALIGN_CENTER
        if color_cfg.get("fill"):
            cell_a.fill = PatternFill(fill_type="solid", fgColor=color_cfg["fill"])
        font_color = color_cfg.get("font_color") or "FF000000"
        cell_a.font = Font(
            bold=color_cfg.get("bold", False),
            size=9,
            color=font_color,
        )

        # Resto de columnas — mapa letra → valor
        field_map = {
            "B": str(sector.prioridad) if sector.prioridad else "",
            "C": sector.periodo,
            "D": sector.ranking_ventas,
            "E": sector.ranking_utilidades,
            "F": sector.competencia_futura,
            "G": sector.retos_principales,
            "H": sector.tendencias,
            "I": sector.benchmark_global,
            "J": sector.notas,
            "M": sector.fuentes,
        }
        for col_letter, value in field_map.items():
            if not value:
                continue
            cell = ws[f"{col_letter}{row}"]
            cell.value = value
            cell.font = DATA_FONT
            cell.alignment = DATA_ALIGN_LEFT if col_letter not in ("B", "C") else DATA_ALIGN_CENTER

    # ------------------------------------------------------------------
    # Sheet 2: Detalle Excel
    # ------------------------------------------------------------------

    def _build_detail_sheet(self, ws, data: ReportData) -> None:
        # Anchos de columna
        for col_letter, width in DETAIL_COLUMN_WIDTHS.items():
            ws.column_dimensions[col_letter].width = width

        current_row = 1
        for fin_data in data.financial_data:
            writer = _SectorDetailWriter(ws, fin_data)
            current_row = writer.write(current_row)
            current_row += 2  # separador entre secciones


# ---------------------------------------------------------------------------
# Escritores específicos por tipo de sector en Sheet 2
# ---------------------------------------------------------------------------

BOLD_FONT = Font(bold=True)
YEAR_ALIGN = Alignment(horizontal="center", vertical="center")


class _SectorDetailWriter:
    """Escribe una sección financiera de un sector en Sheet 2."""

    def __init__(self, ws, data: SectorFinancialData):
        self.ws = ws
        self.data = data

    def write(self, start_row: int) -> int:
        """Escribe la sección y retorna la última fila usada."""
        sector = self.data.sector_name

        if sector == "Banca":
            return self._write_banca(start_row)
        elif sector == "Seguros":
            return self._write_seguros(start_row)
        elif sector == "Telecomunicaciones":
            return self._write_telecom(start_row)
        elif sector == "Belleza":
            return self._write_belleza(start_row)
        else:
            return self._write_generic(start_row)

    # ---- Banca -------------------------------------------------------

    def _write_banca(self, r: int) -> int:
        ws = self.ws
        d = self.data

        # Títulos de sección
        self._bold(f"B{r}", f"Banca: Ingresos Financieros (BM00101 - Hoja 2)")
        self._bold(f"I{r}", "Banca: Utilidad previa a impuestos ( RESULTADO ANTES DE IMPUESTO A LA RENTA )")

        # Unidades y fuente
        ws[f"B{r+1}"].value = d.left_unit
        ws[f"E{r+1}"].value = d.source_url
        ws[f"I{r+1}"].value = d.right_unit

        # Encabezados de tabla
        self._write_table_headers(r + 2, "B", "I")

        # Datos
        end_row = self._write_dual_tables(r + 3, "B", "I")

        return end_row

    # ---- Seguros -----------------------------------------------------

    def _write_seguros(self, r: int) -> int:
        ws = self.ws
        d = self.data

        self._bold(f"B{r}", "Seguros: Ingresos Financieros")
        ws[f"E{r}"].value = d.source_url

        # Sub-encabezados
        ws[f"C{r+1}"].value = "Primas Ganadas Netas:"
        ws[f"C{r+2}"].value = "Soles"
        ws[f"J{r+2}"].value = "Participación de Mercado"

        # Merge cells
        ws.merge_cells(f"C{r+1}:E{r+1}")
        ws.merge_cells(f"C{r+2}:E{r+2}")
        ws.merge_cells(f"J{r+2}:L{r+2}")

        # Encabezados de tabla
        r_header = r + 3
        ws[f"B{r_header}"].value = "Nombre"
        ws[f"C{r_header}"].value = "2022"
        ws[f"D{r_header}"].value = "2023"
        ws[f"E{r_header}"].value = "2024"
        ws[f"I{r_header}"].value = "Nombre"
        ws[f"J{r_header}"].value = "2022"
        ws[f"K{r_header}"].value = "2023"
        ws[f"L{r_header}"].value = "2024"

        # Encabezado mercado total
        if d.market_total:
            ws[f"O{r_header}"].value = "Primas del mercado asegurador"
            ws.merge_cells(f"O{r_header}:Q{r_header}")
            ws[f"O{r_header + 1}"].value = d.market_total.get("2022")
            ws[f"P{r_header + 1}"].value = d.market_total.get("2023")
            ws[f"Q{r_header + 1}"].value = d.market_total.get("2024")

        end_row = self._write_dual_tables(r_header + 1, "B", "I")
        return end_row

    # ---- Telecomunicaciones ------------------------------------------

    def _write_telecom(self, r: int) -> int:
        ws = self.ws
        d = self.data

        self._bold(f"B{r}", "Telecomunicaciones: Ingresos Financieros")
        self._bold(f"I{r}", "Telecomunicaciones: Utilidad previa a impuestos")

        # Sub-encabezados
        r_sub = r + 1
        ws[f"E{r_sub}"].value = d.left_unit
        ws[f"L{r_sub}"].value = d.right_unit

        # Encabezados de tabla
        r_header = r + 2
        ws[f"B{r_header}"].value = "Nombre"
        ws[f"C{r_header}"].value = "2022"
        ws[f"D{r_header}"].value = "2023"
        ws[f"E{r_header}"].value = "2024"
        ws[f"I{r_header}"].value = "Nombre"
        ws[f"J{r_header}"].value = "2022"
        ws[f"K{r_header}"].value = "2023"
        ws[f"L{r_header}"].value = "2024"

        end_row = self._write_dual_tables(r_header + 1, "B", "I")
        return end_row

    # ---- Belleza -----------------------------------------------------

    def _write_belleza(self, r: int) -> int:
        ws = self.ws
        d = self.data

        self._bold(f"B{r}", "Sector: Belleza")
        self._bold(f"I{r}", "Sector: Belleza")

        ws[f"B{r+1}"].value = "Ingresos anuales (ventas netas)"
        ws[f"I{r+1}"].value = "Participación de mercado"

        # Encabezados de tabla
        r_header = r + 2
        ws[f"B{r_header}"].value = "Nombre"
        ws[f"C{r_header}"].value = "2022"
        ws[f"D{r_header}"].value = "2023"
        ws[f"E{r_header}"].value = "2024"
        ws[f"F{r_header}"].value = "Graph"
        ws[f"I{r_header}"].value = "Nombre"
        ws[f"J{r_header}"].value = "2022"
        ws[f"K{r_header}"].value = "2023"
        ws[f"L{r_header}"].value = "2024"
        ws[f"M{r_header}"].value = "Graph"

        end_row = self._write_dual_tables(r_header + 1, "B", "I")
        return end_row

    # ---- Genérico ----------------------------------------------------

    def _write_generic(self, r: int) -> int:
        ws = self.ws
        d = self.data
        self._bold(f"B{r}", f"{d.sector_name}: {d.left_unit}")
        self._bold(f"I{r}", f"{d.sector_name}: {d.right_table_label or d.right_unit}")
        self._write_table_headers(r + 1, "B", "I")
        end_row = self._write_dual_tables(r + 2, "B", "I")
        return end_row

    # ---- Helpers -----------------------------------------------------

    def _bold(self, cell_ref: str, value: str) -> None:
        cell = self.ws[cell_ref]
        cell.value = value
        cell.font = BOLD_FONT

    def _write_table_headers(self, r: int, left_col: str, right_col: str) -> None:
        ws = self.ws
        left_idx = _col_idx(left_col)
        right_idx = _col_idx(right_col)

        # Tabla izquierda
        ws.cell(r, left_idx).value = "Nombre"
        ws.cell(r, left_idx + 1).value = "2022"
        ws.cell(r, left_idx + 2).value = "2023"
        ws.cell(r, left_idx + 3).value = "2024"
        ws.cell(r, left_idx + 4).value = "Graph"

        # Tabla derecha
        ws.cell(r, right_idx).value = "Nombre"
        ws.cell(r, right_idx + 1).value = "2022"
        ws.cell(r, right_idx + 2).value = "2023"
        ws.cell(r, right_idx + 3).value = "2024"
        ws.cell(r, right_idx + 4).value = "Graph"

    def _write_dual_tables(self, start_row: int, left_col: str, right_col: str) -> int:
        ws = self.ws
        left_idx = _col_idx(left_col)
        right_idx = _col_idx(right_col)

        left_entries = self.data.revenue_table
        right_entries = self.data.profit_or_share_table
        n_rows = max(len(left_entries), len(right_entries))

        for i in range(n_rows):
            row = start_row + i
            # Numeración en columna anterior a B (col A para tabla izquierda)
            ws.cell(row, left_idx - 1).value = f"{i + 1}."

            if i < len(left_entries):
                e = left_entries[i]
                ws.cell(row, left_idx).value = e.name
                ws.cell(row, left_idx + 1).value = e.year_2022
                ws.cell(row, left_idx + 2).value = e.year_2023
                ws.cell(row, left_idx + 3).value = e.year_2024

            if i < len(right_entries):
                e = right_entries[i]
                # Numeración tabla derecha
                ws.cell(row, right_idx - 1).value = f"{i + 1}."
                ws.cell(row, right_idx).value = e.name
                ws.cell(row, right_idx + 1).value = e.year_2022
                ws.cell(row, right_idx + 2).value = e.year_2023
                ws.cell(row, right_idx + 3).value = e.year_2024

        return start_row + n_rows - 1 if n_rows else start_row


def _col_idx(letter: str) -> int:
    """Convierte letra de columna a índice numérico (A=1)."""
    result = 0
    for char in letter.upper():
        result = result * 26 + (ord(char) - ord("A") + 1)
    return result
