"""
Plantilla Excel determinista para el reporte de sectores.

Reproduce fielmente el formato de las 2 primeras hojas del Excel de referencia:
- Sheet 1: "Sector"   — análisis cualitativo por sector
- Sheet 2: "Detalle Excel" — tablas financieras por sector

El formato es fijo; solo cambian los datos.
"""

from __future__ import annotations

import io
import zipfile
from datetime import datetime
from io import BytesIO
from typing import Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from app.models.sector import ReportData, SectorFinancialData

# ---------------------------------------------------------------------------
# Constantes de estilo — Sheet 1
# ---------------------------------------------------------------------------

# Header Sheet 1
HEADER_FILL = PatternFill(fill_type="solid", fgColor="FFD9D9D9")
HEADER_FONT = Font(bold=True, size=9)
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
HEADER_ROW_HEIGHT = 46.5

# Fuente estándar para celdas de datos
DATA_FONT = Font(size=9)
DATA_FONT_BOLD = Font(bold=True, size=9)
DATA_ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
DATA_ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Colores de sector — columna A de Sheet 1
SECTOR_COLORS = {
    "Banca":   {"fill": "FF0000FF", "font_color": "FFFFFFFF", "bold": True},
    "Seguros": {"fill": "FF70AD47", "font_color": None,        "bold": True},
}

# Alturas de fila para sectores en Sheet 1 (medidas del Excel de referencia)
SECTOR_ROW_HEIGHTS = {
    "Banca":   394.5,
    "Seguros": 162.0,
}
SECTOR_ROW_HEIGHT_DEFAULT = 120.0

# ---------------------------------------------------------------------------
# Columnas Sheet 1
# ---------------------------------------------------------------------------

SECTOR_COLUMNS = [
    # (letter, header_text, width)
    ("A", "Nombre Sector",                                              17.75),
    ("B", "Prioridad",                                                  10.88),
    ("C", "Periodo",                                                    15.88),
    ("D", "8 empresas Ranking del Sector Ventas",                       35.0),
    ("E", "8 empresas Ranking del Sector Utilidades",                   35.0),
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
# Constantes de estilo — Sheet 2
# ---------------------------------------------------------------------------

# Header de tablas en Sheet 2 — azul oscuro, igual al Excel de referencia
TABLE_HEADER_FILL = PatternFill(fill_type="solid", fgColor="FF0A29CD")
TABLE_HEADER_FONT = Font(bold=False, color="FFFFFFFF")
TABLE_HEADER_ALIGN = Alignment(horizontal="center", vertical="bottom")

# Number formats
FMT_MILES_SOLES = "#,##0"
FMT_PORCENTAJE  = "0.00%"
FMT_MONEDA_PEN  = "[$S/.]#,##0.00"
FMT_FECHA_MES   = "mmm yyyy"

# Alineaciones para celdas numéricas en Sheet 2
NUM_ALIGN_RIGHT  = Alignment(horizontal="right",  vertical="bottom")
NUM_ALIGN_CENTER = Alignment(horizontal="center", vertical="bottom")

# ---------------------------------------------------------------------------
# Sparklines — inyección de XML (openpyxl no soporta sparklines nativamente)
# ---------------------------------------------------------------------------

_SPARKLINE_EXT_URI = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"
_X14_NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_XM_NS  = "http://schemas.microsoft.com/office/excel/2006/main"


def _build_sparkline_groups_inner(
    sheet_name: str,
    data_start_row: int,
    n_data_rows: int,
    left_data_start_col: str,
    left_spark_col: str,
    right_data_start_col: str,
    right_spark_col: str,
    n_years: int,
) -> str:
    """Genera los elementos <x14:sparklineGroup> (sin el wrapper <ext>).

    Produce un sparklineGroup por celda (izquierda + derecha × n_data_rows),
    replicando el formato del Excel de referencia.
    """
    left_end_col  = get_column_letter(_col_idx(left_data_start_col)  + n_years - 1)
    right_end_col = get_column_letter(_col_idx(right_data_start_col) + n_years - 1)

    groups: list[str] = []
    for i in range(n_data_rows):
        row = data_start_row + i
        for data_start, data_end, spark_col in [
            (left_data_start_col,  left_end_col,  left_spark_col),
            (right_data_start_col, right_end_col, right_spark_col),
        ]:
            data_range = f"'{sheet_name}'!{data_start}{row}:{data_end}{row}"
            groups.append(
                f'<x14:sparklineGroup displayEmptyCellsAs="gap">'
                f'<x14:colorSeries rgb="FF000000"/>'
                f'<x14:sparklines>'
                f'<x14:sparkline>'
                f'<xm:f>{data_range}</xm:f>'
                f'<xm:sqref>{spark_col}{row}</xm:sqref>'
                f'</x14:sparkline>'
                f'</x14:sparklines>'
                f'</x14:sparklineGroup>'
            )
    return "".join(groups)


def _build_sparklines_ext_xml(inner_groups: str) -> str:
    """Envuelve los grupos de sparklines en el bloque <ext> completo."""
    return (
        f'<ext uri="{_SPARKLINE_EXT_URI}" xmlns:x14="{_X14_NS}">'
        f'<x14:sparklineGroups xmlns:xm="{_XM_NS}">'
        f'{inner_groups}'
        f'</x14:sparklineGroups>'
        f'</ext>'
    )


def _inject_sparklines_into_bytes(xlsx_bytes: bytes, ext_xml: str) -> bytes:
    """Inyecta sparklines en xl/worksheets/sheet2.xml dentro del ZIP xlsx.

    Si la hoja ya tiene <extLst>, los agrega dentro. Si no, crea el bloque.
    """
    in_buf  = io.BytesIO(xlsx_bytes)
    out_buf = io.BytesIO()

    with zipfile.ZipFile(in_buf, "r") as zin:
        with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                data = zin.read(info.filename)

                if info.filename == "xl/worksheets/sheet2.xml":
                    content = data.decode("utf-8")
                    if "<extLst>" in content:
                        # Insertar dentro del extLst existente, antes de su cierre
                        content = content.replace(
                            "</extLst></worksheet>",
                            ext_xml + "</extLst></worksheet>",
                            1,
                        )
                    else:
                        content = content.replace(
                            "</worksheet>",
                            "<extLst>" + ext_xml + "</extLst></worksheet>",
                            1,
                        )
                    data = content.encode("utf-8")

                zout.writestr(info, data)

    out_buf.seek(0)
    return out_buf.read()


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
        xlsx_bytes = self.to_bytes(data)
        with open(path, "wb") as f:
            f.write(xlsx_bytes)

    def to_bytes(self, data: ReportData) -> bytes:
        wb = self.build(data)
        buf = BytesIO()
        wb.save(buf)
        buf.seek(0)
        xlsx_bytes = buf.read()

        # Inyectar sparklines para Banca y Seguros en Sheet 2
        # (openpyxl no soporta sparklines nativamente; se inyectan via XML en el ZIP)
        banca_fd   = next((fd for fd in data.financial_data if fd.sector_name == "Banca"),   None)
        seguros_fd = next((fd for fd in data.financial_data if fd.sector_name == "Seguros"), None)

        all_inner_groups = ""

        if banca_fd and banca_fd.revenue_table:
            banca_n_rows  = min(len(banca_fd.revenue_table), 8)
            banca_n_years = len(banca_fd.years) or 3
            # Banca: fila 1=título, 2=unidades, 3=headers → datos desde fila 4
            banca_data_start = 4
            all_inner_groups += _build_sparkline_groups_inner(
                sheet_name="Detalle Excel",
                data_start_row=banca_data_start,
                n_data_rows=banca_n_rows,
                left_data_start_col=get_column_letter(_col_idx("B") + 1),           # C
                left_spark_col=get_column_letter(_col_idx("B") + banca_n_years + 1), # F
                right_data_start_col=get_column_letter(_col_idx("I") + 1),            # J
                right_spark_col=get_column_letter(_col_idx("I") + banca_n_years + 1), # M
                n_years=banca_n_years,
            )
        else:
            banca_n_rows  = 0
            banca_n_years = 3

        if seguros_fd and seguros_fd.revenue_table:
            seguros_n_rows  = min(len(seguros_fd.revenue_table), 8)
            seguros_n_years = len(seguros_fd.years) or 3
            # Seguros empieza después de Banca + 2 filas separador
            # Banca ocupa: 3 filas de cabecera + banca_n_rows filas de datos
            # Seguros layout: fila r=título, r+1=unidades, r+2=headers → datos desde r+3
            banca_section_rows = 3 + banca_n_rows
            seguros_start_row  = banca_section_rows + 2       # +2 = 1 blank row + start row
            seguros_data_start = seguros_start_row + 3        # 3 filas de cabecera de Seguros
            all_inner_groups += _build_sparkline_groups_inner(
                sheet_name="Detalle Excel",
                data_start_row=seguros_data_start,
                n_data_rows=seguros_n_rows,
                left_data_start_col=get_column_letter(_col_idx("B") + 1),              # C
                left_spark_col=get_column_letter(_col_idx("B") + seguros_n_years + 1),  # F
                right_data_start_col=get_column_letter(_col_idx("I") + 1),               # J
                right_spark_col=get_column_letter(_col_idx("I") + seguros_n_years + 1),  # M
                n_years=seguros_n_years,
            )

        if all_inner_groups:
            ext_xml = _build_sparklines_ext_xml(all_inner_groups)
            xlsx_bytes = _inject_sparklines_into_bytes(xlsx_bytes, ext_xml)

        return xlsx_bytes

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
            # Altura de fila según el sector (medida del Excel de referencia)
            height = SECTOR_ROW_HEIGHTS.get(sector.nombre_sector, SECTOR_ROW_HEIGHT_DEFAULT)
            ws.row_dimensions[row_idx].height = height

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
            cell.font = DATA_FONT_BOLD if col_letter in ("G", "H") else DATA_FONT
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
SOURCE_LINK_FONT = Font(color="0563C1", underline="single", size=8)
SOURCE_LINK_ALIGN = Alignment(horizontal="left", vertical="bottom")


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
        else:
            return self._write_generic(start_row)

    # ---- Banca -------------------------------------------------------

    def _write_banca(self, r: int) -> int:
        ws = self.ws
        d = self.data

        # Títulos de sección
        self._bold(f"B{r}", "Banca: Ingresos Financieros (BM00101 - Hoja 2)")
        self._bold(f"I{r}", "Banca: Utilidad Neta del Ejercicio ( RESULTADO NETO DEL EJERCICIO )")
        self._write_source_link(f"N{r}", d.source_url)

        # Unidades
        ws[f"B{r+1}"].value = d.left_unit
        ws[f"I{r+1}"].value = d.right_unit

        # Encabezados de tabla con fechas reales (formato "mmm yyyy" → "dic 2022")
        self._write_table_headers_with_dates(r + 2, "B", "I")

        # Datos — ambas tablas en Miles Soles
        end_row = self._write_dual_tables(
            r + 3, "B", "I",
            left_fmt=FMT_MILES_SOLES,
            right_fmt=FMT_MILES_SOLES,
        )

        return end_row

    # ---- Seguros -----------------------------------------------------

    def _write_seguros(self, r: int) -> int:
        ws = self.ws
        d = self.data

        # Títulos (fila r)
        self._bold(f"B{r}", "Seguros: Ingresos Financieros")
        self._bold(f"I{r}", f"Seguros: {d.right_table_label}")
        self._write_source_link(f"N{r}", d.source_url)

        # Unidades (fila r+1): etiqueta izquierda y unidad derecha
        ws[f"B{r+1}"].value = "Primas Ganadas Netas:"
        ws[f"I{r+1}"].value = d.right_unit
        ws.merge_cells(f"B{r+1}:E{r+1}")
        ws.merge_cells(f"I{r+1}:L{r+1}")

        # Encabezados de tabla (fila r+2) con fill azul — años dinámicos
        r_header = r + 2
        left_idx = _col_idx("B")
        right_idx = _col_idx("I")
        header_cells = [
            (f"B{r_header}", "Nombre"),
            (f"I{r_header}", "Nombre"),
        ]
        for offset, yr in enumerate(d.years, start=1):
            left_col = get_column_letter(left_idx + offset)
            right_col = get_column_letter(right_idx + offset)
            header_cells.append((f"{left_col}{r_header}", str(yr)))
            header_cells.append((f"{right_col}{r_header}", str(yr)))
        for ref, val in header_cells:
            self._table_header_cell(ref, val)

        # Columna "Graph" al final de cada tabla
        left_graph_col  = get_column_letter(left_idx  + len(d.years) + 1)
        right_graph_col = get_column_letter(right_idx + len(d.years) + 1)
        self._table_header_cell(f"{left_graph_col}{r_header}",  "Graph")
        self._table_header_cell(f"{right_graph_col}{r_header}", "Graph")

        # Datos — ambas tablas en Miles Soles, empiezan en r+3
        end_row = self._write_dual_tables(
            r_header + 1, "B", "I",
            left_fmt=FMT_MILES_SOLES,
            right_fmt=FMT_MILES_SOLES,
        )

        return end_row

    # ---- Genérico (fallback) -----------------------------------------

    def _write_generic(self, r: int) -> int:
        ws = self.ws
        d = self.data
        self._bold(f"B{r}", f"{d.sector_name}: {d.left_unit}")
        self._bold(f"I{r}", f"{d.sector_name}: {d.right_table_label or d.right_unit}")
        self._write_table_headers(r + 1, "B", "I")
        end_row = self._write_dual_tables(
            r + 2, "B", "I",
            left_fmt=FMT_MILES_SOLES,
            right_fmt=FMT_MILES_SOLES,
        )
        return end_row

    # ---- Helpers -----------------------------------------------------

    def _bold(self, cell_ref: str, value: str) -> None:
        cell = self.ws[cell_ref]
        cell.value = value
        cell.font = BOLD_FONT

    def _table_header_cell(self, cell_ref: str, value) -> None:
        """Aplica estilo de encabezado de tabla (azul oscuro, fuente blanca)."""
        cell = self.ws[cell_ref]
        cell.value = value
        cell.fill = TABLE_HEADER_FILL
        cell.font = TABLE_HEADER_FONT
        cell.alignment = TABLE_HEADER_ALIGN

    def _write_source_link(self, cell_ref: str, url: str) -> None:
        """Escribe hipervínculo corto 'Fuente: SBS' con fuente pequeña azul."""
        if not url:
            return
        cell = self.ws[cell_ref]
        cell.value = "Fuente: SBS"
        cell.hyperlink = url
        cell.font = SOURCE_LINK_FONT
        cell.alignment = SOURCE_LINK_ALIGN

    def _write_table_headers(self, r: int, left_col: str, right_col: str) -> None:
        """Escribe encabezados de columna con fill azul oscuro (años dinámicos)."""
        left_idx = _col_idx(left_col)
        right_idx = _col_idx(right_col)
        years = self.data.years

        for base_idx in (left_idx, right_idx):
            self._table_header_cell(f"{get_column_letter(base_idx)}{r}", "Nombre")
            for offset, yr in enumerate(years, start=1):
                col_letter = get_column_letter(base_idx + offset)
                self._table_header_cell(f"{col_letter}{r}", str(yr))
            # "Graph" siempre al final de los años
            graph_col = get_column_letter(base_idx + len(years) + 1)
            self._table_header_cell(f"{graph_col}{r}", "Graph")

    def _write_table_headers_with_dates(self, r: int, left_col: str, right_col: str) -> None:
        """Encabezados con fechas reales (dic YYYY) para Banca — años dinámicos."""
        left_idx = _col_idx(left_col)
        right_idx = _col_idx(right_col)
        year_dates = [datetime(yr, 12, 1) for yr in self.data.years]

        for base_idx in (left_idx, right_idx):
            # "Nombre"
            col_letter = get_column_letter(base_idx)
            self._table_header_cell(f"{col_letter}{r}", "Nombre")

            # Fechas
            for offset, dt in enumerate(year_dates, start=1):
                col_letter = get_column_letter(base_idx + offset)
                cell = self.ws[f"{col_letter}{r}"]
                cell.value = dt
                cell.number_format = FMT_FECHA_MES
                cell.fill = TABLE_HEADER_FILL
                cell.font = TABLE_HEADER_FONT
                cell.alignment = TABLE_HEADER_ALIGN

            # "Graph"
            graph_col = get_column_letter(base_idx + len(year_dates) + 1)
            self._table_header_cell(f"{graph_col}{r}", "Graph")

    def _write_dual_tables(
        self,
        start_row: int,
        left_col: str,
        right_col: str,
        left_fmt: str = FMT_MILES_SOLES,
        right_fmt: str = FMT_MILES_SOLES,
    ) -> int:
        ws = self.ws
        left_idx = _col_idx(left_col)
        right_idx = _col_idx(right_col)

        # Alineación numérica según formato
        left_num_align  = NUM_ALIGN_CENTER if left_fmt  == FMT_PORCENTAJE else NUM_ALIGN_RIGHT
        right_num_align = NUM_ALIGN_CENTER if right_fmt == FMT_PORCENTAJE else NUM_ALIGN_RIGHT

        left_entries  = self.data.revenue_table
        right_entries = self.data.profit_or_share_table
        n_rows = max(len(left_entries), len(right_entries))

        years = self.data.years

        for i in range(n_rows):
            row = start_row + i
            # Numeración en columna anterior a B (col A para tabla izquierda)
            ws.cell(row, left_idx - 1).value = f"{i + 1}."

            if i < len(left_entries):
                e = left_entries[i]
                ws.cell(row, left_idx).value = e.name
                for offset, yr in enumerate(years, start=1):
                    cell = ws.cell(row, left_idx + offset)
                    cell.value = e.values.get(yr)
                    cell.number_format = left_fmt
                    cell.alignment = left_num_align

            if i < len(right_entries):
                e = right_entries[i]
                # Numeración tabla derecha
                ws.cell(row, right_idx - 1).value = f"{i + 1}."
                ws.cell(row, right_idx).value = e.name
                for offset, yr in enumerate(years, start=1):
                    cell = ws.cell(row, right_idx + offset)
                    cell.value = e.values.get(yr)
                    cell.number_format = right_fmt
                    cell.alignment = right_num_align

        return start_row + n_rows - 1 if n_rows else start_row


def _col_idx(letter: str) -> int:
    """Convierte letra de columna a índice numérico (A=1)."""
    result = 0
    for char in letter.upper():
        result = result * 26 + (ord(char) - ord("A") + 1)
    return result
