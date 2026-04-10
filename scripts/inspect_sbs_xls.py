"""
Script de inspección de archivos XLS del SBS.

Úsalo para confirmar la estructura interna de los XLS antes de ajustar
el parser en app/services/sbs_parser.py.

Ejecutar:
    python scripts/inspect_sbs_xls.py tests/fixtures/sbs/B-2201-di2024.XLS
    python scripts/inspect_sbs_xls.py tests/fixtures/sbs/S-203-di2024.XLS [--rows 30]

Muestra:
    - Nombres de todas las hojas
    - Primeras N filas de cada hoja (para identificar estructura)
    - Columnas con datos numéricos (posibles columnas de datos financieros)
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

import io

import openpyxl
import xlrd


def _is_xlsx(data: bytes) -> bool:
    return data[:4] == b"PK\x03\x04"


def inspect_xls(path: Path, max_rows: int = 20, max_cols: int = 10) -> None:
    data = path.read_bytes()
    fmt = "XLSX (ZIP)" if _is_xlsx(data) else "XLS binario (Excel 97-2003)"
    print(f"\nFormato detectado: {fmt}")

    if not _is_xlsx(data):
        _inspect_xlrd(data, path, max_rows, max_cols)
        return

    # Los archivos SBS pueden ser XLSX con ext .XLS — abrir via BytesIO
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    sheet_names = wb.sheetnames

    print(f"\nArchivo: {path.name}")
    print(f"Hojas ({len(sheet_names)}): {', '.join(repr(n) for n in sheet_names)}")

    for sheet_idx, sheet_name in enumerate(sheet_names):
        ws = wb[sheet_name]
        all_rows = list(ws.iter_rows(max_row=max_rows, max_col=max_cols, values_only=True))
        n_rows = ws.max_row or 0
        n_cols = ws.max_column or 0

        print(f"\n{'='*60}")
        print(f"HOJA {sheet_idx}: '{sheet_name}' (~{n_rows} filas × ~{n_cols} cols)")
        print("=" * 60)

        for row_idx, row in enumerate(all_rows):
            row_data = []
            for val in row:
                if val is None:
                    row_data.append(f"{'':>20}")
                elif isinstance(val, (int, float)):
                    if isinstance(val, float) and val == int(val):
                        row_data.append(f"{int(val):>12,}")
                    elif isinstance(val, float):
                        row_data.append(f"{val:>12.2f}")
                    else:
                        row_data.append(f"{val:>12,}")
                else:
                    row_data.append(f"{str(val)[:20]:>20}")
            print(f"  [{row_idx:3d}] {' | '.join(row_data)}")

        # Columnas con valores grandes (datos financieros)
        print(f"\n  Columnas con valores > 1,000 en primeras {max_rows} filas:")
        col_big: dict[int, list] = {}
        for row_idx, row in enumerate(all_rows):
            for col_idx, val in enumerate(row):
                if isinstance(val, (int, float)) and not isinstance(val, bool) and val > 1000:
                    col_big.setdefault(col_idx, []).append((row_idx, val))
        for col_idx, vals in col_big.items():
            header_row = all_rows[0] if all_rows else []
            header = str(header_row[col_idx] if col_idx < len(header_row) else "")[:30]
            print(f"    Col {col_idx} ('{header}'): {len(vals)} valores, "
                  f"ej. fila {vals[0][0]}={vals[0][1]:,.0f}")

    wb.close()


def _inspect_xlrd(data: bytes, path: Path, max_rows: int, max_cols: int) -> None:
    book = xlrd.open_workbook(file_contents=data)
    print(f"\nArchivo: {path.name}")
    print(f"Hojas ({book.nsheets}): {', '.join(repr(book.sheet_by_index(i).name) for i in range(book.nsheets))}")

    for si in range(book.nsheets):
        ws = book.sheet_by_index(si)
        print(f"\n{'='*60}")
        print(f"HOJA {si}: '{ws.name}' ({ws.nrows} filas × {ws.ncols} cols)")
        print("=" * 60)

        for ri in range(min(max_rows, ws.nrows)):
            row_data = []
            for ci in range(min(max_cols, ws.ncols)):
                val = ws.cell_value(ri, ci)
                if val == "":
                    row_data.append(f"{'':>20}")
                elif isinstance(val, float):
                    if val == int(val):
                        row_data.append(f"{int(val):>12,}")
                    else:
                        row_data.append(f"{val:>12.2f}")
                else:
                    row_data.append(f"{str(val)[:20]:>20}")
            print(f"  [{ri:3d}] {' | '.join(row_data)}")

        print(f"\n  Columnas con valores > 1,000 en primeras {max_rows} filas:")
        col_big: dict[int, list] = {}
        for ri in range(min(max_rows, ws.nrows)):
            for ci in range(ws.ncols):
                val = ws.cell_value(ri, ci)
                if isinstance(val, (int, float)) and val > 1000:
                    col_big.setdefault(ci, []).append((ri, val))
        for ci, vals in col_big.items():
            header = str(ws.cell_value(0, ci))[:30]
            print(f"    Col {ci} ('{header}'): {len(vals)} valores, "
                  f"ej. fila {vals[0][0]}={vals[0][1]:,.0f}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Inspecciona estructura de XLS del SBS")
    parser.add_argument("file", help="Ruta al archivo .XLS")
    parser.add_argument("--rows", type=int, default=25, help="Filas a mostrar por hoja (default: 25)")
    parser.add_argument("--cols", type=int, default=8, help="Columnas a mostrar por fila (default: 8)")
    args = parser.parse_args()

    path = Path(args.file)
    if not path.exists():
        print(f"ERROR: Archivo no encontrado: {path}")
        sys.exit(1)

    inspect_xls(path, max_rows=args.rows, max_cols=args.cols)


if __name__ == "__main__":
    main()
