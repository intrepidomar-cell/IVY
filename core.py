"""Lectura, validación y exportación de los reportes de seguimiento."""

import re
from collections import Counter, defaultdict
from datetime import datetime
from io import BytesIO
from itertools import chain, islice
from math import ceil
from unicodedata import combining, east_asian_width
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet._writer import WorksheetWriter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.writer.excel import ExcelWriter

headers = [
    "RO NUM", "REPAIR SITE", "VENDOR", "UNIT NUMBER", "FOLLOW UP ENTRY",
    "FOLLOWUP DATE BASED ON ENTRY", "CREATED BY",
]
MIN_WIDTHS = (16, 17, 18, 19, 23, 39, 23)
MAX_WIDTH = 60


def _text_width(text):
    """Estima el ancho en caracteres de Excel para la línea más larga."""
    def line_width(line):
        width = 0
        for char in line:
            if combining(char):
                continue
            if east_asian_width(char) in ("W", "F"):
                width += 2
            elif char in "MW@%":
                width += 1.8
            else:
                width += 1.2 if char.isupper() else 1
        return ceil(width)

    return max((line_width(line) for line in text.expandtabs(4).splitlines()), default=0)


class ReportError(ValueError):
    """Mensajes de validación que se pueden mostrar sin exponer valores de celdas."""


class _MemoryWriter(ExcelWriter):
    """Escribe las hojas simples de este reporte sin XML temporal en disco."""

    def write_worksheet(self, ws):
        # En openpyxl 3.1.5, save(BytesIO()) todavía crea un archivo por hoja.
        # El formato de salida solo contiene celdas, estilos y una tabla.
        with BytesIO() as buffer:
            writer = WorksheetWriter(ws, out=buffer)
            writer.write()
            ws._rels = writer._rels
            self._archive.writestr(ws.path[1:], buffer.getvalue())
            self.manifest.append(ws)


def clean(value):
    return " ".join(str(value or "").upper().split())


def read_report(raw):
    with ZipFile(BytesIO(raw)) as archive:
        if sum(item.file_size for item in archive.infolist()) > 200 * 1024 * 1024:
            raise ReportError("El libro descomprimido supera 200 MB. Usa un solo corte del reporte.")
    book = load_workbook(BytesIO(raw), data_only=True, read_only=True, keep_links=False)
    try:
        sheets = [s for s in book if s.title.lower().startswith("orders_followup_hist_detail")]
        if len(sheets) != 1:
            raise ReportError("Selecciona el archivo de Excel original, sin modificar.")
        values = iter(sheets[0].values)
        start = list(islice(values, 5))
        stamp = next((x for row in start for x in row if isinstance(x, datetime)), None)
        return stamp, _read_rows(chain(start, values))
    finally:
        book.close()


def _read_rows(matrix):
    required = headers + ["FOLLOW UP VALID"]
    cols = None
    result = []
    counts = Counter()
    state = None
    for i, row in enumerate(matrix, 1):
        titles = list(map(clean, row))
        if all(k in titles for k in required):
            cols = [titles.index(k) for k in required]
            state = None
            continue
        if not cols:
            continue
        if "ORDER COUNT" in titles and "CREATED BY" in titles:
            break
        vals = [row[j] if j < len(row) else None for j in cols]
        mark = clean(vals.pop())
        if mark in ("INVALID", "VALID"):
            state = mark
            if isinstance(vals[0], (int, float)) or str(vals[0]).isdigit():
                counts[state] += int(vals[0])
                continue
        if not any(v not in (None, "") for v in vals):
            continue
        if state is None or not vals[0]:
            raise ReportError(f"Revisa la fila {i}. No se identificó la orden o su grupo.")
        if isinstance(vals[5], str) and vals[5].strip():
            try:
                vals[5] = datetime.strptime(" ".join(vals[5].split()), "%m/%d/%Y %H:%M")
            except ValueError:
                pass  # Conserva el dato original si usa otro formato.
        result.append((state, vals))
    if not result or Counter(k for k, _ in result) != counts:
        raise ReportError("Los totales no coinciden. Usa el archivo original de un solo corte.")
    return result


def owner(values):
    return str(values[-1] or "").strip() or "(sin responsable)"


def export(rows, separator=True):
    book = Workbook()
    sheet = book.active
    sheet.title = "Orders_Followup_Hist_Detail"
    normal = Font(name="Calibri", size=11)
    red = Font(name="Calibri", size=11, color="FFFF0000")
    center = Alignment(horizontal="center")
    wrapped = Alignment(horizontal="center", wrap_text=True)
    widths = list(MIN_WIDTHS)
    row_number = 0

    def write(values, font):
        nonlocal row_number
        row_number += 1
        for j, value in enumerate(values, 1):
            cell = sheet.cell(row_number, j, value)
            if isinstance(value, str):
                # Mantiene el texto como texto, incluso si empieza con "=".
                cell.data_type = "s"
            if isinstance(value, datetime):
                cell.number_format = "m/d/yy h:mm"
            cell.font = font
            cell.alignment = center
            if value is not None:
                text = value.strftime("%m/%d/%y %H:%M") if isinstance(value, datetime) else str(value)
                # Reserva espacio para la flecha del filtro en los encabezados.
                needed = _text_width(text) + (5 if row_number == 1 else 3)
                widths[j - 1] = max(widths[j - 1], min(needed, MAX_WIDTH))
                if needed > MAX_WIDTH or "\n" in text or "\r" in text:
                    cell.alignment = wrapped

    write(headers, normal)
    for group in ("INVALID", "VALID"):
        subset = [v for k, v in rows if k == group]
        if group == "VALID" and separator and subset:
            write([len(subset)] + [None] * 6, normal)
        for values in subset:
            write(values, red if group == "INVALID" else normal)
    for col, width in zip("ABCDEFG", widths):
        sheet.column_dimensions[col].width = width
    sheet.freeze_panes = "A2"
    table = Table(displayName="Table1", ref=f"A1:G{sheet.max_row}")
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9", showRowStripes=True, showFirstColumn=False,
        showLastColumn=False, showColumnStripes=False,
    )
    sheet.add_table(table)
    with BytesIO() as out:
        with ZipFile(out, "w", ZIP_DEFLATED) as archive:
            _MemoryWriter(book, archive).write_data()
        return out.getvalue()


def package(rows, selected, base, separator):
    if not selected:
        raise ReportError("Selecciona al menos un responsable.")
    by_owner = defaultdict(list)
    for row in rows:
        by_owner[owner(row[1])].append(row)
    with BytesIO() as output:
        with ZipFile(output, "w", ZIP_DEFLATED) as archive:
            for i, user in enumerate(selected, 1):
                subset = by_owner.get(user)
                if not subset:
                    raise ReportError("No se encontraron órdenes para la selección.")
                name = re.sub(r"[^a-zA-Z0-9_.-]", "_", user)[:100]
                archive.writestr(f"{base}_{i:02}_{name}.xlsx", export(subset, separator))
        return output.getvalue()
