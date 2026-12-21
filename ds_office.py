"""Read-only text extraction for Word, Excel, and PowerPoint files."""

from contextlib import ExitStack
from datetime import date, datetime, time


def _word_table_rows(table):
    from docx.text.paragraph import Paragraph

    seen_cells = set()
    for row_number, row in enumerate(table.rows, 1):
        texts = []
        for cell in row.cells:
            # The grid returns the same XML element for each slot of a merged cell.
            if cell._tc in seen_cells:
                continue
            seen_cells.add(cell._tc)
            parts = []
            for block in cell.iter_inner_content():
                if isinstance(block, Paragraph):
                    parts.append(block.text.strip())
                else:
                    parts.extend(text for _, text in _word_table_rows(block))
            cell_text = "\n".join(part for part in parts if part)
            if cell_text:
                texts.append(cell_text)
        if texts:
            yield row_number, "\t".join(texts)


def extract_docx(path):
    from docx import Document
    from docx.text.paragraph import Paragraph

    with open(path, "rb") as source:
        document = Document(source)

    paragraph_number = 0
    table_number = 0
    for block in document.iter_inner_content():
        if isinstance(block, Paragraph):
            paragraph_number += 1
            if text := block.text.strip():
                yield f"Paragraph {paragraph_number}", text
        else:
            table_number += 1
            for row_number, text in _word_table_rows(block):
                yield f"Table {table_number} · Row {row_number}", text


def _cell_text(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, (date, time)):
        return value.isoformat()
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


CACHED_VALUE_SEPARATOR = '\nCached value: '
LEGACY_CACHED_VALUE_SEPARATOR = '\n저장값: '


def xlsx_values(body):
    """Read the formula and cached value from either version of the index."""
    if body.startswith('='):
        for separator in (CACHED_VALUE_SEPARATOR, LEGACY_CACHED_VALUE_SEPARATOR):
            if separator in body:
                return tuple(body.split(separator, 1))
    return (body,)


def _cell_location(sheet_name, row_number, coordinate):
    return f"Sheet {sheet_name} · Row {row_number} · {coordinate}"


def extract_xlsx(path):
    from openpyxl import load_workbook

    with ExitStack() as stack:
        options = {"read_only": True, "keep_links": False}
        formula_source = stack.enter_context(open(path, "rb"))
        value_source = stack.enter_context(open(path, "rb"))
        formulas = load_workbook(formula_source, **options)
        stack.callback(formulas.close)
        values = load_workbook(value_source, data_only=True, **options)
        stack.callback(values.close)

        for sheet in formulas.worksheets:
            saved_sheet = values[sheet.title]
            # Some producers record an incorrect used range in sheet metadata.
            sheet.reset_dimensions()
            saved_sheet.reset_dimensions()
            rows = zip(
                sheet.iter_rows(), saved_sheet.iter_rows(values_only=True), strict=True
            )
            for row, saved_row in rows:
                for cell, saved_value in zip(row, saved_row, strict=True):
                    if cell.data_type == "f":
                        formula = cell.value
                        text = formula if isinstance(formula, str) else getattr(formula, "text", None)
                        text = text or ""
                        cached = _cell_text(saved_value)
                        if cached:
                            text = text + CACHED_VALUE_SEPARATOR + cached if text else cached
                    else:
                        text = _cell_text(cell.value)
                    if text:
                        yield _cell_location(sheet.title, cell.row, cell.coordinate), text


def extract_xls(path):
    import xlrd

    # xlrd exposes values saved in BIFF cells, including cached formula results.
    with xlrd.open_workbook(str(path), on_demand=True, ragged_rows=True) as workbook:
        for sheet_index in range(workbook.nsheets):
            sheet = workbook.sheet_by_index(sheet_index)
            for row_number, row in enumerate(sheet.get_rows(), 1):
                for column, cell in enumerate(row):
                    value = cell.value
                    if cell.ctype == xlrd.XL_CELL_BOOLEAN:
                        value = bool(value)
                    elif cell.ctype == xlrd.XL_CELL_DATE:
                        try:
                            excel_date = xlrd.xldate_as_datetime(value, workbook.datemode)
                        except (OverflowError, ValueError):
                            # A numeric serial can have a date style without being a valid date.
                            pass
                        else:
                            value = excel_date.time() if 0 <= value < 1 else excel_date
                    elif cell.ctype == xlrd.XL_CELL_ERROR:
                        value = xlrd.error_text_from_code.get(value, value)
                    if text := _cell_text(value):
                        col_name = xlrd.colname(column)
                        coordinate = f"{col_name}{row_number}"
                        yield _cell_location(sheet.name, row_number, coordinate), text


def _slide_texts(shapes):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _slide_texts(shape.shapes)
        elif shape.has_table:
            for row in shape.table.rows:
                texts = [
                    cell.text.replace("\v", "\n").strip()
                    for cell in row.cells
                    if not cell.is_spanned
                ]
                if text := "\t".join(text for text in texts if text):
                    yield text
        elif shape.has_text_frame:
            if text := shape.text_frame.text.replace("\v", "\n").strip():
                yield text


def extract_pptx(path):
    from pptx import Presentation

    with open(path, "rb") as source:
        presentation = Presentation(source)

    for slide_number, slide in enumerate(presentation.slides, 1):
        if text := "\n".join(_slide_texts(slide.shapes)):
            yield f"Slide {slide_number}", text
