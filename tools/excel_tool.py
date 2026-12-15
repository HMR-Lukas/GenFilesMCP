from io import BytesIO

from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill

from utils.office_export import publish_office


def generate_excel(sheets, file_name, request, url, enable_knowledge, knowledge_name, output_format="original", quality_check=False):
    book = Workbook()
    book.remove(book.active)
    for spec in sheets:
        sheet = book.create_sheet(spec.name)
        sheet.freeze_panes = "A2"
        widths = [10] * len(spec.headers)
        for row, values in enumerate([spec.headers, *spec.rows], 1):
            for col, value in enumerate(values, 1):
                cell = sheet.cell(row, col, value)
                if isinstance(value, str):
                    cell.data_type = "s"
                if row == 1:
                    cell.fill = PatternFill("solid", fgColor="185D61")
                    cell.font = Font(color="FFFFFF", bold=True)
                widths[col-1] = min(60, max(widths[col-1], len(str(value)) + 3))
        for col, width in enumerate(widths, 1):
            sheet.column_dimensions[get_column_letter(col)].width = width
    buffer = BytesIO()
    book.save(buffer)
    buffer.seek(0)
    return publish_office(buffer, "xlsx", file_name, request, url, enable_knowledge, knowledge_name, output_format, quality_check)
