from io import BytesIO
from math import ceil
import hmac
import json
import secrets

from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.cell.rich_text import CellRichText
from openpyxl.worksheet.table import Table, TableColumn, TableFormula
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule

from utils.office_export import publish_office
from utils.authorization import _get_bearer_token
from utils.download_file import download_file
from utils.design_library import load_excel_design
from utils.excel_design import ExcelLayout
from utils.excel_columns import ExcelColumn
from utils.excel_layout import decorate
from utils.excel_formulas import compile_formulas
from utils.excel_calculation import with_calculated_values
from utils.excel_dashboard import prepare_dashboard, draw_dashboard, verify_charts
from utils.excel_analysis import analyze_excel
from utils.excel_edit import Package, compare_packages, edit_copy, version
from utils.request_guard import current_owner
from utils.excel_read import ExcelError, inspect_excel, verify_excel

_PREVIEW_KEY = secrets.token_bytes(32)


def compare_uploaded_excel(before_id, after_id, request, url):
    token = _get_bearer_token(request)
    sources = []
    for file_id in (before_id, after_id):
        source = download_file(url, token, file_id)
        if isinstance(source, dict):
            return source
        sources.append(source)
    try:
        return compare_packages(*(Package(s) for s in sources))
    except ExcelError as exc:
        return {"error": {"message": str(exc)}}
    except Exception:
        return {"error": {"message": "Unsupported or invalid XLSX for comparison."}}


def edit_uploaded_excel(body, request, url, enable_knowledge, knowledge_name):
    token = _get_bearer_token(request)
    source = download_file(url, token, body.file_id)
    if isinstance(source, dict):
        return source
    if version(source) != body.expected_version:
        return {"error": {"message": "Source changed. Inspect the workbook again."}}
    # Naming the uploaded copy after approval does not change the previewed cells.
    plan = body.model_dump(exclude={"preview_id", "preview_only", "output_name", "quality_check"})
    owner = current_owner.get() or token
    signature = json.dumps([owner, plan], sort_keys=True).encode()
    preview_id = hmac.digest(_PREVIEW_KEY, signature, "sha256").hex()
    if not body.preview_only and not hmac.compare_digest(preview_id, body.preview_id):
        return {"error": {"message": "Preview does not match this account, source or edit plan, or the "
                                     "server restarted. Request a fresh preview with the original file_id, "
                                     "file_name, expected_version and changes. Use its preview_id, not result_version."}}
    try:
        output, report = edit_copy(source, body.changes, body.append_rows)
    except ExcelError as exc:
        return {"error": {"message": str(exc)}}
    except Exception:
        return {"error": {"message": "Unsupported or invalid XLSX. No copy was uploaded."}}
    if body.preview_only:
        return {"preview_only": True, "preview_id": preview_id, "expected_version": body.expected_version,
                "comparison": report}
    name = body.output_name or body.file_name[:-5] + "_edited"
    published = publish_office(output, "xlsx", name, request, url, enable_knowledge, knowledge_name,
                               quality_check=body.quality_check)
    result = json.loads(published) if isinstance(published, str) else published
    return {**result, "comparison": report, "preview_only": False}


def inspect_uploaded_excel(file_id, request, url, sheet=None, area=None, offset=0, *, analysis=None):
    source = download_file(url, _get_bearer_token(request), file_id)
    if isinstance(source, dict):
        return source
    try:
        if analysis is not None:
            return analyze_excel(source, analysis)
        return inspect_excel(source, sheet, area, offset)
    except ExcelError as exc:
        return {"error": {"message": str(exc)}}
    except Exception:
        return {"error": {"message": "Invalid, unsupported or oversized XLSX package."}}


def _column_rules(sheet, spec, columns):
    if not spec.rows:
        return
    for i, setting in enumerate(columns, spec.first_col):
        letter = get_column_letter(i)
        area = f"{letter}{spec.header_row+1}:{letter}{spec.header_row+len(spec.rows)}"
        if setting.choices:
            validation = DataValidation(type="list", formula1='"' + ",".join(setting.choices) + '"',
                                        allow_blank=True, showErrorMessage=True, errorStyle="stop")
            sheet.add_data_validation(validation)
            validation.add(area)
        if setting.highlight == "negative":
            rule = CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor="FFFCE3DE"))
        elif setting.highlight == "data_bar":
            rule = DataBarRule(start_type="min", end_type="max", color="FF55B5AB")
        elif setting.highlight == "color_scale":
            rule = ColorScaleRule(start_type="min", start_color="FFF4B7A9", mid_type="percentile",
                                  mid_value=50, mid_color="FFFFF1C6", end_type="max", end_color="FF84D5BF")
        else:
            continue
        sheet.conditional_formatting.add(area, rule)


def build_excel(sheets, design, dashboard=None):
    if dashboard:
        summary, source = prepare_dashboard(sheets, dashboard)
        sheets = [summary, *sheets]
    def rgb(value):
        return "FF" + value.lstrip("#") if value else None

    heading = Font(name=design.heading_font or design.font_name or "Calibri", size=design.font_size,
                   color=rgb(design.header_text_color), bold=True)
    body = Font(name=design.font_name or "Calibri", size=design.font_size,
                color=rgb(design.text_color))
    header_fill = PatternFill("solid", fgColor=rgb(design.header_color))
    stripe = PatternFill("solid", fgColor=rgb(design.stripe_color)) if design.stripe_color else None
    title_font = Font(name=heading.name, size=design.font_size + 5, bold=True, color=heading.color)
    general = ExcelColumn()
    formulas = compile_formulas(sheets)
    book = Workbook()
    book.remove(book.active)

    def draw_block(sheet, spec, widths_by_col, multiple):
        padded = bool(spec.table_name) or design.preset in ("quote", "invoice")
        header = spec.header_row
        totals = spec.has_totals
        columns = [spec.columns.get(name, general) for name in spec.headers]
        _column_rules(sheet, spec, columns)
        if spec.table_name:
            fields = []
            for i, (name, setting) in enumerate(zip(spec.headers, columns), 1):
                field = TableColumn(id=i, name=name, totalsRowFunction="countNums" if setting.total == "count" else setting.total)
                if setting.formula:
                    first = formulas[sheet.title, f"{get_column_letter(spec.first_col+i-1)}{header+1}"]
                    field.calculatedColumnFormula = TableFormula(attr_text=first[1:])
                if i == 1 and spec.total_label:
                    field.totalsRowLabel = spec.total_label
                fields.append(field)
            table = Table(displayName=spec.table_name, ref=spec.table_ref, tableColumns=fields,
                          totalsRowCount=int(totals), totalsRowShown=totals,
                          autoFilter=AutoFilter(ref=spec.data_ref))
            sheet.add_table(table)
        elif design.auto_filter and not multiple:
            sheet.auto_filter.ref = spec.data_ref
        if spec.title:
            if len(columns) > 1:
                sheet.merge_cells(start_row=spec.top, start_column=spec.first_col,
                                  end_row=spec.top, end_column=spec.max_column)
            title = sheet.cell(spec.top, spec.first_col, spec.title)
            title.data_type = "s"
            title.font = title_font
            title.fill = header_fill
            title.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
        widths = [c.width or 10 for c in columns]
        rows = [spec.headers, *spec.rows]
        if totals:
            rows.append(spec.total_row)
        for row, values in enumerate(rows, header):
            height = 1
            is_total = row > header + len(spec.rows)
            for col, value in enumerate(values, 1):
                setting = columns[col-1]
                is_header = row == header
                formula = formulas.get((sheet.title, f"{get_column_letter(spec.first_col+col-1)}{row}"))
                if formula:
                    value = formula
                elif not is_header and not is_total:
                    value = setting.convert(value)
                # Preserve empty text separately from a missing value on reload.
                cell = sheet.cell(row, spec.first_col+col-1, CellRichText([""]) if value == "" else value)
                if isinstance(value, str) and not formula:
                    cell.data_type = "s"
                if is_header or is_total:
                    cell.font = heading
                    cell.fill = header_fill
                else:
                    if design.font_name or design.text_color or design.font_size != 11:
                        cell.font = body
                    if stripe and (row-header) % 2:
                        cell.fill = stripe
                if not is_header and (not is_total or formula) and setting.type != "general":
                    cell.number_format = "#,##0" if is_total and setting.total == "count" else setting.format_code
                if formula:
                    # Reserve space before recalculation. The cache pass expands for larger results.
                    lines = [""]
                    if not setting.width:
                        widths[col-1] = max(widths[col-1], min(design.max_width, 16))
                elif is_header or is_total:
                    lines = (value or "").split("\n")
                else:
                    lines = setting.display(value).split("\n")
                numeric = setting.type in ("integer", "number", "currency", "percent")
                horizontal = setting.align
                if not horizontal:
                    if numeric:
                        horizontal = "right"
                    elif formula:
                        horizontal = "right"
                    elif is_header or setting.type in ("text", "date") or isinstance(value, str):
                        horizontal = "left"
                    elif type(value) in (float, int):
                        horizontal = "right"
                indent = int(padded and horizontal in ("left", "right"))
                padding = 5 if is_header and (spec.table_name or design.auto_filter) else 3
                padding += indent * 2
                scale = design.font_size / 11
                width = max(map(len, lines)) * scale + padding
                limit = setting.width or design.max_width
                wrap = len(lines) > 1 or width > limit
                if wrap:
                    height = max(height, sum(max(1, ceil(len(line)*scale / (limit-padding))) for line in lines))
                if is_header or is_total or wrap or setting.align or padded:
                    cell.alignment = Alignment(horizontal=horizontal, indent=indent,
                                               vertical="center", wrap_text=wrap)
                if not setting.width:
                    widths[col-1] = min(limit, max(widths[col-1], width))
            if row == header or height > 1 or padded:
                dim = sheet.row_dimensions[row]
                dim.height = max(dim.height or 0, min(405, design.font_size * 1.35 * height + 8))
        if spec.title:
            lines = sum(max(1, ceil(len(line) * (design.font_size+5) / 11 / (sum(widths)-4)))
                        for line in spec.title.split("\n"))
            dim = sheet.row_dimensions[spec.top]
            dim.height = max(dim.height or 0, min(405, (design.font_size+5)*1.5*lines + 12))
        for col, width in enumerate(widths, spec.first_col):
            widths_by_col[col] = max(widths_by_col.get(col, 0), width)

    include_logo = bool(design._brand_logo)
    for layout in sheets:
        sheet = book.create_sheet(layout.name)
        sheet.sheet_view.showGridLines = design.gridlines
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        if not layout.tables and layout.top == 1:
            sheet.freeze_panes = f"A{layout.header_row+1}"
            sheet.print_title_rows = f"1:{layout.header_row}"
        widths_by_col = {}
        for block in layout.blocks:
            draw_block(sheet, block, widths_by_col, bool(layout.tables))
        for col, width in widths_by_col.items():
            sheet.column_dimensions[get_column_letter(col)].width = width
        if sum(widths_by_col.get(i, 9) for i in range(1, layout.dimensions[1]+1)) > 100:
            sheet.page_setup.orientation = "landscape"
        if layout.sections or layout.tables:
            sheet.print_options.horizontalCentered = True
            sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
            sheet.page_margins.left = sheet.page_margins.right = 0.4
            sheet.page_margins.top = sheet.page_margins.bottom = 0.55
        decorate(sheet, layout, design)
        # Excel anchors are absolute. Only use reserved space above a simple table.
        if (include_logo and not layout.tables and not layout.sections and layout.top >= 4
                and not (dashboard and layout is summary)):
            from openpyxl.drawing.image import Image as SheetImage
            logo = SheetImage(BytesIO(design._brand_logo))
            scale = min(150 / logo.width, 48 / logo.height)
            logo.width, logo.height = max(1, round(logo.width * scale)), max(1, round(logo.height * scale))
            sheet.add_image(logo, "A1")
            include_logo = False
    if dashboard:
        draw_dashboard(book, summary, source, dashboard, design)
    buffer = BytesIO()
    book.save(buffer)
    buffer.seek(0)
    if formulas:
        buffer = with_calculated_values(buffer, sheets, formulas, design, dashboard)
    verify_excel(buffer, sheets, formulas)
    if dashboard:
        verify_charts(buffer, dashboard, source)
    return buffer


def generate_excel(sheets, file_name, request, url, enable_knowledge, knowledge_name,
                   output_format="original", quality_check=False, layout=None, dashboard=None):
    design = load_excel_design(layout or ExcelLayout(), request, url)
    buffer = build_excel(sheets, design, dashboard)
    return publish_office(buffer, "xlsx", file_name, request, url, enable_knowledge, knowledge_name,
                          output_format, quality_check, optimize_excel=True)
