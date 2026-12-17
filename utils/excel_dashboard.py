"""Build a summary worksheet whose metrics and native charts reference source cells."""
from zipfile import ZipFile

from lxml import etree
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.chart.data_source import AxDataSource, NumRef, StrRef
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.utils.units import pixels_to_EMU

from utils.excel_columns import ExcelColumn, FormulaCell
from utils.excel_read import ExcelError
from utils.pydantic_models_endpoints import INVALID_XML, Sheet


def prepare_dashboard(sheets, dashboard):
    source = next((s for s in sheets if s.name == dashboard.source_sheet), None)
    if not source or not source.rows:
        raise ExcelError("Select an existing, populated dashboard source sheet.")
    headers = source.headers
    if len(set(headers)) != len(headers) or any(not h.strip() for h in headers):
        raise ExcelError("Dashboard source headings must be unique and nonempty.")
    if any(s.name.casefold() == dashboard.name.casefold() for s in sheets):
        raise ExcelError("Dashboard name conflicts with a worksheet.")
    first, last = source.header_row + 1, source.header_row + len(source.rows)

    def numeric(name):
        if name not in headers:
            raise ExcelError("Use exact source column names for metrics and chart series.")
        col = headers.index(name)
        setting = source.columns.get(name, ExcelColumn())
        if setting.type in ("text", "date"):
            raise ExcelError(f"Expected numeric data in {name}.")
        if not setting.formula:
            values = [row[col] for row in source.rows if row[col] is not None]
            if not values or any(type(v) not in (int, float, FormulaCell) for v in values):
                raise ExcelError(f"Expected numeric data in {name}.")
        return setting

    for chart in dashboard.charts:
        if INVALID_XML.search(chart.title) or not chart.title.strip() or chart.category not in headers:
            raise ExcelError("Use a nonempty chart title and an exact category header.")
        if len(set(chart.series)) != len(chart.series) or chart.category in chart.series:
            raise ExcelError("Chart categories and series must be distinct.")
        if chart.type == "pie" and (len(chart.series) != 1 or len(source.rows) > 12):
            raise ExcelError("Use one series and at most 12 categories for a pie chart.")
        if len(source.rows) > 1000:
            raise ExcelError("Summarize the data to at most 1000 chart rows.")
        for name in chart.series:
            numeric(name)
        pos = headers.index(chart.category)
        if all(r[pos] in (None, "") for r in source.rows):
            raise ExcelError("Chart categories are empty.")

    labels, values, columns = [], [], {}
    for metric in dashboard.metrics:
        setting = numeric(metric.column)
        col = get_column_letter(headers.index(metric.column)+source.first_col)
        ref = f"{quote_sheetname(source.name)}!{col}{first}:{col}{last}"
        labels.append(metric.label)
        values.append(FormulaCell(formula=f"{metric.aggregate.upper()}({ref})"))
        if metric.aggregate == "count":
            setting = ExcelColumn(type="integer")
        elif setting.type == "general" or (setting.type == "integer" and metric.aggregate == "average"):
            setting = ExcelColumn(type="number")
        columns[metric.label] = setting.model_copy(update={"total": None, "formula": None, "width": 40,
                                                         "highlight": None, "choices": None})
    if len(set(labels)) != len(labels) or not dashboard.title.strip():
        raise ExcelError("Use distinct metric labels and a nonempty title.")
    spec = Sheet(name=dashboard.name, title=dashboard.title if labels else None,
                 headers=labels or [dashboard.title], rows=[values] if values else [], columns=columns)
    return spec, source


def _chart(source, ws, config, palette):
    chart = {"line": LineChart, "bar": BarChart, "column": BarChart, "pie": PieChart}[config.type]()
    chart.title = config.title
    if isinstance(chart, BarChart):
        chart.type = "bar" if config.type == "bar" else "col"
        chart.grouping = "clustered"
        chart.gapWidth = 65
    if len(config.series) == 1 and config.type != "pie":
        chart.legend = None
    else:
        chart.legend.position = "b"
    first, last = source.header_row + 1, source.header_row + len(source.rows)
    category = source.headers.index(config.category)+source.first_col
    labels = Reference(ws, min_col=category, min_row=first, max_row=last)
    dates = source.columns.get(config.category, ExcelColumn()).type == "date" and config.type != "pie"
    if config.type in ("column", "line"):
        chart.x_axis.tickLblPos = "low"
    if dates:
        months = [str(row[category-1])[:7] for row in source.rows]
        if len(set(months)) == len(months):
            chart.x_axis.numFmt = "mmm yy"
    for i, name in enumerate(config.series):
        col = source.headers.index(name)+source.first_col
        chart.add_data(Reference(ws, min_col=col, min_row=source.header_row, max_row=last), titles_from_data=True)
        series = chart.series[-1]
        series.cat = (AxDataSource(numRef=NumRef(f=str(labels))) if dates
                      else AxDataSource(strRef=StrRef(f=str(labels))))
        if config.type == "line":
            series.graphicalProperties.line.solidFill = palette[i]
            series.graphicalProperties.line.width = 32000
            series.smooth = False
            if len(source.rows) <= 24:
                series.marker.symbol = "circle"
                series.marker.size = 6
                series.marker.graphicalProperties.solidFill = palette[i]
                series.marker.graphicalProperties.line.solidFill = palette[i]
        elif config.type == "pie":
            for j in range(len(source.rows)):
                point = DataPoint(idx=j)
                point.graphicalProperties.solidFill = palette[j % len(palette)]
                series.data_points.append(point)
        else:
            series.graphicalProperties.solidFill = palette[i]
            series.graphicalProperties.line.noFill = True
    return chart


def draw_dashboard(book, spec, source, dashboard, design):
    ws = book[spec.name]
    data = book[source.name]
    count = len(spec.headers)
    width = 144 / count
    for i in range(1, count+1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = None
    ws.auto_filter.ref = None
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToHeight = 1
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top = ws.page_margins.bottom = 0.4
    ws.row_dimensions[1].height = 48
    title = ws["A1"]
    title.font = Font(name=design.heading_font or design.font_name or "Calibri", size=19, bold=True,
                      color=design.header_text_color.lstrip("#"))
    title.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
    accent = design.header_color.lstrip("#")
    ink = (design.text_color or "173848").lstrip("#")
    palette = [ink if design.preset == "minimal" else accent, "D47C36", "299D91", "6575BD", "CC5671", "99AA51"]
    if design.accent_color:
        palette[1] = design.accent_color.lstrip("#")
    for index, color in enumerate(design.chart_colors or []):
        palette[index] = color.lstrip("#")
    if dashboard.metrics:
        ws.row_dimensions[2].height = 30
        ws.row_dimensions[3].height = 40
        for i in range(1, count+1):
            for row in (2, 3):
                cell = ws.cell(row, i)
                base = (design.stripe_color or "EDF4F7").lstrip("#")
                cell.fill = PatternFill("solid", fgColor=base if i % 2 else "F5F7F9")
                cell.font = Font(name=design.font_name or "Calibri", color=ink,
                                 size=11 if row == 2 else 18, bold=True)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=row == 2,
                                           shrink_to_fit=row == 3)
    top = 4 if dashboard.metrics else 2
    bottom = top + 24
    ws.print_area = f"A1:{get_column_letter(count)}{bottom}"
    for i, config in enumerate(dashboard.charts):
        chart = _chart(source, data, config, palette)
        def marker(fraction, row, gap):
            pos = fraction * count
            col = int(pos)
            pixels = round((pos-col)*width*7) + gap
            return AnchorMarker(col=col, colOff=pixels_to_EMU(pixels), row=row)
        n = len(dashboard.charts)
        chart.anchor = TwoCellAnchor(_from=marker(i/n, top, 8), to=marker((i+1)/n, bottom, -8))
        ws.add_chart(chart)


def verify_charts(buffer, dashboard, source):
    """Check that the saved chart series point to the requested columns and exclude totals."""
    with ZipFile(buffer) as archive:
        for i, config in enumerate(dashboard.charts, 1):
            root = etree.fromstring(archive.read(f"xl/charts/chart{i}.xml"))
            items = root.findall(".//{*}ser")
            if len(items) != len(config.series):
                raise ExcelError("Unexpected chart series count.")
            for item, name in zip(items, config.series):
                for tag, header in (("cat", config.category), ("val", name)):
                    col = get_column_letter(source.headers.index(header)+source.first_col)
                    ref = f"{quote_sheetname(source.name)}!${col}${source.header_row+1}"
                    if len(source.rows) > 1:
                        ref += f":${col}${source.header_row+len(source.rows)}"
                    if item.findtext("{*}"+tag+"/{*}*/{*}f") != ref:
                        raise ExcelError("Chart range mismatch.")
    buffer.seek(0)
