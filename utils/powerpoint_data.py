"""Editable PowerPoint tables and charts. All geometry is in English Metric Units."""
from math import ceil
import re
from unicodedata import east_asian_width

from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt
from pptx.oxml.xmlchemy import OxmlElement

from utils.powerpoint_layout import split_content
from utils.powerpoint_models import SlideItem
from utils.powerpoint_design import blend, legible


KINDS = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
         "line": XL_CHART_TYPE.LINE_MARKERS, "pie": XL_CHART_TYPE.PIE,
         "doughnut": XL_CHART_TYPE.DOUGHNUT, "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
         "stacked_bar": XL_CHART_TYPE.BAR_STACKED, "area": XL_CHART_TYPE.AREA,
         "stacked_area": XL_CHART_TYPE.AREA_STACKED, "radar": XL_CHART_TYPE.RADAR_MARKERS}


def _display(value):
    return value if isinstance(value, str) else format(value, ".15g")


def _length(text):
    return sum(2 if east_asian_width(c) in ("W", "F") else 1 for c in text)


def _columns(table):
    weights, alignments = [], []
    for name, cells in zip(table.headers, zip(*table.rows)):
        values = [_display(v).strip() for v in cells if v not in ("", "-", "–", "—")]
        numbers = values and all(re.fullmatch(
            r"(?:[€$£]\s*)?[+−-]?\d[\d.,' \u00a0]*(?:%|€|[$£]|EUR|USD|kg|cm|m|g|h)?", v
        ) for v in values)
        widths = sorted(_length(v) for v in values) or [0]
        weights.append(max(10, min(22, _length(name)+2), min(39, widths[round(.85*(len(widths)-1))]+2)))
        alignments.append("right" if numbers else "left")
    return table.column_weights or weights, table.column_alignments or alignments


def _lines(text, capacity):
    lines = 0
    for part in text.split("\n"):
        used = 0
        lines += 1
        for word in part.split():
            size = _length(word)
            if used and used + 1 + size > capacity:
                used = 0
                lines += 1
            if size > capacity:
                lines += (size - 1) // capacity
                size = (size - 1) % capacity + 1
            used += size + bool(used)
    return lines


def _row_height(row, weights, width):
    capacity = [max(1, int((width * weight / sum(weights) - Pt(15)) / Pt(8.5))) for weight in weights]
    lines = max(_lines(_display(value), cap) for value, cap in zip(row, capacity))
    return Pt(max(36, 20 * lines + 11))


def _groups(rows, heights, capacity, maximum):
    """Fit contiguous rows first, then even out the page lengths without adding pages."""
    groups = [[]]
    used = 0
    for i, size in enumerate(heights):
        if groups[-1] and (len(groups[-1]) >= maximum or used + size > capacity):
            groups.append([])
            used = 0
        groups[-1].append(i)
        used += size
    # Moving only the boundary element preserves the original reading order.
    for _ in range(maximum):
        changed = False
        for i in reversed(range(1, len(groups))):
            a, b = groups[i-1:i+1]
            if len(a) > len(b) + 1 and sum(heights[j] for j in b) + heights[a[-1]] <= capacity:
                b.insert(0, a.pop())
                changed = True
        if not changed:
            break
    return [[rows[i] for i in group] for group in groups]


def _continuation(spec, i, count, **changes):
    title = spec.title if count == 1 else f"{spec.title} ({i}/{count})"
    return spec.model_copy(update={**changes, "title": title, "notes": spec.notes if i == 1 else ""})


def paginate(slides, style, deck=None, *, origins=None):
    """Plan continuations before rendering. Edit operations never change slide count."""
    result = []
    first_page = {}
    sections = [(i, s.title.strip()) for i, s in enumerate(slides, 1) if s.kind == "section"]
    for number, spec in enumerate(slides, 1):
        first_page[number] = len(result) + 1
        if spec.auto_agenda:
            if not 2 <= len(sections) <= 8 or any(not title or len(title) > 50 for _, title in sections):
                raise ValueError("auto_agenda needs 2-8 section titles of 1-50 characters. Otherwise use manual items.")
            items = [SlideItem(label=title, target_slide=i) for i, title in sections]
            spec = spec.model_copy(update={"items": items, "auto_agenda": False})
        if any(item.target_slide == number or (item.target_slide or 0) > len(slides) for item in spec.items):
            raise ValueError(f"Slide {number}: target_slide must refer to a different input slide.")
        if style.adaptive and not style.uses_template:
            parts = split_content(spec)
        elif spec.bullets and not (spec.table or spec.chart or spec.image or style.uses_template):
            heights = [Pt(28 * _lines(b, 69) + 13) for b in spec.bullets]
            parts = [{"bullets": group} for group in _groups(spec.bullets, heights, Inches(5.1), 6)]
        else:
            parts = [{}]
        if spec.table:
            sample = None
            if deck is not None and style.uses_template and getattr(deck, "_samples", None):
                from utils.powerpoint_template import choose_layout
                from utils.powerpoint_samples import choose_sample
                sample = choose_sample(deck, spec, False, style, choose_layout(deck, spec, False))
            parts = _table_parts(spec, parts, sample)
        offset = 0
        for i, part in enumerate(parts, 1):
            page = _continuation(spec, i, len(parts), **part)
            if spec.kind == "agenda":
                page._agenda_offset = offset
                offset += len(page.items)
            result.append(page)
            if origins is not None:
                origins.append(number)
        if len(result) > 100:
            raise ValueError("Pagination produces more than 100 slides. Split the presentation.")
    for page in result:
        if page.kind == "agenda":
            page.items = [item.model_copy(update={"target_slide": first_page[item.target_slide]})
                          if item.target_slide else item for item in page.items]
    return result


def _table_parts(spec, parts, sample=None):
    table = spec.table
    weights, alignments = _columns(table)
    width = Inches(7.5 if spec.bullets or spec.text else 11.93)
    available = Inches(5.2)
    if sample:
        from utils.powerpoint_samples import visual_frame
        frame = visual_frame(sample, spec, bool(spec.text or spec.bullets))
        if frame:
            width, available = frame[2:]
        if not table.column_weights and len(sample.column_weights) == len(table.headers):
            weights = sample.column_weights
    header = _row_height(table.headers, weights, width)
    heights = [_row_height(row, weights, width) for row in table.rows]
    groups = _groups(table.rows, heights, available - header, table.rows_per_slide)
    tables = [table.model_copy(update={"rows": rows, "column_weights": weights, "column_alignments": alignments})
              for rows in groups]
    if len(parts) == 1:
        return [{**parts[0], "table": t} for t in tables]
    # Do not associate arbitrary fragments of a long explanation with different rows.
    # Repeat the introduction alongside each table, then continue the narrative.
    return [{**parts[0], "table": t} for t in tables] + parts[1:]


def contrast(color):
    return RGBColor.from_string(legible("FFFFFF", str(color), "102D40"))


def add_table(slide, spec, bounds, style, sample=None):
    rows = [spec.headers, *spec.rows]
    x, y, w, h = bounds
    weights, alignments = _columns(spec)
    heights = [_row_height(row, weights, w) for row in rows]
    scale = min(1.45, h / sum(heights))
    if scale < .93 and not style.uses_template:
        raise ValueError("Table content exceeds the slide. Shorten text or adjust column_weights.")
    table = slide.shapes.add_table(len(rows), len(weights), x, y, w, h).table
    total = sum(weights)
    edge = 0
    for j, column in enumerate(table.columns):
        stop = round(w * sum(weights[:j+1]) / total)
        column.width = stop - edge
        edge = stop
    header = RGBColor.from_string(spec.header_color or style.accent_color or "102D40")
    row_fill = sample.colors.get("row") if sample else None
    paper = RGBColor.from_string(style.background_color or row_fill or "FFFFFF")
    ink = RGBColor.from_string(style.text_color or "102D40")
    stripe = RGBColor.from_string(spec.stripe_color) if spec.stripe_color else RGBColor(
        *(round(.93*a + .07*b) for a, b in zip(paper, header)))
    border = blend(str(paper), str(ink), .20)
    for i, row in enumerate(rows):
        table.rows[i].height = int(heights[i] * scale)
        fill = header if i == 0 else paper if i % 2 else stripe
        key = "header" if not i else "row" if i % 2 else "stripe"
        hint = sample.fonts.get(key, {}) if sample else {}
        for j, value in enumerate(row):
            cell = table.cell(i, j)
            own_color = (not style.uses_template or (i and row_fill) or (not i and (spec.header_color or style.accent_color))
                         or (i and not i % 2 and spec.stripe_color))
            if own_color:
                cell.fill.solid()
                cell.fill.fore_color.rgb = fill
            if style.theme:
                props = cell._tc.get_or_add_tcPr()
                for edge in ("L", "R", "T", "B"):
                    line = OxmlElement("a:ln"+edge)
                    line.set("w", str(Pt(.55)))
                    solid = OxmlElement("a:solidFill")
                    color = OxmlElement("a:srgbClr")
                    color.set("val", border)
                    solid.append(color)
                    line.append(solid)
                    props.insert_element_before(line, "a:solidFill")
            cell.text = _display(value)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.text_frame.word_wrap = True
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN[alignments[j].upper()]
                p.font.size = Pt(hint.get("size_pt", 16))
                p.font.bold = hint.get("bold", not i)
                font = style.heading_font if not i and style.heading_font else style.font_name or hint.get("font")
                if font:
                    p.font.name = font
                if own_color:
                    preferred = style.text_color if i and style.text_color else hint.get("color")
                    if preferred:
                        p.font.color.rgb = RGBColor.from_string(legible(preferred, str(fill), str(ink)))
                    else:
                        p.font.color.rgb = contrast(fill) if not i or (spec.stripe_color and not i % 2) else ink


def normalize_chart_schema(chart):
    """Repair python-pptx writer defaults in generated or explicitly edited charts."""
    root = chart._chartSpace
    nodes = root.xpath(".//c:axId[@val] | .//c:crossAx[@val]")
    # References can precede their axis definitions. Reserve existing UInt32 IDs
    # before allocating replacements so a mixed chart keeps distinct axes.
    used = {int(node.get("val")) for node in nodes}
    mapping = {}
    candidate = 1
    for old in sorted(used):
        if 0 <= old <= 0xFFFFFFFF:
            continue
        while candidate in used:
            candidate += 1
        mapping[old] = candidate
        candidate += 1
    for node in nodes:
        old = int(node.get("val"))
        if old in mapping:
            node.set("val", str(mapping[old]))
    for smooth in root.xpath(".//c:radarChart/c:ser/c:smooth"):
        smooth.getparent().remove(smooth)


def style_chart(chart, spec, style):
    normalize_chart_schema(chart)
    pie = spec.kind in ("pie", "doughnut")
    defaults = style is not None and not style.uses_template
    if style is not None:
        chart.has_title = False
        chart.has_legend = spec.show_legend if spec.show_legend is not None else pie or len(spec.series) > 1
    elif spec.show_legend is not None:
        chart.has_legend = spec.show_legend
    if chart.has_legend and (style is not None or spec.show_legend is not None):
        chart.legend.position = XL_LEGEND_POSITION.RIGHT if pie else XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    if style and style.font_name:
        chart.font.name = style.font_name
    if defaults:
        chart.font.size = Pt(16)
        chart.font.color.rgb = RGBColor.from_string(style.text_color or "102D40")
        if not pie:
            chart.value_axis.has_major_gridlines = True
            grid = chart.value_axis.major_gridlines.format.line
            grid.width = Pt(0.65)
            grid.color.rgb = RGBColor.from_string(blend(style.background_color or "FFFFFF",
                                                         style.text_color or "102D40", .21))
        if spec.kind in ("column", "bar", "stacked_column", "stacked_bar"):
            chart.plots[0].gap_width = 60
    if style and spec.kind in ("stacked_column", "stacked_bar"):
        chart.plots[0].overlap = 100
    accent = style.accent_color if style else None
    palette = [accent or "087B73", "D97537", "436AAF", "905F89", "909831", "4F95B0", "B04952", "58616B"]
    if style and style.chart_colors:
        palette[:len(style.chart_colors)] = style.chart_colors
    for i, series in enumerate(chart.series):
        points = spec.series[i].point_colors
        if points is not None:
            for node in series._element.xpath("./c:dPt"):
                node.getparent().remove(node)
            for j, override in enumerate(points):
                if override:
                    fill = series.points[j].format.fill
                    fill.solid()
                    fill.fore_color.rgb = RGBColor.from_string(override)
        if not (defaults or accent or spec.series[i].color or (style and style.chart_colors)):
            continue
        color = RGBColor.from_string(spec.series[i].color or palette[i])
        if pie:
            for j, point in enumerate(series.points):
                if points and points[j]:
                    continue
                point.format.fill.solid()
                point.format.fill.fore_color.rgb = color if j == 0 else RGBColor.from_string(palette[j])
        elif spec.kind in ("line", "radar"):
            series.format.line.color.rgb = color
            series.format.line.width = Pt(3)
            if spec.kind == "line":
                series.smooth = False
            series.marker.format.fill.solid()
            series.marker.format.fill.fore_color.rgb = color
            series.marker.format.line.color.rgb = color
        else:
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = color
    if spec.show_values is not None:
        plot = chart.plots[0]
        plot.has_data_labels = spec.show_values
        if spec.show_values:
            plot.data_labels.show_value = True
            plot.data_labels.font.size = Pt(16)
            if defaults:
                plot.data_labels.font.color.rgb = RGBColor.from_string(style.text_color or "102D40")
            if spec.kind in ("stacked_column", "stacked_bar"):
                plot.data_labels.position = XL_LABEL_POSITION.CENTER
            if pie or spec.kind in ("stacked_column", "stacked_bar"):
                for series in chart.series:
                    for j, point in enumerate(series.points):
                        # Read direct RGB only. A template may use an inherited theme fill.
                        colors = series._element.xpath(
                            f"./c:dPt[c:idx/@val='{j}']/c:spPr/a:solidFill/a:srgbClr/@val"
                        ) or series._element.xpath("./c:spPr/a:solidFill/a:srgbClr/@val")
                        if colors:
                            point.data_label.font.color.rgb = contrast(RGBColor.from_string(colors[0]))
                            point.data_label.font.bold = True
                            point.data_label.font.size = Pt(16)


def add_chart(slide, spec, bounds, style, sample=None):
    data = CategoryChartData()
    data.categories = spec.categories
    for series in spec.series:
        data.add_series(series.name, series.values)
    chart = slide.shapes.add_chart(KINDS[spec.kind], *bounds, data).chart
    style_chart(chart, spec, style)
    if sample:
        if "axis" in sample.colors:
            chart.font.color.rgb = RGBColor.from_string(style.text_color or sample.colors["axis"])
        if "grid" in sample.colors and spec.kind not in ("pie", "doughnut"):
            chart.value_axis.has_major_gridlines = True
            grid = chart.value_axis.major_gridlines.format.line
            grid.width = Pt(.65)
            grid.color.rgb = RGBColor.from_string(sample.colors["grid"])
