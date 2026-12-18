"""PowerPoint operations use one-based positions in the current slide order."""
from io import BytesIO
from itertools import count

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.shapes.picture import Picture
from pptx.util import Inches

from tools.powerpoint_tool import append_slides, _load_image
from utils.file_limits import MAX_EXPANDED, check_office
from utils.powerpoint_images import picture_geometry, mask_picture
from utils.powerpoint_photo import focus_point
from utils.powerpoint_models import PowerPointLayout
from utils.powerpoint_design import read_theme
from utils.brand import logo_png
from utils.powerpoint_data import style_chart
from utils.powerpoint_quality import template_signature


CHART_KINDS = {XL_CHART_TYPE.PIE: "pie", XL_CHART_TYPE.DOUGHNUT: "doughnut",
               XL_CHART_TYPE.COLUMN_CLUSTERED: "column", XL_CHART_TYPE.BAR_CLUSTERED: "bar",
               XL_CHART_TYPE.LINE: "line", XL_CHART_TYPE.LINE_MARKERS: "line"}


def chart_info(chart):
    try:
        kind = CHART_KINDS.get(chart.chart_type)
        if not kind or len(chart.plots) != 1:
            return {"editable": False}
        categories = chart.plots[0].categories
        if len(categories) > 20 or len(chart.series) > 5 or categories.depth != 1:
            return {"kind": kind, "editable": False}
        return {"kind": kind, "editable": not any(r.is_external for r in chart.part.rels.values()),
                "categories": [c.label for c in categories],
                "series": [{"name": s.name, "values": list(s.values)} for s in chart.series]}
    except (ValueError, KeyError, AttributeError, IndexError, NotImplementedError):
        return {"editable": False}


def _name(parts, pattern):
    return next(PackURI(pattern % i) for i in count(1) if pattern % i not in parts)


def _duplicate(deck, slide):
    # Clone mutable chart data and notes. Share immutable media and the original slide layout.
    package = deck.part.package
    names = {p.partname for p in package.iter_parts()}
    copies = {}
    patterns = {RT.SLIDE: "/ppt/slides/slide%d.xml", RT.NOTES_SLIDE: "/ppt/notesSlides/notesSlide%d.xml",
                RT.CHART: "/ppt/charts/chart%d.xml", RT.PACKAGE: "/ppt/embeddings/Copy%d.xlsx"}

    def clone(part, kind):
        if part in copies:
            return copies[part]
        name = _name(names, patterns[kind])
        names.add(name)
        result = type(part).load(name, part.content_type, package, part.blob)
        copies[part] = result
        targets = {}
        for rel in part.rels.values():
            if rel.is_external:
                continue
            target = rel.target_part
            if rel.reltype in (RT.NOTES_SLIDE, RT.CHART, RT.PACKAGE):
                if rel.reltype == RT.PACKAGE and not str(target.partname).lower().endswith(".xlsx"):
                    raise ValueError("Duplicating embedded packages other than XLSX is unsupported.")
                target = clone(target, rel.reltype)
            elif rel.reltype == RT.SLIDE and target is slide.part:
                target = copies[slide.part]
            elif rel.reltype.rsplit("/", 1)[-1] in {"comments", "comment", "oleObject"}:
                raise ValueError("Duplicating slides with comments or OLE objects is unsupported.")
            targets[rel.target_part.partname] = target
        result.load_rels_from_xml(parse_xml(part.rels.xml), targets)
        return result

    duplicate = clone(slide.part, RT.SLIDE)
    deck.slides._sldIdLst.add_sldId(deck.part.relate_to(duplicate, RT.SLIDE))


def _delete(deck, slide, index):
    if len(deck.slides) == 1:
        raise ValueError("Keep at least one slide.")
    for part in deck.part.package.iter_parts():
        if part is deck.part or part is slide.part or (slide.has_notes_slide and part is slide.notes_slide.part):
            continue
        if any(not r.is_external and r.target_part is slide.part for r in part.rels.values()):
            raise ValueError("Another slide links to this slide. Remove the link first.")
    ids = deck.slides._sldIdLst
    rid = ids[index].rId
    ids.remove(ids[index])
    deck.part.drop_rel(rid)


def _replace_picture(slide, shape, spec, request, url):
    if not isinstance(shape, Picture):
        raise ValueError("Select an embedded picture.")
    blip = shape._element.blipFill.blip
    old = blip.get(qn("r:embed"))
    if not old or blip.get(qn("r:link")) or blip.xpath(".//*[local-name()='svgBlip']"):
        raise ValueError("Use an embedded raster picture without a linked or SVG alternative.")
    stream, size = _load_image(spec, request, url)
    _, rid = slide.part.get_or_add_image_part(stream)
    blip.set(qn("r:embed"), rid)
    if old != rid and not any(old in node.attrib.values() for node in slide._element.iter()):
        slide.part.drop_rel(old)
    bounds = (shape.left, shape.top, shape.width, shape.height)
    focus = spec.focus
    if not focus and spec.smart_crop and "alignment" not in spec.model_fields_set and (spec.fit == "cover" or spec.shape == "circle"):
        focus = focus_point(stream)
    frame, crop = picture_geometry(spec, size, bounds, focus)
    mask_picture(shape, spec.shape)
    if frame != bounds:
        shape.left, shape.top, shape.width, shape.height = frame
    shape.crop_left, shape.crop_top, shape.crop_right, shape.crop_bottom = crop
    shape._element.nvPicPr.cNvPr.set("descr", spec.alt_text)


def _replace_chart(shape, data):
    if not shape.has_chart:
        raise ValueError("Select a chart.")
    chart = shape.chart
    info = chart_info(chart)
    if not info["editable"] or info["kind"] != data.kind:
        raise ValueError("Choose an editable chart and keep its existing kind.")
    workbook = chart.part.chart_workbook.xlsx_part
    for target in (chart.part, workbook):
        if target is not None and sum(not rel.is_external and rel.target_part is target
                                      for rel in chart.part.package.iter_rels()) > 1:
            raise ValueError("This chart or its workbook is shared with another object.")
    if any(v.startswith(("http://", "https://", "mailto:", "external:", "internal:"))
           for v in data.categories + [s.name for s in data.series]):
        raise ValueError("Use plain category and series names.")
    values = CategoryChartData()
    values.categories = data.categories
    for series in data.series:
        values.add_series(series.name, series.values)
    chart.replace_data(values)
    style_chart(chart, data, None)
    return {"before": info, "after": data.model_dump(), "workbook_rebuilt": True}


def _set_text(frame, value):
    # Preserve the first paragraph and its run formatting when replacing a whole field.
    first, *rest = frame.paragraphs
    for paragraph in rest:
        paragraph._p.getparent().remove(paragraph._p)
    if first.runs and "\n" not in value:
        first.runs[0].text = value
        for run in first.runs[1:]:
            first._p.remove(run._r)
        for node in first._p.xpath("./a:br | ./a:fld"):
            first._p.remove(node)
    else:
        frame.text = value


def _edit_object(slide, change, request, url):
    shape = next((s for s in slide.shapes if s.shape_id == change.shape_id), None)
    if shape is None:
        raise ValueError("Unknown shape_id.")
    if change.op == "picture":
        _replace_picture(slide, shape, change.image, request, url)
        return {"fit": change.image.fit, "alt_text": change.image.alt_text}
    elif change.op == "chart":
        return _replace_chart(shape, change.data)
    elif change.op == "cell":
        if (not shape.has_table or change.row > len(shape.table.rows) or
                change.column > len(shape.table.columns)):
            raise ValueError("Unknown table cell.")
        cell = shape.table.cell(change.row - 1, change.column - 1)
        if cell.is_spanned:
            raise ValueError("Select the top-left cell of a merged range.")
        previous = cell.text
        _set_text(cell.text_frame, change.text)
        return {"before": previous[:200], "after": cell.text[:200]}
    elif change.op == "text":
        if not shape.has_text_frame:
            raise ValueError("Select a shape with text.")
        runs = [r for p in shape.text_frame.paragraphs for r in p.runs]
        if change.run > len(runs) or runs[change.run - 1].text != change.expected:
            raise ValueError("Text does not match the selected run.")
        runs[change.run - 1].text = change.replacement
        return {"before": change.expected[:200], "after": change.replacement[:200]}


def _position(deck, index, position):
    ids = deck.slides._sldIdLst
    if position > len(ids):
        raise ValueError("Position outside the presentation.")
    node = ids[index]
    ids.remove(node)
    ids.insert(position - 1, node)


def _existing_style(deck, file_id, content):
    """GenFiles sets its own colors on the slide. Other designs inherit the master."""
    master = PowerPointLayout(template_file_id=file_id)
    if content.layout_name or deck.slide_width != Inches(13.333) or deck.slide_height != Inches(7.5):
        return master
    for slide in deck.slides:
        title = slide.shapes.title
        named = slide._element.cSld.get("name", "").startswith("GenFiles ")
        if title is None or (not named and (title.left != Inches(.6) or title.top not in (Inches(.45), Inches(2.2)))):
            continue
        cover = slide.slide_layout == deck.slide_layouts[0] if named else title.top == Inches(2.2)
        # Older decks predate the named accent. Check its exact geometry as well.
        bar = next((s for s in slide.shapes if s.name == "GenFiles accent" or
                    (s.left == Inches(.7) and s.width == Inches(1.05) and s.height == Inches(.07)
                     and s.top == Inches(1.9 if cover else .3))), None)
        if bar is None:
            continue
        bg = slide._element.xpath("./p:cSld/p:bg/p:bgPr/a:solidFill/a:srgbClr/@val")
        fg = title._element.xpath("./p:txBody/a:p/a:pPr/a:defRPr/a:solidFill/a:srgbClr/@val")
        accent = bar._element.xpath("./p:spPr/a:solidFill/a:srgbClr/@val")
        if not (bg and fg and accent):
            continue
        footer = ""
        numbered = False
        for page in deck.slides:
            for shape in page.shapes:
                if shape.name == "GenFiles footer" and shape.has_text_frame and len(shape.text) <= 80:
                    footer = shape.text
                elif shape.name == "GenFiles slide number":
                    numbered = True
            if footer or numbered:
                break
        theme = read_theme(deck)
        if theme:
            return PowerPointLayout(**theme, footer=footer, slide_numbers=numbered,
                                    heading_font=title.text_frame.paragraphs[0].font.name).resolved()
        return PowerPointLayout(footer=footer, slide_numbers=numbered,
                                text_color=bg[0] if cover else fg[0], background_color=fg[0] if cover else bg[0],
                                accent_color=accent[0], font_name=title.text_frame.paragraphs[0].font.name)
    return master


def apply_changes(source, body, request, url):
    deck = Presentation(source)
    before = len(deck.slides)
    design = [template_signature(layout) for master in deck.slide_masters for layout in master.slide_layouts]
    plan = []
    for step, change in enumerate(body.changes, 1):
        op = change.op
        try:
            if op in ("add", "delete", "duplicate", "move") and deck._element.xpath(
                    ".//*[local-name()='sectionLst'] | ./p:custShowLst"):
                raise ValueError("Structural changes to sections or custom shows are unsupported.")
            if op != "add":
                if change.slide > len(deck.slides):
                    raise ValueError("Unknown slide.")
                slide = deck.slides[change.slide - 1]
            entry = change.model_dump(exclude={"content", "image", "data", "replacement", "text", "expected"})
            if op == "add":
                if change.content.table and len(change.content.table.rows) > 10:
                    raise ValueError("An add operation creates one slide. Split tables above ten rows into separate changes.")
                name = deck.part.package.next_partname("/ppt/slides/slide%d.xml")
                style = _existing_style(deck, body.file_id, change.content)
                logo = None
                if not style.uses_template:
                    badge = next((s for page in deck.slides for s in page.shapes
                                  if s.name == "GenFiles brand logo" and isinstance(s, Picture)), None)
                    if badge is not None:
                        logo = logo_png(badge.image.blob)
                append_slides(deck, [change.content], style, request, url, brand_logo=logo)
                deck.slides[-1].part.partname = name
                entry.update(position=change.position or len(deck.slides), title=change.content.title,
                             layout=deck.slides[-1].slide_layout.name)
                _position(deck, -1, entry["position"])
            elif op == "duplicate":
                _duplicate(deck, slide)
                entry["position"] = change.position or change.slide + 1
                _position(deck, -1, entry["position"])
            elif op == "move":
                _position(deck, change.slide - 1, change.position)
            elif op == "delete":
                entry["title"] = slide.shapes.title.text[:200] if slide.shapes.title is not None else ""
                _delete(deck, slide, change.slide - 1)
            elif op == "notes":
                frame = slide.notes_slide.notes_text_frame
                if frame is None:
                    raise ValueError("No notes placeholder available.")
                entry.update(before=frame.text[:200], after=change.text[:200])
                _set_text(frame, change.text)
            else:
                entry.update(_edit_object(slide, change, request, url))
            if op in ("add", "duplicate", "picture") and sum(
                    len(p.blob) for p in deck.part.package.iter_parts()) > MAX_EXPANDED:
                raise ValueError("Edited presentation exceeds the size limit.")
            plan.append(entry)
        except ValueError as exc:
            raise ValueError(f"Change {step} ({op}): {exc}") from None
    if any(change.op in ("move", "duplicate", "delete", "add") for change in body.changes):
        for number, slide in enumerate(deck.slides, 1):
            for shape in slide.shapes:
                if shape.name == "GenFiles slide number":
                    for node in shape._element.xpath('.//a:fld[@type="slidenum"]/a:t'):
                        node.text = str(number)
    output = BytesIO()
    deck.save(output)
    check_office(output, "pptx")
    saved = Presentation(output)
    def structure(presentation):
        return [(s.slide_id, s.slide_layout.part.partname) for s in presentation.slides]

    if (structure(saved) != structure(deck) or design != [
            template_signature(layout) for master in saved.slide_masters for layout in master.slide_layouts]):
        raise ValueError("Slide count or template changed unexpectedly.")
    output.seek(0)
    return output, {"before": before, "after": len(deck.slides), "steps": plan, "master_check": "matched",
                    "titles": [s.shapes.title.text[:150] if s.shapes.title is not None else ""
                               for s in saved.slides][:100]}
