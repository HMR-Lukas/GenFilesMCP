"""One conservative, render-verified pagination pass for generated Word reports."""
from io import BytesIO
from zipfile import ZipFile

from docx import Document
from docx.oxml import parse_xml
from docx.opc.oxml import serialize_part_xml
from docx.shared import Cm, Pt

from utils.word_design import WordLayout


def repair_plan(source, spec):
    layout = WordLayout.model_validate(spec.get("layout") or {})
    items = spec["sections"]
    if (layout.uses_template or layout.preset != "report" or layout.watermark
            or layout.table_of_contents or spec.get("columns_body") == 2
            or spec.get("include_cover") or spec.get("metadata", {}).get("page_break")
            or any(item.get("type") == "SectionBreak" or
                   (item.get("format") or {}).get("page_break_before") for item in items)):
        return None
    document = Document(source)
    source.seek(0)
    if len(document.sections) != 1:
        return None
    section = document.sections[0]
    bounds = (section.top_margin / section.page_height, 1 - section.bottom_margin / section.page_height)
    if bounds[1] - bounds[0] < 0.25:
        return None
    return {
        "bounds": bounds,
        "paragraphs": layout.paragraph_spacing_pt is None,
        "tables": all(not any(item.get(key) not in (None, []) for key in ("cell_padding_cm", "row_heights_cm",
                      "cell_formats", "cell_widths_cm", "merge_cells"))
                      for item in items if item.get("type") == "Table"),
        "images": all(not item.get("width_cm") and not item.get("height_cm")
                      for item in items if item.get("type") == "Image"),
    }


def _trial(source, plan, fills=()):
    """Only alter automatic spacing and large, naturally sized inline photos."""
    changes = set()
    result = BytesIO()
    with ZipFile(source) as archive, ZipFile(result, "w") as out:
        root = parse_xml(archive.read("word/document.xml"))
        if plan["paragraphs"]:
            for p in root.xpath("./w:body/w:p[w:r/w:t and not(w:pPr/w:pStyle)]"):
                fmt = p.get_or_add_pPr()
                if fmt.spacing_after is None:
                    fmt.spacing_after = Pt(5)
                    changes.add("paragraph_spacing")
        if plan["tables"]:
            # Allow tighter rows only when a substantial part of a short last page must fit.
            padding = Pt(2 if fills and 12 < fills[-1] <= 25 else 3)
            for p in root.xpath("./w:body/w:tbl/w:tr[position()>1]/w:tc/w:p"):
                fmt = p.get_or_add_pPr()
                if fmt.spacing_before == fmt.spacing_after == Pt(4):
                    fmt.spacing_before = fmt.spacing_after = padding
                    changes.add("table_spacing")
        if plan["images"]:
            for shape in root.xpath("./w:body/w:p/w:r/w:drawing/wp:inline"):
                picture = shape.xpath("./a:graphic/a:graphicData/pic:pic")
                if not picture or shape.extent.cy < Cm(7):
                    continue
                width, height = round(shape.extent.cx * 0.9), round(shape.extent.cy * 0.9)
                shape.extent.cx, shape.extent.cy = width, height
                picture[0].spPr.cx, picture[0].spPr.cy = width, height
                changes.add("image_size")
        if not changes:
            return None, []
        for entry in archive.infolist():
            data = serialize_part_xml(root) if entry.filename == "word/document.xml" else archive.read(entry)
            out.writestr(entry, data)
    result.seek(0)
    return result, sorted(changes)


def _problem(fills):
    return len(fills) > 1 and (fills[-1] <= 25 or min(fills[:-1]) < 60)


def _improved(before, after):
    old = before["body_fill_percent"]
    new = after.get("body_fill_percent", [])
    if (after["warnings"] or after["text"] != before["text"] or after["text"]["missing_tokens"]
            or set(after["unverified"]) - set(before["unverified"])
            or after.get("chart_labels") != before.get("chart_labels")
            or [t["matched"] for t in after.get("tables", [])] !=
               [t["matched"] for t in before.get("tables", [])]):
        return False
    if after["page_count"] == 1:
        return True
    if len(new) != after["page_count"] or len(new) > len(old) or min(new) == 0:
        return False
    if len(new) < len(old):
        return not _problem(new)
    return (min(old[:-1]) < 60 and min(new[:-1]) >= min(old[:-1]) + 12
            and new[-1] > 25 and all(b >= a - 5 for a, b in zip(old[:-1], new[:-1])))


def verified_copy(source, checked, owner, plan):
    from utils.office_export import convert_to_pdf
    from utils.pdf_inspection import inspect_pdf

    _, report, _ = checked
    fills = report.get("body_fill_percent", [])
    if not _problem(fills):
        return source, checked
    decision = {"applied": False, "before_pages": len(fills), "before_fill_percent": fills}
    report["layout_adjustment"] = decision
    if report["warnings"] or report["text"]["missing_tokens"]:
        decision["reason"] = "resolve_content_warnings_first"
        return source, checked
    try:
        candidate, changes = _trial(source, plan, fills)
        if candidate is None:
            decision["reason"] = "no_automatic_spacing"
            return source, checked
        pdf = convert_to_pdf(candidate, "docx", owner)
        trial, preview = inspect_pdf(pdf, candidate, "docx", word_bounds=plan["bounds"])
        if not _improved(report, trial):
            decision["reason"] = "no_verified_improvement"
            return source, checked
        decision.update(applied=True, changes=changes, after_pages=trial["page_count"])
        trial["layout_adjustment"] = decision
        candidate.seek(0)
        return candidate, (pdf, trial, preview)
    except Exception as exc:
        decision.update(reason="verification_failed", error=type(exc).__name__)
        return source, checked
    finally:
        source.seek(0)
