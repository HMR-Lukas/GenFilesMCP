"""Inspect slide objects and replace individual formatted text runs in a copy."""
from io import BytesIO
from typing import Annotated
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree
from pptx import Presentation
from pydantic import BaseModel, Field

from utils.authorization import _get_bearer_token
from utils.download_file import download_file
from utils.file_limits import check_office
from utils.pydantic_models_endpoints import FileName, OfficeOutput

UploadId = Annotated[str, Field(pattern=r"^[a-zA-Z0-9_-]+$")]


class TextEdit(BaseModel, extra="forbid"):
    slide: int = Field(ge=1)
    shape_id: int = Field(ge=1)
    run: int = Field(ge=1)
    expected: str = Field(max_length=4000)
    replacement: str = Field(max_length=4000, pattern=r"^[^\x00-\x1f]*$")


class EditPresentation(OfficeOutput, extra="forbid"):
    file_id: UploadId
    file_name: FileName
    edits: list[TextEdit] = Field(min_length=1, max_length=100)


def load_upload(file_id, request, url):
    source = download_file(url, _get_bearer_token(request), file_id)
    if isinstance(source, dict):
        raise ValueError(source["error"]["message"])
    check_office(source, "pptx")
    return source


def _runs(shape):
    if shape.has_text_frame:
        for paragraph in shape.text_frame.paragraphs:
            yield from paragraph.runs


def inspect_slides(source, start, count):
    deck = Presentation(source)
    result = {"total": len(deck.slides), "slides": []}
    for number in range(start, min(start + count, len(deck.slides) + 1)):
        slide = deck.slides[number - 1]
        objects = []
        for shape in slide.shapes:
            item = {"shape_id": shape.shape_id, "name": shape.name[:150], "type": str(shape.shape_type)}
            if shape.has_text_frame:
                item["text"] = shape.text[:4000]
                item["runs"] = [{"run": i, "text": run.text} for i, run in enumerate(_runs(shape), 1)
                                if len(run.text) <= 4000]
            objects.append(item)
        notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        result["slides"].append({"slide": number, "layout": slide.slide_layout.name,
                                 "notes": notes.text[:4000] if notes is not None else "", "objects": objects})
        if len(str(result)) > 120000:
            raise ValueError("Too much slide content. Request a smaller range.")
    return result


def edit_slides(source, edits):
    deck = Presentation(source)
    # Accessing deck.slides renames parts in presentation order in python-pptx.
    original_names = {part: str(part.partname).lstrip("/") for part in deck.part.package.iter_parts()}
    changed = {}
    seen = set()
    for edit in edits:
        target = edit.slide, edit.shape_id, edit.run
        if target in seen or edit.slide > len(deck.slides):
            raise ValueError("Duplicate edit or missing slide.")
        seen.add(target)
        slide = deck.slides[edit.slide - 1]
        shape = next((s for s in slide.shapes if s.shape_id == edit.shape_id), None)
        run = next((r for i, r in enumerate(_runs(shape), 1) if i == edit.run), None) if shape else None
        if run is None or run.text != edit.expected:
            raise ValueError(f"Slide {edit.slide}: target or text changed. Run analyze_powerpoint again.")
        run.text = edit.replacement
        changed[original_names[slide.part]] = slide

    # Copy untouched XML, media and master parts verbatim, including unknown extensions.
    output = BytesIO()
    with ZipFile(source) as original, ZipFile(output, "w", ZIP_DEFLATED) as copy:
        for name in original.namelist():
            data = (etree.tostring(changed[name]._element, encoding="UTF-8", xml_declaration=True)
                    if name in changed else original.read(name))
            copy.writestr(name, data)
    check_office(output, "pptx")
    return output
