"""Inspect, preview and edit an uploaded presentation without overwriting it."""
from hashlib import sha256
import hmac
from io import BytesIO
import json
import secrets
from typing import Annotated, Literal
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree
from pptx import Presentation
from pptx.shapes.picture import Picture
from pydantic import BaseModel, Field, model_validator

from utils.authorization import _get_bearer_token
from utils.download_file import download_file
from utils.file_limits import check_office
from utils.office_export import convert_to_pdf, inspect_pdf, publish_office
from utils.powerpoint_repair import verified_copy
from utils.pydantic_models_endpoints import FileName, OfficeOutput
from utils.powerpoint_models import Slide, SlideChart, SlideImage
from utils.powerpoint_changes import apply_changes, chart_info
from utils.request_guard import current_owner

_PREVIEW_KEY = secrets.token_bytes(32)
Index = Annotated[int, Field(ge=1)]
Digest = Annotated[str, Field(pattern=r"^[a-f0-9]{64}$")]

UploadId = Annotated[str, Field(pattern=r"^[a-zA-Z0-9_-]+$")]


class TextEdit(BaseModel, extra="forbid"):
    slide: int = Field(ge=1)
    shape_id: int = Field(ge=1)
    run: int = Field(ge=1)
    expected: str = Field(max_length=4000)
    replacement: str = Field(max_length=4000, pattern=r"^[^\x00-\x1f]*$")


class AddSlide(BaseModel, extra="forbid"):
    op: Literal["add"]
    content: Slide
    position: Index | None = None

    @model_validator(mode="after")
    def stable_sources(self):
        if self.content.takeaway or self.content.story_role:
            raise ValueError("Use story_role and takeaway only for new presentations.")
        if self.content.auto_agenda or any(i.target_slide for i in self.content.items):
            raise ValueError("Linked agendas require the full slide list in generate_powerpoint.")
        for img in (self.content.image, self.content.background_image, *self.content.images, *self.content.canvas_images()):
            if img and (img.search or img.prompt):
                raise ValueError("Use an existing image for edit previews.")
        return self


class SlideTarget(BaseModel, extra="forbid"):
    slide: Index


class MoveSlide(SlideTarget):
    op: Literal["move"]
    position: Index


class DuplicateSlide(SlideTarget):
    op: Literal["duplicate"]
    position: Index | None = None


class DeleteSlide(SlideTarget):
    op: Literal["delete"]


class NotesEdit(SlideTarget):
    op: Literal["notes"]
    text: str = Field(max_length=5000)


class PictureEdit(SlideTarget):
    op: Literal["picture"]
    shape_id: Index
    image: SlideImage

    @model_validator(mode="after")
    def fixed_frame(self):
        if self.image.prompt or self.image.search or self.image.icon or self.image.credit:
            raise ValueError("Replace pictures using a stable image ID or URL. Edit credits in notes.")
        if self.image.caption or self.image.width_cm:
            raise ValueError("Picture replacement uses the existing frame. Edit captions separately.")
        return self


class CellEdit(SlideTarget):
    op: Literal["cell"]
    shape_id: Index
    row: Index
    column: Index
    text: str = Field(max_length=4000)


class ChartEdit(SlideTarget):
    op: Literal["chart"]
    shape_id: Index
    data: SlideChart


class RunEdit(TextEdit):
    op: Literal["text"]


Change = Annotated[AddSlide | MoveSlide | DuplicateSlide | DeleteSlide | NotesEdit | PictureEdit |
                   CellEdit | ChartEdit | RunEdit, Field(discriminator="op")]


class EditPresentation(OfficeOutput, extra="forbid"):
    repair_layout: bool = Field(False, description="Preview and verify layout corrections on the edited copy.")
    file_id: UploadId
    file_name: FileName
    edits: list[TextEdit] = Field(default_factory=list, max_length=100)
    changes: list[Change] = Field(default_factory=list, max_length=100)
    expected_version: Digest | None = None
    preview_only: bool | None = None
    preview_id: Digest | None = None

    @model_validator(mode="after")
    def check_plan(self):
        versioned = bool(self.changes or self.repair_layout)
        if bool(self.edits) == versioned:
            raise ValueError("Use changes or repair_layout, or legacy text edits separately.")
        if versioned and not self.expected_version:
            raise ValueError("Use source_version from analyze_powerpoint as expected_version.")
        if self.preview_only is None:
            self.preview_only = versioned
        if versioned and not self.preview_only and not self.preview_id:
            raise ValueError("Preview the changes first and pass preview_id.")
        return self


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
    result = {"total": len(deck.slides), "source_version": sha256(source.getbuffer()).hexdigest(),
              "layouts": [layout.name for master in deck.slide_masters for layout in master.slide_layouts],
              "slides": []}
    for number in range(start, min(start + count, len(deck.slides) + 1)):
        slide = deck.slides[number - 1]
        objects = []
        for shape in slide.shapes:
            item = {"shape_id": shape.shape_id, "name": shape.name[:150], "type": str(shape.shape_type)}
            if isinstance(shape, Picture):
                item["picture"] = {"alt_text": shape._element.nvPicPr.cNvPr.get("descr", "")[:500]}
            if shape.has_table:
                table = shape.table
                item["table"] = {"rows": len(table.rows), "columns": len(table.columns),
                                 "cells": [[table.cell(r, c).text[:200] for c in range(min(12, len(table.columns)))]
                                           for r in range(min(20, len(table.rows)))]}
            if shape.has_chart:
                item["chart"] = chart_info(shape.chart)
            if shape.has_text_frame:
                item["text"] = shape.text[:4000]
                item["runs"] = [{"run": i, "text": run.text} for i, run in enumerate(_runs(shape), 1)
                                if len(run.text) <= 4000]
            objects.append(item)
        notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        result["slides"].append({"slide": number, "slide_id": slide.slide_id, "layout": slide.slide_layout.name,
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


def prepare_edit(source, body, request, url, *, checked=None):
    version = sha256(source.getbuffer()).hexdigest()
    if body.expected_version and body.expected_version != version:
        raise ValueError("Source changed. Run analyze_powerpoint again.")
    if body.changes:
        output, report = apply_changes(source, body, request, url)
    elif body.repair_layout:
        output, report = source, {"steps": []}
    else:
        output = edit_slides(source, body.edits)
        report = {"text_edits": len(body.edits)}
        if not body.preview_only and not body.preview_id:
            return output, None

    # Bind the preview to the user, source and exact operations, including downloaded images.
    # ZIP and embedded workbook timestamps can change between preview and publication.
    plan = body.model_dump(exclude={"preview_id", "preview_only", "expected_version", "file_name",
                                    "quality_check", "output_format"})
    if body.repair_layout:
        account = current_owner.get() if isinstance(request.get("headers"), dict) else None
        pdf = convert_to_pdf(output, "pptx", account)
        words = []
        initial, preview = inspect_pdf(pdf, output, "pptx", page_content=words)
        output, review = verified_copy(output, (pdf, initial, preview), account, words)
        quality = review[1]
        report["layout_adjustment"] = quality.get("layout_adjustment", {"applied": False, "reason": "no_target"})
        report["remaining_warnings"] = quality["warnings"]
        if "schema" in quality:
            report["schema"] = quality["schema"]
        report["unverified"] = quality["unverified"]
        plan["verified_layout"] = report["layout_adjustment"]
        if checked is not None:
            checked["checked"] = review
    with ZipFile(output) as archive:
        media = {name: sha256(archive.read(name)).hexdigest() for name in archive.namelist()
                 if name.startswith("ppt/media/")}
    owner = current_owner.get() or _get_bearer_token(request)
    signature = json.dumps([owner, version, plan, media], sort_keys=True).encode()
    preview_id = hmac.digest(_PREVIEW_KEY, signature, "sha256").hex()
    output.seek(0)
    if body.preview_only:
        return None, {"preview_only": True, "preview_id": preview_id, "expected_version": version,
                      "comparison": report}
    if not hmac.compare_digest(preview_id, body.preview_id):
        raise ValueError("Preview mismatch. Preview the changes again with the same account, file and images.")
    return output, {"preview_only": False, "comparison": report}


def edit_uploaded_powerpoint(body, request, url, enable_knowledge, knowledge_name):
    checked = {}
    try:
        source = load_upload(body.file_id, request, url)
        data, report = prepare_edit(source, body, request, url, checked=checked)
    except ValueError as error:
        return {"error": str(error)}
    except Exception:
        return {"error": "Could not edit the PPTX file. No copy was uploaded."}
    if data is None:
        return report
    response = publish_office(data, "pptx", body.file_name, request, url, enable_knowledge,
                              knowledge_name, body.output_format, body.quality_check or body.repair_layout, **checked)
    result = json.loads(response) if isinstance(response, str) else response
    return {**result, **(report or {})}
