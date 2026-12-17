"""Bounded worksheet decorations, applied after table content and column widths."""
from copy import copy
from math import ceil
from typing import Annotated, Literal

from openpyxl.formatting.rule import CellIsRule, IconSetRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter, range_boundaries
from pydantic import BaseModel, Field, FiniteFloat, model_validator

from utils.excel_design import Family
from utils.word_design import Color

Anchor = Annotated[str, Field(pattern=r"^[A-Za-z]{1,3}[1-9][0-9]{0,4}$")]
Area = Annotated[str, Field(pattern=r"^[A-Za-z]{1,3}[1-9][0-9]{0,4}(:[A-Za-z]{1,3}[1-9][0-9]{0,4})?$")]


class Region(BaseModel, extra="forbid"):
    range: Area

    @property
    def bounds(self):
        return range_boundaries(self.range.upper())

    @model_validator(mode="after")
    def check_range(self):
        a, b, c, d = self.bounds
        if not (a <= c <= 256 and b <= d <= 10003):
            raise ValueError("Choose an ordered range within A1:IV10003.")
        return self


class Section(Region):
    text: str = Field(min_length=1, max_length=500, pattern=r"^[^\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]+$")
    role: Literal["title", "section", "note"] = "section"


class CellStyle(Region):
    font_name: Family | None = None
    font_size: int | None = Field(None, ge=8, le=36)
    bold: bool | None = None
    italic: bool | None = None
    color: Color | None = None
    fill: Color | None = None
    align: Literal["left", "center", "right"] | None = None
    wrap: bool | None = None
    border: Literal["bottom", "all"] | None = None
    border_color: Color | None = None


class Highlight(Region):
    operator: Literal["lessThan", "lessThanOrEqual", "greaterThan", "greaterThanOrEqual",
                      "equal", "notEqual", "between", "arrows", "traffic_lights"]
    reverse: bool = False
    thresholds: list[FiniteFloat] = Field(min_length=1, max_length=2)
    fill: Color | None = None
    color: Color | None = None

    @model_validator(mode="after")
    def check_thresholds(self):
        icons = self.operator in ("arrows", "traffic_lights")
        if self.reverse and not icons:
            raise ValueError("Only icon sets support reversed order.")
        if icons and (self.fill or self.color):
            raise ValueError("Icon sets have fixed Excel colors.")
        if icons or self.operator == "between":
            if len(self.thresholds) != 2 or self.thresholds[0] >= self.thresholds[1]:
                raise ValueError("Provide two increasing numeric thresholds.")
        elif len(self.thresholds) != 1:
            raise ValueError("Provide one numeric threshold.")
        return self


def _rgb(value):
    return "FF" + value.lstrip("#")


def _height(ws, row, height):
    dim = ws.row_dimensions[row]
    dim.height = min(405, max(dim.height or 0, height))


def decorate(ws, spec, design):
    ink = design.text_color or "203649"
    accent = design.accent_color or design.header_color
    for section in spec.sections:
        a, b, c, d = section.bounds
        if a != c or b != d:
            ws.merge_cells(section.range.upper())
        cell = ws.cell(b, a)
        cell.value = section.text
        cell.data_type = "s"
        title = section.role == "title"
        note = section.role == "note"
        size = design.font_size + (7 if title else -1 if note else 1)
        bg = design.header_color if title else "FFFFFF" if note else design.stripe_color or "EDF3F7"
        cell.fill = PatternFill("solid", fgColor=_rgb(bg))
        cell.font = Font(name=(None if note else design.heading_font) or design.font_name or "Calibri",
                         size=size, bold=not note, color=_rgb(design.header_text_color if title else ink))
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        if not title and not note:
            cell.border = Border(left=Side(style="thick", color=_rgb(accent)))
        width = sum(ws.column_dimensions[get_column_letter(i)].width for i in range(a, c+1))
        lines = sum(max(1, ceil(len(line)*size/11/max(1, width-4))) for line in section.text.split("\n"))
        for row in range(b, d+1):
            _height(ws, row, (size*1.5*lines + (18 if title else 10))/(d-b+1))

    for style in spec.styles:
        a, b, c, d = style.bounds
        fill = PatternFill("solid", fgColor=_rgb(style.fill)) if style.fill else None
        border = None
        if style.border:
            line = Side(style="thin", color=_rgb(style.border_color or accent))
            border = Border(bottom=line) if style.border == "bottom" else Border(
                left=line, right=line, top=line, bottom=line)
        font_changes = {key.removeprefix("font_"): _rgb(value) if key == "color" else value
                        for key, value in style.model_dump(exclude_none=True).items()
                        if key in ("bold", "italic", "font_size", "font_name", "color")}
        for row in ws.iter_rows(min_col=a, max_col=c, min_row=b, max_row=d):
            for cell in row:
                if font_changes:
                    font = copy(cell.font)
                    for key, value in font_changes.items():
                        setattr(font, key, value)
                    cell.font = font
                if fill:
                    cell.fill = fill
                if style.align or style.wrap is not None:
                    alignment = copy(cell.alignment)
                    if style.align:
                        alignment.horizontal = style.align
                        alignment.indent = 0
                    if style.wrap is not None:
                        alignment.wrap_text = style.wrap
                    cell.alignment = alignment
                if border:
                    cell.border = border
                if style.font_size:
                    _height(ws, cell.row, style.font_size*1.5 + 6)

    for entry in spec.rules:
        if entry.operator in ("arrows", "traffic_lights"):
            icons = "3Arrows" if entry.operator == "arrows" else "3TrafficLights1"
            rule = IconSetRule(icons, "num", [min(0, entry.thresholds[0]), *entry.thresholds],
                               showValue=True, reverse=entry.reverse)
            rule.iconSet.cfvo[0].type = "min"
            rule.iconSet.cfvo[0].val = None
        else:
            rule = CellIsRule(operator=entry.operator, formula=[str(v) for v in entry.thresholds],
                              fill=PatternFill("solid", fgColor=_rgb(entry.fill or "FFF0D3")),
                              font=Font(color=_rgb(entry.color)) if entry.color else None)
        ws.conditional_formatting.add(entry.range.upper(), rule)
