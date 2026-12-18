"""Public layout options for structured Word generation."""

from typing import Annotated, Literal

from pydantic import BaseModel, ConfigDict, Field, PrivateAttr

Color = Annotated[str, Field(pattern=r"^#?[0-9a-fA-F]{6}$", description="Six-digit RGB hex color")]
Size = Annotated[float, Field(gt=0, le=144, allow_inf_nan=False)]
Distance = Annotated[float, Field(ge=0, le=40, allow_inf_nan=False)]
FontName = Annotated[str, Field(min_length=1, max_length=100)]
Align = Literal["left", "center", "right", "justify"]


class Margins(BaseModel, extra="forbid"):
    top: Distance | None = None
    right: Distance | None = None
    bottom: Distance | None = None
    left: Distance | None = None


class TextFormat(BaseModel, extra="forbid"):
    font_name: FontName | None = None
    font_size_pt: Size | None = None
    color: Color | None = None
    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    alignment: Align | None = None
    line_spacing: float | None = Field(None, ge=0.5, le=5)
    space_before_pt: float | None = Field(None, ge=0, le=720)
    space_after_pt: float | None = Field(None, ge=0, le=720)
    page_break_before: bool | None = None
    keep_with_next: bool | None = None


class Border(BaseModel, extra="forbid"):
    style: Literal["single", "double", "dashed", "dotted", "none"] = "single"
    color: Color = "555555"
    width_pt: float = Field(0.75, ge=0.25, le=12)


class CellBorders(BaseModel, extra="forbid"):
    top: Border | None = None
    left: Border | None = None
    bottom: Border | None = None
    right: Border | None = None


class CellLayout(BaseModel, extra="forbid"):
    padding_cm: Margins | Distance | None = None
    borders: CellBorders | None = None
    vertical_alignment: Literal["top", "center", "bottom"] | None = None


class CellFormat(CellLayout):
    row: int = Field(ge=0, description="Zero-based row, header is 0.")
    column: int = Field(ge=0, description="Zero-based visible column.")
    fill: Color | None = None
    color: Color | None = None
    bold: bool | None = None
    alignment: Align | None = None


class PageSection(BaseModel, extra="forbid"):
    orientation: Literal["portrait", "landscape"] | None = None
    paper_size: Literal["A3", "A4", "A5", "Letter", "Legal"] | None = None
    margins_cm: Margins | Distance | None = None
    columns: Literal[1, 2] | None = None


class Watermark(BaseModel, extra="forbid"):
    text: str = Field(min_length=1, max_length=60, pattern=r"\S")
    color: Color = "DADFE3"
    diagonal: bool = True
    include_cover: bool = True


class WordLayout(BaseModel):
    model_config = ConfigDict(extra="forbid")

    preset: Literal["report", "classic", "modern", "editorial", "minimal"] = "classic"
    brand_name: FontName | None = None
    _brand_logo: bytes | None = PrivateAttr(None)
    watermark: Watermark | None = None
    template_name: FontName | None = Field(None, description="Exact .docx or .json name from list_design_assets. Omit template_file_id.")
    template_file_id: str | None = Field(None, pattern=r"^[a-zA-Z0-9_-]+$",
                                         description="Use a trusted uploaded DOCX as a design reference.")
    paper_size: Literal["A3", "A4", "A5", "Letter", "Legal"] | None = None
    orientation: Literal["portrait", "landscape"] | None = None
    margins_cm: Margins | Distance | None = Field(None, description="One value for all margins or top, right, bottom and left.")
    font_name: FontName | None = None
    font_size_pt: Size | None = None
    text_color: Color | None = None
    heading_font: FontName | None = None
    heading_sizes_pt: list[Size] | None = Field(None, min_length=1, max_length=6, description="Sizes starting at heading level 1.")
    accent_color: Color | None = Field(None, description="Brand color for headings, cover and table headers.")
    alignment: Align | None = None
    heading_alignment: Align | None = None
    line_spacing: float | None = Field(None, ge=0.5, le=5)
    paragraph_spacing_pt: float | None = Field(None, ge=0, le=144)
    header: str | None = Field(None, description="Header text. Supports {page} and {pages} fields.")
    footer: str | None = Field(None, description="Footer text. Supports {page} and {pages} fields.")
    header_alignment: Align = "left"
    footer_alignment: Align = "left"
    page_numbers: bool = Field(False, description="Add a PAGE field to the footer unless already present.")
    page_number_start: int | None = Field(None, ge=1, le=32767)
    table_of_contents: bool = False
    toc_title: str = "Inhaltsverzeichnis"
    toc_depth: int = Field(3, ge=1, le=6)
    toc_page_break: bool = True

    @property
    def uses_template(self):
        return bool(self.template_file_id or self.template_name)


PRESETS = {
    "classic": {},
    "report": dict(font_name="Carlito", font_size_pt=11.5, heading_font="Carlito",
                   text_color="233544", accent_color="14645F", heading_sizes_pt=[28, 17, 13],
                   alignment="left", heading_alignment="left", line_spacing=1.15,
                   paragraph_spacing_pt=8, paper_size="A4", margins_cm=2.2),
    "modern": dict(font_name="Carlito", font_size_pt=11.5, heading_font="Carlito",
                   text_color="24354A", accent_color="006A69", heading_sizes_pt=[24, 17, 14],
                   alignment="left", heading_alignment="left", line_spacing=1.15,
                   paragraph_spacing_pt=8, paper_size="A4", margins_cm=2.2),
    "editorial": dict(font_name="Liberation Serif", font_size_pt=12, heading_font="Caladea",
                      text_color="302623", accent_color="843B29", heading_sizes_pt=[26, 19, 15],
                      alignment="justify", heading_alignment="left", line_spacing=1.2,
                      paragraph_spacing_pt=8, paper_size="A4", margins_cm=2.5),
    "minimal": dict(font_name="Liberation Sans", font_size_pt=10.5, heading_font="Liberation Sans",
                    text_color="24272C", accent_color="313E51", heading_sizes_pt=[20, 15, 12],
                    alignment="left", heading_alignment="left", line_spacing=1.1,
                    paragraph_spacing_pt=6, paper_size="A4", margins_cm=2),
}


def resolve_layout(options):
    layout = WordLayout.model_validate(options or {})
    overrides = layout.model_dump(exclude_none=True)
    return WordLayout.model_validate({**PRESETS[layout.preset], **overrides})
