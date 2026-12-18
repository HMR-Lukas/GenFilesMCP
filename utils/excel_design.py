"""Reusable Excel designs. No workbook content in templates."""
from typing import Annotated, Literal

from pydantic import BaseModel, Field, PrivateAttr

from utils.word_design import Color

Family = Annotated[str, Field(min_length=1, max_length=80, pattern=r"^[^\x00-\x1f]*\S[^\x00-\x1f]*$")]


class ExcelStyle(BaseModel, extra="forbid"):
    _brand_logo: bytes | None = PrivateAttr(None)
    preset: Literal["classic", "modern", "finance", "minimal", "quote", "invoice", "budget", "project"] = "classic"
    font_name: Family | None = None
    heading_font: Family | None = None
    font_size: int = Field(11, ge=8, le=28)
    header_color: Color | None = None
    header_text_color: Color = "FFFFFF"
    text_color: Color | None = None
    stripe_color: Color | None = None
    accent_color: Color | None = None
    chart_colors: list[Color] | None = Field(None, min_length=1, max_length=6)
    gridlines: bool | None = None
    auto_filter: bool | None = None
    max_width: int = Field(60, ge=12, le=100)


class ExcelLayout(ExcelStyle):
    brand_name: str | None = Field(None, min_length=1, max_length=100)
    template_name: str | None = Field(None, max_length=100,
                                      pattern=r"^.+\.[eE][xX][cC][eE][lL]\.[jJ][sS][oO][nN]$")


PRESETS = {
    "quote": dict(header_color="19384B", accent_color="C77D29", stripe_color="F9F3E9",
                  text_color="233B48", auto_filter=False),
    "invoice": dict(header_color="113F48", accent_color="138370", stripe_color="E7F5F2",
                    text_color="153D44", auto_filter=False),
    "budget": dict(header_color="222F55", accent_color="4665AB", stripe_color="EAF0FB",
                   text_color="1D2D4D", font_size=10),
    "project": dict(header_color="382C59", accent_color="7F60B4", stripe_color="F2EFFA",
                    text_color="302647", font_size=10),
    "classic": dict(header_color="185D61", gridlines=True, auto_filter=False),
    "modern": dict(header_color="164956", stripe_color="E7F5F2", text_color="173C45"),
    "finance": dict(header_color="193456", stripe_color="EFF4FA", text_color="172B42", font_size=10),
    "minimal": dict(header_color="F0F1F4", header_text_color="242D3B", text_color="303947",
                    auto_filter=False),
}


def resolve_excel(layout, template):
    options = {**template, **layout.model_dump(exclude_unset=True, exclude_none=True, exclude={"template_name", "brand_name"})}
    defaults = PRESETS[options.get("preset", "classic")]
    return ExcelStyle.model_validate({"auto_filter": True, "gridlines": False, **defaults, **options})
