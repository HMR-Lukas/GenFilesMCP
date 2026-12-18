"""Format-independent brand files, with an optional offline logo."""
import base64
from io import BytesIO
from typing import Annotated

from PIL import Image, ImageOps
from pydantic import BaseModel, Field, model_validator

from utils.file_limits import check_image
from utils.word_design import Color


Family = Annotated[str, Field(min_length=1, max_length=60, pattern=r"^[^\x00-\x1f]*\S[^\x00-\x1f]*$")]


class Brand(BaseModel, extra="forbid"):
    font_name: Family | None = None
    heading_font: Family | None = None
    accent_color: Color | None = None
    text_color: Color | None = None
    chart_colors: list[Color] | None = Field(None, min_length=1, max_length=8)

    @model_validator(mode="after")
    def check_fields(self):
        if not any(self.model_dump().values()):
            raise ValueError("Provide at least one brand setting.")
        return self

    def settings(self):
        fields = self.model_dump(exclude_none=True, exclude={"logo_base64"})
        for key in ("accent_color", "text_color"):
            if key in fields:
                fields[key] = fields[key].lstrip("#").upper()
        if self.chart_colors:
            fields["chart_colors"] = [c.lstrip("#").upper() for c in self.chart_colors]
        return fields


def logo_png(data):
    if len(data) > 2 * 1024**2:
        raise ValueError("Logo exceeds 2 MiB.")
    source = BytesIO(data)
    check_image(source)
    with Image.open(source, formats=["PNG", "JPEG"]) as image:
        if image.width * image.height > 4_000_000:
            raise ValueError("Logo exceeds four megapixels.")
        clean = ImageOps.exif_transpose(image).convert("RGBA")
        clean.thumbnail((1200, 600))
        clean.info.clear()
        out = BytesIO()
        clean.save(out, "PNG")
    if out.tell() > 2 * 1024**2:
        raise ValueError("Normalized logo exceeds 2 MiB.")
    return out.getvalue()


class StoredBrand(Brand):
    logo_base64: str | None = Field(None, max_length=2800000)

    def logo(self):
        if self.logo_base64:
            try:
                return logo_png(base64.b64decode(self.logo_base64, validate=True))
            except (ValueError, OSError, SyntaxError):
                raise ValueError("Invalid brand logo. Use a PNG or JPEG up to 2 MiB and four megapixels.") from None
        return None
