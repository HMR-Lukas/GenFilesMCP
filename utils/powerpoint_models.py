from typing import Annotated

from pydantic import BaseModel, Field

from utils.pydantic_models_arguments import Image


class SlideImage(Image, extra="forbid"):
    caption: str = Field("", max_length=120)
    alt_text: str = Field("", max_length=500)


class Slide(BaseModel, extra="forbid"):
    title: str = Field(min_length=1, max_length=200)
    bullets: list[Annotated[str, Field(max_length=1000)]] = Field(default_factory=list, max_length=20)
    image: SlideImage | None = None
