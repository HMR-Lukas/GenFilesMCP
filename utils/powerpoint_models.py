from typing import Annotated

from pydantic import BaseModel, Field, model_validator

from utils.pydantic_models_arguments import Image


class SlideImage(Image, extra="forbid"):
    caption: str = Field("", max_length=120)
    alt_text: str = Field("", max_length=500)


class Slide(BaseModel, extra="forbid"):
    title: str = Field(min_length=1, max_length=200)
    bullets: list[Annotated[str, Field(max_length=1000)]] = Field(default_factory=list, max_length=20)
    image: SlideImage | None = None
    subtitle: str = Field("", max_length=180)
    notes: str = Field("", max_length=5000)

    @model_validator(mode="after")
    def check_layout(self):
        if self.subtitle and (self.image or self.bullets):
            raise ValueError("Use subtitle on a title slide only.")
        return self
