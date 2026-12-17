from typing import Annotated, Literal

from pydantic import BaseModel, Field, FiniteFloat, model_validator

from utils.pydantic_models_arguments import Image


class SlideImage(Image, extra="forbid"):
    caption: str = Field("", max_length=120)
    alt_text: str = Field("", max_length=500)


Label = Annotated[str, Field(min_length=1, max_length=60)]


class SlideTable(BaseModel, extra="forbid"):
    headers: list[Label] = Field(min_length=1, max_length=8)
    rows: list[list[Annotated[str, Field(max_length=120)] | FiniteFloat]] = Field(min_length=1, max_length=10)

    @model_validator(mode="after")
    def check_rows(self):
        if any(len(row) != len(self.headers) for row in self.rows):
            raise ValueError("Each row must match the header count.")
        return self


class Series(BaseModel, extra="forbid"):
    name: Label
    values: list[FiniteFloat] = Field(min_length=1, max_length=20)


class SlideChart(BaseModel, extra="forbid"):
    kind: Literal["column", "bar", "line"] = "column"
    categories: list[Label] = Field(min_length=1, max_length=20)
    series: list[Series] = Field(min_length=1, max_length=5)

    @model_validator(mode="after")
    def check_series(self):
        if any(len(s.values) != len(self.categories) for s in self.series):
            raise ValueError("Each series must match the category count.")
        if any(label.startswith("=") for label in self.categories + [s.name for s in self.series]):
            raise ValueError("Use literal chart labels.")
        return self


class Slide(BaseModel, extra="forbid"):
    title: str = Field(min_length=1, max_length=200)
    bullets: list[Annotated[str, Field(max_length=1000)]] = Field(default_factory=list, max_length=20)
    image: SlideImage | None = None
    subtitle: str = Field("", max_length=180)
    notes: str = Field("", max_length=5000)
    table: SlideTable | None = None
    chart: SlideChart | None = None

    @model_validator(mode="after")
    def check_layout(self):
        if sum(bool(x) for x in (self.subtitle, self.image or self.bullets, self.table, self.chart)) > 1:
            raise ValueError("Choose subtitle, bullets with optional image, table or chart.")
        return self
