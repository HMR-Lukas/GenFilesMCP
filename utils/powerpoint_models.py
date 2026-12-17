from typing import Annotated, Literal

from pydantic import BaseModel, Field, FiniteFloat, model_validator

from utils.pydantic_models_arguments import Image


class SlideImage(Image, extra="forbid"):
    caption: str = Field("", max_length=120)
    alt_text: str = Field("", max_length=500)


Label = Annotated[str, Field(min_length=1, max_length=60)]
Color = Annotated[str, Field(pattern=r"^[0-9a-fA-F]{6}$")]


class PowerPointLayout(BaseModel, extra="forbid"):
    template_name: str | None = Field(None, min_length=1, max_length=100)
    template_file_id: str | None = Field(None, pattern=r"^[a-zA-Z0-9_-]+$")
    template_url: str | None = Field(None, pattern=r"^https://", max_length=4096)
    font_name: Label | None = None
    accent_color: Color | None = None
    text_color: Color | None = None
    background_color: Color | None = None
    logo: SlideImage | None = None

    @property
    def uses_template(self):
        return bool(self.template_name or self.template_file_id or self.template_url)

    @model_validator(mode="after")
    def check_source(self):
        if sum(bool(s) for s in (self.template_name, self.template_file_id, self.template_url)) > 1:
            raise ValueError("Choose one PowerPoint template source.")
        if self.logo and self.logo.caption:
            raise ValueError("Use alt_text instead of a caption for a logo.")
        return self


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


class SlideItem(BaseModel, extra="forbid"):
    label: str = Field(min_length=1, max_length=50)
    text: str = Field("", max_length=160)
    value: str = Field("", max_length=22, description="Displayed KPI, e.g. 42%.")


class Slide(BaseModel, extra="forbid"):
    kind: Literal["auto", "agenda", "section", "kpi", "timeline", "roadmap", "process",
                  "comparison", "swot", "summary"] = "auto"
    items: list[SlideItem] = Field(default_factory=list, max_length=8)
    layout_name: str | None = Field(None, min_length=1, max_length=200)
    title: str = Field(min_length=1, max_length=200)
    bullets: list[Annotated[str, Field(max_length=1000)]] = Field(default_factory=list, max_length=20)
    image: SlideImage | None = None
    subtitle: str = Field("", max_length=180)
    notes: str = Field("", max_length=5000)
    table: SlideTable | None = None
    chart: SlideChart | None = None

    @model_validator(mode="after")
    def check_layout(self):
        if self.kind == "auto" and self.items:
            raise ValueError("Select a slide kind for items.")
        if self.kind != "auto":
            if self.bullets or self.image or self.table or self.chart or (self.subtitle and self.kind != "section"):
                raise ValueError("Use items for structured slides and subtitle only for section dividers.")
            low, high = {"section": (0, 0), "agenda": (2, 8), "summary": (1, 5), "comparison": (2, 2),
                         "kpi": (1, 4), "swot": (4, 4)}.get(self.kind, (2, 6))
            if not low <= len(self.items) <= high:
                raise ValueError(f"{self.kind} requires {low} to {high} items.")
            if any(bool(item.value.strip()) != (self.kind == "kpi") for item in self.items):
                raise ValueError("Provide value for every KPI and omit it for other slide kinds.")
        if sum(bool(x) for x in (self.subtitle, self.image or self.bullets, self.table, self.chart)) > 1:
            raise ValueError("Choose subtitle, bullets with optional image, table or chart.")
        return self
