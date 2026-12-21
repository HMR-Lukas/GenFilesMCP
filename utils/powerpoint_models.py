from typing import Annotated, Literal

from pydantic import BaseModel, Field, FiniteFloat, PrivateAttr, model_validator

from utils.pydantic_models_arguments import Image
from utils.powerpoint_story import StoryRole
from utils.powerpoint_design import Preset, THEMES, legible


Color = Annotated[str, Field(pattern=r"^[0-9a-fA-F]{6}$")]


class SlideMedia(Image, extra="forbid"):
    search: str | None = Field(None, min_length=2, max_length=160, pattern=r"\S", description="Public photo search terms only.")
    prompt: str | None = Field(None, min_length=4, max_length=800, pattern=r"\S", description="Image generation only on explicit request.")
    focus: tuple[float, float] | None = Field(None, description="Normalized focal point [x,y], from top left.")
    smart_crop: bool = True
    credit: str | None = Field(None, min_length=1, max_length=160)

    @model_validator(mode="after")
    def validate_source(self):
        if sum(v is not None for v in (self.id, self.url, self.search, self.prompt, getattr(self, "icon", None))) != 1:
            raise ValueError("Choose exactly one image source.")
        if self.url and not self.url.lower().startswith("https://"):
            raise ValueError("An image URL must start with https://.")
        if self.focus and not all(0 <= v <= 1 for v in self.focus):
            raise ValueError("Both focus coordinates must be between 0 and 1.")
        return self


class SlideImage(SlideMedia):
    icon: str | None = Field(None, pattern=r"^[a-z0-9-]{1,60}$", description="Local Feather icon name.")
    icon_color: Color | None = None
    shape: Literal["rectangle", "rounded", "circle", "ellipse", "hexagon", "diamond", "chevron"] = "rectangle"

    @model_validator(mode="after")
    def check_icon(self):
        if self.icon_color and not self.icon:
            raise ValueError("Use icon_color only with an icon.")
        if self.icon and (self.fit != "contain" or self.shape != "rectangle"):
            raise ValueError("Use icons without masks or cropping.")
        return self

    fit: Literal["contain", "cover"] = "contain"
    caption: str = Field("", max_length=120)
    alt_text: str = Field("", max_length=500)


class BackgroundImage(SlideMedia):
    gradient: Literal["none", "left", "right", "top", "bottom"] = "none"
    opacity: float | None = Field(None, ge=0, le=1, description="Tint opacity, 0 to 1.")
    tone: Literal["auto", "dark", "light", "original"] = "auto"

    @model_validator(mode="after")
    def full_slide(self):
        if self.width_cm or self.caption:
            raise ValueError("A full-slide background cannot have a width or caption.")
        return self


Label = Annotated[str, Field(min_length=1, max_length=60)]


class PowerPointLayout(BaseModel, extra="forbid"):
    preset: Preset | None = Field(None, description="New decks default to report. Omit for a template.")
    brand_name: str | None = Field(None, min_length=1, max_length=100, description="Exact name from list_design_assets.brands.")
    heading_font: Label | None = None
    chart_colors: list[Color] | None = Field(None, min_length=1, max_length=8)
    photo_style: Literal["original", "monochrome", "warm", "cool"] = "original"
    credits_title: str = Field("Bildquellen", min_length=1, max_length=80)
    image_credits: bool = Field(False, description="Append source slides as well as slide notes.")
    adaptive: bool = Field(True, description="Choose a composition for each slide. Templates keep their own layout.")
    footer: str = Field("", max_length=80)
    slide_numbers: bool = False
    template_mode: Literal["auto", "master"] = Field("auto", description="Use sample design hints or only master and layouts.")
    sample_backgrounds: bool = Field(False, description="Reuse embedded sample background photos only when requested.")
    template_name: str | None = Field(None, min_length=1, max_length=100)
    template_file_id: str | None = Field(None, pattern=r"^[a-zA-Z0-9_-]+$")
    template_url: str | None = Field(None, pattern=r"^https://", max_length=4096)
    font_name: Label | None = None
    accent_color: Color | None = None
    text_color: Color | None = None
    background_color: Color | None = None
    logo: SlideImage | None = None

    @property
    def theme(self):
        if self.uses_template or self.preset == "classic":
            return None
        return THEMES[self.preset or "report"]

    def resolved(self, brand=None):
        explicit = self.model_dump(exclude_unset=True, exclude_none=True)
        values = {**(brand or {}), **explicit}
        if not self.theme:
            return PowerPointLayout.model_validate(values)
        theme = self.theme
        palette = theme.palette
        accent = values.get("accent_color", palette[0])
        palette[0] = accent
        custom = values.get("chart_colors", [])
        palette[:len(custom)] = custom
        paper = values.get("background_color", theme.paper)
        ink = values.get("text_color", theme.ink)
        if "text_color" not in explicit:
            ink = legible(ink, paper, theme.ink)
        values.update(text_color=ink, background_color=paper, accent_color=accent, chart_colors=palette)
        values.setdefault("heading_font", values.get("font_name", theme.heading))
        values.setdefault("font_name", theme.body)
        return PowerPointLayout.model_validate(values)

    @property
    def uses_template(self):
        return bool(self.template_name or self.template_file_id or self.template_url)

    @model_validator(mode="after")
    def check_source(self):
        if sum(bool(s) for s in (self.template_name, self.template_file_id, self.template_url)) > 1:
            raise ValueError("Choose one PowerPoint template source.")
        if self.logo and (self.logo.search or self.logo.prompt or self.logo.icon):
            raise ValueError("Use an uploaded logo or public logo URL.")
        if self.logo and self.logo.caption:
            raise ValueError("Use alt_text instead of a caption for a logo.")
        return self


class SlideTable(BaseModel, extra="forbid"):
    column_weights: list[Annotated[FiniteFloat, Field(gt=0, le=1000)]] | None = None
    column_alignments: list[Literal["left", "center", "right"]] | None = None
    rows_per_slide: int = Field(8, ge=1, le=10, description="Maximum data rows per generated slide. Repeat headers on continuations.")
    header_color: Color | None = None
    stripe_color: Color | None = None
    headers: list[Label] = Field(min_length=1, max_length=8)
    rows: list[list[Annotated[str, Field(max_length=120)] | FiniteFloat]] = Field(min_length=1, max_length=100)

    @model_validator(mode="after")
    def check_rows(self):
        for values in (self.column_weights, self.column_alignments):
            if values is not None and len(values) != len(self.headers):
                raise ValueError("Supply one width weight or alignment per column.")
        if self.column_weights and min(self.column_weights) / sum(self.column_weights) < 0.04:
            raise ValueError("Each column must occupy at least 4% of the table.")
        if any(len(row) != len(self.headers) for row in self.rows):
            raise ValueError("Each row must match the header count.")
        return self


class Series(BaseModel, extra="forbid"):
    name: Label
    color: Color | None = None
    point_colors: list[Color | None] | None = Field(None, min_length=1, max_length=20,
        description="One color or null per category for columns, bars and pie slices.")
    values: list[FiniteFloat] = Field(min_length=1, max_length=20)


class SlideChart(BaseModel, extra="forbid"):
    kind: Literal["column", "bar", "line", "pie", "doughnut", "stacked_column", "stacked_bar",
                  "area", "stacked_area", "radar"] = "column"
    show_values: bool | None = None
    show_legend: bool | None = None
    categories: list[Label] = Field(min_length=1, max_length=20)
    series: list[Series] = Field(min_length=1, max_length=5)

    @model_validator(mode="after")
    def check_series(self):
        if any(len(s.values) != len(self.categories) for s in self.series):
            raise ValueError("Each series must match the category count.")
        for series in self.series:
            if series.point_colors and (len(series.point_colors) != len(self.categories) or
                                        self.kind in ("area", "stacked_area", "line", "radar")):
                raise ValueError("Supply one point color or null per bar, column or slice.")
        if self.kind == "radar" and not 3 <= len(self.categories) <= 10:
            raise ValueError("Use 3 to 10 categories for a radar chart.")
        if self.kind in ("pie", "doughnut"):
            values = self.series[0].values
            if len(self.series) != 1 or min(values) < 0 or max(values) <= 0 or len(values) > 8:
                raise ValueError("Use one nonnegative series with a positive total and up to eight slices.")
        if any(label.lstrip().lower().startswith(("=", "http://", "https://", "mailto:", "external:", "internal:")) for label in self.categories + [s.name for s in self.series]):
            raise ValueError("Use literal chart labels.")
        return self


TREE_KINDS = {"org_chart", "decision_tree", "flowchart"}
STAGE_KINDS = {"funnel", "pyramid"}


class SlideItem(BaseModel, extra="forbid"):
    target_slide: int | None = Field(None, strict=True, ge=1, le=100,
        description="Agenda only. Link to a one-based input slide before automatic pagination.")
    parent: int | None = Field(None, ge=1, le=7, description="One-based earlier item in a hierarchy. Omit for root.")
    label: str = Field(min_length=1, max_length=50)
    text: str = Field("", max_length=160)
    value: str = Field("", max_length=22, description="Displayed KPI, e.g. 42%.")


ElementId = Annotated[str, Field(pattern=r"^[a-zA-Z0-9_-]{1,48}$")]
Percent = Annotated[FiniteFloat, Field(ge=0, le=100)]


class Layer(BaseModel, extra="forbid"):
    id: ElementId
    group: ElementId | None = None
    layer: int = Field(0, ge=-100, le=100, description="Lower layers behind higher ones. Groups share one layer.")


class Frame(Layer):
    x: Percent
    y: Percent
    w: Percent
    h: Percent

    @model_validator(mode="after")
    def bounds(self):
        if min(self.w, self.h) < .1 or self.x + self.w > 100 or self.y + self.h > 100:
            raise ValueError("Keep x, y, w and h within the slide in percent. Minimum size is 0.1%.")
        return self


class CanvasShape(Frame):
    type: Literal["text", "title", "rectangle", "rounded", "ellipse", "diamond", "chevron", "arrow"]
    text: str = Field("", max_length=1200)
    fill: Color | None = None
    stroke: Color | None = None
    stroke_pt: FiniteFloat = Field(1.5, ge=.25, le=12)
    color: Color | None = None
    font: str | None = Field(None, min_length=1, max_length=80)
    size: FiniteFloat | None = Field(None, ge=8, le=120)
    bold: bool | None = None
    align: Literal["left", "center", "right"] | None = None

    @model_validator(mode="after")
    def content(self):
        if self.type == "text" and not self.text.strip():
            raise ValueError("Text elements require text.")
        if self.type == "title" and self.text:
            raise ValueError("Title elements display the slide title. Omit text.")
        return self


class CanvasImage(Frame):
    type: Literal["image"]
    image: SlideImage


class CanvasTable(Frame):
    type: Literal["table"]
    table: SlideTable


class CanvasChart(Frame):
    type: Literal["chart"]
    chart: SlideChart


class CanvasConnector(Layer):
    type: Literal["connector"]
    start: ElementId
    end: ElementId
    path: Literal["straight", "elbow", "curve"] = "straight"
    arrow: bool = True
    stroke: Color | None = None
    stroke_pt: FiniteFloat = Field(2, ge=.25, le=12)


CanvasElement = Annotated[CanvasShape | CanvasImage | CanvasChart | CanvasTable | CanvasConnector,
                          Field(discriminator="type")]


def validate_canvas(elements):
    by_id = {e.id: e for e in elements}
    if not elements or len(by_id) != len(elements):
        raise ValueError("Provide canvas elements with unique IDs.")
    if sum(e.type == "title" for e in elements) > 1:
        raise ValueError("Use at most one canvas title.")
    if sum(e.type in ("chart", "table", "image") for e in elements) > 6:
        raise ValueError("Use at most six canvas images, charts and tables combined.")
    groups = {}
    for e in elements:
        if e.group:
            groups.setdefault(e.group, []).append(e.layer)
        if isinstance(e, CanvasImage) and e.image.caption:
            raise ValueError("Use a separate text element for canvas captions.")
        if isinstance(e, CanvasTable) and len(e.table.rows) > 10:
            raise ValueError("Canvas tables support up to ten rows without pagination.")
        if isinstance(e, CanvasConnector):
            ends = [by_id.get(e.start), by_id.get(e.end)]
            if e.start == e.end or any(not isinstance(node, CanvasShape) or node.group != e.group for node in ends):
                raise ValueError("Connect two different text or shape IDs in the same group as the connector.")
    if any(len(layers) < 2 or len(set(layers)) != 1 for layers in groups.values()):
        raise ValueError("Use at least two elements on the same layer per group.")


class Slide(BaseModel, extra="forbid"):
    kind: Literal["auto", "canvas", "agenda", "section", "kpi", "timeline", "roadmap", "process",
                  "comparison", "swot", "summary", "org_chart", "decision_tree", "flowchart",
                  "funnel", "pyramid"] = "auto"
    elements: list[CanvasElement] = Field(default_factory=list, max_length=60,
        description="For kind=canvas only. Position using x,y,w,h as percentages. Include a title element to show title.")
    _agenda_offset: int = PrivateAttr(default=0)
    auto_agenda: bool = Field(False, description="For kind=agenda, omit items and link to 2-8 section slides by title.")
    items: list[SlideItem] = Field(default_factory=list, max_length=8)
    composition: Literal[
        "auto", "hero", "centered", "divider", "statement", "editorial", "columns", "prose",
        "list", "list_columns", "split", "product", "image", "panorama", "data_story", "data_band",
        "chart", "table", "gallery", "image_strip", "feature", "agenda", "index", "summary",
        "brief", "bento", "kpi", "big_number", "dashboard", "timeline", "process", "steps",
        "roadmap", "comparison", "before_after", "swot"
    ] = Field("auto", description="Optional composition override for compatible content without a template.")
    sample_slide: int | None = Field(None, ge=1, le=100, description="Reference design by one-based slide number from inspect_powerpoint_template.")
    layout_name: str | None = Field(None, min_length=1, max_length=200)
    title: str = Field(min_length=1, max_length=200)
    text: str = Field("", max_length=1200, description="Plain paragraphs instead of bullets. May accompany one image, chart or table.")
    visual_side: Literal["left", "right"] = Field("right", description="Side for the visual when paired with text.")
    bullets: list[Annotated[str, Field(max_length=1000)]] = Field(default_factory=list, max_length=20)
    image: SlideImage | None = None
    images: list[SlideImage] = Field(default_factory=list, max_length=6)
    gallery_columns: int | None = Field(None, ge=1, le=3)
    background_image: BackgroundImage | None = None
    subtitle: str = Field("", max_length=180)
    story_role: StoryRole | None = Field(None, description="Optional narrative role override from plan_powerpoint_story.")
    takeaway: str | None = Field(None, min_length=1, max_length=100, pattern=r"\S",
        description="Optional factual headline to display instead of title in story mode.")
    notes: str = Field("", max_length=5000)
    table: SlideTable | None = None
    chart: SlideChart | None = None

    def canvas_images(self):
        return [e.image for e in self.elements if isinstance(e, CanvasImage)]

    def check_canvas(self):
        if (self.items or self.text or self.bullets or self.subtitle or self.auto_agenda or self.chart or self.table
                or self.image or self.images or self.gallery_columns or self.sample_slide or self.composition != "auto"):
            raise ValueError("Use only elements for canvas content, with optional background_image, layout_name and notes.")
        validate_canvas(self.elements)

    @model_validator(mode="after")
    def check_layout(self):
        if self.kind == "canvas":
            self.check_canvas()
            return self
        if self.elements:
            raise ValueError("Use elements with kind=canvas.")
        if self.text and not self.text.strip():
            raise ValueError("Provide non-empty slide text.")
        if self.bullets and self.text:
            raise ValueError("Choose text or bullets.")
        if self.images and (len(self.images) < 2 or self.image or self.bullets or self.text or self.kind != "auto"):
            raise ValueError("Use images for 2–6 pictures on a separate gallery slide.")
        if self.gallery_columns and (self.gallery_columns > len(self.images) or
                                     len(self.images) > self.gallery_columns * 3):
            raise ValueError("Use gallery_columns with images and at most three rows.")
        if self.kind == "auto" and self.items:
            raise ValueError("Select a slide kind for items.")
        if self.auto_agenda and (self.kind != "agenda" or self.items):
            raise ValueError("Use auto_agenda only with kind=agenda and no items.")
        if self.kind != "agenda" and any(item.target_slide for item in self.items):
            raise ValueError("Use target_slide only on agenda items.")
        if self.kind != "auto":
            if self.text or self.bullets or self.image or self.table or (self.chart and self.kind != "kpi") or (self.subtitle and self.kind != "section"):
                raise ValueError("Use items for structured slides and subtitle only for section dividers.")
            low, high = {"section": (0, 0), "agenda": (2, 8), "summary": (1, 5), "comparison": (2, 2),
                         "kpi": (1, 4), "swot": (4, 4), "org_chart": (2, 8),
                         "decision_tree": (3, 8), "flowchart": (2, 5)}.get(self.kind, (2, 6))
            if not self.auto_agenda and not low <= len(self.items) <= high:
                raise ValueError(f"{self.kind} requires {low} to {high} items.")
            if self.kind not in STAGE_KINDS and any(bool(item.value.strip()) != (self.kind == "kpi") for item in self.items):
                raise ValueError("Values are required for KPIs and optional for funnels and pyramids.")
            if self.kind in TREE_KINDS - {"flowchart"}:
                self.tree()
            elif any(item.parent is not None for item in self.items):
                raise ValueError("Use parent only with org_chart or decision_tree.")
        if self.subtitle and (self.text or self.bullets):
            raise ValueError("Use subtitle on a title slide or section divider.")
        if sum(bool(x) for x in (self.subtitle, self.image, self.images, self.table, self.chart)) > 1:
            raise ValueError("Use only one visual per slide, or a gallery.")
        return self

    def tree(self):
        children = [[] for _ in self.items]
        depths = [0]
        if self.items[0].parent is not None:
            raise ValueError("The first item is the root and must omit parent.")
        for i, item in enumerate(self.items[1:], 1):
            parent = (item.parent or 1) - 1
            if parent >= i:
                raise ValueError("parent must reference an earlier item, starting at 1.")
            children[parent].append(i)
            depths.append(depths[parent]+1)
        if max(depths) > 3 or children.count([]) > 4:
            raise ValueError("Split trees with more than four levels or four leaves.")
        if self.kind == "decision_tree" and any(len(c) not in (0, 2) for c in children):
            raise ValueError("Each decision needs exactly two branches.")
        return children, depths
