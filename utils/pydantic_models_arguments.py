from typing import Annotated, List, Literal, Optional
from pydantic import BaseModel, ConfigDict, Field, model_validator
from utils.logger import get_logger
from utils.word_design import CellFormat, Color, Size, TextFormat, CellLayout, PageSection, Margins, Distance

logger = get_logger(__name__)

# --- Models for review comments and document elements ---
class CellAddress(BaseModel):
    table: int
    row: int
    column: int


class ReviewComment(BaseModel):
    index: int | None = Field(None, description="Paragraph index returned by list_docx_elements.")
    cell: CellAddress | None = Field(None, description="Copy the zero-based cell address from list_docx_elements.")
    comment: str


class WordEdit(BaseModel):
    model_config = ConfigDict(extra="forbid")

    action: Literal["replace", "insert_before", "insert_after", "append", "format"] = "replace"
    index: int | None = Field(None, ge=0, description="Original paragraph index from list_docx_elements.")
    cell: CellAddress | None = Field(None, description="Original cell address copied from list_docx_elements.")
    find: str | None = Field(None, min_length=1, description="Exact, unique substring for replace. Omit to replace the entire paragraph or single-paragraph cell.")
    text: str | None = Field(None, description="Required except for format. An empty string clears matched text.")
    format: TextFormat | None = Field(None, description="Styling for action=format. Applies to the entire target.")
    cell_layout: CellLayout | None = None
    fill: Color | None = Field(None, description="Background color for action=format on a cell.")

    @model_validator(mode="after")
    def check_target(self):
        targets = int(self.index is not None) + int(self.cell is not None)
        if self.action == "append":
            if targets:
                raise ValueError("append adds a paragraph at the document end. Omit index and cell.")
        elif targets != 1:
            raise ValueError("Provide either index or cell from list_docx_elements.")
        if self.action == "format":
            if self.text is not None or self.find is not None:
                raise ValueError("Use separate replace and format actions to modify both text and style.")
            if (self.fill or self.cell_layout) and not self.cell:
                raise ValueError("Cell layout and fill require a cell target.")
            if not self.fill and not self.cell_layout and not (self.format and self.format.model_dump(exclude_none=True)):
                raise ValueError("Provide format settings or a cell fill color.")
            return self
        if self.format or self.fill or self.cell_layout:
            raise ValueError("Use action=format for styling.")
        if self.text is None:
            raise ValueError("Provide the new text for this edit.")
        if self.action != "replace" and (self.find is not None or not self.text.strip()):
            raise ValueError("Insertions require non-empty text and no find field.")
        return self

class ImagesList(BaseModel):
    images: str

# --- Models for docx document structure --- 
class ParagraphListItem(BaseModel):
    format: TextFormat | None = None
    list_style: Literal['List Number', 'List Bullet'] = Field(..., description="When adding a list to a docx document, choose either 'List Number' or 'List Bullet' based on the desired formatting style.")
    items: List[str] = Field(..., description="List entries must include one or more non-empty strings, with each string representing a separate item. This type does not support Markdown formatting for bold or italic text. Do not use this type for equations; use the 'Equation' type instead to ensure proper formatting.")
   
Dimension = Annotated[float, Field(strict=True, gt=0, allow_inf_nan=False)]
Alignment = Literal["left", "center", "right"]


class MergeRange(BaseModel, extra="forbid"):
    row: int = Field(ge=0)
    column: int = Field(ge=0)
    end_row: int | None = Field(None, ge=0)
    end_column: int | None = Field(None, ge=0)


class Table(BaseModel):
    model_config = ConfigDict(extra="forbid")

    @model_validator(mode="before")
    @classmethod
    def check_options(cls, values):
        if isinstance(values, dict):
            unknown = values.keys() - cls.model_fields.keys()
            if unknown:
                raise ValueError(f"Unknown table options: {', '.join(sorted(unknown))}. "
                                 f"Supported fields: {', '.join(cls.model_fields)}.")
        return values

    table_headers: list[str] = Field(min_length=1, description="Column headers in display order.")
    table_rows: list[list[str]] = Field(min_length=1, description="One string per column in each data row.")
    caption: str = Field(default="", description="Optional visible caption above the table.")
    column_widths_cm: list[Dimension] | None = Field(None, description="Fixed widths in cm, one per column.")
    column_weights: list[Dimension] | None = Field(None, description="Relative widths across the text area, e.g. [1,3,1]. Excludes fixed widths.")
    cell_widths_cm: list[list[Dimension] | None] | None = Field(None, description="Widths per row including header. All totals must match. Null rows inherit column_widths_cm.")
    row_heights_cm: list[Dimension | None] | None = Field(None, description="Minimum heights including header. Null means automatic.")
    column_alignments: list[Alignment] | None = Field(None, description="Horizontal text alignment per column including header.")
    style: Literal["Light List Accent 1", "Table Grid", "Light Shading Accent 1", "Normal Table"] | None = Field(
        default=None, description="Omit to inherit the reference or preset table style.")
    header_color: Color | None = Field(None, description="Table header background.")
    header_text_color: Color | None = None
    stripe_color: Color | None = Field(None, description="Background on alternating data rows.")
    border_color: Color | None = None
    font_size_pt: Size | None = None
    cell_padding_cm: Margins | Distance | None = None
    merge_cells: list[MergeRange] = Field(default_factory=list, max_length=500)
    cell_formats: list[CellFormat] = Field(default_factory=list)
    repeat_header: bool | None = Field(None, description="Repeat the header on subsequent pages.")
    allow_row_split: bool = Field(False, description="Allow a single data row to span pages. Omit to keep its cells together.")

    @model_validator(mode="after")
    def validate_layout(self):
        count = len(self.table_headers)
        rows = len(self.table_rows) + 1
        occupied = set()
        for region in self.merge_cells:
            r, c = region.row, region.column
            bottom = region.end_row if region.end_row is not None else r
            right = region.end_column if region.end_column is not None else c
            if (not r <= bottom < rows or not c <= right < count or (r, c) == (bottom, right)
                    or (r == 0 and bottom and self.repeat_header) or self.cell_widths_cm):
                raise ValueError("Merge a valid rectangular range on a regular grid without crossing the repeated header.")
            area = {(i, j) for i in range(r, bottom+1) for j in range(c, right+1)}
            if area & occupied:
                raise ValueError("Merge ranges must not overlap.")
            occupied.update(area)
        for cell in self.cell_formats:
            if cell.row >= rows or cell.column >= count:
                raise ValueError("cell_formats address is outside the table. Row and column start at zero.")
        if any(len(row) != count for row in self.table_rows):
            raise ValueError("Each row must match table_headers.")
        for name in ("column_widths_cm", "column_weights", "column_alignments"):
            values = getattr(self, name)
            if values is not None and len(values) != count:
                raise ValueError(f"{name} requires one value per column.")
        if self.row_heights_cm is not None and len(self.row_heights_cm) != rows:
            raise ValueError("row_heights_cm must include the header and every data row.")
        if self.column_weights is not None and (self.column_widths_cm is not None or self.cell_widths_cm is not None):
            raise ValueError("Use either column_weights or fixed widths.")
        if self.cell_widths_cm is not None:
            if len(self.cell_widths_cm) != rows:
                raise ValueError("cell_widths_cm must include the header and every data row.")
            total = sum(self.column_widths_cm) if self.column_widths_cm else None
            for widths in self.cell_widths_cm:
                if widths is None:
                    if self.column_widths_cm is None:
                        raise ValueError("Null rows require column_widths_cm.")
                    continue
                if len(widths) != count:
                    raise ValueError("Each cell_widths_cm row requires one width per column.")
                if total is not None and abs(sum(widths) - total) > 1e-6:
                    raise ValueError("All rows must have the same total width.")
                total = sum(widths)
        return self


class Image(BaseModel):
    width_cm: float | None = Field(None, gt=0, le=42)
    alignment: Alignment = "center"
    id: str | None = Field(None, pattern=r"^[\w-]+$", description="Uploaded Open WebUI image ID from chat_context.")
    url: str | None = Field(None, min_length=1, description="Direct public HTTPS image URL supplied by the user.")
    caption: str = Field("", description="Optional caption below the image.")

    @model_validator(mode="after")
    def validate_source(self):
        if (self.id is None) == (self.url is None):
            raise ValueError("Provide exactly one image source, either id or url.")
        if self.url and not self.url.lower().startswith("https://"):
            raise ValueError("An image URL must start with https://.")
        return self
    
class WordImage(Image):
    alt_text: str = Field("", max_length=500)
    height_cm: float | None = Field(None, gt=0, le=42, description="Maximum height, or frame height for cover.")
    fit: Literal["contain", "cover"] = Field("contain", description="Cover crops the center to fill the frame without stretching.")

    @model_validator(mode="after")
    def require_frame(self):
        if self.fit == "cover" and self.height_cm is None:
            raise ValueError("Provide height_cm for a cropped image.")
        return self


class Cover(BaseModel):
    logo: Image | None = None
    title_format: TextFormat | None = None
    author_label: str = "Autor"
    title: str = Field("", description="Cover title. Use a short, specific title.")
    subtitle: str = Field("", description="Cover subtitle. Use only if it adds context.")
    description: str = Field("", description="One concise sentence describing the purpose of the document.")
    author: str = Field("", description="Author name as it should appear on the cover.")
    month: str = Field("", description="Publication month in plain text, for example: 'January'.")
    year: str = Field("", description="Publication year in 4 digits, for example: '2024'.")
    page_break: bool = Field(False, description="Set true to start body content on a new page after the cover; false to continue immediately.")

class Equation(BaseModel):
    latex: str = Field(..., description="Required LaTeX expression, for example: E = mc^{2}")
    caption: str = Field(..., description="Caption for the equation. Captions should be brief and concise. For example: 'Equation 1: Einstein's mass-energy equivalence.'")
    
class ParagraphHeader(BaseModel):
    format: TextFormat | None = None
    text: str = Field(..., description="Heading text in plain language. Markdown formatting is not allowed")
    level: Literal[1,2,3,4,5,6] = Field(..., description="Heading level from 1 (main section) to 6 (minor subsection).")
    
class ParagraphBody(BaseModel):
    role: Literal["body", "lead", "quote", "note"] = Field("body", description="Use lead for a short introduction, quote for a quotation, note for a takeaway.")
    format: TextFormat | None = None
    text: str = Field(description="One paragraph. Use **bold** or *italic* for emphasis.")


class WordSeries(BaseModel, extra="forbid"):
    name: str = Field(min_length=1, max_length=80)
    values: list[Annotated[float, Field(strict=True, allow_inf_nan=False)]] = Field(min_length=1, max_length=52)
    color: Color | None = None


class WordChart(BaseModel, extra="forbid"):
    kind: Literal["column", "bar", "line", "pie"] = "column"
    categories: list[Annotated[str, Field(min_length=1, max_length=100)]] = Field(min_length=1, max_length=52)
    series: list[WordSeries] = Field(min_length=1, max_length=6)
    title: str = Field("", max_length=180)
    caption: str = Field("", max_length=500)
    height_cm: float | None = Field(None, ge=3, le=25)
    show_values: bool = False

    @model_validator(mode="after")
    def validate_data(self):
        if any(len(s.values) != len(self.categories) for s in self.series):
            raise ValueError("Each series needs one number per category.")
        if self.kind == "pie":
            values = self.series[0].values
            if len(self.series) != 1 or min(values) < 0 or max(values) <= 0 or len(values) > 8:
                raise ValueError("Pie charts need one nonnegative series with a positive total and at most eight slices.")
        return self


class TextImage(BaseModel, extra="forbid"):
    format: TextFormat | None = None
    text: str = Field(min_length=1, pattern=r"\S", description="Text beside the image. Separate paragraphs with newlines.")
    image: WordImage
    image_side: Literal["left", "right"] = Field("right", description="Side occupied by the picture.")


elements_lit = Literal[
    "Chart",
    "TextImage",
    "ParagraphBody",
    "ParagraphHeader",
    "ParagraphListItem",
    "Table",
    "Image",
    "Equation",
    "SectionBreak"
]


ELEMENT_FIELDS: dict[elements_lit, str] = {
    "ParagraphBody": "paragraph",
    "ParagraphHeader": "header",
    "ParagraphListItem": "list_item",
    "Table": "table",
    "Image": "image",
    "Chart": "chart",
    "TextImage": "text_image",
    "Equation": "equation",
    "SectionBreak": "section_break",
}


class DocumentElement(BaseModel):
    type: elements_lit | None = Field(
        default=None, description="Optional. Inferred from the single populated content field."
    )
    paragraph: Optional[ParagraphBody] = Field(default=None, description="Content for ParagraphBody.")
    header: Optional[ParagraphHeader] = Field(default=None, description="Content for ParagraphHeader.")
    list_item: Optional[ParagraphListItem] = Field(default=None, description="Content for ParagraphListItem.")
    table: Optional[Table] = Field(
        default=None,
        description="Use for type='Table'. Only table_headers and table_rows are required. Example: "
        '{"table_headers":["Item","Price"],"table_rows":[["Tea","3"]],"column_weights":[3,1]}',
    )
    chart: WordChart | None = Field(None, description="Native editable Word chart with embedded numeric data.")
    text_image: TextImage | None = Field(None, description="Use for text beside a picture in the same row. Keep columns_body=1.")
    image: Optional[WordImage] = Field(default=None, description="Use either url for a direct image link or id for an upload. Caption is optional.")
    section_break: PageSection | None = Field(None, description="Start a new page section. Omitted settings inherit the preceding section.")
    equation: Optional[Equation] = Field(default=None, description="Content for Equation.")

    @model_validator(mode="after")
    def resolve_type(self):
        types = [kind for kind, field in ELEMENT_FIELDS.items() if getattr(self, field) is not None]
        if len(types) != 1:
            raise ValueError("Provide exactly one of paragraph, header, list_item, table, chart, image, text_image, equation or section_break.")
        expected = types[0]
        if self.type is not None and self.type != expected:
            raise ValueError(f"Expected type '{expected}' for field '{ELEMENT_FIELDS[expected]}'.")
        self.type = expected
        return self


logger.info("=> Pydantic argument models loaded successfully.")
