import json
from typing import Annotated, List, Literal, Optional, get_args, get_origin
from pydantic import BaseModel, ConfigDict, Field, model_validator
from utils.logger import get_logger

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

    action: Literal["replace", "insert_before", "insert_after", "append"] = "replace"
    index: int | None = Field(None, ge=0, description="Original paragraph index from list_docx_elements.")
    cell: CellAddress | None = Field(None, description="Original cell address copied from list_docx_elements.")
    find: str | None = Field(None, min_length=1, description="Exact, unique substring for replace. Omit to replace the entire paragraph or single-paragraph cell.")
    text: str = Field(description="New plain text. An empty string clears the matched text.")

    @model_validator(mode="after")
    def check_target(self):
        targets = int(self.index is not None) + int(self.cell is not None)
        if self.action == "append":
            if targets:
                raise ValueError("append adds a paragraph at the document end. Omit index and cell.")
        elif targets != 1:
            raise ValueError("Provide either index or cell from list_docx_elements.")
        if self.action != "replace" and (self.find is not None or not self.text.strip()):
            raise ValueError("Insertions require non-empty text and no find field.")
        return self

class ImagesList(BaseModel):
    images: str

# --- Models for docx document structure --- 
class Cover(BaseModel):
    title: str = Field("", description="Cover title. Use a short, specific title.")
    subtitle: str = Field("", description="Cover subtitle. Use only if it adds context.")
    description: str = Field("", description="One concise sentence describing the purpose of the document.")
    author: str = Field("", description="Author name as it should appear on the cover.")
    month: str = Field("", description="Publication month in plain text, for example: 'January'.")
    year: str = Field("", description="Publication year in 4 digits, for example: '2024'.")
    page_break: bool = Field(False, description="Set true to start body content on a new page after the cover; false to continue immediately.")

class ParagraphListItem(BaseModel):
    list_style: Literal['List Number', 'List Bullet'] = Field(..., description="When adding a list to a docx document, choose either 'List Number' or 'List Bullet' based on the desired formatting style.")
    items: List[str] = Field(..., description="List entries must include one or more non-empty strings, with each string representing a separate item. This type does not support Markdown formatting for bold or italic text. Do not use this type for equations; use the 'Equation' type instead to ensure proper formatting.")
   
Dimension = Annotated[float, Field(strict=True, gt=0, allow_inf_nan=False)]
Alignment = Literal["left", "center", "right"]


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
    style: Literal["Light List Accent 1", "Table Grid", "Light Shading Accent 1", "Normal Table"] = Field(
        default="Light List Accent 1", description="Built-in Word table style.")
    repeat_header: bool = Field(False, description="Repeat the header on subsequent pages.")

    @model_validator(mode="after")
    def validate_layout(self):
        count = len(self.table_headers)
        rows = len(self.table_rows) + 1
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
    id: str | None = Field(None, pattern=r"^[\w-]+$", description="Uploaded Open WebUI image ID from chat_context.")
    url: str | None = Field(None, min_length=1, description="Direct public HTTP(S) image URL supplied by the user.")
    caption: str = Field("", description="Optional caption below the image.")

    @model_validator(mode="after")
    def validate_source(self):
        if (self.id is None) == (self.url is None):
            raise ValueError("Provide exactly one image source, either id or url.")
        if self.url and not self.url.lower().startswith(("https://", "http://")):
            raise ValueError("An image URL must start with https:// or http://.")
        return self
    
class Equation(BaseModel):
    latex: str = Field(..., description="Required LaTeX expression, for example: E = mc^{2}")
    caption: str = Field(..., description="Caption for the equation. Captions should be brief and concise. For example: 'Equation 1: Einstein's mass-energy equivalence.'")
    
class ParagraphHeader(BaseModel):
    text: str = Field(..., description="Heading text in plain language. Markdown formatting is not allowed")
    level: Literal[1,2,3,4,5,6] = Field(..., description="Heading level from 1 (main section) to 6 (minor subsection).")
    
class ParagraphBody(BaseModel):
    text: str = Field(
        ..., 
        description=(
            "Paragraph content. Markdown emphasis is allowed: **bold** and *italic*. "
            "Paragraphs should have a maximum of 50 words and minimun 38. Line breaks can be created by adding. For consecutive paragraphs, use multiple 'ParagraphBody' elements in the 'DocumentElement' list, as combining multiple paragraphs into a single 'ParagraphBody' will result in poorly formatted output. "
            "Do not include titles in this field; use the type 'ParagraphHeader' for titles, as using 'ParagraphBody' for titles will result in poorly formatted output. "
            "If you need to create lists, use the type 'ParagraphListItem', as using 'ParagraphBody' for list items will result in poorly formatted output. "
            "Similarly, do not use 'ParagraphBody' for equations; use the type 'Equation' instead to ensure proper formatting."
        )
    )
    #index_element: int = Field(..., description="Unique index across all document elements for global ordering in the document. Values must be unique integers starting from 1 or higher, and do not need to be consecutive.")

def _fields_summary(model: type[BaseModel]) -> str:
    required_fields = [name for name, info in model.model_fields.items() if info.is_required()]
    required_text = ", ".join(required_fields) if required_fields else "none"

    field_details = []
    json_example = {}
    for name, info in model.model_fields.items():
        description = info.description or "No description provided."
        annotation = info.annotation
        origin = get_origin(annotation)

        literal_options = get_args(annotation) if origin is Literal else ()
        if literal_options:
            options_text = " | ".join([f"'{opt}'" for opt in literal_options])
            field_details.append(f"{name}: {description} Allowed values: {options_text}.")
            json_example[name] = literal_options[0]
        elif origin is list:
            json_example[name] = ["..."]
            field_details.append(f"{name}: {description}")
        elif annotation in (int, float):
            json_example[name] = 1
            field_details.append(f"{name}: {description}")
        elif annotation is bool:
            json_example[name] = True
            field_details.append(f"{name}: {description}")
        else:
            json_example[name] = "..."
            field_details.append(f"{name}: {description}")

    details_text = " | ".join(field_details) if field_details else "No field details."
    example_text = json.dumps(json_example, ensure_ascii=False)
    return (
        f"All keys inside this object are required. "
        f"Required fields: [{required_text}]. "
        f"Field details: {details_text}. "
        f"JSON shape example: {example_text}."
    )

elements_lit = Literal[
    "ParagraphBody",
    "ParagraphHeader",
    "ParagraphListItem",
    "Table",
    "Image",
    "Equation"
]


ELEMENT_FIELDS: dict[elements_lit, str] = {
    "ParagraphBody": "paragraph",
    "ParagraphHeader": "header",
    "ParagraphListItem": "list_item",
    "Table": "table",
    "Image": "image",
    "Equation": "equation",
}


class DocumentElement(BaseModel):
    type: elements_lit | None = Field(
        default=None, description="Optional. Inferred from the single populated content field."
    )
    paragraph: Optional[ParagraphBody] = Field(default=None, description=f"Use only when type='ParagraphBody'. Omit for any other type. {_fields_summary(ParagraphBody)}")
    header: Optional[ParagraphHeader] = Field(default=None, description=f"Use only when type='ParagraphHeader'. Omit for any other type. {_fields_summary(ParagraphHeader)}")
    list_item: Optional[ParagraphListItem] = Field(default=None, description=f"Use only when type='ParagraphListItem'. Omit for any other type. {_fields_summary(ParagraphListItem)}")
    table: Optional[Table] = Field(
        default=None,
        description="Use for type='Table'. Only table_headers and table_rows are required. Example: "
        '{"table_headers":["Item","Price"],"table_rows":[["Tea","3"]],"column_weights":[3,1]}',
    )
    image: Optional[Image] = Field(default=None, description="Use either url for a direct image link or id for an upload. Caption is optional.")
    equation: Optional[Equation] = Field(default=None, description=f"Use only when type='Equation'. Omit for any other type. {_fields_summary(Equation)}")

    @model_validator(mode="after")
    def resolve_type(self):
        types = [kind for kind, field in ELEMENT_FIELDS.items() if getattr(self, field) is not None]
        if len(types) != 1:
            raise ValueError("Provide exactly one of paragraph, header, list_item, table, image or equation.")
        expected = types[0]
        if self.type is not None and self.type != expected:
            raise ValueError(f"Expected type '{expected}' for field '{ELEMENT_FIELDS[expected]}'.")
        self.type = expected
        return self


logger.info("=> Pydantic argument models loaded successfully.")


