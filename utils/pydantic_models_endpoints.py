from typing import List, Literal, Annotated
from pydantic import Field, BaseModel, field_validator, model_validator, FiniteFloat
from utils.word_design import WordLayout
from utils.argument_descriptions import ARGUMENT_DESCRIPTIONS
from utils.logger import get_logger
from utils.pydantic_models_arguments import (
    Cover,
    ELEMENT_FIELDS,
    ReviewComment,
    WordEdit,
    DocumentElement
)

logger = get_logger(__name__)

# --- Request Models for API Endpoints ---
OutputFormat = Literal["original", "pdf", "both"]


class OfficeOutput(BaseModel):
    quality_check: bool = Field(False, description="Render and compare before upload. Include a quality report and PNG preview on request.")
    output_format: OutputFormat = Field(
        default="original", description="Return the editable Office file, only a PDF, or both download links."
    )


FileName = Annotated[str, Field(min_length=1, max_length=150, pattern=r"^[^/\\\x00-\x1f]+$", description="Filename without extension.")]
CellText = Annotated[str, Field(max_length=32767)]
Cell = CellText | bool | int | FiniteFloat | None


class Slide(BaseModel, extra="forbid"):
    title: str = Field(min_length=1, max_length=200)
    bullets: list[Annotated[str, Field(max_length=1000)]] = Field(default_factory=list, max_length=20)


class GeneratePowerPointRequest(OfficeOutput, extra="forbid"):
    file_name: FileName
    slides: list[Slide] = Field(min_length=1, max_length=100)


class Sheet(BaseModel, extra="forbid"):
    name: str = Field(min_length=1, max_length=31, pattern=r"^[^\\/*?:\[\]\x00-\x1f]+$")
    headers: list[CellText] = Field(min_length=1, max_length=256)
    rows: list[list[Cell]] = Field(max_length=10000)

    @model_validator(mode="after")
    def check_rows(self):
        if not self.name.strip() or self.name.startswith("'") or self.name.endswith("'"):
            raise ValueError("Invalid worksheet name.")
        if any(len(row) != len(self.headers) for row in self.rows):
            raise ValueError("Each row must match the number of headers.")
        return self


class GenerateExcelRequest(OfficeOutput, extra="forbid"):
    file_name: FileName
    sheets: list[Sheet] = Field(min_length=1, max_length=32)

    @model_validator(mode="after")
    def check_workbook(self):
        if len({s.name.casefold() for s in self.sheets}) != len(self.sheets):
            raise ValueError("Worksheet names must be unique.")
        if sum((len(s.rows)+1)*len(s.headers) for s in self.sheets) > 100000:
            raise ValueError("A workbook can contain at most 100000 cells.")
        return self


class GenerateMarkdownRequest(BaseModel, extra="forbid"):
    file_name: FileName
    content: str = Field(min_length=1, max_length=1000000)


class DocxBodyElements(OfficeOutput, extra='forbid'):
    include_cover: bool | None = Field(None, description="False suppresses all cover metadata. True creates a separate cover. Omit for legacy metadata behavior.")
    document_cover: Cover | None = Field(default_factory=Cover, description="Optional. Omit unless a cover or title block is requested.")
    layout: WordLayout = Field(default_factory=WordLayout, description="Optional page, typography, branding, header/footer and contents settings.")
    columns_body: Literal[1, 2] | None = Field(None, description="Omit to inherit DOCX columns, otherwise defaults to one.")
    document_elements: List[DocumentElement] = Field(max_length=1000, description="Ordered document elements. Prefer separate entries for header, paragraph, list_item, table, image and equation. A grouped heading and its content are expanded automatically.")
    file_name: FileName

    @model_validator(mode="after")
    def check_budget(self):
        tables = [e.table for e in self.document_elements if e.table]
        cells = sum(len(t.table_headers) * (1 + len(t.table_rows)) for t in tables)
        if cells > 20000 or any(len(t.table_headers) > 63 for t in tables):
            raise ValueError("Word documents support up to 20000 cells and 63 columns per table.")
        if sum(e.image is not None for e in self.document_elements) > 24:
            raise ValueError("Use up to 24 inline images per document.")
        return self

    @field_validator("document_elements", mode="before")
    @classmethod
    def expand_grouped_elements(cls, elements):
        """Split grouped content before validating each individual DocumentElement."""
        if not isinstance(elements, list):
            return elements
        expanded = []
        for item in elements:
            if not isinstance(item, dict):
                expanded.append(item)
                continue
            fields = [key for key, value in item.items() if key in ELEMENT_FIELDS.values() and value is not None]
            if len(fields) < 2:
                expanded.append(item)
                continue
            declared = item.get("type")
            if declared is not None and (not isinstance(declared, str) or ELEMENT_FIELDS.get(declared) not in fields):
                raise ValueError(f"Declared type must match one of the grouped fields {fields}.")
            # Some clients alphabetize keys. Headings always introduce the section.
            fields.sort(key=lambda field: field != "header")
            expanded.extend({field: item[field]} for field in fields)
        return expanded

class EditDocxRequest(OfficeOutput):
    file_id: str = Field(pattern=r"^[a-zA-Z0-9_-]+$", description="Original DOCX file ID.")
    file_name: str = Field(pattern=r"^[^/\\]+\.[dD][oO][cC][xX]$", description="Original filename including .docx.")
    edits: list[WordEdit] = Field(min_length=1, description="Apply in order using original indices. All edits must succeed before upload.")


class FullContextDocxRequest(BaseModel):
    file_id: str = Field(pattern=r"^[a-zA-Z0-9_-]+$", description=ARGUMENT_DESCRIPTIONS["full_context_docx"]["file_id"])
    file_name: str = Field(description=ARGUMENT_DESCRIPTIONS["full_context_docx"]["file_name"])

class ReviewDocxRequest(BaseModel):
    file_id: str = Field(pattern=r"^[a-zA-Z0-9_-]+$", description=ARGUMENT_DESCRIPTIONS["review_docx"]["file_id"])
    review_comments: List[ReviewComment] = Field(description=ARGUMENT_DESCRIPTIONS["review_docx"]["review_comments"])
    file_name: str = Field(description=ARGUMENT_DESCRIPTIONS["review_docx"]["file_name"])

logger.info("=> Pydantic endpoint models loaded successfully.")
