from typing import List, Literal
from pydantic import Field, BaseModel, field_validator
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
    output_format: OutputFormat = Field(
        default="original", description="Return the editable Office file, only a PDF, or both download links."
    )


class GeneratePowerPointRequest(OfficeOutput):
    python_script: str = Field(description=ARGUMENT_DESCRIPTIONS["common_args"]["python_script"])
    file_name: str = Field(description=ARGUMENT_DESCRIPTIONS["common_args"]["file_name"])

class GenerateExcelRequest(OfficeOutput):
    python_script: str = Field(description=ARGUMENT_DESCRIPTIONS["common_args"]["python_script"])
    file_name: str = Field(description=ARGUMENT_DESCRIPTIONS["common_args"]["file_name"])

class GenerateMarkdownRequest(BaseModel):
    python_script: str = Field(description=ARGUMENT_DESCRIPTIONS["common_args"]["python_script"])
    file_name: str = Field(description=ARGUMENT_DESCRIPTIONS["common_args"]["file_name"])
 
class DocxBodyElements(OfficeOutput):
    include_cover: bool | None = Field(None, description="False suppresses all cover metadata. True creates a separate cover. Omit for legacy metadata behavior.")
    document_cover: Cover | None = Field(default_factory=Cover, description="Optional. Omit unless a cover or title block is requested.")
    layout: WordLayout = Field(default_factory=WordLayout, description="Optional page, typography, branding, header/footer and contents settings.")
    columns_body: Literal[1, 2] | None = Field(None, description="Omit to inherit DOCX columns, otherwise defaults to one.")
    document_elements: List[DocumentElement] = Field(description="Ordered document elements. Prefer separate entries for header, paragraph, list_item, table, image and equation. A grouped heading and its content are expanded automatically.")
    file_name: str = Field(description=ARGUMENT_DESCRIPTIONS["common_args"]["file_name"])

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
    file_id: str = Field(description=ARGUMENT_DESCRIPTIONS["full_context_docx"]["file_id"])
    file_name: str = Field(description=ARGUMENT_DESCRIPTIONS["full_context_docx"]["file_name"])

class ReviewDocxRequest(BaseModel):
    file_id: str = Field(description=ARGUMENT_DESCRIPTIONS["review_docx"]["file_id"])
    review_comments: List[ReviewComment] = Field(description=ARGUMENT_DESCRIPTIONS["review_docx"]["review_comments"])
    file_name: str = Field(description=ARGUMENT_DESCRIPTIONS["review_docx"]["file_name"])

logger.info("=> Pydantic endpoint models loaded successfully.")
