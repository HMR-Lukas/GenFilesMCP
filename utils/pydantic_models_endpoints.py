from typing import List, Literal, Annotated
from pydantic import Field, BaseModel, field_validator, model_validator, FiniteFloat
from utils.word_design import WordLayout
from utils.excel_design import ExcelLayout
from utils.excel_columns import ExcelColumn, FormulaCell
from openpyxl.utils import get_column_letter, coordinate_to_tuple
from utils.excel_layout import Anchor, CellStyle, Highlight, Section
import re
from utils.argument_descriptions import ARGUMENT_DESCRIPTIONS
from utils.logger import get_logger
from utils.powerpoint_story import Story
from utils.powerpoint_models import PowerPointLayout, Slide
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
Cell = CellText | bool | int | FiniteFloat | FormulaCell | None
INVALID_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


class GeneratePowerPointRequest(OfficeOutput, extra="forbid"):
    story: Story | None = Field(None, description="Optional narrative brief from plan_powerpoint_story. Use quality_check for pacing and review.")
    repair_layout: bool = Field(True, description="With quality_check, try a verified layout repair before upload.")
    layout: PowerPointLayout = Field(default_factory=PowerPointLayout)
    file_name: FileName
    slides: list[Slide] = Field(min_length=1, max_length=100)


class ExcelBlock(BaseModel, extra="forbid"):
    start: Anchor = "A1"
    total_label: str | None = Field(None, min_length=1, max_length=100)
    title: str | None = Field(None, min_length=1, max_length=150)
    table_name: str | None = Field(None, pattern=r"^[A-Za-z_][A-Za-z0-9_]{0,99}$",
                                   description="Set to create a native Excel table with filter buttons.")
    columns: dict[str, ExcelColumn] = Field(default_factory=dict, max_length=256,
                                            description="Optional settings keyed by exact header text.")
    headers: list[CellText] = Field(min_length=1, max_length=256)
    rows: list[list[Cell]] = Field(max_length=10000)

    @property
    def first_col(self):
        return coordinate_to_tuple(self.start.upper())[1]

    @property
    def top(self):
        return coordinate_to_tuple(self.start.upper())[0]

    @property
    def header_row(self):
        return self.top + bool(self.title)

    @property
    def max_row(self):
        return self.header_row + len(self.rows) + self.has_totals

    @property
    def max_column(self):
        return self.first_col + len(self.headers) - 1

    @property
    def data_ref(self):
        return f"{get_column_letter(self.first_col)}{self.header_row}:{get_column_letter(self.max_column)}{self.header_row + len(self.rows)}"

    @property
    def has_totals(self):
        return any(c.total for c in self.columns.values())

    @property
    def table_ref(self):
        return f"{get_column_letter(self.first_col)}{self.header_row}:{get_column_letter(self.max_column)}{self.header_row + len(self.rows) + self.has_totals}"

    @property
    def total_row(self):
        values = [None] * len(self.headers)
        if self.total_label:
            values[0] = self.total_label
        return values

    @model_validator(mode="after")
    def check_rows(self):
        label = getattr(self, "name", self.table_name)
        if self.max_column > 256 or self.max_row > 10003:
            raise ValueError("Place tables within A1:IV10003.")
        if any(len(row) != len(self.headers) for row in self.rows):
            raise ValueError("Each row must match the number of headers.")
        if self.title and (not self.title.strip() or INVALID_XML.search(self.title)):
            raise ValueError("Invalid sheet title.")
        if self.table_name:
            if re.fullmatch(r"(?:[a-z]{1,3}[0-9]+|r[0-9]*c[0-9]*|r|c)", self.table_name, re.I):
                raise ValueError("Table names cannot be cell references.")
            if not self.rows or any(not h.strip() or len(h) > 255 for h in self.headers):
                raise ValueError("Native tables require data rows and headings of 1 to 255 characters.")
        if self.columns or self.table_name:
            if len({h.strip().casefold() for h in self.headers}) != len(self.headers):
                raise ValueError("Provide unique column headings.")
            if self.columns.keys() - set(self.headers):
                raise ValueError("Column settings must match header names exactly.")
        if not self.rows and any(c.formula or c.total for c in self.columns.values()):
            raise ValueError("Calculated columns and totals require data rows.")
        first = self.columns.get(self.headers[0])
        if self.total_label and (INVALID_XML.search(self.total_label) or not self.has_totals or (first and first.total)):
            raise ValueError("A total label requires totals and an unused first total cell.")
        for row, values in enumerate([self.headers, *self.rows], self.header_row):
            for col, value in enumerate(values, 1):
                setting = self.columns.get(self.headers[col-1])
                if row > self.header_row and setting and setting.formula and value is not None:
                    raise ValueError(f"Use null in calculated column at {label}!{get_column_letter(self.first_col+col-1)}{row}.")
                if isinstance(value, FormulaCell):
                    if setting and setting.choices:
                        raise ValueError("Dropdown cells cannot contain formulas.")
                    continue
                if row > self.header_row and setting:
                    try:
                        setting.convert(value)
                    except ValueError as exc:
                        raise ValueError(f"{label}!{get_column_letter(self.first_col+col-1)}{row}: {exc}") from exc
                if isinstance(value, str) and INVALID_XML.search(value):
                    raise ValueError(f"Invalid XML character at {label}!{get_column_letter(self.first_col+col-1)}{row}.")
                if type(value) is int and abs(value) >= 10**15:
                    raise ValueError(f"Use text for long integers at {label}!{get_column_letter(self.first_col+col-1)}{row}.")
        return self


class ExtraTable(ExcelBlock):
    start: Anchor
    table_name: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_]{0,99}$")


class Sheet(ExcelBlock):
    name: str = Field(min_length=1, max_length=31, pattern=r"^[^\\/*?:\[\]\x00-\x1f]+$")
    tables: list[ExtraTable] = Field(default_factory=list, max_length=15)
    sections: list[Section] = Field(default_factory=list, max_length=50)
    styles: list[CellStyle] = Field(default_factory=list, max_length=100)
    rules: list[Highlight] = Field(default_factory=list, max_length=50)

    @property
    def blocks(self):
        return (self, *self.tables)

    @property
    def dimensions(self):
        return (max([b.max_row for b in self.blocks] + [s.bounds[3] for s in self.sections]),
                max([b.max_column for b in self.blocks] + [s.bounds[2] for s in self.sections]))

    @model_validator(mode="after")
    def check_layout(self):
        if not self.name.strip() or self.name.startswith("'") or self.name.endswith("'") or INVALID_XML.search(self.name):
            raise ValueError("Invalid worksheet name.")
        regions = [(b.first_col, b.top, b.max_column, b.max_row) for b in self.blocks]
        regions.extend(s.bounds for s in self.sections)
        for i, (a, b, c, d) in enumerate(regions):
            if any(x <= c and y <= d and end >= a and stop >= b for x, y, end, stop in regions[:i]):
                raise ValueError(f"Overlapping table or section at {self.name}!{get_column_letter(a)}{b}.")
        rows, cols = self.dimensions
        if rows*cols > 100000:
            raise ValueError("Worksheet layout exceeds 100000 cells including gaps.")
        cost = 0
        for item in [*self.styles, *self.rules]:
            a, b, c, d = item.bounds
            if c > cols or d > rows:
                raise ValueError(f"Range {item.range} exceeds the layout of {self.name}.")
            cost += (c-a+1)*(d-b+1)
        if cost > 200000:
            raise ValueError("Reduce overlapping styles and conditional rules to 200000 cell applications.")
        return self


class DashboardMetric(BaseModel, extra="forbid"):
    label: str = Field(min_length=1, max_length=36)
    column: CellText
    aggregate: Literal["sum", "average", "count", "min", "max"] = "sum"


class DashboardChart(BaseModel, extra="forbid"):
    type: Literal["bar", "column", "line", "pie"]
    title: str = Field(min_length=1, max_length=64)
    category: CellText
    series: list[CellText] = Field(min_length=1, max_length=4)


class ExcelDashboard(BaseModel, extra="forbid"):
    name: str = Field("Dashboard", min_length=1, max_length=31)
    title: str = Field(min_length=1, max_length=80)
    source_sheet: str = Field(min_length=1, max_length=31)
    metrics: list[DashboardMetric] = Field(default_factory=list, max_length=4)
    charts: list[DashboardChart] = Field(min_length=1, max_length=2)


class GenerateExcelRequest(OfficeOutput, extra="forbid"):
    dashboard: ExcelDashboard | None = None
    layout: ExcelLayout = Field(default_factory=ExcelLayout)
    file_name: FileName
    sheets: list[Sheet] = Field(min_length=1, max_length=32)

    @model_validator(mode="after")
    def check_workbook(self):
        if len({s.name.casefold() for s in self.sheets}) != len(self.sheets):
            raise ValueError("Worksheet names must be unique.")
        tables = [b.table_name.casefold() for s in self.sheets for b in s.blocks if b.table_name]
        if len(set(tables)) != len(tables):
            raise ValueError("Table names must be unique across the workbook.")
        extra = 0
        if self.dashboard:
            if len(self.sheets) == 32 or self.dashboard.name.casefold() in {s.name.casefold() for s in self.sheets}:
                raise ValueError("Reserve a unique sheet name and one sheet slot for the dashboard.")
            extra = max(1, 3 * len(self.dashboard.metrics))
        if sum(rows*cols for rows, cols in (s.dimensions for s in self.sheets)) + extra > 100000:
            raise ValueError("A workbook can contain at most 100000 cells.")
        return self


class AnalyzeExcelRequest(BaseModel, extra="forbid"):
    file_id: str = Field(pattern=r"^[a-zA-Z0-9_-]+$")
    sheet: str = Field(min_length=1, max_length=31)
    range: str = Field(max_length=24, description="A1 rectangle including headers but excluding totals.")
    column: CellText
    group_by: CellText | None = None
    by_month: bool = False
    filters: dict[str, CellText | bool | int | FiniteFloat | None] = Field(default_factory=dict, max_length=8)


class ExcelChange(BaseModel, extra="forbid"):
    sheet: str = Field(min_length=1, max_length=31)
    range: str = Field(min_length=1, max_length=24, description="A single cell or A1 rectangle.")
    values: list[list[Cell]] | None = Field(None, min_length=1, max_length=1000,
                                          description="Rectangular replacement. Null cells clear values.")
    copy_style_from: str | None = Field(None, max_length=12, description="Single cell on this sheet.")

    @model_validator(mode="after")
    def check_change(self):
        if self.values is None and not self.copy_style_from:
            raise ValueError("Supply values or copy_style_from.")
        return self


class AppendExcelRows(BaseModel, extra="forbid"):
    sheet: str = Field(min_length=1, max_length=31)
    table_name: str = Field(min_length=1, max_length=255)
    rows: list[list[Cell]] = Field(min_length=1, max_length=1000,
                                  description="Full rows in table order. Use null for calculated columns.")


class EditExcelRequest(BaseModel, extra="forbid"):
    quality_check: bool = Field(False, description="Check the approved copy during save and include a PNG preview. No automatic changes.")
    file_id: str = Field(pattern=r"^[a-zA-Z0-9_-]+$")
    file_name: FileName = Field(description="Original XLSX filename. Keep this unchanged when saving a copy.")
    expected_version: str = Field(pattern="^[a-f0-9]{64}$", description="Original source_version from inspect_xlsx, including when applying a preview.")
    changes: list[ExcelChange] = Field(default_factory=list, max_length=100)
    append_rows: AppendExcelRows | None = None
    preview_only: bool = True
    preview_id: str | None = Field(None, pattern="^[a-f0-9]{64}$")
    output_name: FileName | None = Field(None, description="Optional copy name. May be chosen after preview.")

    @field_validator("file_name")
    @classmethod
    def normalize_excel_source(cls, value):
        if "." not in value and len(value) <= 145:
            return value + ".xlsx"
        return value

    @field_validator("output_name")
    @classmethod
    def normalize_excel_output(cls, value):
        if value and value.lower().endswith(".xlsx"):
            value = value[:-5]
        if value is not None and not value.strip():
            raise ValueError("Provide a nonempty copy name.")
        return value

    @model_validator(mode="after")
    def validate_request(self):
        if bool(self.changes) == bool(self.append_rows):
            raise ValueError("Provide either changes or append_rows.")
        if not self.file_name.lower().endswith(".xlsx"):
            raise ValueError("Provide the original .xlsx filename.")
        if not self.preview_only and not self.preview_id:
            raise ValueError("Apply requires a preview_id.")
        return self


class GenerateMarkdownRequest(BaseModel, extra="forbid"):
    file_name: FileName
    content: str = Field(min_length=1, max_length=1000000)


class DocxBodyElements(OfficeOutput, extra='forbid'):
    repair_layout: bool = Field(True, description="With quality_check, try a verified pagination improvement for new report documents.")
    include_cover: bool | None = Field(None, description="False suppresses all cover metadata. True creates a separate cover. Omit for legacy metadata behavior.")
    document_cover: Cover | None = Field(default_factory=Cover, description="Optional. Omit unless a cover or title block is requested.")
    layout: WordLayout = Field(default_factory=lambda: WordLayout(preset="report"), description="Optional page, typography, branding, header/footer and contents settings.")
    columns_body: Literal[1, 2] | None = Field(None, description="Flowing newspaper columns. For a picture beside text, use text_image with one column.")
    document_elements: List[DocumentElement] = Field(max_length=1000, description="Ordered document elements. Prefer separate entries for header, paragraph, list_item, table, chart, image, text_image and equation. A grouped heading and its content are expanded automatically.")
    file_name: FileName

    @field_validator("layout", mode="before")
    @classmethod
    def default_report(cls, value):
        if isinstance(value, dict) and not (value.get("template_name") or value.get("template_file_id")):
            return {"preset": "report", **value}
        return value

    @model_validator(mode="after")
    def check_budget(self):
        tables = [e.table for e in self.document_elements if e.table]
        cells = sum(len(t.table_headers) * (1 + len(t.table_rows)) for t in tables)
        if cells > 20000 or any(len(t.table_headers) > 63 for t in tables):
            raise ValueError("Word documents support up to 20000 cells and 63 columns per table.")
        if sum(e.chart is not None for e in self.document_elements) > 12:
            raise ValueError("Use up to 12 charts per document.")
        if sum(e.image is not None or e.text_image is not None for e in self.document_elements) > 24:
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

class FillTemplateRequest(OfficeOutput, extra="forbid"):
    template_name: str | None = Field(None, max_length=100, description="Exact saved DOCX name.")
    template_file_id: str | None = Field(None, pattern=r"^[a-zA-Z0-9_-]+$")
    file_name: FileName = "Filled"
    inspect_only: bool = Field(False, description="List placeholders without publishing.")
    expected_version: str | None = Field(None, pattern="^[a-f0-9]{64}$")
    values: dict[str, str] = Field(default_factory=dict, description="Literal field text by exact name, e.g. kunde.name.")
    records: dict[str, list[dict[str, str]]] = Field(default_factory=dict, description="Rows keyed by group name, e.g. positionen.")

    @model_validator(mode="after")
    def check_reference(self):
        if bool(self.template_name) == bool(self.template_file_id):
            raise ValueError("Provide one saved DOCX template_name or template_file_id.")
        if self.template_name and not self.template_name.lower().endswith(".docx"):
            raise ValueError("Placeholders require a DOCX template.")
        return self


class TableEdit(BaseModel, extra="forbid"):
    action: Literal["insert_row", "delete_row", "insert_column", "delete_column",
                    "merge_cells", "split_cell", "repair_page_breaks"]
    table: int = Field(ge=0, description="Original zero-based top-level table index.")
    row: int | None = Field(None, ge=0, description="Zero-based row, header is 0. Insert before this position or at row count to append.")
    column: int | None = Field(None, ge=0, description="Zero-based column. Insert before this position or at column count to append.")
    end_column: int | None = Field(None, ge=0, description="Last column for a horizontal merge, inclusive.")
    end_row: int | None = Field(None, ge=0, description="Last row for a vertical merge, inclusive.")
    values: list[str] | None = Field(None, max_length=20000, description="One text per new cell. Include the header for a new column. Omit for empty cells.")

    @model_validator(mode="after")
    def check_fields(self):
        required = {"insert_row": {"row"}, "delete_row": {"row"},
                    "insert_column": {"column"}, "delete_column": {"column"},
                    "merge_cells": {"row", "column", "end_column"},
                    "split_cell": {"row", "column"}, "repair_page_breaks": set()}[self.action]
        if self.action == "merge_cells" and self.end_row is not None:
            required = {"row", "column", "end_row"}
        provided = {k for k in ("row", "column", "end_column", "end_row") if getattr(self, k) is not None}
        if provided != required or (self.values is not None and not self.action.startswith("insert_")):
            raise ValueError(f"{self.action} needs table and coordinates {sorted(required)}. Only insertions accept values.")
        return self


class EditDocxRequest(OfficeOutput, extra="forbid"):
    track_changes: bool = Field(False, description="Create native Word revisions for text edits and paragraph insertions.")
    revision_author: str = Field("GenFiles", min_length=1, max_length=80)
    preview_only: bool = Field(False, description="Show a verified before/after diff without publishing the edited document.")
    expected_version: str | None = Field(None, pattern="^[a-f0-9]{64}$", description="Copy source_version from list_docx_elements to reject stale input.")
    preview_id: str | None = Field(None, pattern="^[a-f0-9]{64}$", description="Apply only the exact file and operations from a prior preview.")
    table_edit: TableEdit | None = Field(None, description="One structural change instead of edits. Read fresh indices after each change.")
    file_id: str = Field(pattern=r"^[a-zA-Z0-9_-]+$", description="Original DOCX file ID.")
    file_name: str = Field(pattern=r"^[^/\\]+\.[dD][oO][cC][xX]$", description="Original filename including .docx.")
    edits: list[WordEdit] = Field(default_factory=list, max_length=500, description="Apply in order using original indices. All edits must succeed before upload.")

    @model_validator(mode="after")
    def check_operations(self):
        if self.track_changes and (self.table_edit or any(e.action == "format" for e in self.edits)):
            raise ValueError("Track Changes supports plain text edits and paragraph insertions only.")
        if bool(self.edits) == bool(self.table_edit):
            raise ValueError("Provide either edits or one table_edit.")
        return self


class FullContextDocxRequest(BaseModel):
    file_id: str = Field(pattern=r"^[a-zA-Z0-9_-]+$", description=ARGUMENT_DESCRIPTIONS["full_context_docx"]["file_id"])
    file_name: str = Field(description=ARGUMENT_DESCRIPTIONS["full_context_docx"]["file_name"])

class ReviewDocxRequest(BaseModel):
    file_id: str = Field(pattern=r"^[a-zA-Z0-9_-]+$", description=ARGUMENT_DESCRIPTIONS["review_docx"]["file_id"])
    review_comments: List[ReviewComment] = Field(description=ARGUMENT_DESCRIPTIONS["review_docx"]["review_comments"])
    file_name: str = Field(description=ARGUMENT_DESCRIPTIONS["review_docx"]["file_name"])

logger.info("=> Pydantic endpoint models loaded successfully.")
