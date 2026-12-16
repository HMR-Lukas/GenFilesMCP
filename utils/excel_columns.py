"""Column semantics shared by request validation, XLSX generation and verification."""
from datetime import date
import re
from typing import Literal

from pydantic import BaseModel, Field, model_validator


class FormulaCell(BaseModel, extra="forbid"):
    formula: str = Field(min_length=1, max_length=400, description="Numeric expression, e.g. [Quantity]*[Price] or SUM(A2:A5).")


class ExcelColumn(BaseModel, extra="forbid"):
    highlight: Literal["data_bar", "color_scale", "negative"] | None = None
    choices: list[str] | None = Field(None, min_length=1, max_length=50,
                                     description="Literal text options for a dropdown.")
    formula: str | None = Field(None, min_length=1, max_length=400,
                                description="Numeric expression for all rows, e.g. ROUND([Qty]*[Price],2). Supply null in the rows.")
    total: Literal["sum", "average", "min", "max", "count"] | None = None
    type: Literal["general", "text", "integer", "number", "currency", "percent", "date"] = "general"
    currency: Literal["EUR", "USD", "GBP", "CHF"] | None = None
    decimals: int | None = Field(None, ge=0, le=6)
    width: int | None = Field(None, ge=8, le=100)
    align: Literal["left", "center", "right"] | None = None

    @model_validator(mode="after")
    def check_options(self):
        if self.highlight and self.type in ("text", "date"):
            raise ValueError("Conditional highlighting requires a numeric column.")
        if self.choices:
            if self.type not in ("text", "general") or self.formula or self.highlight:
                raise ValueError("Dropdowns require a text or general input column.")
            if (len(",".join(self.choices)) > 253 or len(set(self.choices)) != len(self.choices)
                    or any(not item.strip() or re.search(r'[,;"\x00-\x1f\ufffe\uffff]', item) for item in self.choices)):
                raise ValueError("Use unique short dropdown labels without commas, semicolons or quotes.")
        if self.type in ("text", "date") and (self.formula or self.total):
            raise ValueError("Formulas and totals require numeric or general columns.")
        if self.currency and self.type != "currency":
            raise ValueError("Only currency columns accept a currency code.")
        if self.decimals is not None and self.type not in ("number", "currency", "percent"):
            raise ValueError("Decimals require a number, currency or percent column.")
        return self

    @property
    def precision(self):
        return self.decimals if self.decimals is not None else (1 if self.type == "percent" else 2)

    @property
    def symbol(self):
        return {"EUR": "€", "USD": "$", "GBP": "£", "CHF": "CHF"}[self.currency or "EUR"]

    @property
    def format_code(self):
        fixed = {"general": "General", "text": "@", "integer": "#,##0", "date": "dd.mm.yyyy"}
        if self.type in fixed:
            return fixed[self.type]
        fraction = "." + "0" * self.precision if self.precision else ""
        if self.type == "percent":
            return "0" + fraction + "%"
        suffix = f' "{self.symbol}"' if self.type == "currency" else ""
        return "#,##0" + fraction + suffix

    def convert(self, value):
        if self.choices and value is not None and value not in self.choices:
            raise ValueError("Value is not a dropdown option.")
        if value is None or self.type == "general":
            return value
        if self.type == "date":
            if isinstance(value, str) and re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", value):
                parsed = date.fromisoformat(value)
                if parsed.year >= 1900:
                    return parsed
            raise ValueError("Expected YYYY-MM-DD from 1900 onwards.")
        if self.type == "text":
            if not isinstance(value, str):
                raise ValueError("Expected literal text.")
        elif self.type == "integer":
            if type(value) is not int:
                raise ValueError("Expected an integer.")
        elif type(value) not in (int, float):
            raise ValueError("Expected a numeric value.")
        return value

    def display(self, value):
        if value is None:
            return ""
        if self.type == "percent":
            return f"{value:.{self.precision}%}"
        if self.type == "integer":
            return f"{value:,}"
        if self.type in ("number", "currency"):
            suffix = " " + self.symbol if self.type == "currency" else ""
            return f"{value:,.{self.precision}f}" + suffix
        return str(value)
