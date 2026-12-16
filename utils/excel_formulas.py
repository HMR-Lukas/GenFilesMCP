"""Compile numeric expressions to local Excel references without evaluating caller code."""
from graphlib import CycleError, TopologicalSorter
import re

from openpyxl.utils import get_column_letter, quote_sheetname, range_boundaries

from utils.excel_columns import FormulaCell
from utils.excel_read import ExcelError

TOTALS = {"sum": 109, "average": 101, "min": 105, "max": 104, "count": 102}
TOKEN = re.compile(
    r"(?P<column>\[[^\[\]\r\n]+\])|"
    r"(?P<ref>(?:(?:'(?:[^']|'')+'|[\w.]+)!)?\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}(?::\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6})?)|"
    r"(?P<number>[0-9]+(?:\.[0-9]+)?)|(?P<func>SUBTOTAL|SUM|AVERAGE|MIN|MAX|IFERROR|IF|COUNT|ROUND)\b|"
    r"(?P<op><>|<=|>=|[-+*/(),=<>])", re.I)


class Expression:
    def __init__(self, source, sheets, spec, row, budget):
        self.spec, self.row, self.sheets = spec, row, sheets
        self.dependencies = set()
        self.budget = budget
        self.tokens = []
        text = source.strip().removeprefix("=").strip()
        length = len(text)
        while text:
            match = TOKEN.match(text)
            if not match:
                word = re.match(r"[A-Za-z_][A-Za-z_0-9.]{0,30}", text)
                token = word.group() if word else text[0]
                raise ExcelError(f"Unsupported token {token!r} at position {length-len(text)+1}. "
                                 "Use numeric results, English function names, commas and local A1 references.")
            if len(self.tokens) >= 80:
                raise ExcelError("Formula exceeds 80 tokens. Split it across cells.")
            self.tokens.append((match.lastgroup, match.group()))
            text = text[match.end():].lstrip()
        self.tokens.reverse()

    def peek(self):
        return self.tokens[-1][1] if self.tokens else ""

    def take(self, expected):
        if self.peek() != expected:
            raise ExcelError(f"Expected {expected} in formula.")
        self.tokens.pop()

    def reference(self, kind, token, allow_range):
        target = self.spec
        prefix = ""
        if kind == "column":
            name = token[1:-1]
            if not hasattr(target, "headers") or target.headers.count(name) != 1:
                raise ExcelError("Unknown or ambiguous column in formula.")
            address = get_column_letter(target.headers.index(name)+1) + str(self.row)
        else:
            name, sep, address = token.rpartition("!")
            if sep:
                if name.startswith("'"):
                    name = name[1:-1].replace("''", "'")
                if name not in self.sheets:
                    raise ExcelError("Unknown sheet in formula.")
                target = self.sheets[name]
                prefix = quote_sheetname(name) + "!"
            address = address.upper()
        if ":" in address and not allow_range:
            raise ExcelError("Ranges require SUM, AVERAGE, MIN or MAX.")
        x, y, right, bottom = range_boundaries(address)
        if not (x <= right <= target.max_column and target.header_row < y <= bottom <= target.max_row):
            raise ExcelError("Reference outside worksheet data.")
        self.budget[0] -= (right-x+1)*(bottom-y+1)
        if self.budget[0] < 0:
            raise ExcelError("Formula references exceed the workbook budget.")
        for col in range(x, right+1):
            for row in range(y, bottom+1):
                self.dependencies.add((target.name, f"{get_column_letter(col)}{row}"))
        return prefix + address

    def atom(self):
        if not self.tokens:
            raise ExcelError("Missing formula operand.")
        kind, token = self.tokens.pop()
        if kind in ("column", "ref"):
            return self.reference(kind, token, False)
        if kind == "number":
            return token
        if token in ("+", "-"):
            return token + self.atom()
        if token == "(":
            result = self.expression()
            self.take(")")
            return "(" + result + ")"
        if kind != "func":
            raise ExcelError("Expected a numeric expression.")
        function = token.upper()
        self.take("(")
        if function in ("SUM", "AVERAGE", "MIN", "MAX", "COUNT", "SUBTOTAL"):
            code = ""
            if function == "SUBTOTAL":
                if self.peek() not in ("101", "102", "104", "105", "109"):
                    raise ExcelError("Unsupported SUBTOTAL function number.")
                code = self.tokens.pop()[1] + ","
                self.take(",")
            if not self.tokens or self.tokens[-1][0] != "ref":
                raise ExcelError("Aggregation requires one A1 reference or range.")
            args = code + self.reference(*self.tokens.pop(), True)
        else:
            args = self.expression()
            if function == "IF":
                if self.peek() in ("=", "<>", "<", ">", "<=", ">="):
                    args += self.tokens.pop()[1] + self.expression()
                self.take(",")
                args += "," + self.expression()
            self.take(",")
            args += "," + self.expression()
        self.take(")")
        return f"{function}({args})"

    def expression(self):
        result = self.atom()
        while self.peek() in ("+", "-", "*", "/"):
            result += self.tokens.pop()[1] + self.atom()
        return result

    def compile(self):
        result = self.expression()
        if self.tokens:
            raise ExcelError("Unexpected token in formula.")
        return "=" + result


def compile_formulas(specs):
    sheets = {s.name: s for s in specs}
    formulas, graph = {}, {}
    budget = [500_000]
    for spec in specs:
        first = spec.header_row + 1
        last = first + len(spec.rows) - 1
        for col, header in enumerate(spec.headers, 1):
            setting = spec.columns.get(header)
            letter = get_column_letter(col)
            for row, values in enumerate(spec.rows, first):
                value = values[col-1]
                source = value.formula if isinstance(value, FormulaCell) else setting.formula if setting else None
                if source is None:
                    continue
                if len(formulas) >= 25000:
                    raise ExcelError("Workbook exceeds 25000 calculated cells.")
                key = spec.name, f"{letter}{row}"
                try:
                    expr = Expression(source, sheets, spec, row, budget)
                    formulas[key] = expr.compile()
                    graph[key] = expr.dependencies
                except ExcelError as exc:
                    raise ExcelError(f"{spec.name}!{key[1]}: {exc}") from exc
            if setting and setting.total:
                key = spec.name, f"{letter}{last+1}"
                formulas[key] = f"=SUBTOTAL({TOTALS[setting.total]},{letter}{first}:{letter}{last})"
                graph[key] = {(spec.name, f"{letter}{r}") for r in range(first, last+1)}
    if len(formulas) > 25000:
        raise ExcelError("Workbook exceeds 25000 calculated cells.")
    check_cycles(graph)
    return formulas


def check_cycles(graph):
    try:
        TopologicalSorter({k: [d for d in deps if d in graph] for k, deps in graph.items()}).prepare()
    except CycleError as exc:
        name, address = exc.args[1][0]
        raise ExcelError(f"Circular reference at {name}!{address}.") from exc
