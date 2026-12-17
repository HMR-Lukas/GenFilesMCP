"""Compile allowlisted expressions to local Excel references without evaluating caller code."""
from graphlib import CycleError, TopologicalSorter
import re

from openpyxl.utils import get_column_letter, quote_sheetname, range_boundaries

from utils.excel_columns import FormulaCell
from utils.excel_read import ExcelError

TOTALS = {"sum": 109, "average": 101, "min": 105, "max": 104, "count": 102}
# Argument counts. Range positions and additional constraints are checked separately.
ARITY = {
    "SUM": (1, 1), "COUNT": (1, 1), "AVERAGE": (1, 1), "MIN": (1, 1), "MAX": (1, 1),
    "SUBTOTAL": (2, 2), "ROUND": (2, 2), "IF": (3, 3), "IFERROR": (2, 2),
    "SUMIF": (2, 3), "AVERAGEIF": (2, 3), "COUNTIF": (2, 2),
    "SUMIFS": (3, 79), "AVERAGEIFS": (3, 79), "COUNTIFS": (2, 80),
    "AND": (1, 80), "OR": (1, 80), "NOT": (1, 1),
    "YEAR": (1, 1), "MONTH": (1, 1), "DAY": (1, 1), "TODAY": (0, 0), "DATE": (3, 3),
    "VLOOKUP": (4, 4), "XLOOKUP": (3, 5), "INDEX": (2, 3), "MATCH": (3, 3),
    "ISTEXT": (1, 1), "SUBSTITUTE": (3, 3),
    "RUNNING_SUM": (1, 1), "PERCENT_CHANGE": (2, 2),
}
HINTS = {"SUMME": "SUM", "SUMMEWENN": "SUMIF", "SUMMEWENNS": "SUMIFS",
         "WENN": "IF", "WENNFEHLER": "IFERROR", "SVERWEIS": "VLOOKUP",
         "XVERWEIS": "XLOOKUP", "JAHR": "YEAR", "MONAT": "MONTH", "HEUTE": "TODAY"}
TOKEN = re.compile(
    r'(?P<string>"(?:[^"\x00-\x1f]|"")*")|'
    r"(?P<column>\[[^\[\]\r\n]+\])|"
    r"(?P<ref>(?:(?:'(?:[^']|'')+'|[\w.]+)!)?\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}(?::\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6})?)|"
    r"(?P<number>[0-9]+(?:\.[0-9]+)?)|(?P<bool>TRUE|FALSE)\b|"
    r"(?P<func>" + "|".join(ARITY) + r"|_xlfn\.XLOOKUP)\b|"
    r"(?P<op><>|<=|>=|[-+*/(),=<>&%])", re.I)


class Expression:
    def __init__(self, source, sheets, spec, row, budget, block=None):
        self.block = block or spec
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
                hint = "Use English function names, commas and local A1 references."
                if token.upper() in HINTS:
                    hint = f"Use {HINTS[token.upper()]} with commas."
                elif token == ";":
                    hint = "Separate arguments with commas instead of semicolons."
                raise ExcelError(f"Unsupported token {token!r} at position {length-len(text)+1}. "
                                 f"{hint}")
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
            if not hasattr(self.block, "headers") or self.block.headers.count(name) != 1:
                raise ExcelError(f"Unknown or ambiguous column [{name}]. Use one exact header.")
            address = get_column_letter(self.block.headers.index(name)+self.block.first_col) + str(self.row)
        else:
            name, sep, address = token.rpartition("!")
            if sep:
                if name.startswith("'"):
                    name = name[1:-1].replace("''", "'")
                if name not in self.sheets:
                    raise ExcelError(f"Unknown sheet {name!r}. Check spelling and quote names with spaces.")
                target = self.sheets[name]
                prefix = quote_sheetname(name) + "!"
            address = address.upper()
        if ":" in address and not allow_range:
            raise ExcelError("Use a range inside an aggregation or lookup function.")
        x, y, right, bottom = range_boundaries(address)
        blocks = getattr(target, "blocks", (target,))
        if not any(getattr(block, "first_col", 1) <= x <= right <= block.max_column
                   and block.header_row < y <= bottom <= block.max_row for block in blocks):
            raise ExcelError(f"Reference {target.name}!{address} outside worksheet data. "
                             "Select data or totals within one table.")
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
        if kind in ("number", "string"):
            return token
        if kind == "bool":
            return token.upper()
        if token in ("+", "-"):
            return token + self.atom()
        if token == "(":
            result = self.expression()
            self.take(")")
            return "(" + result + ")"
        if kind != "func":
            raise ExcelError("Expected a value, function or local cell reference.")
        function = token.upper().removeprefix("_XLFN.")
        self.take("(")
        args, shapes = [], {}
        while self.peek() != ")":
            pos = len(args)
            if function == "RUNNING_SUM":
                if not self.tokens or self.tokens[-1][0] != "column" or pos:
                    raise ExcelError("Use RUNNING_SUM([Column]) in a generated data row.")
                name = self.tokens.pop()[1][1:-1]
                if not hasattr(self.block, "headers") or self.block.headers.count(name) != 1:
                    raise ExcelError("Choose a unique source column for RUNNING_SUM.")
                col = get_column_letter(self.block.headers.index(name)+self.block.first_col)
                ref = f"${col}${self.block.header_row+1}:{col}{self.row}"
                args.append(self.reference("ref", ref, True))
            elif self.range_arg(function, pos):
                if not self.tokens or self.tokens[-1][0] not in ("ref", "column"):
                    raise ExcelError(f"{function} argument {pos+1} requires an A1 range.")
                ref = self.reference(*self.tokens.pop(), True)
                x, y, right, bottom = range_boundaries(ref.rpartition("!")[2])
                shapes[pos] = bottom-y+1, right-x+1
                args.append(ref)
            else:
                args.append(self.expression())
            if self.peek() != ",":
                break
            self.tokens.pop()
            if self.peek() == ")":
                raise ExcelError(f"Missing argument in {function}.")
        self.take(")")
        return self.call(function, args, shapes)

    @staticmethod
    def range_arg(function, pos):
        if function in ("SUM", "COUNT", "AVERAGE", "MIN", "MAX", "INDEX"):
            return pos == 0
        if function in ("SUBTOTAL", "MATCH", "VLOOKUP"):
            return pos == 1
        if function == "XLOOKUP":
            return pos in (1, 2)
        if function in ("SUMIFS", "AVERAGEIFS"):
            return pos == 0 or pos % 2 == 1
        return function in ("SUMIF", "COUNTIF", "AVERAGEIF", "COUNTIFS") and pos % 2 == 0

    def call(self, function, args, shapes):
        low, high = ARITY[function]
        if not low <= len(args) <= high:
            expected = str(low) if low == high else f"{low} to {high}"
            raise ExcelError(f"{function} expects {expected} arguments. Received {len(args)}.")
        criteria_start = 0 if function == "COUNTIFS" else 1
        if function.endswith("IFS") and (len(args) - criteria_start) % 2:
            raise ExcelError(f"{function} requires complete range, criterion pairs.")
        if len(set(shapes.values())) > 1:
            raise ExcelError(f"Use equally sized ranges in {function}.")
        if function == "SUBTOTAL" and args[0] not in ("101", "102", "104", "105", "109"):
            raise ExcelError("Use SUBTOTAL with 101, 102, 104, 105 or 109.")
        if function == "SUBSTITUTE" and tuple(args[1:]) not in (
                ('"~"', '"~~"'), ('"*"', '"~*"'), ('"?"', '"~?"')):
            raise ExcelError("SUBSTITUTE is limited to escaping wildcard characters in lookup keys.")
        if function == "PERCENT_CHANGE":
            return f"(({args[0]})/({args[1]})-1)"
        if function == "RUNNING_SUM":
            function = "SUM"
        if function == "VLOOKUP":
            if args[3] not in ("0", "FALSE"):
                raise ExcelError("Use VLOOKUP(key,range,column,FALSE) for an exact match.")
            if not args[2].isdigit() or not 1 <= int(args[2]) <= shapes[1][1]:
                raise ExcelError("VLOOKUP needs a column number inside the lookup range.")
        if function in ("MATCH", "XLOOKUP") and min(shapes[1]) != 1:
            raise ExcelError(f"{function} requires a single row or column for lookup.")
        if function == "MATCH" and args[2] != "0":
            raise ExcelError("Use MATCH(key,range,0) for an exact match.")
        if function == "INDEX" and len(args) == 2 and min(shapes[0]) != 1:
            raise ExcelError("Use INDEX(range,row,column) for a two-dimensional range.")
        if function == "XLOOKUP":
            if len(args) == 5 and args[4] != "0":
                raise ExcelError("XLOOKUP only supports exact match mode 0.")
            # Calc 7 cannot evaluate XLOOKUP. Keep the equivalent expression live in Excel.
            key = args[0]
            # MATCH interprets wildcards even in mode 0. Escape text without coercing numbers.
            literal = TOKEN.fullmatch(key)
            if literal and literal.lastgroup == "string":
                key = key.replace("~", "~~").replace("*", "~*").replace("?", "~?")
            elif literal and literal.lastgroup == "ref":
                self.budget[0] -= 2
                if self.budget[0] < 0:
                    raise ExcelError("Formula references exceed the workbook budget.")
                escaped = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({key},"~","~~"),"*","~*"),"?","~?")'
                key = f"IF(ISTEXT({key}),{escaped},{key})"
            elif not literal or literal.lastgroup not in ("number", "bool"):
                raise ExcelError("Use a literal or single cell as the XLOOKUP key. Put calculations in a helper cell.")
            match = f"MATCH({key},{args[1]},0)"
            index = f"1,{match}" if shapes[1][0] == 1 else match
            result = f"INDEX({args[2]},{index})"
            return f"IFERROR({result},{args[3]})" if len(args) >= 4 else result
        return f"{function}({','.join(args)})"

    def expression(self):
        result = self.atom()
        while self.peek() in ("+", "-", "*", "/", "&", "=", "<>", "<=", ">=", "<", ">", "%"):
            op = self.tokens.pop()[1]
            result += op
            if op != "%":
                result += self.atom()
        return result

    def compile(self):
        result = self.expression()
        if self.tokens:
            raise ExcelError("Unexpected token in formula.")
        if len(result) > 400 or sum(1 for _ in TOKEN.finditer(result)) > 80:
            raise ExcelError("Expanded formula exceeds 400 characters or 80 tokens. Use helper cells.")
        return "=" + result


def compile_formulas(specs):
    sheets = {s.name: s for s in specs}
    formulas, graph = {}, {}
    budget = [500_000]
    for spec in specs:
        for block in spec.blocks:
            first = block.header_row + 1
            last = first + len(block.rows) - 1
            for col, header in enumerate(block.headers, 1):
                setting = block.columns.get(header)
                letter = get_column_letter(block.first_col+col-1)
                for row, values in enumerate(block.rows, first):
                    value = values[col-1]
                    source = value.formula if isinstance(value, FormulaCell) else setting.formula if setting else None
                    if source is None:
                        continue
                    if len(formulas) >= 25000:
                        raise ExcelError("Workbook exceeds 25000 calculated cells.")
                    key = spec.name, f"{letter}{row}"
                    try:
                        expr = Expression(source, sheets, spec, row, budget, block)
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
