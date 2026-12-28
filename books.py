"""Typed values, range validation and direct .numbers transformations."""

import math
import re
from datetime import datetime, timedelta
from decimal import Decimal
from typing import Annotated, Literal

import numbers_parser as np
from pydantic import BaseModel, ConfigDict, Field

import numbers_decimal as nd
import workspace as w

MAX_CELLS = 150000
MAX_EDIT = 5000
ADDRESS = re.compile(r"([A-Za-z]{1,3})([1-9][0-9]{0,6})")
COLUMN = re.compile("[A-Za-z]{1,3}")
Color = Annotated[str, Field(pattern="^#[A-Fa-f0-9]{6}$")]


class Model(BaseModel):
    model_config = ConfigDict(extra="forbid", allow_inf_nan=False)


class DateValue(Model):
    date: str = Field(description="YYYY-MM-DD or local YYYY-MM-DDTHH:MM[:SS]")


class DecimalValue(Model):
    decimal: str = Field(
        max_length=80, pattern=r"^[+-]?[0-9]+(?:\.[0-9]+)?(?:[eE][+-]?[0-9]{1,4})?$"
    )


Scalar = str | int | float | bool | DateValue | DecimalValue | None
Matrix = list[list[Scalar]]


class NewTable(Model):
    sheet: str
    table: str
    values: Matrix
    header_rows: int = Field(default=1, ge=0, le=5)
    header_columns: int = Field(default=0, ge=0, le=5)
    accent: Color | None = "#225568"


class Style(Model):
    background: Color | None = None
    color: Color | None = None
    font: str | None = None
    size: float | None = Field(None, ge=5, le=100)
    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    strikethrough: bool | None = None
    wrap: bool | None = None
    horizontal: Literal["left", "center", "right", "auto", "justified"] | None = None
    vertical: Literal["top", "middle", "bottom"] | None = None
    format: (
        Literal[
            "number",
            "currency",
            "percentage",
            "datetime",
            "tickbox",
            "popup",
            "scientific",
            "rating",
            "fraction",
            "stepper",
            "slider",
            "duration",
        ]
        | None
    ) = None
    currency_code: str | None = Field(None, pattern="^[A-Z]{3}$")
    decimal_places: int | None = Field(None, ge=0, le=12)
    show_thousands_separator: bool | None = None
    date_time_format: str | None = None
    popup_values: list[str] | None = None
    minimum: float | None = None
    maximum: float | None = None
    increment: float | None = Field(None, gt=0)


def label(s):
    if not s or not s.strip() or s != s.strip() or len(s) > 128 or any(ord(c) < 32 for c in s):
        raise ValueError("Use a short, nonblank name without control characters or extra spaces.")
    return s


def select(items, name, kind):
    hits = [x for x in items if name == x.name]
    if len(hits) != 1:
        raise ValueError(f"Expected one exact {kind} name. Check workbook_info.")
    return hits[0]


def target(doc, sheet, table):
    return select(select(doc.sheets, sheet, "sheet").tables, table, "table")


def numeric(x):
    return isinstance(x, (int, float, Decimal)) and not isinstance(x, bool)


def encode(v):
    if isinstance(v, Decimal):
        return nd.wire(v)
    if isinstance(v, datetime):
        return v.isoformat()
    if isinstance(v, timedelta):
        return {"duration_seconds": v.total_seconds()}
    if isinstance(v, float) and not math.isfinite(v):
        return str(v)
    if v is None or isinstance(v, (str, float, int, bool)):
        return v
    return str(v)


def decode(v):
    if isinstance(v, DecimalValue):
        v = Decimal(v.decimal)
    if isinstance(v, Decimal):
        nd.pack(v)
        return v
    if isinstance(v, DateValue):
        if not re.fullmatch(r"\d{4}-\d\d-\d\d(?:T\d\d:\d\d(?::\d\d)?)?", v.date):
            raise ValueError("Use an ISO date or local date and time without an offset.")
        return datetime.fromisoformat(v.date)
    if isinstance(v, str) and (len(v) > 32000 or "\x00" in v):
        raise ValueError("Invalid or oversized cell text.")
    if isinstance(v, int) and abs(v) > nd.MAX_SAFE_INT:
        raise ValueError("Use a decimal object for large integers or text for identifiers.")
    if isinstance(v, float) and not math.isfinite(v):
        raise ValueError("Use a finite numeric value.")
    return v


def dimensions(rows, cols):
    if not (1 <= rows <= 100000 and 1 <= cols <= 1000 and rows * cols <= MAX_CELLS):
        raise ValueError("Use 1–1,000 columns and up to 100,000 rows or 150,000 cells per table.")


def rect(values, max_cells=MAX_EDIT):
    if not values or not values[0] or any(len(row) != len(values[0]) for row in values):
        raise ValueError("Supply a nonempty rectangular matrix.")
    r, c = len(values), len(values[0])
    dimensions(r, c)
    if r * c > max_cells:
        raise ValueError(f"Limit this operation to {max_cells} cells.")
    return r, c


def col(name):
    if not COLUMN.fullmatch(name):
        raise ValueError("Use column letters, e.g. B.")
    return np.xl_cell_to_rowcol(name.upper() + "1")[1]


def coord(s):
    if not ADDRESS.fullmatch(s):
        raise ValueError("Expected one A1 address, e.g. C3.")
    return np.xl_cell_to_rowcol(s.upper())


def addr(r, c):
    return np.xl_rowcol_to_cell(r, c)


def bounds(t, area=None, limit=MAX_CELLS):
    if area is None:
        r, c, y, x = 0, 0, t.num_rows - 1, t.num_cols - 1
    else:
        parts = area.split(":")
        if len(parts) > 2:
            raise ValueError("Expected a rectangular range.")
        r, c = coord(parts[0])
        y, x = coord(parts[-1])
    if r > y or c > x or y >= t.num_rows or x >= t.num_cols:
        raise ValueError(f"Range must be inside A1:{addr(t.num_rows - 1, t.num_cols - 1)}.")
    if (y - r + 1) * (x - c + 1) > limit:
        raise ValueError(f"Select at most {limit} cells.")
    return r, c, y, x


def points(box):
    r, c, y, x = box
    for i in range(r, y + 1):
        for j in range(c, x + 1):
            yield i, j


def formula(cell):
    if not getattr(cell, "is_formula", False):
        return None
    try:
        return cell.formula or "[unknown formula]"
    except Exception:
        return "[formula could not be decoded]"


def val(cell):
    if isinstance(cell, np.NumberCell):
        return nd.value(cell)
    return getattr(cell, "value", None)


def display(cell):
    try:
        if isinstance(cell, np.NumberCell):
            return nd.display(cell)
        return cell.formatted_value
    except Exception:
        return encode(val(cell))


def info(t):
    return dict(
        name=t.name,
        rows=t.num_rows,
        columns=t.num_cols,
        header_rows=t.num_header_rows,
        header_columns=t.num_header_cols,
        range="A1:" + addr(t.num_rows - 1, t.num_cols - 1),
        merged=list(t.merge_ranges),
        caption=t.caption if t.caption_enabled else None,
    )


def tables(doc):
    for s in doc.sheets:
        for t in s.tables:
            yield s, t


def load(path):
    w.validate_archive(path)
    try:
        doc = np.Document(path)
    except OverflowError:
        raise ValueError(
            "Workbook contains a value outside the parser's supported range."
        ) from None
    if sum(t.num_rows * t.num_cols for _, t in tables(doc)) > 500000:
        raise ValueError("Choose a smaller workbook with at most 500,000 cells.")
    return doc


def text_color(hexval):
    return np.RGB(*(int(hexval[i : i + 2], 16) for i in (1, 3, 5)))


def style_range(doc, t, box, style):
    opts = style.model_dump(exclude_none=True)
    if not opts:
        raise ValueError("Specify at least one formatting change.")
    kind = opts.pop("format", None)
    fmt = {
        k: opts.pop(k)
        for k in tuple(opts)
        if k
        in [
            "currency_code",
            "decimal_places",
            "show_thousands_separator",
            "date_time_format",
            "popup_values",
            "minimum",
            "maximum",
            "increment",
        ]
    }
    if fmt and not kind:
        raise ValueError("Specify a format for these formatting options.")
    if kind == "currency" and "currency_code" not in fmt:
        raise ValueError("Supply a currency code such as USD or CAD.")
    if kind == "popup" and not fmt.get("popup_values"):
        raise ValueError("Supply popup_values.")
    if kind == "datetime":
        fmt.setdefault("date_time_format", "yyyy-MM-dd")
    aliases = {
        "color": "font_color",
        "background": "bg_color",
        "font": "font_name",
        "size": "font_size",
        "wrap": "text_wrap",
    }
    cache = {}
    for r, c in points(box):
        cell = t.cell(r, c)
        if isinstance(cell, np.MergedCell):
            raise ValueError("Select unmerged cells.")
        if opts:
            prev = cell.style
            attrs = {
                k: getattr(prev, k)
                for k in (
                    "font_color",
                    "bg_color",
                    "font_size",
                    "font_name",
                    "bold",
                    "italic",
                    "underline",
                    "strikethrough",
                    "text_wrap",
                    "alignment",
                )
            }
            if "horizontal" in opts or "vertical" in opts:
                attrs["alignment"] = np.Alignment(
                    opts.get("horizontal", prev.alignment.horizontal),
                    opts.get("vertical", prev.alignment.vertical),
                )
            for k, v in opts.items():
                if k not in ("horizontal", "vertical"):
                    attrs[aliases.get(k, k)] = text_color(v) if k in ("background", "color") else v
            key = repr(attrs)
            if key not in cache:
                cache[key] = doc.add_style(**attrs)
            t.set_cell_style(r, c, cache[key])
        if kind:
            t.set_cell_formatting(r, c, kind, **fmt)


def _write_value(t, r, c, value):
    if numeric(value):
        nd.write(t, r, c, value)
    else:
        t.write(r, c, value)


def write(t, r, c, data):
    cell = t.cell(r, c)
    if isinstance(cell, np.MergedCell) or getattr(cell, "merge_range", None):
        raise ValueError("Unmerge this range before editing it.")
    if formula(cell):
        raise ValueError(
            f"{addr(r, c)} contains a formula. Use native_cells for intentional replacements."
        )
    if cell.style.bg_image:
        raise ValueError("This cell contains an image.")
    value = decode(data)
    _write_value(t, r, c, value)
    # numbers-parser 4.23.2 copies text styles but drops number-format references on writes.
    new = t.cell(r, c)
    if type(cell) is type(new):
        for k in (
            "_num_format_id",
            "_bool_format_id",
            "_date_format_id",
            "_duration_format_id",
            "_currency_format_id",
        ):
            setattr(new, k, getattr(cell, k, None))


def put(t, start, values):
    h, k = rect(values)
    r, c = coord(start)
    dimensions(max(t.num_rows, r + h), max(t.num_cols, c + k))
    if r > t.num_rows or c > t.num_cols:
        raise ValueError("Start within the table or immediately beside it.")
    if r + h > t.num_rows:
        t.add_row(r + h - t.num_rows)
    if c + k > t.num_cols:
        t.add_column(c + k - t.num_cols)
    for i, row in enumerate(values, r):
        for j, v in enumerate(row, c):
            write(t, i, j, v)
    return {"range": start.upper() + ":" + addr(r + h - 1, c + k - 1), "cell_count": h * k}


def add_spec(doc, spec):
    label(spec.sheet)
    label(spec.table)
    h, k = rect(spec.values, MAX_CELLS)
    h = max(h, spec.header_rows + 1, 2)
    if spec.header_columns >= k:
        raise ValueError("Leave at least one non-header column.")
    dimensions(h, k)
    if doc is None:
        doc = np.Document(
            sheet_name=spec.sheet,
            table_name=spec.table,
            num_rows=h,
            num_cols=k,
            num_header_rows=spec.header_rows,
            num_header_cols=spec.header_columns,
        )
    elif spec.sheet in [s.name for s in doc.sheets]:
        s = select(doc.sheets, spec.sheet, "sheet")
        if any(t.name == spec.table for t in s.tables):
            raise ValueError("Duplicate table name in sheet.")
        s.add_table(
            spec.table,
            num_rows=h,
            num_cols=k,
            num_header_rows=spec.header_rows,
            num_header_cols=spec.header_columns,
        )
    else:
        doc.add_sheet(spec.sheet, spec.table, num_rows=h, num_cols=k)
    t = target(doc, spec.sheet, spec.table)
    t.num_header_cols = spec.header_columns
    t.num_header_rows = spec.header_rows
    sizes = [8] * k
    for i, row in enumerate(spec.values):
        for j, item in enumerate(row):
            value = decode(item)
            if value is not None:
                _write_value(t, i, j, value)
            sizes[j] = max(sizes[j], min(45, len(str(value))))
    for j, size in enumerate(sizes):
        t.col_width(j, 22 + size * 8)
    if spec.header_rows and spec.accent:
        style_range(
            doc,
            t,
            (0, 0, spec.header_rows - 1, k - 1),
            Style(background=spec.accent, color="#FFFFFF", bold=True, size=11, vertical="middle"),
        )
        for r in range(spec.header_rows):
            t.row_height(r, 29)
    return doc


def save_checked(doc, path):
    for _, table in tables(doc):
        for cell in table.iter_cells():
            if isinstance(cell, np.NumberCell):
                nd.preserve(cell)
    doc.save(path)
    reopened = load(path)
    left = list(tables(doc))
    right = list(tables(reopened))
    if len(left) != len(right):
        raise ValueError("Table count changed unexpectedly while saving.")
    for (s, a), (z, b) in zip(left, right, strict=True):
        if (s.name, a.name, a.num_rows, a.num_cols) != (z.name, b.name, b.num_rows, b.num_cols):
            raise ValueError("Sheet, table or size changed while saving.")
        for r, c in points((0, 0, a.num_rows - 1, a.num_cols - 1)):
            before, after = a.cell(r, c), b.cell(r, c)
            x, y = val(before), val(after)
            if bool(getattr(before, "is_formula", False)) != bool(
                getattr(after, "is_formula", False)
            ):
                raise ValueError("A formula was lost while saving. Use a native edit instead.")
            if numeric(x) or numeric(y):
                if not (numeric(x) and numeric(y) and nd.payload(before) == nd.payload(after)):
                    raise ValueError(
                        f"Numeric precision check failed at {addr(r, c)}. No changes applied."
                    )
                continue
            if (
                isinstance(x, datetime)
                and isinstance(y, datetime)
                and abs((x - y).total_seconds()) < 0.001
            ):
                continue
            if x != y and not (x == "" and y is None):
                raise ValueError(
                    f"Value check failed at {s.name}/{a.name}/{addr(r, c)}. No changes applied."
                )
    return reopened
