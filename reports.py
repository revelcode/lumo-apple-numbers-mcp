"""Local read-only analysis of stored workbook values. No formula execution."""

from collections import defaultdict
from decimal import Inexact, localcontext
from statistics import median
from typing import Literal

import books as b
import numbers_decimal as nd


class Filter(b.Model):
    column: str
    operator: Literal[
        "equal",
        "not_equal",
        "contains",
        "starts_with",
        "gt",
        "lt",
        "gte",
        "lte",
        "empty",
        "not_empty",
    ]
    value: b.Scalar = None


class Rule(b.Model):
    column: str
    operation: Literal["sum", "count", "average", "min", "max", "median", "distinct", "empty"]
    label: str | None = None


def comment(c):
    return {
        "author": c.author,
        "text": c.text,
        "date": b.encode(c.creation_date),
        "replies": [comment(x) for x in c.replies],
    }


def details(t, r, c):
    x = t.cell(r, c)
    data = dict(
        address=b.addr(r, c),
        type=type(x).__name__,
        value=b.encode(b.val(x)),
        display=b.display(x),
        formula=b.formula(x),
        comments=[comment(v) for v in (getattr(x, "comments", None) or [])],
        merged_range=getattr(x, "merge_range", None),
    )
    if not isinstance(x, b.np.MergedCell):
        style = x.style

        def rgb(v):
            return "#%02X%02X%02X" % tuple(v) if isinstance(v, b.np.RGB) else None

        data["style"] = dict(
            font=style.font_name,
            size=style.font_size,
            bold=style.bold,
            italic=style.italic,
            color=rgb(style.font_color),
            background=rgb(style.bg_color),
            wrap=style.text_wrap,
            horizontal=style.alignment.horizontal.name.lower(),
            vertical=style.alignment.vertical.name.lower(),
        )
    return data


def read(t, area, mode):
    r, c, y, x = b.bounds(t, area, 1000)

    def cell_value(i, j):
        cell = t.cell(i, j)
        if mode == "display":
            return b.display(cell)
        if mode == "formulas":
            return b.formula(cell)
        if mode == "details":
            return details(t, i, j)
        return b.encode(b.val(cell))

    if mode == "details" and (y - r + 1) * (x - c + 1) > 100:
        raise ValueError("Select up to 100 cells in details mode.")
    return {
        "range": area,
        "rows": [[cell_value(i, j) for j in range(c, x + 1)] for i in range(r, y + 1)],
    }


def scan(doc, kind, query, sheet, table, limit, offset):
    if sheet is not None:
        b.select(doc.sheets, sheet, "sheet")
    if table is not None:
        if sheet is None:
            raise ValueError("Specify the sheet for a table search.")
        b.target(doc, sheet, table)
    total = 0
    found = []
    if kind == "search" and not query.strip():
        raise ValueError("Enter a search term.")
    for s, t in b.tables(doc):
        if sheet is not None and s.name != sheet or table is not None and t.name != table:
            continue
        for i, j in b.points(b.bounds(t)):
            c = t.cell(i, j)
            f = b.formula(c)
            if kind == "formulas" and not f:
                continue
            if kind == "comments" and not getattr(c, "comments", None):
                continue
            if kind == "errors" and not isinstance(c, b.np.ErrorCell):
                continue
            if kind == "search" and not any(
                query.casefold() in str(v).casefold()
                for v in [b.val(c), b.display(c), f]
                if v is not None
            ):
                continue
            if offset <= total < offset + limit:
                row = {
                    "sheet": s.name,
                    "table": t.name,
                    "address": b.addr(i, j),
                    "value": b.encode(b.val(c)),
                    "formula": f,
                }
                if kind == "comments":
                    row["comments"] = [comment(x) for x in c.comments]
                found.append(row)
            total += 1
    return {
        "total": total,
        "matches": found,
        "next_offset": offset + limit if offset + limit < total else None,
    }


def norm(x):
    if isinstance(x, str):
        return ("text", x.casefold())
    if b.numeric(x):
        return ("number", nd.as_decimal(x))
    return (type(x).__name__, str(b.encode(x)))


def fits(actual, rule):
    wanted = b.decode(rule.value)
    op = rule.operator
    if op == "empty":
        return actual is None or actual == ""
    if op == "not_empty":
        return actual is not None and actual != ""
    if op == "equal":
        return norm(actual) == norm(wanted)
    if op == "not_equal":
        return norm(actual) != norm(wanted)
    if actual is None or wanted is None:
        return False
    if op == "contains":
        return str(wanted).casefold() in str(actual).casefold()
    if op == "starts_with":
        return str(actual).casefold().startswith(str(wanted).casefold())
    x, y = norm(actual), norm(wanted)
    if x[0] != y[0]:
        return False
    return {"lt": x < y, "gt": x > y, "lte": x <= y, "gte": x >= y}[op]


def columns(t, names):
    indexes = [b.col(n) for n in names]
    if not indexes or len(set(indexes)) != len(indexes) or max(indexes) >= t.num_cols:
        raise ValueError("Supply distinct column letters inside the table.")
    return indexes


def selected(t, filters=None):
    rules = [(columns(t, [f.column])[0], f) for f in filters or []]
    for i in range(t.num_header_rows, t.num_rows):
        if all(fits(b.val(t.cell(i, j)), f) for j, f in rules):
            yield i


def filtered(t, filters, show, sort_by, descending, limit, offset):
    cols = columns(t, show) if show is not None else list(range(t.num_cols))
    if len(cols) * limit > 4000:
        raise ValueError("Reduce the number of rows or columns.")
    rows = list(selected(t, filters))
    if sort_by:
        k = columns(t, [sort_by])[0]
        rows.sort(key=lambda i: norm(b.val(t.cell(i, k))), reverse=descending)
        rows.sort(key=lambda i: b.val(t.cell(i, k)) is None)
    return {
        "total": len(rows),
        "columns": [b.addr(0, j)[:-1] for j in cols],
        "rows": [
            {"row": i + 1, "values": [b.encode(b.val(t.cell(i, j))) for j in cols]}
            for i in rows[offset : offset + limit]
        ],
        "next_offset": offset + limit if offset + limit < len(rows) else None,
    }


def stats(values):
    nonempty = [x for x in values if x is not None and x != ""]
    nums = [nd.as_decimal(x) for x in nonempty if b.numeric(x)]
    total, average, middle = 0, None, None
    if nums:
        # Span all decimal places, plus carry digits and terminating division
        # by a count of up to 150,000. Avoid Decimal's default 28-digit limit.
        with localcontext() as ctx:
            span = max(x.adjusted() for x in nums) - min(x.as_tuple().exponent for x in nums)
            ctx.prec = max(34, span + 26)
            total = sum(nums)
            middle = median(nums)
            ctx.clear_flags()
            average = total / len(nums)
            if ctx.flags[Inexact]:
                # Recurring means keep the previous JSON-number convention.
                average = float(average)
    return {
        "count": len(nonempty),
        "empty": len(values) - len(nonempty),
        "distinct": len({norm(x) for x in nonempty}),
        "numeric": len(nums),
        "sum": b.encode(total),
        "average": b.encode(average),
        "median": b.encode(middle),
        "min": b.encode(min(nums, default=None)),
        "max": b.encode(max(nums, default=None)),
    }


def grouped(t, group_by, rules, filters, limit, offset):
    if not rules or len(rules) > 20:
        raise ValueError("Provide 1 to 20 metrics.")
    cols = columns(t, group_by) if group_by else []
    targets = {
        b.label(rule.label or rule.operation + "_" + rule.column.upper()): (
            columns(t, [rule.column])[0],
            rule.operation,
        )
        for rule in rules
    }
    if len(targets) != len(rules):
        raise ValueError("Use a unique name per metric.")
    groups = defaultdict(list)
    for i in selected(t, filters):
        groups[tuple(norm(b.val(t.cell(i, j))) for j in cols)].append(i)
    out = []
    for rows in list(groups.values())[offset : offset + limit]:
        values = [b.encode(b.val(t.cell(rows[0], j))) for j in cols]
        results = {
            label: stats([b.val(t.cell(i, j)) for i in rows])[op]
            for label, (j, op) in targets.items()
        }
        out.append({"group": values, "rows": len(rows), "metrics": results})
    return {
        "groups": out,
        "total": len(groups),
        "next_offset": offset + limit if offset + limit < len(groups) else None,
    }


def duplicates(t, keys, limit, offset):
    cols = columns(t, keys)
    groups = defaultdict(list)
    for i in selected(t):
        values = [b.val(t.cell(i, j)) for j in cols]
        if all(x is None or x == "" for x in values):
            continue
        groups[tuple(norm(x) for x in values)].append(i + 1)
    dup = [v for v in groups.values() if len(v) > 1]
    return dict(
        total_groups=len(dup),
        groups=[
            {
                "key": [b.encode(b.val(t.cell(v[0] - 1, j))) for j in cols],
                "count": len(v),
                "rows": v[:200],
            }
            for v in dup[offset : offset + limit]
        ],
        next_offset=offset + limit if offset + limit < len(dup) else None,
    )


def diff(t1, t2, area, limit, offset):
    box = b.bounds(t1, area)
    b.bounds(t2, area)

    def entry(t, i, j):
        c = t.cell(i, j)
        return (b.encode(b.val(c)), b.formula(c), type(c).__name__)

    total = 0
    out = []
    for i, j in b.points(box):
        left, right = entry(t1, i, j), entry(t2, i, j)
        if left != right:
            if offset <= total < offset + limit:
                out.append(dict(cell=b.addr(i, j), before=left, after=right))
            total += 1
    return {
        "total": total,
        "changes": out,
        "fields": ["value", "formula", "type"],
        "next_offset": offset + limit if offset + limit < total else None,
    }
