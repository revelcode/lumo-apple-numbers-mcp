"""Stage every mutation on a copy. Reopen it before issuing a preview."""

import shutil
import warnings

import books as b
import workspace as w


def create(file, specs):
    dest = w.resolve(file, new=True)
    if not 1 <= len(specs) <= 30:
        raise ValueError("Use 1 to 30 tables.")
    if sum(b.rect(s.values, b.MAX_CELLS)[0] * len(s.values[0]) for s in specs) > b.MAX_CELLS:
        raise ValueError("Limit new workbooks to 150,000 cells.")
    doc = None
    for spec in specs:
        doc = b.add_spec(doc, spec)
    d = w.job()
    try:
        out = d / "new.numbers"
        saved = b.save_checked(doc, out)
        return {
            **w.publish(out, dest),
            "tables": [{"sheet": s.name, **b.info(t)} for s, t in b.tables(saved)],
        }
    finally:
        shutil.rmtree(d, ignore_errors=True)


def staged(file, output, replace_original, action):
    src = w.resolve(file)
    version = w.fingerprint(src)
    d = w.job()
    try:
        with warnings.catch_warnings(record=True) as notices:
            warnings.simplefilter("always", RuntimeWarning)
            doc = b.load(src)
            has_formula = any(
                getattr(c, "is_formula", False) for s, t in b.tables(doc) for c in t.iter_cells()
            )
            if has_formula and replace_original:
                raise ValueError("Use a copy or a native edit for a workbook with formulas.")
            summary = action(doc)
            b.save_checked(doc, d / "edited.numbers")
            if any("Pivot table" in str(n.message) for n in notices):
                raise ValueError("Use Numbers itself to edit a pivot table workbook.")
            if has_formula:
                summary["warning"] = (
                    "Check original formulas and cached results in Numbers. Structural changes may affect references."
                )
            if notices and replace_original:
                raise ValueError("The file produced conversion warnings. Save a new copy instead.")
            if notices:
                summary["file_warnings"] = list(
                    dict.fromkeys(str(n.message)[:180] for n in notices)
                )[:4]
        return w.preview(d, src, version, summary, output, replace_original)
    except BaseException:
        shutil.rmtree(d, ignore_errors=True)
        raise


def changes(t, ops):
    if not ops or len(ops) > b.MAX_EDIT:
        raise ValueError("Specify 1 through 5,000 cells.")
    indexes = set()
    sample = []
    for address, value in ops.items():
        i, j = b.coord(address)
        b.bounds(t, address)
        if (i, j) in indexes:
            raise ValueError("Duplicate cell address.")
        indexes.add((i, j))
        if len(sample) < 10:
            sample.append(
                dict(cell=address, old=b.encode(b.val(t.cell(i, j))), new=b.encode(b.decode(value)))
            )
        b.write(t, i, j, value)
    return {"cells": len(indexes), "sample": sample}


def append(t, rows):
    h, k = b.rect(rows)
    if k > t.num_cols:
        raise ValueError("More columns than the target table. Insert columns first.")
    last = t.num_header_rows
    for i in reversed(range(t.num_header_rows, t.num_rows)):
        if any(
            b.val(c) is not None or b.formula(c) or getattr(c, "comments", None)
            for c in t.iter_cells(min_row=i, max_row=i)
        ):
            last = i + 1
            break
    return b.put(t, b.addr(last, 0), rows)


def resize(t, axis, action, start, count):
    n = t.num_rows if axis == "rows" else t.num_cols
    headers = t.num_header_rows if axis == "rows" else t.num_header_cols
    at = start - 1
    inserting = action == "insert"
    if t.merge_ranges:
        raise ValueError("Unmerge cells before changing table structure.")
    if at < headers or at > n or not inserting and (at + count > n or n - count <= headers):
        raise ValueError("Stay inside the body and leave at least one non-header row and column.")
    size = n + count if inserting else n - count
    b.dimensions(size if axis == "rows" else t.num_rows, size if axis == "columns" else t.num_cols)
    sample = []
    if not inserting:
        for i in range(at, min(at + count, at + 5)):
            if axis == "rows":
                sample.append([b.encode(b.val(t.cell(i, j))) for j in range(min(t.num_cols, 10))])
            else:
                sample.append([b.encode(b.val(t.cell(j, i))) for j in range(min(t.num_rows, 10))])
    method = (
        (t.add_row if inserting else t.delete_row)
        if axis == "rows"
        else (t.add_column if inserting else t.delete_column)
    )
    method(count, None if at == n else at)
    return {
        "axis": axis,
        "start": start,
        "count": count,
        "before": n,
        "after": size,
        "removed_sample": sample,
    }


def replace(t, area, search, replacement, exact):
    if not search:
        raise ValueError("Supply text to replace.")
    edits = {}
    for i, j in b.points(b.bounds(t, area)):
        cell = t.cell(i, j)
        v = b.val(cell)
        if not isinstance(v, str) or b.formula(cell):
            continue
        if v == search or not exact and search in v:
            edits[b.addr(i, j)] = v.replace(search, replacement)
    if not edits:
        raise ValueError("No matching text cells in this range.")
    return changes(t, edits)


def setup_table(t, header_rows, header_columns, caption, show_title):
    if all(x is None for x in (header_rows, header_columns, caption, show_title)):
        raise ValueError("Specify a table setting.")
    if header_rows is not None:
        if not 0 <= header_rows < min(6, t.num_rows):
            raise ValueError("Choose up to five header rows and leave a body row.")
        t.num_header_rows = header_rows
    if header_columns is not None:
        if not 0 <= header_columns < min(6, t.num_cols):
            raise ValueError("Choose up to five header columns and leave a body column.")
        t.num_header_cols = header_columns
    if caption is not None:
        t.caption_enabled = bool(caption)
        if caption:
            t.caption = caption
    if show_title is not None:
        t.table_name_enabled = show_title
    return {"after": b.info(t), "show_title": t.table_name_enabled}


def dimensions(t, area, width, height, fit):
    if fit and width is not None:
        raise ValueError("Use an explicit width or autofit.")
    if not fit and width is None and height is None:
        raise ValueError("Choose a width, height or autofit.")
    r, c, y, x = b.bounds(t, area)
    if height is not None:
        for i in range(r, y + 1):
            t.row_height(i, height)
    if width is not None or fit:
        for j in range(c, x + 1):
            value = width
            if fit:
                longest = max(len(str(b.display(t.cell(i, j)) or "")) for i in range(r, y + 1))
                value = min(450, max(72, longest * 8 + 20))
            t.col_width(j, value)
    return {"range": area, "width": width, "height": height, "autofit": fit}


def copy(t, area, start, transpose):
    r, c, y, x = b.bounds(t, area, b.MAX_EDIT)
    values = [[b.val(t.cell(i, j)) for j in range(c, x + 1)] for i in range(r, y + 1)]
    if transpose:
        values = [list(row) for row in zip(*values, strict=True)]
    return {**b.put(t, start, values), "from": area, "transpose": transpose}


def merge(t, area):
    box = b.bounds(t, area, b.MAX_EDIT)
    if box[:2] == box[2:]:
        raise ValueError("Choose at least two cells.")
    for i, j in b.points(box):
        if (i, j) == box[:2]:
            continue
        cell = t.cell(i, j)
        if b.val(cell) is not None or getattr(cell, "comments", None) or b.formula(cell):
            raise ValueError("All cells except the top-left must be empty.")
    t.merge_cells(area.upper())
    return {"merged": area}


def table_edit(file, sheet, table, output, replace_original, operation, fn):
    def action(doc):
        t = b.target(doc, sheet, table)
        return {"action": operation, "sheet": sheet, "table": table, **(fn(doc, t) or {})}

    return staged(file, output, replace_original, action)
