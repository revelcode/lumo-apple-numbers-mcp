"""Build typed, bounded jobs for the optional one-shot automation helper."""

import json
import re
import shutil

import books as b
import workspace as w


def request(d, src, args):
    if not w.HELPER.is_dir():
        raise ValueError("Optional helper missing. Run bash native/build.sh.")
    payload = json.dumps(args, ensure_ascii=False).encode()
    if len(payload) > 900000:
        raise ValueError("Reduce the number or size of native edits.")
    shutil.copyfile(src, d / "edited.numbers")
    (d / "actions.json").write_bytes(payload)


def plan(file, sheet, table, kind, output, replace_original, *, cells=None, options=None):
    src = w.resolve(file)
    version = w.fingerprint(src)
    doc = b.load(src)
    s = b.select(doc.sheets, sheet, "sheet")
    t = b.target(doc, sheet, table) if kind != "delete_sheet" else None
    args = [kind, sheet, table or ""]
    summary = {"action": kind, "sheet": sheet, "table": table, "engine": "Numbers Actions"}
    if kind == "delete_sheet":
        if len(doc.sheets) < 2:
            raise ValueError("Keep at least one sheet.")
        summary["tables"] = [v.name for v in s.tables]
    if kind == "delete_table" and len(s.tables) < 2:
        raise ValueError("Keep at least one table in this sheet.")
    if kind in ("formulas", "values"):
        if not cells or len(cells) > 250:
            raise ValueError("Use 1 to 250 individual cells.")
        summary["cells"] = []
        seen = set()
        for ref, v in cells.items():
            i, j = b.coord(ref)
            b.bounds(t, ref)
            if (i, j) in seen:
                raise ValueError("Duplicate cell.")
            seen.add((i, j))
            cell = t.cell(i, j)
            if getattr(cell, "merge_range", None):
                raise ValueError("Unmerge cells first.")
            if kind == "formulas":
                if not isinstance(v, str) or not v.startswith("=") or len(v) < 2 or len(v) > 4096:
                    raise ValueError("Supply each formula as text starting with =.")
                if re.search(
                    r"(?i)\b(HYPERLINK|STOCK|STOCKH|CURRENCY|CURRENCYH|WEBSERVICE|RTD|IMAGE)\s*\(|://|[\r\n\x00]",
                    v,
                ):
                    raise ValueError(
                        "Use a local calculation without web or external data functions."
                    )
                ty = "formula"
                text = v
            elif v is None:
                ty = "clear"
                text = ""
            elif isinstance(v, bool):
                ty = "boolean"
                text = str(v).lower()
            elif b.numeric(v):
                ty = "number"
                text = str(b.decode(v))
            elif isinstance(v, str) and not v.lstrip().startswith("="):
                ty = "text"
                text = b.decode(v)
            else:
                raise ValueError(
                    "Use text, numbers, booleans or null. Use write_formulas for formulas."
                )
            args.extend([ref.upper(), ty, text])
            summary["cells"].append(
                {
                    "cell": ref.upper(),
                    "before": b.formula(cell) or b.encode(b.val(cell)),
                    "after": v,
                }
            )
    if kind == "freeze":
        if options[0] and not t.num_header_rows or options[1] and not t.num_header_cols:
            raise ValueError("Set header counts before freezing them.")
        args.extend("yes" if x else "no" for x in options)
        summary.update(rows=options[0], columns=options[1])
    if kind == "sort":
        col = b.col(options[0])
        if col >= t.num_cols:
            raise ValueError("Invalid sort column.")
        args.extend([str(col + 1), options[1]])
        summary.update(column=options[0], direction=options[1])
    if kind == "unmerge":
        b.bounds(t, options[0])
        args.append(options[0].upper())
        summary["area"] = options[0]
    d = w.job()
    try:
        request(d, src, args)
        return w.preview(d, src, version, summary, output, replace_original, True)
    except BaseException:
        shutil.rmtree(d, ignore_errors=True)
        raise


def export(file, output):
    src = w.resolve(file)
    w.validate_archive(src)
    dest = w.resolve(output, (".pdf", ".xlsx"), new=True)
    kind = dest.suffix[1:].lower()
    d = w.job()
    try:
        request(d, src, [kind])
        w.helper(d)
        out = d / ("export." + kind)
        with out.open("rb") as stream:
            if not stream.read(5).startswith(b"%PDF-" if kind == "pdf" else b"PK"):
                raise ValueError("Unexpected output from Numbers.")
        return w.publish(out, dest)
    finally:
        shutil.rmtree(d, ignore_errors=True)
