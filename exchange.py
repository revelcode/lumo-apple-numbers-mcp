"""Import/export snapshots. Never execute imported formulas or external links."""

import csv
import re
import shutil
from datetime import date, datetime, time, timedelta

import openpyxl
import xlsxwriter

import books as b
import edits
import numbers_decimal as nd
import workspace as w


def csv_import(source, file, sheet, table, separator, header, parse_numbers):
    path = w.resolve(source, (".csv",))
    if separator not in (",", ";", "\t", "|"):
        raise ValueError("Use comma, semicolon, pipe or tab.")
    rows = []
    cells = 0

    def convert(text):
        if text == "":
            return None
        if parse_numbers and len(text) < 16 and re.fullmatch(r"-?(?:0|[1-9]\d*)(?:\.\d+)?", text):
            return float(text) if "." in text else int(text)
        return text

    with path.open("r", encoding="utf-8-sig", newline="") as stream:
        for row in csv.reader(stream, delimiter=separator, strict=True):
            if not row:
                continue
            cells += len(row)
            if cells > b.MAX_CELLS:
                raise ValueError("CSV exceeds 150,000 cells.")
            rows.append([convert(x) for x in row])
    return edits.create(
        file, [b.NewTable(sheet=sheet, table=table, values=rows, header_rows=int(header))]
    )


def excel_import(source, file, header):
    path = w.resolve(source, (".xlsx",))
    w.validate_archive(path)
    book = openpyxl.load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        specs = []
        total = 0
        for s in book.worksheets:
            if s.sheet_state != "visible":
                continue
            if not s.max_row or not s.max_column:
                raise ValueError("Missing worksheet dimensions. Resave first.")
            total += s.max_row * s.max_column
            if total > b.MAX_CELLS:
                raise ValueError("Import exceeds 150,000 cells.")

            def convert(v):
                if isinstance(v, (datetime, date)):
                    return b.DateValue(date=v.isoformat().split(".")[0])
                if isinstance(v, (time, timedelta)):
                    return str(v)
                return v

            data = [[convert(v) for v in row] for row in s.iter_rows(values_only=True)]
            specs.append(
                b.NewTable(sheet=s.title, table="Data", values=data, header_rows=int(header))
            )
        return {
            **edits.create(file, specs),
            "note": "Visible sheets and cached values only. Uncalculated formulas may be blank.",
        }
    finally:
        book.close()


def csv_export(t, area, output):
    dest = w.resolve(output, (".csv",), new=True)
    r, c, y, x = b.bounds(t, area)
    protected = 0
    d = w.job()
    try:
        out = d / "export.csv"
        with out.open("w", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream)
            for i in range(r, y + 1):
                row = []
                for j in range(c, x + 1):
                    raw = b.val(t.cell(i, j))
                    value = b.encode(raw)
                    if b.numeric(raw) and isinstance(value, dict):
                        value = value["decimal"]
                    elif isinstance(value, str) and (
                        value.lstrip().startswith(("=", "+", "-", "@"))
                        or value.startswith(("\r", "\t", "\n"))
                    ):
                        value = "'" + value
                        protected += 1
                    row.append(value)
                writer.writerow(row)
        return {**w.publish(out, dest), "rows": y - r + 1, "quoted_formula_like_strings": protected}
    finally:
        shutil.rmtree(d, ignore_errors=True)


def excel_export(doc, output, chart=None):
    dest = w.resolve(output, (".xlsx",), new=True)
    d = w.job()
    try:
        if chart:
            b.target(doc, chart.sheet, chart.table)
            if chart.title.lstrip().startswith("="):
                raise ValueError("Use a literal chart title.")
        out = d / "export.xlsx"
        sheets = []
        with xlsxwriter.Workbook(
            str(out), {"strings_to_formulas": False, "strings_to_urls": False, "tmpdir": str(d)}
        ) as wb:
            header = wb.add_format(
                {"bg_color": "#225568", "bold": True, "font_color": "#FFFFFF", "valign": "vcenter"}
            )
            dt = wb.add_format({"num_format": "yyyy-mm-dd hh:mm"})
            for i, (s, t) in enumerate(b.tables(doc), 1):
                title = f"{i} " + re.sub(r"[\\/\[\]:?*\x00-\x1f]", " ", s.name + " - " + t.name)
                title = title[:31].rstrip(" '")
                sh = wb.add_worksheet(title)
                sheets.append({"sheet": s.name, "table": t.name, "worksheet": title})
                sh.freeze_panes(t.num_header_rows, t.num_header_cols)
                for j in range(t.num_cols):
                    sh.set_column(j, j, min(60, max(10, t.col_width(j) / 7)))
                for r in range(t.num_rows):
                    if r < t.num_header_rows:
                        sh.set_row(r, 23)
                    for j in range(t.num_cols):
                        v = b.val(t.cell(r, j))
                        style = header if r < t.num_header_rows else None
                        if isinstance(v, datetime):
                            sh.write_datetime(r, j, v, dt)
                        else:
                            encoded = str(v) if isinstance(v, timedelta) else b.encode(v)
                            if b.numeric(v) and (
                                isinstance(encoded, dict)
                                or len(nd.as_decimal(encoded).as_tuple().digits) > 15
                            ):
                                # Keep extra digits as text when exporting to Excel.
                                sh.write_string(r, j, str(v), style)
                            else:
                                sh.write(r, j, encoded, style)
                if chart and s.name == chart.sheet and t.name == chart.table:
                    a, c = b.col(chart.category_column), b.col(chart.value_column)
                    if max(a, c) >= t.num_cols or a == c:
                        raise ValueError("Choose distinct columns within the table.")
                    start = t.num_header_rows
                    if not any(b.numeric(b.val(t.cell(k, c))) for k in range(start, t.num_rows)):
                        raise ValueError("Choose a numeric series.")
                    obj = wb.add_chart({"type": chart.kind})
                    series = str(b.val(t.cell(start - 1, c)) or "Values") if start else "Values"
                    obj.add_series(
                        {
                            "name": "Values" if series.lstrip().startswith("=") else series,
                            "categories": [title, start, a, t.num_rows - 1, a],
                            "values": [title, start, c, t.num_rows - 1, c],
                        }
                    )
                    obj.set_title({"name": chart.title})
                    obj.set_style(10)
                    sh.insert_chart(1, t.num_cols + 1, obj)
        return {
            **w.publish(out, dest),
            "worksheets": sheets,
            "values_only": True,
            "chart": bool(chart),
        }
    finally:
        shutil.rmtree(d, ignore_errors=True)
