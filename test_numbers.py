"""Exercise the installed protocol with real throwaway files. No GUI or private spreadsheets."""

import asyncio
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
import unittest
import zipfile
from decimal import Decimal
from pathlib import Path
from unittest.mock import patch

import openpyxl
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

import books as b
import numbers_decimal as nd
import reports
import server as app
import workspace as w

ROOT = Path(__file__).resolve().parent
FILE = "Travel budget.numbers"
SHEET = "Trip"
TABLE = "Expenses"
DATA = [
    ["Category", "Price", "Paid", "Day"],
    ["Food", 10.5, True, {"date": "2027-01-01"}],
    ["Transit", 7, False, {"date": "2027-01-02"}],
    ["Food", 4.5, True, {"date": "2027-01-03"}],
]
SPEC = {"sheet": SHEET, "table": TABLE, "values": DATA}
WHERE = {"file": FILE, "sheet": SHEET, "table": TABLE}


class Project(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory(prefix="numbers test ")
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name).resolve()
        self.docs = self.folder / "Spreadsheets"
        env = patch.multiple(
            w,
            BASE=self.folder,
            ROOT=self.docs,
            JOBS=self.folder / ".jobs",
            BACKUPS=self.folder / "Backups",
            HELPER=self.folder / "Numbers Actions.app",
        )
        env.start()
        self.addCleanup(env.stop)
        w.setup()
        self.path = self.docs / FILE
        app.create_workbook(FILE, [b.NewTable(**SPEC)])

    def test_scope_and_archives(self):
        for name in [
            "../secret.numbers",
            "/tmp/secret.numbers",
            "a/b.numbers",
            "a\\b.numbers",
            "x.png",
            ".a.numbers",
            "x.numbers ",
        ]:
            self.assertRaises(ValueError, w.resolve, name, new=True)
        (self.docs / "link.numbers").symlink_to(self.path)
        self.assertRaises(ValueError, w.resolve, "link.numbers")
        with zipfile.ZipFile(self.docs / "bad.numbers", "w") as out:
            out.writestr("../unsafe", "x")
        self.assertRaises(ValueError, app.workbook_info, "bad.numbers")
        self.assertRaises(ValueError, app.create_workbook, FILE, [b.NewTable(**SPEC)])
        self.assertRaises(ValueError, app.read_range, **WHERE, area="A0")
        self.assertRaises(ValueError, app.read_range, **WHERE, area="A1:Z99999")
        self.assertRaises(ValueError, app.get_cell, **WHERE, address="ZZ900")
        self.assertRaises(ValueError, app.rename_item, FILE, SHEET, SHEET)
        self.assertRaises(
            ValueError, app.change_structure, **WHERE, axis="rows", action="delete", start=1
        )
        self.assertRaises(ValueError, app.write_cells, **WHERE, cells={"A2": "ab", "a2": "cd"})

    def test_decimal_payload_and_exact_comparisons(self):
        # Legacy parser writes 25 with fifteen trailing decimal places.
        legacy = bytes.fromhex("008062175ed158000000000000002230")
        self.assertEqual(nd.unpack(legacy), Decimal(25))
        self.assertEqual(nd.pack(nd.unpack(legacy)), legacy)
        self.assertEqual(nd.wire(nd.unpack(legacy)), 25)
        near = Decimal("25.000000000000004")
        self.assertNotEqual(nd.wire(near), 25)
        rule = reports.Filter(column="B", operator="equal", value=25)
        self.assertTrue(reports.fits(nd.unpack(legacy), rule))
        self.assertFalse(reports.fits(near, rule))
        self.assertEqual(reports.stats([0.1, 0.2])["sum"], 0.3)
        self.assertEqual(reports.stats([0.1, 0.2])["median"], 0.15)
        self.assertEqual(reports.stats([0.1, 0.2])["average"], 0.15)
        self.assertEqual(
            reports.stats([Decimal("1e30"), Decimal("0.001"), Decimal("-1e30")])["sum"], 0.001
        )
        self.assertEqual(reports.stats([True, False, None])["numeric"], 0)
        self.assertRaises(ValueError, nd.pack, Decimal("1" * 35))
        self.assertRaises(ValueError, nd.pack, Decimal("NaN"))
        self.assertRaisesRegex(
            ValueError,
            "magnitude",
            app.write_cells,
            **WHERE,
            cells={"B2": b.DecimalValue(decimal="1e310")},
        )

    def test_decimal_roundtrip_preserves_unedited_bytes(self):
        exact = "12345678901234567890.12345678901234"
        cells = {"B2": 25, "B3": 25.000000000000004, "B4": b.DecimalValue(decimal=exact)}

        def commit(plan):
            app.apply_edit(plan["preview_id"])

        def raw():
            table = b.target(b.load(self.path), SHEET, TABLE)
            return [table.cell(i, 1)._buffer[12:28] for i in range(1, 4)]

        commit(app.write_cells(**WHERE, cells=cells, replace_original=True))
        first = raw()
        self.assertEqual(
            [nd.unpack(v) for v in first],
            [Decimal(25), Decimal("25.000000000000004"), Decimal(exact)],
        )
        commit(
            app.replace_text(
                **WHERE, area="A2:A4", search="Food", replacement="Meals", replace_original=True
            )
        )
        self.assertEqual(first, raw())
        commit(app.copy_range(**WHERE, area="B4:B4", start="B2", replace_original=True))
        self.assertEqual(raw(), [first[2], first[1], first[2]])
        self.assertEqual(app.get_cell(**WHERE, address="B2")["value"], {"decimal": exact})
        app.export_csv(**WHERE, output="Exact.csv", area="B2:B2")
        self.assertEqual((self.docs / "Exact.csv").read_text(encoding="utf-8-sig").strip(), exact)
        app.export_excel(FILE, output="Exact.xlsx")
        excel = openpyxl.load_workbook(self.docs / "Exact.xlsx")
        try:
            self.assertEqual(excel.active["B2"].value, exact)
            self.assertEqual(excel.active["B3"].value, "25.000000000000004")
        finally:
            excel.close()

    def test_reject_tiny_numeric_change_on_save(self):
        original = self.path.read_bytes()
        actual = nd._serialize

        def altered(cell):
            data = actual(cell)
            if cell.row == 1 and cell.col == 1:
                return data[:12] + nd.pack(Decimal("25.000000000000004")) + data[28:]
            return data

        with patch.object(nd, "_serialize", altered):
            with self.assertRaisesRegex(ValueError, "Numeric precision"):
                app.write_cells(**WHERE, cells={"B2": 25}, replace_original=True)
        self.assertEqual(self.path.read_bytes(), original)

    def test_preview_binding(self):
        old = self.path.read_bytes()

        def preview():
            return app.write_cells(**WHERE, cells={"B2": 20}, replace_original=True)["preview_id"]

        key = preview()
        self.assertEqual(old, self.path.read_bytes())
        with patch("workspace.time.time", return_value=time.time() + 400):
            self.assertRaises(ValueError, app.apply_edit, key)
        app.cancel_edit(key)
        key = preview()
        self.path.write_bytes(old + b"changed")
        self.assertRaises(ValueError, app.apply_edit, key)
        self.path.write_bytes(old)
        app.cancel_edit(key)
        key = preview()
        (w.JOBS / key / "edited.numbers").write_bytes(b"wrong")
        self.assertRaises(ValueError, app.apply_edit, key)
        app.cancel_edit(key)
        key = preview()
        with patch("workspace.backup", side_effect=OSError("No space")):
            self.assertRaises(OSError, app.apply_edit, key)
        self.assertEqual(self.path.read_bytes(), old)
        key = preview()
        rec = app.apply_edit(key)
        self.assertEqual((w.BACKUPS / rec["backup"]).read_bytes(), old)
        self.assertEqual(app.get_cell(**WHERE, address="B2")["value"], 20)
        self.assertRaises(ValueError, app.apply_edit, key)
        key = app.write_cells(**WHERE, cells={"A2": "unchanged"}, output="New.numbers")[
            "preview_id"
        ]
        other = self.docs / "New.numbers"
        other.write_bytes(old)
        self.assertRaises(ValueError, app.apply_edit, key)
        self.assertEqual(other.read_bytes(), old)

    def preview_replace(self):
        return app.write_cells(**WHERE, cells={"B2": 20}, replace_original=True)["preview_id"]

    def test_transient_reader_waits_without_replaying_edit(self):
        original = self.path.read_bytes()
        key = self.preview_replace()
        reader = [("Indexer", 111, "read-only")]
        with (
            patch.object(w, "_open_handles", side_effect=[reader, reader, [], []]) as probe,
            patch("workspace.time.sleep") as sleep,
            patch("workspace.os.replace", wraps=os.replace) as replace,
        ):
            saved = app.apply_edit(key)
        self.assertEqual(probe.call_count, 4)
        self.assertEqual(sleep.call_count, 2)
        replace.assert_called_once()
        self.assertEqual((w.BACKUPS / saved["backup"]).read_bytes(), original)
        self.assertEqual(app.get_cell(**WHERE, address="B2")["value"], 20)
        self.assertRaisesRegex(ValueError, "already applied", app.apply_edit, key)

    def test_persistent_reader_and_recovery(self):
        original = self.path.read_bytes()
        key = self.preview_replace()
        reader = [("Indexer", 111, "read-only")]
        with (
            patch.object(w, "_open_handles", return_value=reader),
            patch("workspace.time.sleep") as sleep,
        ):
            self.assertRaisesRegex(ValueError, "Indexer .*PID 111, read-only", app.apply_edit, key)
        self.assertEqual(sleep.call_count, len(w.READ_RECHECKS))
        self.assertEqual(self.path.read_bytes(), original)
        self.assertFalse(list(w.BACKUPS.iterdir()))
        app.cancel_edit(key)
        self.assertEqual(app.apply_edit(self.preview_replace())["status"], "replaced")

    def test_numbers_writers_and_unknown_access_stop_immediately(self):
        original = self.path.read_bytes()
        key = self.preview_replace()
        for name, mode in [
            ("Numbers", "read-only"),
            ("Editor", "read/write"),
            ("Writer", "write"),
            ("App", "unknown"),
        ]:
            with (
                self.subTest(process=name),
                patch.object(w, "_open_handles", return_value=[(name, 123, mode)]),
                patch("workspace.time.sleep") as sleep,
            ):
                self.assertRaisesRegex(ValueError, f"{name} .*{mode}", app.apply_edit, key)
                sleep.assert_not_called()
        with patch.object(w, "_open_handles", side_effect=AssertionError("copy must skip probe")):
            plan = app.write_cells(**WHERE, cells={"B2": 20})
            self.assertEqual(app.apply_edit(plan["preview_id"])["status"], "created")
        self.assertEqual(self.path.read_bytes(), original)

    def test_reader_wait_revalidates_source_and_expiry(self):
        reader = [("Indexer", 111, "read-only")]
        key = self.preview_replace()
        now = time.time()
        with (
            patch.object(w, "_open_handles", return_value=reader),
            patch("workspace.time.time", return_value=now) as clock,
            patch(
                "workspace.time.sleep",
                side_effect=lambda _: setattr(clock, "return_value", now + w.TTL + 1),
            ),
        ):
            self.assertRaisesRegex(ValueError, "expired", app.apply_edit, key)
        app.cancel_edit(key)
        key = self.preview_replace()
        with (
            patch.object(w, "_open_handles", side_effect=[reader, []]),
            patch(
                "workspace.time.sleep", side_effect=lambda _: self.path.write_bytes(b"other save")
            ),
        ):
            self.assertRaisesRegex(ValueError, "changed", app.apply_edit, key)
        self.assertEqual(self.path.read_bytes(), b"other save")
        self.assertFalse(list(w.BACKUPS.iterdir()))

    def test_new_writer_before_replace_preserves_original(self):
        key = self.preview_replace()
        original = self.path.read_bytes()
        with patch.object(w, "_open_handles", side_effect=[[], [("Editor", 77, "write")]]):
            self.assertRaisesRegex(ValueError, "Editor .*PID 77", app.apply_edit, key)
        self.assertEqual(self.path.read_bytes(), original)
        self.assertFalse(list(self.docs.glob(".numbers-*")))
        self.assertRaisesRegex(ValueError, "missing", app.apply_edit, key)

    def test_lsof_records_and_failures(self):
        pid = os.getpid()
        data = (
            f"p{pid}\ncPython\nf3\nar\np{pid + 1}\ncName with spaces\nf5\nar\n"
            f"f6\nau\np{pid + 2}\ncWriter\nf3\naw\np{pid + 3}\ncOther\nf12\n"
        ).encode()
        with patch(
            "workspace.subprocess.run", return_value=subprocess.CompletedProcess([], 0, data, b"")
        ):
            self.assertEqual(
                w._open_handles(self.path, 2),
                [
                    ("Name_with_spaces", pid + 1, "read-only, read/write"),
                    ("Writer", pid + 2, "write"),
                    ("Other", pid + 3, "unknown"),
                ],
            )
        with patch(
            "workspace.subprocess.run", return_value=subprocess.CompletedProcess([], 1, b"", b"")
        ):
            self.assertEqual(w._open_handles(self.path, 2), [])
        for code, output, stderr in [
            (1, b"", b"error"),
            (0, b"", b""),
            (0, b"bad", b""),
            (2, b"", b""),
        ]:
            with patch(
                "workspace.subprocess.run",
                return_value=subprocess.CompletedProcess([], code, output, stderr),
            ):
                self.assertRaisesRegex(
                    ValueError, "Could not verify", w._open_handles, self.path, 2
                )
        for err in [FileNotFoundError(), subprocess.TimeoutExpired("lsof", 2)]:
            with patch("workspace.subprocess.run", side_effect=err):
                self.assertRaisesRegex(
                    ValueError, "Could not verify", w._open_handles, self.path, 2
                )

    def test_structure_roundtrip(self):
        def change(fn, **kw):
            args = WHERE.copy()
            if fn == app.add_table:
                args = {"file": FILE}
            key = fn(**args, replace_original=True, **kw)["preview_id"]
            app.apply_edit(key)

        change(
            app.format_range,
            area="B2:B4",
            style=b.Style(format="currency", currency_code="CAD", decimal_places=2),
        )
        change(app.write_cells, cells={"B2": 16.75})
        self.assertIn("16.75", app.get_cell(**WHERE, address="B2")["display"])
        change(app.format_range, area="C2:C4", style=b.Style(format="tickbox"))
        change(
            app.format_range,
            area="A2:A4",
            style=b.Style(format="popup", popup_values=["Food", "Transit"]),
        )
        change(app.change_structure, axis="columns", action="insert", start=2, count=2)
        self.assertEqual(app.get_cell(**WHERE, address="D2")["value"], 16.75)
        change(app.change_structure, axis="columns", action="delete", start=2, count=2)
        self.assertEqual(app.get_cell(**WHERE, address="B2")["value"], 16.75)
        change(app.change_structure, axis="rows", action="insert", start=3, count=1)
        self.assertEqual(app.get_cell(**WHERE, address="A4")["value"], "Transit")
        change(app.change_structure, axis="rows", action="delete", start=3, count=1)
        change(app.add_table, spec=b.NewTable(sheet=SHEET, table="Summary", values=[["Sum"], [22]]))
        change(
            app.add_table,
            spec=b.NewTable(sheet="Review", table="Checks", values=[["Item"], ["Done"]]),
            new_sheet=True,
        )
        result = app.workbook_info(FILE)
        self.assertEqual(len(result["sheets"]), 2)
        self.assertEqual(len(result["sheets"][0]["tables"]), 2)

    def test_native_failure_preserves_source(self):
        w.HELPER.mkdir()
        old = self.path.read_bytes()
        for v in ["missing", '="https://example.org"', '=HYPERLINK("x")']:
            self.assertRaises(ValueError, app.write_formulas, **WHERE, formulas={"B2": v})
        self.assertRaises(ValueError, app.native_cells, **WHERE, cells={"A2": "=1+1"})
        key = app.write_formulas(**WHERE, formulas={"B2": "=SUM(B3:B4)"}, replace_original=True)[
            "preview_id"
        ]
        self.assertEqual(
            json.loads((w.JOBS / key / "actions.json").read_bytes())[-3:],
            ["B2", "formula", "=SUM(B3:B4)"],
        )
        with patch("workspace.helper", side_effect=RuntimeError("Not allowed")):
            self.assertRaises(RuntimeError, app.apply_edit, key)
        self.assertEqual(self.path.read_bytes(), old)

    def test_protocol(self):
        for file in ROOT.glob("*.py"):
            shutil.copyfile(file, self.folder / file.name)
        w.HELPER.mkdir()
        # Only mock the user-authorized native app boundary. Disable the actual OS launch here.
        (self.folder / "fake_server.py").write_text("""import workspace, server
def mock(d):
    import json,shutil
    op=json.loads((d/'actions.json').read_bytes())[0]
    if op=='pdf': (d/'export.pdf').write_bytes(b'%PDF-1.7 test only')
    elif op=='xlsx': (d/'export.xlsx').write_bytes(b'PK test only')
    else: raise RuntimeError('Native previews only in this test')
workspace.helper=mock
server.mcp.run(transport='stdio')
""")
        asyncio.run(asyncio.wait_for(self.run_session(), timeout=90))

    async def run_session(self):
        params = StdioServerParameters(
            command=sys.executable,
            args=["-E", "-s", "-B", str(self.folder / "fake_server.py")],
            cwd="/",
            env={"NUMBERS_FOLDER": str(self.docs), "LUMO_MCP_OUTPUT": "structured"},
        )
        async with stdio_client(params) as (r, wr), ClientSession(r, wr) as session:
            await session.initialize()
            definitions = {t.name: t for t in (await session.list_tools()).tools}
            self.assertEqual(set(definitions), set(app._PARAMS))
            self.assertTrue(all(tool.outputSchema for tool in definitions.values()))
            called = set()

            async def call(name, expect_error=False, **kw):
                result = await session.call_tool(name, kw)
                self.assertEqual(result.isError, expect_error, (name, result.content))
                if expect_error:
                    return
                called.add(name)
                if result.structuredContent is not None:
                    if name == "read_range":
                        self.assertEqual(result.content, [])
                    response = result.structuredContent
                    return response["result"] if set(response) == {"result"} else response
                return json.loads(result.content[0].text)

            self.assertEqual((await call("numbers_status"))["transport"], "stdio")
            self.assertEqual((await call("list_files"))["total"], 1)
            await call("list_files", expect_error=True, limitt=2)
            await call("create_workbook", file="Second.numbers", tables=[SPEC])
            exact = {"decimal": "-0.1234567890123456789012345678901234"}
            values = [25, 19.99, 25.000000000000004, exact, 0.000000000012345, True]
            precision = {**WHERE, "file": "Precision.numbers"}
            spec = {**SPEC, "values": [["Amount"], *[[x] for x in values]]}
            await call("create_workbook", file=precision["file"], tables=[spec])
            result = await call("read_range", **precision, area="A2:A7")
            self.assertEqual(result["rows"], [[x] for x in values])
            await call("workbook_info", file=FILE)
            self.assertEqual((await call("get_cell", **WHERE, address="C2"))["value"], True)
            self.assertEqual(
                (await call("read_range", **WHERE, area="A2:B3"))["rows"][0], ["Food", 10.5]
            )
            self.assertEqual((await call("search_workbook", file=FILE, query="food"))["total"], 2)
            self.assertEqual((await call("inspect_cells", file=FILE, kind="formulas"))["total"], 0)
            self.assertEqual(
                (
                    await call(
                        "filter_rows",
                        **WHERE,
                        filters=[dict(column="B", operator="gt", value=6)],
                        sort_by="B",
                    )
                )["rows"][0]["row"],
                3,
            )
            self.assertEqual((await call("summarize_range", **WHERE, area="B2:B4"))["sum"], 22)
            self.assertEqual(
                (
                    await call(
                        "group_summary",
                        **WHERE,
                        group_by=["A"],
                        metrics=[dict(column="B", operation="sum")],
                    )
                )["groups"][0]["metrics"]["sum_B"],
                15,
            )
            self.assertEqual(
                (await call("find_duplicates", **WHERE, columns=["A"]))["groups"][0]["rows"], [2, 4]
            )
            await call("duplicate_workbook", file=FILE, output="Twin.numbers")
            self.assertEqual(
                (await call("compare_ranges", **WHERE, area="A1:B4", other_file="Twin.numbers"))[
                    "total"
                ],
                0,
            )
            (self.docs / "input.csv").write_text("Name,Cost\n=1+1,10\n")
            await call("import_csv", source="input.csv", file="Input.numbers", parse_numbers=True)
            result = await call(
                "export_csv", file="Input.numbers", sheet="Sheet 1", table="Data", output="data.csv"
            )
            self.assertEqual(result["quoted_formula_like_strings"], 1)
            await call(
                "export_excel",
                file=FILE,
                output="Costs.xlsx",
                chart=dict(
                    sheet=SHEET, table=TABLE, category_column="A", value_column="B", title="Costs"
                ),
            )
            with zipfile.ZipFile(self.docs / "Costs.xlsx") as z:
                self.assertIn("xl/charts/chart1.xml", z.namelist())
            await call("import_excel", source="Costs.xlsx", file="Costs.numbers")
            await call("export_native", file=FILE, output="Print.pdf")
            for name, kw in [
                ("write_cells", dict(cells={"B2": 30.2})),
                (
                    "write_range",
                    dict(start="A5", values=[["Lunch", 3, True, {"date": "2027-01-04"}]]),
                ),
                ("append_rows", dict(rows=[["Bus", 6, False, None]])),
                ("fill_range", dict(area="A3:B3", value=None)),
                ("copy_range", dict(area="A2:B3", start="A5", transpose=True)),
                ("replace_text", dict(area="A2:A4", search="Food", replacement="Meals")),
                ("format_range", dict(area="A2:A3", style={"color": "#006633", "bold": True})),
                ("resize_cells", dict(area="A1:B4", height=22, autofit=True)),
                ("add_comment", dict(address="A2", text="Keep receipt")),
                ("change_structure", dict(axis="rows", action="insert", start=5, count=2)),
                ("table_settings", dict(header_columns=1, caption="Vacation", show_title=True)),
                ("rename_item", dict(new_name="Spending")),
                ("write_formulas", dict(formulas={"B4": "=SUM(B2:B3)"})),
                ("native_cells", dict(cells={"B3": True})),
                ("sort_table", dict(column="B")),
                ("freeze_headers", dict(rows=True, columns=False)),
                ("native_layout", dict(action="transpose")),
            ]:
                plan = await call(name, **WHERE, **kw)
                self.assertEqual(plan["status"], "preview")
                if name in (
                    "write_formulas",
                    "native_cells",
                    "sort_table",
                    "freeze_headers",
                    "native_layout",
                ):
                    await call("cancel_edit", preview_id=plan["preview_id"])
                else:
                    saved = await call("apply_edit", preview_id=plan["preview_id"])
                    if name == "add_comment":
                        self.assertEqual(
                            (await call("inspect_cells", file=saved["file"], kind="comments"))[
                                "total"
                            ],
                            1,
                        )
                    if name == "fill_range":
                        p = await call(
                            "merge_cells", **{**WHERE, "file": saved["file"]}, area="A3:B3"
                        )
                        await call("apply_edit", preview_id=p["preview_id"])
            plan = await call(
                "add_table", file=FILE, spec={**SPEC, "sheet": "Summary"}, new_sheet=True
            )
            await call("apply_edit", preview_id=plan["preview_id"])
            save = await call("backup_workbook", file=FILE)
            self.assertEqual((await call("list_backups"))["total"], 1)
            await call("restore_backup", backup=save["backup"], output="Original.numbers")
            self.assertEqual((self.docs / "Original.numbers").read_bytes(), self.path.read_bytes())
            self.assertEqual(called, set(definitions))
            print("MCP tools exercised:", len(called))


if __name__ == "__main__":
    unittest.main()
