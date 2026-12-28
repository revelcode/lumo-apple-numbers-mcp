# Lumo Apple Numbers MCP

Use Lumo Desktop to work with saved Apple Numbers spreadsheets on your Mac. Lumo starts this MCP server over local stdio. It has no network listener, login item or persistent Terminal window. Each client connection runs its own process.

[Usage and license](#usage-and-license)

New to the connector? [Install from source](#install-from-source) first.

## Use an installed copy

1. Place a **copy** of a saved single-file `.numbers` workbook in **Spreadsheets** inside this project. You can start from an empty folder too. Ask Lumo to create a workbook or import a CSV or XLSX file.
2. In Lumo Desktop, open **Customize → Connectors → Add MCP server**. Add the following server. Each path must be absolute. Preserve spaces, omit quote marks and put the one script path on a single line.
3. Choose **Connect**. Look for **43 tools** in Functions. Set **apply_edit** to **Ask human**. Use the same permission for creating, exporting or backing up files if you want to approve each action. See [Lumo connector settings](https://proton.me/support/lumo-connectors).
4. Ask “Check Apple Numbers status, then list my spreadsheet files.” For your first edit, ask for a copy and review the result in Numbers. If Numbers is already open, save any pending work before reading a file.

| Field | Value |
| --- | --- |
| ID | `apple-numbers` |
| Display name | Apple Numbers |
| Description | Read, analyze and edit Numbers spreadsheets in the designated folder. Preview edits, keep backups and export reports. |
| Transport | Local (command) |
| Command | The full path ending in `/.venv/bin/python` printed by the installer |
| Args | The full path ending in `/server.py` printed by the installer |
| Environment | Leave blank for Spreadsheets. Optionally set `NUMBERS_FOLDER=/absolute/path/to/dedicated-folder`. |
| Secret environment | Leave blank |

No Apple ID or password is needed. Keep the project itself in a local private folder. A workbook in a different location must be copied into the selected folder. The server does not follow symlinks or traverse subfolders. It can see only saved changes. Leave Terminal closed during normal use.

## Smaller tool replies

For a total or average, request `summarize_range` on the numeric column. Use `group_summary` for totals by category and `filter_rows` for matching rows and selected columns. Use `read_range` for the underlying values, formulas, or details. Follow pagination for complete results.

The connector removes formatting whitespace from generated JSON while preserving field values, IDs, and row order. If the launcher is Lumo Desktop or Lumo Tools on macOS, the connector also sends each matching result once in `structuredContent`. Unknown launchers keep both text and structured output. No setting is required.

If a client shows blank results, set `LUMO_MCP_OUTPUT=portable` in its **Environment** field and reconnect. This keeps the text copy. Use `LUMO_MCP_OUTPUT=structured` only for a client that reads structured results. Neither mode changes permissions, available tools, previews, or the amount of data a query selects.

## Try these requests

- “Create Grocery Prices.numbers with Store, Item, Price and Date columns. Use a sheet called Shopping and a table called Prices.”
- “Show me the average price by store and check for duplicate store and item pairs.”
- “Preview adding a row for a purchase. Save it as a new copy after I approve.”
- “Show all spreadsheet formulas and any cells with saved errors.”
- “Export an Excel snapshot and include a column chart comparing the first two columns.”
- “Use Numbers to export the workbook as a PDF.”

## Editing and recovery

The usual flow is **workbook_info → preview tool → review → apply_edit**. Ask the client to show the destination, the affected cells and any warnings. A preview doesn't change your original. `apply_edit` needs a single-use preview ID within five minutes. If the source changed, create a new preview. Previews stage workbook data under `.jobs`. Cancel with `cancel_edit`. Expired files are cleaned on later requests.

- Normal edits produce a new version in Spreadsheets. You can choose a new filename with `output`. Files that already exist cannot be used as copy destinations.
- Only ask for `replace_original=true` if you want the saved original replaced. **Close it in Numbers first.** An open-file check cannot catch every open document. Before replacing a file, the server makes a timestamped copy in **Backups**. Keep backups until you have checked your work. Restore always creates a new file.
- Creations, imports, exports, manual backups and restores create new files directly. They do not use an edit preview. Deny those functions and `apply_edit` for a client that should never publish files. Use only read tools for purely read-only work.
- Backups and previews contain spreadsheet data. Only the installed server's private local directories are used for them. Never publish an installed folder with its documents, temporary files, environments or backups.
- The server works locally. Cell contents and other tool results requested by Lumo are returned to Lumo. Use a dedicated folder with documents you are comfortable making available to your client.

### When replacing an original is blocked

The connector checks for open files before starting a replacement and again before committing it. If another process is briefly reading the file, each check can wait about three seconds for it to finish. Only the open-file check repeats. The connector never replays an edit, closes your documents or quits Numbers.

- **Open in an app** — The error shows the process name, process ID and access mode when available. A writer, an unknown access mode or Numbers itself stops the replacement immediately. A reader that stays open also blocks replacement. Save and close the workbook yourself or wait for the reader to finish. You can also request a new copy.
- **Changed, expired or missing preview** — Check the saved cells first, especially before appending rows. If the change is still needed, request a fresh preview and approve it. An old preview cannot be reused the next day.
- **Could not verify open files** — The connector leaves the original in place if the macOS check fails or times out. Save a copy and compare the results.

There is no need to restart the server to clear a temporary file hold. After installing a code update, disconnect and reconnect Apple Numbers in Lumo once to load the new version.

## What the tools do

| Task | Tools |
| --- | --- |
| Find files and inspect saved data | `numbers_status`, `list_files`, `workbook_info`, `read_range`, `get_cell`, `search_workbook`, `inspect_cells` |
| Analyze tables | `filter_rows`, `summarize_range`, `group_summary`, `find_duplicates`, `compare_ranges` |
| Create and exchange workbooks | `create_workbook`, `duplicate_workbook`, `import_csv`, `import_excel`, `export_csv`, `export_excel`, `export_native` |
| Edit data | `write_cells`, `write_range`, `append_rows`, `fill_range`, `copy_range`, `replace_text` |
| Format and organize | `format_range`, `resize_cells`, `merge_cells`, `add_comment`, `change_structure`, `table_settings`, `add_table`, `rename_item` |
| Edit with Numbers Actions | `write_formulas`, `native_cells`, `sort_table`, `freeze_headers`, `native_layout` |
| Review and recover | `apply_edit`, `cancel_edit`, `backup_workbook`, `list_backups`, `restore_backup` |

Use exact sheet and table names and A1 addresses. Dates are objects like `{"date":"2027-01-10"}`. Use `null` to clear cells. Cell formats apply to compatible populated cells. Filtering and grouping skip header rows and include other stored rows, even if hidden in the app. Aggregations use numeric cells only for arithmetic. A grouped summary is returned to chat. It does not create a Numbers pivot table.

## File compatibility and Automation

### Numeric precision

Direct Numbers reads decode stored decimals, including cached numeric formula results. Ordinary values stay JSON numbers. When a number would lose digits in a JSON round trip or exceed the safe integer range, the connector returns an object such as `{"decimal":"0.1234567890123456789012345678901234"}`. Pass this object back unchanged for direct edits and filters. Use it for long numbers before your client can round them. A quoted string by itself remains text.

Direct saves preserve the original numeric bytes of untouched cells. The connector reopens the staged workbook and compares numeric payloads exactly before offering a preview. A precision mismatch stops the edit. Formatting can still show fewer digits, so use `read_range` in `values` mode for comparisons.

The direct writer accepts up to 34 coefficient digits within the supported decimal and parser ranges. Unsupported inputs are rejected. CSV exports retain the digits, and Excel snapshots store numbers exceeding Excel's precision as text. Native edits and exports use Apple's own conversion rules. Recurring averages are approximate.

### Supported files

[Numbers Parser](https://pypi.org/project/numbers-parser/) powers direct file features. Use unencrypted single-file workbooks up to 64 MiB. Keep copies of complex workbooks. Rich text, custom styles, formulas, charts, pivot tables and other advanced features can change during a file conversion. Direct edits on formula workbooks always produce copies. Formula results are cached. Open the output in Numbers and check calculations before relying on them.

CSV import accepts rectangular UTF-8 data. Numeric conversion is optional. CSV export prefixes formula-like strings with an apostrophe. Excel import takes cached values in visible worksheets. Excel snapshot export uses one worksheet per table, with an optional Excel chart. For a native PDF or Excel conversion use `export_native`.

**Numbers Actions** is a locally built, on-demand macOS helper included with this project. The first native edit or export may open Numbers and ask you for permission. Review **System Settings → Privacy & Security → Automation → Numbers Actions → Numbers** if needed. The helper opens a temporary copy of the target workbook and closes that copy after processing. It does not require a running Terminal, Accessibility access or Full Disk Access. Do not edit the temporary copy. Native features depend on the installed Numbers version, formula syntax and your Mac's Automation settings. The helper does not create native charts or pivots.

## Update an installed copy

Finish pending edits and disconnect Numbers in Lumo. Update the project files together, including `compact_results.py` and `numbers_decimal.py`. In a clean Git checkout, use `git pull --ff-only` and run `bash install.sh --check`. Keep your workspace and backups in place, then reconnect with the same command and argument.

## Install from source

Use macOS with Python 3.12. The optional helper also needs Apple Numbers in Applications and the Xcode Command Line Tools. Clone the repository and run the installer once. If you downloaded the ZIP from GitHub, extract it and run just the last command inside the extracted folder.

```bash
git clone https://github.com/revelcode/lumo-apple-numbers-mcp.git
cd lumo-apple-numbers-mcp
bash install.sh
```

The installer creates a virtual environment, installs the pinned dependencies, builds the helper if possible and prints the Command and Args paths for Lumo. Use `bash install.sh --files-only` to skip the helper. You can close Terminal after installation. If you move the project, preserve your files, recreate the Python environment and update the two paths in Lumo.

```bash
bash install.sh --check
.venv/bin/python -B -m unittest -v test_numbers test_compact_results
```

Tests create disposable spreadsheets. They exercise the MCP transport, file round trips, stale previews and backups. Native jobs use a simulated app boundary in the tests. A passing test does not establish macOS Automation permission or native export fidelity.

## Uninstall

Disconnect and remove **Apple Numbers** in Lumo. Save any files you want to keep from Spreadsheets and Backups before moving the project folder to the Trash. If configured, the external spreadsheet folder remains in place. No login agent or background service needs removal.

## Usage and license

You may install and use this connector for yourself or within your organization. You keep the rights to your own spreadsheets and exports. To share the connector, send a link to this repository.

The [Revel Code Use-Only License](LICENSE) requires prior written permission from Revel Code to modify or redistribute the connector, host it for others, or provide installation or integration services to third parties.

### Earlier versions

The four helper files in `native/` were previously published under [MIT at commit d4ab895](https://github.com/revelcode/lumo-apple-numbers-mcp/blob/d4ab895d0813d48a9c97887ff41881cd93622100/LICENSE). Those permissions remain available for that helper version. The main connector first appeared under the [Revel Code Use-Only License](LICENSE).
