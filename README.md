# KatodLog

Desktop tool (Windows, Python + PySide6) that writes weighing results into an existing Excel journal
automatically, without breaking the workbook's formatting.

A weighing station produces one record per pack: pack number, number of sheets, net weight. Operators used to type
every value into an `.xlsx` journal by hand. KatodLog takes the record and fills the right row itself.

![History page](docs/history.png)

## Status

Working prototype. Tested with synthetic workbooks and a simulated data source (92 automated tests).
It has **not** been validated against real scale hardware. The scale-software integration is a pluggable source
(see "Data sources"); only the demo source and manual entry are complete.

## Features

- **Safe Excel writing.** The `.xlsx` is edited at the XML level inside the zip: only the target sheet part changes,
  every other part stays byte-identical, so styles, formulas, conditional formatting and validation survive.
  openpyxl is used read-only. The result is re-read and checked before the file is replaced atomically.
- **Never overwrites data.** Non-empty cells are refused, formulas are never touched.
- **Cross-checks** pack number, sheet count and date against the row before writing; on mismatch nothing is written.
- **Auto-fill** of empty date / pack / sheet-count cells (sheet count by pack parity), creating the next row with the
  style of the row above.
- **Edit an already written pack** (weight and sheets) from the history page. A backup copy is made, the previous
  value must still be in the cell (so manual changes are detected), formulas are refused.
- **Safety net.** Dry-run by default, local SQLite journal, duplicate detection, queue when the file is locked by
  another program, stop on first problem to keep row order, a minimum interval between weighings, and a median-based
  weight-deviation warning that needs operator confirmation.
- **History** with a calendar, grouping by hour, search, status filter and CSV export.
- **UI languages:** Russian, English, Chinese (Chinese text is machine-written and needs a native review).
- **Self-check and report** screen for diagnosing a new machine.

## Architecture

    katodlog/
      xlsx_patch.py     low-level XML patching of one worksheet (insert/overwrite numeric cells)
      excel_sheet.py    reading rows, finding the target row, cross-checks, backup, verify, atomic replace, amend
      engine.py         dedup, validation, queue, confirmation rules, amend
      journal.py        SQLite journal (weighings, events, meta)
      sources*.py       data sources: demo, none (manual), scale-software database reader
      spool.py          parser for captured print jobs (ZPL)
      ui/               PySide6 windows, history page, dialogs, theme
      i18n.py           ru / en / zh texts
    tests/              pytest suite (92 tests)
    tools/              diagnostic helpers (Excel probe, print-job capture, icon generator)

## Run

    python -m pip install -r requirements.txt
    python run_app.py

Tests:

    python -m pytest -q          # QT_QPA_PLATFORM=offscreen on a headless machine

Build a single exe (Windows):

    python -m PyInstaller --noconfirm --onefile --windowed --name KatodLog --icon assets\icon.ico --add-data "assets;assets" --paths . run_app.py

## Data sources

`source_kind` in `config.json`: `demo` (simulated weighings, for testing), `none` (manual entry),
`chinese` (reads a copy of a scale-software SQLite file, read-only). New sources only need a `poll()` method
returning `Weighing` objects.

## Notes

- The `logo/` folder next to the exe is picked up automatically for the window logo.
- `config.json`, the journal, logs and backups are created next to the exe and are git-ignored.

## License

MIT, see `LICENSE`.
