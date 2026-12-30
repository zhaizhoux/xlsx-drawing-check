# XLSX Drawing Check

Find drawings that disappear when a spreadsheet agent edits an Excel template. Run a no-edit save with the same writer to see which losses you can reproduce before giving the agent a task.

The included template has a chart, a text box and a small column of numbers. An openpyxl edit changes `Plan!A2` from 3 to 4. The chart survives. The text box disappears even when openpyxl saves the original template with no changes. Cell assertions alone pass in both cases.

## Try the real example

Python 3.11 or later. Runs locally without Excel or an API key.

```sh
python -m pip install https://github.com/zhaizhoux/xlsx-drawing-check/releases/download/v0.1.0/xlsx_drawing_check-0.1.0-py3-none-any.whl
xlsx-drawing-check demo
```

With openpyxl 3.1.5 the demo reports the following loss.

```text
Matched 1 of 2 baseline drawing objects.
Plan | shape | TextBox 2 | 1 -> 0 | also missing in control: 1 | only missing in edit: 0
```

## Check your own template

| When | Command |
| --- | --- |
| Before an agent edits a template | `xlsx-drawing-check probe template.xlsx` |
| After an edit | `xlsx-drawing-check compare template.xlsx edited.xlsx` |
| Compare against a fresh openpyxl no-edit save | `xlsx-drawing-check compare template.xlsx edited.xlsx --probe-openpyxl --json` |
| Supply a no-edit save from ExcelJS, LibreOffice or another writer | `xlsx-drawing-check compare template.xlsx edited.xlsx --control no-edit.xlsx --json` |
| Inspect an individual workbook | `xlsx-drawing-check inspect template.xlsx` |

The probe uses the openpyxl installed in the current Python environment and an anonymous temporary file. Run it in the editor's environment to match its version and image support. For a custom editor, generate the control by loading and saving the same original template with that editor and its usual options.

The checks return **0** when every baseline item is matched, **1** when an item is missing and **2** when the check cannot complete. Additions pass. A missing item still fails when the same loss occurs in the control. The demo returns 0 after printing its example. JSON reports include sheet and object identifiers suitable for local CI logs.

## What counts as a match?

The checker follows package relationships from the workbook to each worksheet, its drawings and their media or chart parts. An orphaned image or chart left in the ZIP does not count as a displayed worksheet drawing.

| Object | Identity within the same worksheet |
| --- | --- |
| Shapes, text boxes, connectors and groups | Object kind and DrawingML name. Group members count individually. |
| Embedded pictures | SHA-256 of the referenced image bytes, counted once per placement. |
| Standard charts | Number of chart frames referencing readable chart parts. |

Renaming a sheet or shape can produce a missing item. Re-encoding an image changes its identity. Moving an object within a sheet is allowed. Two charts with different contents can match by count, and two shapes with the same name can match even if their text changed. For repeated identifiers, the control split compares counts. An overlap shows the loss also occurs in the no-edit run; causal attribution requires inspecting the writer and the edit.

Version 0.1 covers standard worksheet DrawingML in Transitional XLSX. Cell contents, VML notes, styles, chart contents, chartsheets and rendered appearance are outside the check. Linked pictures, alternate drawing representations and unsupported graphic frames produce an input error. The parser limits each worksheet to 128 MiB, structural XML parts to 16 MiB, pictures to 64 MiB and aggregate inspected bytes to 512 MiB.

## Reproduce the test

```sh
python -m pip install -e . XlsxWriter==3.3.7 openpyxl==3.1.5 Pillow ruff build
python -m unittest discover -s tests -v
ruff check .
ruff format --check .
python -m build
```

The tests generate a new template with XlsxWriter, perform a real openpyxl edit, and compare the inventories with the two bundled example files.
