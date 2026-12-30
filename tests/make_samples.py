"""Generate the two workbooks used by the demo in a caller-supplied directory."""

import sys
from datetime import datetime
from pathlib import Path

import openpyxl
import xlsxwriter


def make_samples(out):
    before = out / "before.xlsx"
    after = out / "after.xlsx"
    with xlsxwriter.Workbook(before) as workbook:
        workbook.set_properties({"author": "Example", "created": datetime(2025, 1, 1)})
        sheet = workbook.add_worksheet("Plan")
        sheet.write_column("A1", ["Units", 3, 5])
        sheet.insert_textbox("D2", "Review the projected units.")
        chart = workbook.add_chart({"type": "column"})
        chart.add_series({"values": "=Plan!$A$2:$A$3"})
        sheet.insert_chart("D10", chart)
    edited = openpyxl.load_workbook(before)
    edited["Plan"]["A2"] = 4
    edited.save(after)
    edited.close()


if __name__ == "__main__":
    make_samples(Path(sys.argv[1]))
