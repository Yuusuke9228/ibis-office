#!/usr/bin/env python3
# SPDX-License-Identifier: AGPL-3.0-only
"""Create independent inputs for the public issue 252 range scenarios with openpyxl.

These workbooks contain inputs only. No Excel results are synthesized.
Existing workbooks (including the upstream team's fixtures) are never replaced.
"""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference

root = Path(__file__).resolve().parents[1] / "test" / "fixtures" / "issue252-macro-ranges"
root.mkdir(parents=True, exist_ok=True)
for case, names in {
    "plain": "Data Summary",
    "hidden-first": "Secret Data Summary",
    "hidden-middle": "Data Secret Summary",
    "hidden-last": "Data Summary Secret",
    "hidden-two": "Secret Secret2 Data Summary",
    "very-hidden-first": "Secret Data Summary",
    "chart-first": "Data Summary",
    "code-names": "Data Summary",
    "code-names-hidden": "Secret Data Summary",
    "hidden-sheet3": "Sheet3 Data Summary",
}.items():
    path = root / (case + ".xlsx")
    if path.exists():
        continue
    book = Workbook()
    book.remove(book.active)
    for name in names.split():
        sheet = book.create_sheet(name)
        sheet["A1"] = name
        sheet["A2"] = 1
        sheet["B2"] = 2
        if name not in ("Data", "Summary"):
            sheet.sheet_state = "veryHidden" if case == "very-hidden-first" else "hidden"
        if case.startswith("code-names"):
            sheet.sheet_properties.codeName = {"Data": "Sheet3", "Summary": "Sheet1" if case == "code-names" else "Sheet2", "Secret": "Sheet1"}[name]
    if case == "chart-first":
        chart = BarChart()
        chart.add_data(Reference(book["Data"], min_row=2, max_row=2, min_col=1, max_col=2))
        book.create_chartsheet("Chart", 0).add_chart(chart)
    book.active = book["Data"]
    with path.open("xb") as output:
        book.save(output)
