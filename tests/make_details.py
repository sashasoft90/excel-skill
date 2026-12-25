# /// script
# requires-python = ">=3.13"
# dependencies = ["xlsxwriter==3.2.9"]
# ///
"""Writes tests/details.xlsx, everything in it made up. Run: uv run tests/make_details.py

The unit test `details::tests::matches_the_committed_files` compares its export with
tests/expected-details on both systems and without Excel. After a change here run
`task accept-snapshot`.
"""

import datetime
from pathlib import Path

import xlsxwriter

book = xlsxwriter.Workbook(Path(__file__).parent / "details.xlsx")
book.set_properties({"created": datetime.datetime(2026, 1, 1)})
unlocked = book.add_format({"locked": False})

layout = book.add_worksheet("Layout")
layout.write_row("A1", ["Region", "Units", "Price"])
layout.write_row("A2", ["North", 5, 1.5], unlocked)
layout.write_row("A3", ["South", 7, 2.5])
layout.write_row("A4", ["West", 9, 3.5])
layout.autofilter("A1:C4")
layout.filter_column("B", "x > 5 and x < 9")
layout.set_row(1, None, None, {"hidden": True})
layout.set_row(3, None, None, {"hidden": True})
layout.set_column("E:F", None, None, {"hidden": True})
layout.set_column("H:H", None, unlocked)
layout.write("H3", 1, book.add_format({"bold": True}))
layout.merge_range("A9:C9", "Total")
layout.merge_range("A7:B8", "Note")
layout.set_row(11, None, unlocked)
layout.write("B12", 1, book.add_format({"bold": True}))
# Saved while scrolled down, which is not part of the freeze.
layout.freeze_panes(1, 1, 5, 2)
layout.protect("summer", {"sort": True, "format_cells": True, "objects": True})
layout.unprotect_range("D1:D9", "Input", "winter")

notes = book.add_worksheet("Notes & links")
notes.write_comment("B3", "Check this\nwith sales", {"author": "Ada"})
notes.write_comment("A2", "First", {"author": "Bo"})
notes.write_url("C5", "https://example.com/report?year=2026#top", string="Report", tip="Opens the report")
notes.write_url("A1", "internal:'Layout'!A1", string="Back")
notes.insert_button("D2", {"macro": "Refresh", "caption": "Refresh all", "width": 128, "height": 40})
notes.insert_textbox("D6", "Second\nline", {"object_name": "Hint", "url": "https://example.com/help"})
notes.insert_textbox("D12", "", {"textlink": "=$A$1", "description": "Shows A1"})

rules = book.add_worksheet("Rules")
red = book.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006", "bold": True})
rules.conditional_format("A1:A9", {"type": "cell", "criteria": ">", "value": 5, "format": red, "stop_if_true": True})
rules.conditional_format("B1:B9", {"type": "formula", "criteria": '=$A1="x"', "format": red})
rules.conditional_format("C1:C9", {"type": "3_color_scale"})
rules.conditional_format("D1:D9", {"type": "data_bar", "bar_solid": True, "bar_color": "#63C384"})
rules.conditional_format("E1:E9", {"type": "icon_set", "icon_style": "3_arrows", "reverse_icons": True})
rules.conditional_format("F1:F9", {"type": "top", "value": 10, "criteria": "%", "format": red})
rules.conditional_format("G1:G9", {"type": "text", "criteria": "containing", "value": "late", "format": red})
rules.data_validation("H1:H9", {"validate": "list", "source": ["open", "done"], "error_title": "Status", "error_message": "Only open or done"})
rules.data_validation("I1:I9", {"validate": "integer", "criteria": "between", "minimum": 1, "maximum": 9, "error_type": "warning", "input_title": "Rating", "input_message": "From 1 to 9"})
rules.data_validation("J1", {"validate": "custom", "value": "=ISTEXT(J1)", "show_error": False, "ignore_blank": False})

alike = book.add_worksheet("Look-alikes")
alike.write_column("A1", ["a", "b", "c"])
alike.write_string("B1", "00123")
alike.write_number("B2", 123)
alike.write_string("B3", "#N/A")
alike.write_formula("B4", "=NA()", None, "#N/A")
alike.write_string("B5", "=A1")
alike.write_formula("B6", "=A1", None, "a")
alike.write_string("B7", " 5 ")
alike.write_string("B8", "2023-03-15T00:00:00")
alike.write_array_formula("C1:C3", "{=B2*{1;2;3}}")
alike.write_dynamic_array_formula("D1:D3", "=SORT(A1:A3)")

formats = book.add_worksheet("Formats")
money = book.add_format({"num_format": "#,##0.00 [$EUR]"})
formats.set_column("B:C", None, money)
formats.set_row(4, None, book.add_format({"num_format": "0%"}))
formats.write("A5", 0.5, book.add_format({"num_format": "0%"}))
formats.write("B1", 1, money)
formats.write("B2", 1)
formats.write_datetime("A1", datetime.datetime(2026, 1, 2), book.add_format({"num_format": "dd.mm.yyyy"}))
formats.write_blank("A2", None, book.add_format({"num_format": "@"}))

charts = book.add_worksheet("Charts")
charts.write_row("A1", ["Month", "Units", "Price"])
for row, line in enumerate([["Jan", 3, 1.5], ["Feb", 5, 1.7], ["Mar", 4, 1.6]], start=1):
    charts.write_row(row, 0, line)
column = book.add_chart({"type": "column", "subtype": "stacked", "name": "Units"})
column.add_series({"name": "=Charts!$B$1", "categories": "=Charts!$A$2:$A$4", "values": "=Charts!$B$2:$B$4", "data_labels": {"value": True}, "trendline": {"type": "linear"}})
line = book.add_chart({"type": "line"})
line.add_series({"name": "Price", "categories": "=Charts!$A$2:$A$4", "values": "=Charts!$C$2:$C$4", "y2_axis": True})
column.combine(line)
column.set_title({"name": "Units and price"})
column.set_y_axis({"name": "Units", "min": 0, "max": 10})
line.set_y2_axis({"name": "=Charts!$C$1"})
column.set_legend({"position": "bottom"})
charts.insert_chart("E2", column, {"description": "Sales"})
xy = book.add_chart({"type": "scatter"})
xy.add_series({"categories": "=Charts!$B$2:$B$4", "values": "=Charts!$C$2:$C$4"})
xy.set_legend({"none": True})
charts.insert_chart("E20", xy)

book.close()
