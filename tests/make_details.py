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
layout.freeze_panes(1, 1)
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

book.close()
