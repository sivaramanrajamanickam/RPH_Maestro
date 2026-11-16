"""Read Lessons/Timetable from Google Sheets and write Status back.

Enabled only when both env vars are set:
  GSHEET_ID                   the long ID in the sheet URL
  GOOGLE_SERVICE_ACCOUNT_JSON full contents of the service-account key file
"""
import json
import os

import gspread
from openpyxl import Workbook

_sheet = None


def enabled():
    return bool(os.getenv("GSHEET_ID") and os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON"))


def _spreadsheet():
    global _sheet
    if _sheet is None:
        creds = json.loads(os.environ["GOOGLE_SERVICE_ACCOUNT_JSON"])
        _sheet = gspread.service_account_from_dict(creds).open_by_key(os.environ["GSHEET_ID"])
    return _sheet


def pull(excel_path, lesson_tab, timetable_tab, status_columns):
    """Download both tabs into a local erph_data.xlsx so the existing bot logic runs unchanged."""
    sh = _spreadsheet()
    wb = Workbook()
    wb.remove(wb.active)
    for tab in (lesson_tab, timetable_tab):
        ws = sh.worksheet(tab)
        values = ws.get_all_values()  # formatted text, exactly as shown in the sheet
        if tab == timetable_tab and values:
            header = [h.strip() for h in values[0]]
            missing = [c for c in status_columns if c not in header]
            if missing:
                start = len(header) + 1
                needed = start + len(missing) - 1
                if needed > ws.col_count:  # grid too narrow: add the columns first
                    ws.add_cols(needed - ws.col_count)
                ws.update(
                    range_name=gspread.utils.rowcol_to_a1(1, start),
                    values=[missing],
                )
                values[0] = list(values[0]) + missing
                print(f"Added {missing} to the Google Sheet Timetable header.", flush=True)
        out = wb.create_sheet(tab)
        for r, row in enumerate(values, start=1):
            for c, cell in enumerate(row, start=1):
                if cell != "":
                    out.cell(row=r, column=c, value=cell)
    wb.save(excel_path)
    print(f"Pulled '{lesson_tab}' and '{timetable_tab}' from Google Sheets.", flush=True)


def push_status(slot_id, status, processed_at, message):
    ws = _spreadsheet().worksheet(os.getenv("TIMETABLE_TAB", "Timetable"))
    header = [h.strip() for h in ws.row_values(1)]
    col = {name: header.index(name) + 1 for name in ("SlotID", "Status", "ProcessedAt", "Message")}
    slot_ids = [v.strip() for v in ws.col_values(col["SlotID"])]
    if slot_id not in slot_ids:
        raise RuntimeError(f"SlotID {slot_id!r} not found in Google Sheet.")
    row = slot_ids.index(slot_id) + 1
    ws.update_cells(
        [
            gspread.Cell(row, col["Status"], status),
            gspread.Cell(row, col["ProcessedAt"], processed_at),
            gspread.Cell(row, col["Message"], message),
        ],
        value_input_option="RAW",
    )
