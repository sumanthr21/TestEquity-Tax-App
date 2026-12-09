import datetime as dt
import io
import os
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))
import config  # noqa: E402
import tax_updater as T  # noqa: E402


def test_basics():
    assert T.week_label(dt.date(2026, 12, 4)) == "Week 1"
    assert T.find_month_sheet(["Dec'26", "April'26", "Data"], dt.date(2026, 4, 9)) == "April'26"
    assert T.find_month_sheet(["Dec'26"], dt.date(2027, 1, 4)) is None
    assert T.agent_guess("Daily_report_updated_RECENT (4).xlsx") == "Mahalakshmi Palanisamy"
    assert T.agent_guess("Daily_Report_Excel_2026 (version 1).xlsx") == "\u00a0Abhinaya B"
    assert T.agent_guess("something.xlsx") is None
    assert T.col_index("F") == 5 and T.col_index("S") == 18
    assert T.output_filename("Test_Equity_-_OS_-_Tax_Compliance_Specialist__4-Dec-2026.xlsx", dt.date(2026, 12, 7)) == \
        "Test_Equity_-_OS_-_Tax_Compliance_Specialist__7-Dec-2026.xlsx"
    assert all(a in config.AGENTS for a in config.FILE_HINTS.values())


def _eod():
    d = dt.datetime(2026, 12, 4)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "T-HOLD"
    ws.append(["Date", "Order Number", "Customer Account Number &", "Taken by", "Status", "State", "CERT Type", "Issue type"])
    ws.append([d, "4242271-00", "71502 - FATH Inc", "WA01", "Ordered", "FL", "Resale", "T-Hold"])
    ws.append([dt.datetime(2026, 12, 3), "4242000-00", "x", "WA01", "Ordered", "FL", "Resale", "T-Hold"])
    ws.append([None, "187495 - X", "TY01", "Ordered", "CA", "NA", "Not Uploaded", "2054866-00"])  # stray row, no date
    ws2 = wb.create_sheet("Invalid report")
    ws2.append(["Date", "CERT Number", "Customer Account Number", "State", "Issue type"])
    ws2.append([d, "5307", "657650", "VT", "Missing description"])
    ws3 = wb.create_sheet("WebUI tax cert")
    ws3.append(["DATE", "Customer ID"])
    ws3.append([d, "7012934"])
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def test_parse_picks_rows_by_date_and_flags_unhandled_sheets():
    r = T.parse_eod(_eod(), "x.xlsx", "Kenneth Ojeno")
    assert not r.errors and r.agent == "Kenneth Ojeno" and not r.warnings
    s = T.to_serial(dt.datetime(2026, 12, 4))
    assert r.count_on(s) == {"Invalid Report": 1, "T-Hold": 1, "Email": 0, "Credit Memo": 0}
    assert r.rows_on("T-Hold", s)[0][1] == "4242271-00"
    assert r.unhandled["WebUI tax cert"][s] == 1
    assert T.latest_date([r]) == dt.date(2026, 12, 4)


def test_changed_header_is_flagged():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Credit Memo"
    ws.append(["Date", "Something", "Else"])
    ws.append([dt.datetime(2026, 12, 4), "a", "b"])
    b = io.BytesIO()
    wb.save(b)
    assert T.parse_eod(b.getvalue(), "x.xlsx").warnings


def test_names_keep_hidden_space():
    assert config.AGENTS[1] == "\u00a0Abhinaya B"
