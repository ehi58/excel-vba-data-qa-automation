"""Build DataQA_Automation.xlsm: the sheets, the rule set and the VBA from src/.

Run:  python build/build_workbook.py
"""
from __future__ import annotations

import datetime as dt
import os
import sys
import tempfile
from pathlib import Path

import xlsxwriter

sys.path.insert(0, str(Path(__file__).resolve().parent))
from vba_project import build_vba_project  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
OUT = Path(os.environ.get("WORKBOOK_OUT", ROOT / "DataQA_Automation.xlsm"))
SRC = Path(os.environ.get("VBA_SRC_DIR", ROOT / "src"))
AS_OF = dt.datetime(2026, 12, 21, 8, 0)

NAVY, GRAY, LIGHT = "#1F3A5F", "#666666", "#F3F6FA"

FEEDS = [
    # Feed, File prefix, Data sheet, Key field, Owner, Owner email
    ("Freight shipments", "freight_shipments", "Freight", "shipment_id", "Ops desk", "ops-desk@example.com"),
    ("AP invoices", "ap_invoices", "AP_Invoices", "invoice_no", "AP team", "ap-team@example.com"),
    ("Imaging orders", "imaging_orders", "Imaging_Orders", "order_id", "Radiology desk", "radiology-desk@example.com"),
]

FIELDS = {
    "Freight shipments": [
        ("shipment_id", "ID", "SHP- plus 4 digits"), ("mode", "UPPER", "AIR or OCEAN"),
        ("house_bill", "ID", ""), ("carrier", "TEXT", ""), ("origin", "UPPER", "Airport or port code"),
        ("destination", "UPPER", "Airport or port code"), ("eta", "DATE", ""), ("arrived_on", "DATE", ""),
        ("customs_status", "PROPER", "Not Filed, Filed, Hold or Released"), ("broker", "TEXT", ""),
        ("last_free_day", "DATE", "Last day before storage or demurrage"), ("delivered_on", "DATE", ""),
        ("consignee", "TEXT", ""), ("pieces", "NUMBER", ""), ("weight_kg", "NUMBER", ""), ("value_usd", "NUMBER", ""),
    ],
    "AP invoices": [
        ("invoice_no", "ID", ""), ("vendor_id", "ID", "Must be in the vendor master"), ("vendor_name", "TEXT", ""),
        ("invoice_date", "DATE", ""), ("due_date", "DATE", ""), ("amount", "NUMBER", "USD"),
        ("currency", "UPPER", ""), ("po_number", "ID", "Needed over $5,000"), ("gl_code", "TEXT", ""),
        ("cost_center", "ID", ""), ("approver", "PROPER", "Needed over $10,000"), ("approved", "YN", ""),
        ("payment_status", "PROPER", "Open, Scheduled or Paid"),
    ],
    "Imaging orders": [
        ("order_id", "ID", ""), ("accession", "ID", "One per exam"), ("mrn", "ID", "MRN plus 7 digits"),
        ("patient_dob", "DATE", ""), ("sex", "UPPER", ""), ("modality", "UPPER", ""), ("exam_code", "UPPER", ""),
        ("priority", "UPPER", "STAT, URGENT or ROUTINE"), ("ordered_at", "DATETIME", ""),
        ("scheduled_at", "DATETIME", ""), ("performed_at", "DATETIME", "Blank until the exam is done"),
        ("ordering_npi", "ID", "10 digits with a check digit"), ("department", "TEXT", ""), ("contrast", "YN", ""),
        ("egfr", "NUMBER", "mL/min/1.73 m2"), ("pregnancy_status", "TEXT", ""),
    ],
}

H, M = "High", "Medium"
RULES = [
    # Rule ID, Feed, Field, Check, Parameter, Parameter 2, When, Severity, Urgent, Message, Next step
    ("FR-01", "Freight shipments", "shipment_id", "REQUIRED", "", "", "", H, "N", "Shipment ID is blank.", "Find the shipment by house bill and add its ID."),
    ("FR-02", "Freight shipments", "shipment_id", "PATTERN", "SHP-####", "", "", H, "N", "Shipment ID {value} doesn't match SHP-####.", "Correct the ID in the source system."),
    ("FR-03", "Freight shipments", "shipment_id", "UNIQUE", "", "", "", H, "N", "Shipment {value} appears twice (first on row {extra}).", "Delete the duplicate before anyone books it twice."),
    ("FR-04", "Freight shipments", "mode", "ONE_OF", "Modes", "", "", H, "N", "Mode {value} is not AIR or OCEAN.", "Correct the mode, or send truck moves to the domestic feed."),
    ("FR-05", "Freight shipments", "customs_status", "ONE_OF", "CustomsStatus", "", "", M, "N", "Customs status {value} is not a known status.", "Use Not Filed, Filed, Hold or Released."),
    ("FR-06", "Freight shipments", "weight_kg", "NUMBER_RANGE", "0.1", "30000", "", H, "N", "Weight {value} kg is outside 0.1 to 30,000 kg.", "Check the weight on the house bill."),
    ("FR-07", "Freight shipments", "pieces", "NUMBER_RANGE", "1", "999", "", M, "N", "Piece count {value} is outside 1 to 999.", "Check the piece count on the house bill."),
    ("FR-08", "Freight shipments", "eta", "DATE", "", "", "", H, "N", "ETA {value} is not a real date.", "Get the right ETA from the carrier."),
    ("FR-09", "Freight shipments", "delivered_on", "DATE_ORDER", "arrived_on", "", "", H, "N", "Delivered {value}, before it arrived ({extra}).", "Check both dates with the trucker."),
    ("FR-10", "Freight shipments", "broker", "REQUIRED", "", "", "arrived_on<>", M, "N", "Shipment has arrived but no customs broker is assigned.", "Assign a broker today."),
    ("FR-11", "Freight shipments", "customs_status", "FLAG", "", "", "customs_status=Hold", H, "Y", "Customs hold on this shipment.", "Call the broker today and find out what CBP needs."),
    ("FR-12", "Freight shipments", "last_free_day", "BEFORE_AS_OF", "", "", "delivered_on=; arrived_on<>", H, "Y", "Last free day was {value}; days past: {extra}. Storage or demurrage is running.", "Book the pickup today and ask the terminal for the charges."),
    ("FR-13", "Freight shipments", "eta", "BEFORE_AS_OF", "", "", "arrived_on=", M, "N", "ETA {value} has passed with no arrival recorded.", "Get an update from the carrier."),
    ("FR-14", "Freight shipments", "origin", "PATTERN", "[A-Z][A-Z][A-Z]", "", "mode=AIR", M, "N", "Origin {value} is not a 3-letter airport code.", "Correct the origin."),
    ("FR-15", "Freight shipments", "origin", "PATTERN", "[A-Z][A-Z][A-Z][A-Z][A-Z]", "", "mode=OCEAN", M, "N", "Origin {value} is not a 5-letter port code (UN/LOCODE).", "Correct the origin."),

    ("AP-01", "AP invoices", "invoice_no", "REQUIRED", "", "", "", H, "N", "Invoice number is blank.", "Get the number from the vendor's invoice before posting."),
    ("AP-02", "AP invoices", "vendor_id", "ONE_OF", "VendorMaster", "", "", H, "N", "Vendor {value} is not in the vendor master.", "Hold payment until purchasing sets up and verifies the vendor."),
    ("AP-03", "AP invoices", "invoice_no", "UNIQUE", "vendor_id", "", "", H, "Y", "Invoice {value} from this vendor appears twice (first on row {extra}).", "Hold the second copy so it isn't paid twice."),
    ("AP-04", "AP invoices", "amount", "NUMBER_RANGE", "0.01", "250000", "", H, "N", "Amount {value} is not between $0.01 and $250,000.", "Check the invoice. Credits go through the credit memo process."),
    ("AP-05", "AP invoices", "currency", "ONE_OF", "Currencies", "", "", M, "N", "Currency {value} is not USD, CAD or EUR.", "Confirm the currency with the vendor."),
    ("AP-06", "AP invoices", "due_date", "DATE_ORDER", "invoice_date", "", "", H, "N", "Due date {value} is before the invoice date ({extra}).", "Check the terms and correct the due date."),
    ("AP-07", "AP invoices", "invoice_date", "DATE", "NOT FUTURE", "", "", M, "N", "Invoice date {value} is in the future.", "Check the date on the invoice."),
    ("AP-08", "AP invoices", "po_number", "REQUIRED", "", "", "amount>5000", H, "N", "Invoices over $5,000 need a PO number.", "Get the PO number from the requester."),
    ("AP-09", "AP invoices", "gl_code", "ONE_OF", "GLCodes", "", "", M, "N", "GL code {value} is not on the chart of accounts.", "Ask accounting for the right GL code."),
    ("AP-10", "AP invoices", "approver", "REQUIRED", "", "", "amount>10000", H, "N", "Invoices over $10,000 need a named approver.", "Route it to the budget owner."),
    ("AP-11", "AP invoices", "due_date", "DUE_WITHIN_DAYS", "3", "", "approved=N; payment_status<>Paid", H, "Y", "Due {value} and not approved yet. Days left: {extra}.", "Chase the approver today so it is paid on time."),
    ("AP-12", "AP invoices", "amount", "UNIQUE", "vendor_id+invoice_date", "", "", M, "N", "Same vendor, amount and date as row {extra}.", "Check whether it is a duplicate before paying."),
    ("AP-13", "AP invoices", "due_date", "BEFORE_AS_OF", "", "", "payment_status<>Paid", H, "Y", "Due {value} and still unpaid. Days late: {extra}.", "Pay it today or tell the vendor when."),
    ("AP-14", "AP invoices", "payment_status", "ONE_OF", "PaymentStatus", "", "", M, "N", "Payment status {value} is not Open, Scheduled or Paid.", "Correct the status."),

    ("IM-01", "Imaging orders", "accession", "REQUIRED", "", "", "", H, "N", "Accession number is blank.", "Get it from the RIS before the exam is scheduled."),
    ("IM-02", "Imaging orders", "accession", "UNIQUE", "", "", "", H, "N", "Accession {value} is on two orders (first on row {extra}).", "Fix it in the RIS. One exam gets one accession number."),
    ("IM-03", "Imaging orders", "mrn", "PATTERN", "MRN#######", "", "", H, "N", "MRN {value} doesn't match MRN plus 7 digits.", "Confirm the patient's MRN with registration."),
    ("IM-04", "Imaging orders", "patient_dob", "DATE", "NOT FUTURE", "", "", H, "N", "Date of birth {value} is not a valid past date.", "Correct it with registration."),
    ("IM-05", "Imaging orders", "modality", "ONE_OF", "Modalities", "", "", H, "N", "Modality {value} is not XR, CT, MR, US or NM.", "Correct the modality on the order."),
    ("IM-06", "Imaging orders", "priority", "ONE_OF", "Priorities", "", "", M, "N", "Priority {value} is not STAT, URGENT or ROUTINE.", "Ask the ordering team to set a priority."),
    ("IM-07", "Imaging orders", "exam_code", "PREFIX_OF", "modality", "", "", M, "N", "Exam {value} doesn't match modality {extra}.", "Check the order with the ordering provider."),
    ("IM-08", "Imaging orders", "ordering_npi", "NPI", "", "", "", H, "N", "NPI {value} fails the check digit.", "Look up the provider's NPI and correct the order."),
    ("IM-09", "Imaging orders", "scheduled_at", "DATE_ORDER", "ordered_at", "", "", M, "N", "Scheduled {value}, before the order time ({extra}).", "Check the schedule entry."),
    ("IM-10", "Imaging orders", "ordered_at", "OLDER_THAN_HOURS", "1", "", "priority=STAT; performed_at=", H, "Y", "STAT order waiting {extra} hours.", "Call the department now and escalate to the lead tech."),
    ("IM-11", "Imaging orders", "ordered_at", "OLDER_THAN_HOURS", "24", "", "priority=URGENT; performed_at=", H, "Y", "Urgent order waiting {extra} hours.", "Put it on today's schedule."),
    ("IM-12", "Imaging orders", "egfr", "REQUIRED", "", "", "contrast=Y", H, "Y", "Contrast ordered but no eGFR on file.", "Get labs or a radiologist decision before the exam."),
    ("IM-13", "Imaging orders", "egfr", "LESS_THAN", "30", "", "contrast=Y", H, "Y", "eGFR {value} is below 30 with contrast ordered.", "Flag for radiologist review under the site's contrast protocol."),
    ("IM-14", "Imaging orders", "pregnancy_status", "REQUIRED", "", "", "sex=F; modality=CT", M, "N", "Pregnancy status is blank for a female CT patient.", "Screen the patient before the exam."),
    ("IM-15", "Imaging orders", "performed_at", "DATE_ORDER", "ordered_at", "", "", H, "N", "Performed {value}, before it was ordered ({extra}).", "Correct the timestamps in the RIS."),
    ("IM-16", "Imaging orders", "department", "ONE_OF", "Departments", "", "", M, "N", "Department {value} is not ED, Inpatient or Outpatient.", "Correct the department."),
    ("IM-17", "Imaging orders", "sex", "ONE_OF", "Sex", "", "", M, "N", "Sex {value} is not F, M or X.", "Confirm with registration."),
]

LISTS = {
    "Modes": ["AIR", "OCEAN"],
    "CustomsStatus": ["Not Filed", "Filed", "Hold", "Released"],
    "VendorMaster": [f"V{1000 + i}" for i in range(1, 13)],
    "Currencies": ["USD", "CAD", "EUR"],
    "GLCodes": [5100, 5200, 6100, 6150, 6200, 7100],
    "PaymentStatus": ["Open", "Scheduled", "Paid"],
    "Modalities": ["XR", "CT", "MR", "US", "NM"],
    "Priorities": ["STAT", "URGENT", "ROUTINE"],
    "Departments": ["ED", "Inpatient", "Outpatient"],
    "Sex": ["F", "M", "X"],
}

CHECKS = [
    ("REQUIRED", "The field is blank.", "", "", "broker when arrived_on<>"),
    ("PATTERN", "The value doesn't match a pattern: # a digit, ? any character, [A-Z] a capital letter, * anything.", "Pattern", "", "SHP-####"),
    ("ONE_OF", "The value is not on a list on the Lists sheet. Case doesn't matter.", "List name", "", "Modes"),
    ("NUMBER_RANGE", "Not a number, or outside a range.", "Minimum", "Maximum", "0.1 and 30000"),
    ("LESS_THAN", "A number below a limit.", "Limit", "", "egfr below 30"),
    ("GREATER_THAN", "A number above a limit.", "Limit", "", ""),
    ("DATE", "Not a real date. NOT FUTURE also flags dates after the as-of time.", "NOT FUTURE (optional)", "", "2026-02-30"),
    ("DATE_ORDER", "This date is earlier than another date field on the same row.", "Other field", "", "delivered_on before arrived_on"),
    ("PREFIX_OF", "The value doesn't start with another field's value and a dash.", "Other field", "", "CT-HEAD on an MR order"),
    ("UNIQUE", "The same value appears earlier in the file. Add more key fields with +.", "Extra key fields", "", "vendor_id+invoice_date"),
    ("NPI", "Not a valid 10-digit NPI (Luhn check digit with the 80840 prefix).", "", "", "1234567890"),
    ("OLDER_THAN_HOURS", "A date and time more than N hours before the as-of time.", "Hours", "", "STAT order waiting over 1 hour"),
    ("BEFORE_AS_OF", "A date earlier than the as-of date.", "", "", "Last free day has passed"),
    ("DUE_WITHIN_DAYS", "A date from today up to N days ahead.", "Days", "", "Invoice due within 3 days"),
    ("FLAG", "Always flags the row. Use it with When.", "", "", "customs_status=Hold"),
]

SHEETS = ["Control", "Urgent", "Exceptions", "Freight", "AP_Invoices", "Imaging_Orders", "Changes", "Run_Log",
          "Rules", "Fields", "Feeds", "Lists", "Check_Types", "Test_Results"]


def build() -> Path:
    wb = xlsxwriter.Workbook(str(OUT))
    wb.set_vba_name("ThisWorkbook")
    wb.set_properties({"title": "Data QA Automation", "author": "Ehi Eromosele",
                       "comments": "Excel VBA data validation workbook. All sample data is synthetic."})
    sheets = {}
    for i, name in enumerate(SHEETS, start=1):
        ws = wb.add_worksheet(name)
        ws.set_vba_name(f"Sheet{i}")
        sheets[name] = ws

    f = {
        "title": wb.add_format({"bold": True, "font_size": 18, "font_color": NAVY}),
        "subtitle": wb.add_format({"font_color": GRAY, "font_size": 11}),
        "section": wb.add_format({"bold": True, "font_size": 12, "font_color": NAVY, "bottom": 1, "bottom_color": NAVY}),
        "label": wb.add_format({"font_color": "#333333"}),
        "input": wb.add_format({"bg_color": "#FFF8DC", "border": 1, "border_color": "#D9D9D9"}),
        "input_dt": wb.add_format({"bg_color": "#FFF8DC", "border": 1, "border_color": "#D9D9D9",
                                   "num_format": "yyyy-mm-dd hh:mm", "align": "left"}),
        "note": wb.add_format({"font_color": GRAY, "italic": True}),
        "value": wb.add_format({"bold": True, "align": "left"}),
        "head": wb.add_format({"bold": True, "font_color": "#FFFFFF", "bg_color": NAVY, "valign": "vcenter",
                               "text_wrap": True}),
        "wrap": wb.add_format({"text_wrap": True, "valign": "top"}),
        "top": wb.add_format({"valign": "top"}),
    }

    # ---------------- Control ----------------
    ws = sheets["Control"]
    ws.set_tab_color(NAVY)
    ws.hide_gridlines(2)
    ws.set_column("A:A", 30)
    ws.set_column("B:B", 44)
    ws.set_column("C:K", 11)
    ws.write("A1", "Data QA Automation", f["title"])
    ws.write("A2", "Checks every new file in the inbox against the Rules sheet, cleans what it safely can "
                   "and puts what needs action today on the Urgent sheet.", f["subtitle"])
    ws.set_row(3, 34)
    buttons = [("Run QA", "RunQA"), ("Run self-tests", "RunSelfTests"),
               ("Email urgent list", "DraftUrgentEmail"), ("Reset demo", "ResetDemo")]
    for i, (caption, macro) in enumerate(buttons):
        ws.insert_button(3, 0, {"macro": macro, "caption": caption, "width": 160, "height": 30,
                                "x_offset": 2 + i * 170, "y_offset": 2})
    ws.write("A5", "Run QA reads the inbox folder. Results land on Urgent, Exceptions and the feed sheets. "
                   "Email urgent list opens an Outlook draft; it never sends.", f["note"])

    ws.write("A6", "Settings", f["section"])
    ws.write("B6", "", f["section"])
    ws.write("C6", "", f["section"])
    settings = [
        (7, "Inbox folder", "", "Blank = the inbox folder next to this workbook."),
        (8, "Archive folder", "", "Blank = the archive folder next to this workbook."),
        (9, "As-of time", AS_OF, "Time rules (STAT waits, due dates, free time) count from here. Blank = now."),
        (10, "Move processed files to archive", "Y", "Y or N."),
    ]
    for row, label, value, note in settings:
        ws.write(row - 1, 0, label, f["label"])
        if isinstance(value, dt.datetime):
            ws.write_datetime(row - 1, 1, value, f["input_dt"])
        else:
            ws.write(row - 1, 1, value, f["input"])
        ws.write(row - 1, 2, note, f["note"])
    ws.write("A12", "Last run", f["section"])
    ws.write("B12", "", f["section"])
    ws.write("C12", "", f["section"])
    labels = ["Run ID", "Run at", "As of", "Files processed", "Rows checked", "Rows passed", "Rows with warnings",
              "Rows failed", "Issues found", "Urgent items", "Values cleaned", "Alert file", "Self-tests"]
    for i, label in enumerate(labels):
        ws.write(12 + i, 0, label, f["label"])
    ws.write("A27", "By file", f["section"])
    feed_head = ["Feed", "File", "Rows", "Passed", "Warnings", "Failed", "High", "Medium", "Low", "Urgent", "Cleaned"]
    for c, h in enumerate(feed_head):
        ws.write(27, c, h, f["head"])
    ws.freeze_panes(4, 0)

    # The VBA reads settings from B7:B10, writes the summary to B13:B25 and the file table
    # from row 29 (modReport.FEED_TABLE_ROW). Keep these in step.

    # ---------------- Output sheets ----------------
    def header(ws, cols, widths=None, freeze=True):
        for c, h in enumerate(cols):
            ws.write(0, c, h, f["head"])
        if widths:
            for c, w in enumerate(widths):
                ws.set_column(c, c, w)
        if freeze:
            ws.freeze_panes(1, 0)

    header(sheets["Urgent"], ["#", "Feed", "Key", "Issue", "Next step", "Owner", "Row", "Rule", "Severity"],
           [5, 18, 14, 60, 55, 16, 6, 8, 10])
    sheets["Urgent"].set_tab_color("#C0392B")
    header(sheets["Exceptions"], ["Run ID", "Feed", "File", "Row", "Key", "Field", "Value", "Rule", "Severity",
                                  "Urgent", "Issue", "Next step", "Owner"],
           [20, 18, 30, 6, 14, 16, 18, 8, 10, 8, 60, 55, 16])
    header(sheets["Changes"], ["Run ID", "Feed", "Row", "Field", "Before", "After", "Fix"], [20, 18, 6, 16, 28, 28, 34])
    header(sheets["Run_Log"], ["Run ID", "Run at", "As of", "Feed", "File", "Rows", "Passed", "Warnings", "Failed",
                               "High", "Medium", "Low", "Urgent", "Cleaned", "Archived as"],
           [20, 17, 17, 18, 30, 7, 8, 10, 8, 7, 8, 6, 8, 9, 30])
    header(sheets["Test_Results"], ["Test", "Expected", "Actual", "Result"], [55, 26, 26, 9])
    for name in ("Freight", "AP_Invoices", "Imaging_Orders"):
        sheets[name].write("A1", "Run QA on the Control sheet to fill this sheet.", f["note"])
        sheets[name].freeze_panes(1, 2)

    # ---------------- Config sheets ----------------
    ws = sheets["Rules"]
    ws.set_tab_color("#7F8C8D")
    rule_cols = ["Rule ID", "Feed", "Field", "Check", "Parameter", "Parameter 2", "When", "Severity", "Urgent",
                 "Message", "Next step", "Active"]
    header(ws, rule_cols, [8, 17, 16, 18, 24, 12, 30, 9, 8, 62, 58, 7])
    for r, rule in enumerate(RULES, start=1):
        for c, v in enumerate(list(rule) + ["Y"]):
            ws.write_string(r, c, str(v), f["top"])
    last = len(RULES)
    ws.autofilter(0, 0, last, len(rule_cols) - 1)
    ws.data_validation(1, 3, 500, 3, {"validate": "list", "source": [c[0] for c in CHECKS]})
    ws.data_validation(1, 7, 500, 7, {"validate": "list", "source": ["High", "Medium", "Low"]})
    ws.data_validation(1, 8, 500, 8, {"validate": "list", "source": ["Y", "N"]})
    ws.data_validation(1, 11, 500, 11, {"validate": "list", "source": ["Y", "N"]})

    ws = sheets["Fields"]
    ws.set_tab_color("#7F8C8D")
    header(ws, ["Feed", "Field", "Clean", "Notes"], [18, 18, 10, 40])
    r = 1
    for feed, fields in FIELDS.items():
        for field, clean, note in fields:
            ws.write_row(r, 0, [feed, field, clean, note])
            r += 1
    ws.data_validation(1, 2, 500, 2, {"validate": "list",
                                      "source": ["TEXT", "UPPER", "PROPER", "ID", "DATE", "DATETIME", "NUMBER", "YN"]})
    ws.write(r + 1, 0, "Clean types: TEXT trims spaces. UPPER and PROPER change case. ID also removes spaces. "
                       "DATE and DATETIME rewrite dates as yyyy-mm-dd. NUMBER removes $ and commas. "
                       "YN turns Yes/No/True/False into Y/N.", f["note"])

    ws = sheets["Feeds"]
    ws.set_tab_color("#7F8C8D")
    header(ws, ["Feed", "File prefix", "Data sheet", "Key field", "Owner", "Owner email"], [18, 20, 16, 13, 16, 28])
    for r, row in enumerate(FEEDS, start=1):
        ws.write_row(r, 0, row)

    ws = sheets["Lists"]
    ws.set_tab_color("#7F8C8D")
    for c, (name, values) in enumerate(LISTS.items()):
        ws.write(0, c, name, f["head"])
        ws.set_column(c, c, 15)
        for r, v in enumerate(values, start=1):
            ws.write(r, c, v)
    ws.freeze_panes(1, 0)

    ws = sheets["Check_Types"]
    ws.set_tab_color("#7F8C8D")
    header(ws, ["Check", "What it flags", "Parameter", "Parameter 2", "Example"], [18, 70, 20, 12, 32])
    for r, row in enumerate(CHECKS, start=1):
        ws.write_row(r, 0, row, f["wrap"])
    n = len(CHECKS) + 2
    ws.write(n, 0, "When", f["value"])
    ws.write(n, 1, "Optional conditions, all of which must hold, separated by semicolons. field=value matches text; "
                   "field= means blank; field<> means not blank; > < >= <= compare numbers. "
                   "Example: priority=STAT; performed_at=", f["wrap"])
    ws.write(n + 1, 0, "Message", f["value"])
    ws.write(n + 1, 1, "{value} is the field's value, {param} and {param2} the parameters, {extra} the detail the "
                       "check found: hours waiting, days, the other field's value or the first row of a duplicate.",
             f["wrap"])

    # ---------------- VBA ----------------
    with tempfile.TemporaryDirectory() as tmp:
        bin_path = Path(tmp) / "vbaProject.bin"
        bas_files = sorted(SRC.glob("*.bas"))
        extra = os.environ.get("EXTRA_VBA_DIR")
        if extra:
            bas_files += sorted(Path(extra).glob("*.bas"))
        build_vba_project(bas_files, [f"Sheet{i}" for i in range(1, len(SHEETS) + 1)], bin_path)
        wb.add_vba_project(str(bin_path))
        sheets["Control"].activate()
        wb.close()
    return OUT


if __name__ == "__main__":
    print(f"Built {build()}")
