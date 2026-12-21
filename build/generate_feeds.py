"""Write the three sample feeds into inbox/ and the issues they should produce into tests/.

All data is made up. Each feed mixes clean rows, rows that only need cleaning (extra spaces,
mixed date formats, "$1,234.50", "Yes"/"no") and rows with one seeded problem.
The as-of time for the sample run is Mon Dec 21, 2026 08:00.

Run:  python build/generate_feeds.py
"""
from __future__ import annotations

import csv
import random
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "inbox"
TESTS = ROOT / "tests"
random.seed(7)


def npi(nine_digits: str) -> str:
    """A valid NPI: 9 digits plus the Luhn check digit over 80840 + the 9 digits."""
    digits = "80840" + nine_digits
    total = 0
    for i, ch in enumerate(reversed(digits)):
        d = int(ch)
        if i % 2 == 0:  # positions that get doubled once the check digit is appended
            d *= 2
            if d > 9:
                d -= 9
        total += d
    return nine_digits + str((10 - total % 10) % 10)


def mrn() -> str:
    return "MRN" + str(random.randint(1000000, 9999999))


# ---------------------------------------------------------------------------
# Freight shipments
# ---------------------------------------------------------------------------
FREIGHT_COLS = ["shipment_id", "mode", "house_bill", "carrier", "origin", "destination", "eta", "arrived_on",
                "customs_status", "broker", "last_free_day", "delivered_on", "consignee", "pieces", "weight_kg",
                "value_usd"]
CB = "Coastal Customs Brokerage"
GL = "Garden State Brokers"
FREIGHT = [
    # (row values..., [expected rule ids])
    (["SHP-2201", "AIR", "NBA-261210-11", "Skyline Cargo Airlines", "HKG", "ORD", "2026-12-15", "2026-12-15", "Released", CB, "2026-12-17", "2026-12-16", "Copperleaf Electronics", "92", "1096", "7600"], []),
    (["SHP-2202", "AIR", "NBA-261212-14", "Eastwind Air Cargo", "PVG", "JFK", "2026-12-18", "2026-12-18", "Released", GL, "2026-12-20", "2026-12-19", "Northgate Office Systems", "39", "762", "26550"], []),
    (["SHP-2203", "OCEAN", "NBO-261114-08", "Bluewater Consolidators", "CNNGB", "USNYC", "2026-12-14", "2026-12-14", "Released", GL, "2026-12-18", "", "Northgate Home Goods", "8", "2240", "10320"], ["FR-12"]),
    (["SHP-2204", "AIR", "NBA-261207-03", "Atlantic Bridge Airways", "FRA", "EWR", "2026-12-19", "2026-12-19", "Hold", CB, "2026-12-21", "", "Ridgeline Industrial Supply", "5", "2130", "38450"], ["FR-11"]),
    (["SHP-2205", "AIR", "NBA-261210-04", "Eastwind Air Cargo", "SGN", "ATL", "12/20/2026", "20-Dec-2026", "released", CB, "2026-12-22", "", "Peachtree Apparel Group", "110", "1508", "27480"], []),
    (["SHP-2206", "OCEAN", "NBO-261112-09", "Bluewater Consolidators", "VNSGN", "USSAV", "2026-12-12", "2026-12-12", "Released", CB, "2026-12-16", "", "Summit Fitness Gear", "6", "4050", "11400"], ["FR-12"]),
    (["SHP2207", "AIR", "NBA-261205-05", "Eastwind Air Cargo", "TPE", "LAX", "2026-12-15", "2026-12-15", "Released", CB, "2026-12-17", "2026-12-16", "Westfield Hardware Distributors", "4", "1520", "17400"], ["FR-02"]),
    (["SHP-2208", "AIR", "NBA-261204-06", "Atlantic Bridge Airways", "BOM", "JFK", "2026-12-17", "2026-12-17", "Released", "", "2026-12-19", "2026-12-18", "Ironbound Pump & Valve", "5", "2680", "17040"], ["FR-10"]),
    (["SHP-2209", "TRUCK", "NBT-261218-02", "Harbor Line LTL", "MEX", "LRD", "2026-12-22", "", "Not Filed", CB, "", "", "Westfield Hardware Distributors", "12", "5400", "21800"], ["FR-04"]),
    (["SHP-2210", "AIR", "NBA-261209-10", "Eastwind Air Cargo", "KUL", "ATL", "2026-12-18", "2026-12-18", "Released", CB, "2026-12-20", "2026-12-19", "Magnolia Medical Supply", "3", "930", "15600"], []),
    (["SHP-2210", "AIR", "NBA-261209-10", "Eastwind Air Cargo", "KUL", "ATL", "2026-12-18", "2026-12-18", "Released", CB, "2026-12-20", "2026-12-19", "Magnolia Medical Supply", "3", "930", "15600"], ["FR-03"]),
    (["SHP-2212", "AIR", "NBA-261208-11", "Atlantic Bridge Airways", "CDG", "JFK", "2026-12-16", "2026-12-16", "Released", GL, "2026-12-18", "2026-12-17", "Ironbound Pump & Valve", "4", "0", "24400"], ["FR-06"]),
    (["SHP-2213", "AIR", "NBA-261211-07", "Skyline Cargo Airlines", "PEN", "ORD", "2026-12-16", "2026-12-16", "Released", CB, "2026-12-18", "2026-12-17", "Copperleaf Electronics", "1200", "12,400", "4450"], ["FR-07"]),
    (["SHP-2214", "OCEAN", "NBO-261110-12", "Bluewater Consolidators", "CNXMN", "USNYC", "2026-02-30", "", "Filed", GL, "", "", "Northgate Home Goods", "8", "1440", "5760"], ["FR-08"]),
    (["SHP-2215", "AIR", "NBA-261213-15", "Skyline Cargo Airlines", "HKG", "ORD", "2026-12-19", "2026-12-19", "Released", CB, "2026-12-21", "2026-12-18", "Copperleaf Electronics", "14", "220", "3900"], ["FR-09"]),
    (["SHP-2216", "OCEAN", "NBO-261116-16", "Bluewater Consolidators", "CNSHA", "USNYC", "2026-12-17", "", "Filed", GL, "", "", "Northgate Home Goods", "10", "3100", "14200"], ["FR-13"]),
    (["SHP-2217", "AIR", "NBA-261214-17", "Eastwind Air Cargo", "JFKX", "MIA", "2026-12-18", "2026-12-18", "Released", CB, "2026-12-20", "2026-12-19", "Bayview Auto Parts", "6", "410", "8800"], ["FR-14"]),
    (["SHP-2218", "AIR", "NBA-261215-18", "Atlantic Bridge Airways", "AMS", "EWR", "2026-12-19", "2026-12-19", "Pending", CB, "2026-12-21", "2026-12-20", "Ridgeline Industrial Supply", "3", "260", "6100"], ["FR-05"]),
    (["SHP-2219", "AIR", "NBA-261215-19", "  Atlantic   Bridge Airways ", "LHR", "EWR", "2026-12-18", "2026-12-18", "Released", CB, "2026-12-20", "2026-12-19", "Ridgeline Industrial Supply", "2", "88", "2950"], []),
    (["SHP-2220", "OCEAN", "NBO-261117-20", "Bluewater Consolidators", "CNNGB", "USNYC", "Dec 13, 2026", "2026-12-13", "Released", GL, "2026-12-17", "2026-12-16", "Northgate Home Goods", "12", "3600", "$18,450.00"], []),
    (["SHP-2221", "AIR", "NBA-261216-21", "Skyline Cargo Airlines", "ICN", "ORD", "2026-12-20", "2026-12-20", "Released", CB, "2026-12-22", "", "Copperleaf Electronics", "7", "640", "9900"], []),
    (["SHP-2222", "OCEAN", "NBO-261118-22", "Bluewater Consolidators", "VNSGN", "USSAV", "2026-12-15", "2026-12-15", "Hold", CB, "2026-12-20", "", "Summit Fitness Gear", "9", "5100", "13800"], ["FR-11", "FR-12"]),
    (["SHP-2223", "AIR", "NBA-261219-23", "Eastwind Air Cargo", "TPE", "LAX", "2026-12-23", "", "Not Filed", CB, "", "", "Westfield Hardware Distributors", "3", "390", "4100"], []),
    (["SHP-2224", "OCEAN", "NBO-261119-24", "Bluewater Consolidators", "CNXMN", "USNYC", "2026-12-16", "2026-12-16", "Released", GL, "2026-12-20", "2026-12-18", "Northgate Home Goods", "6", "1800", "7300"], []),
    # A comma inside an unquoted name: the row splits into 17 values and every field after it shifts.
    (["SHP-2225", "OCEAN", "NBO-261120-25", "Bluewater Consolidators", "VNSGN", "USSAV", "2026-12-14", "2026-12-14", "Released", CB, "2026-12-18", "2026-12-17", "Summit Fitness, Inc", "6", "4050", "11400"], ["FILE-03", "FR-07"]),
]

# ---------------------------------------------------------------------------
# AP invoices
# ---------------------------------------------------------------------------
AP_COLS = ["invoice_no", "vendor_id", "vendor_name", "invoice_date", "due_date", "amount", "currency", "po_number",
           "gl_code", "cost_center", "approver", "approved", "payment_status"]
AP = [
    (["INV-50101", "V1001", "Northwind Paper Co.", "2026-12-01", "2026-12-31", "1250.00", "USD", "PO-7781", "6100", "CC-210", "R. Patel", "Y", "Open"], []),
    (["INV-50102", "V1002", "Delta Freight Services", "2026-12-03", "2027-01-02", "8450.00", "USD", "PO-7790", "5200", "CC-300", "M. Chen", "Y", "Scheduled"], []),
    (["INV-50103", "V1003", "Keystone Office Interiors", "2026-12-05", "2027-01-05", "$18,400.00", "USD", "PO-7802", "6200", "CC-210", "", "N", "Open"], ["AP-10"]),
    (["INV-50104", "V1004", "Harbor Point Janitorial", "2026-12-06", "2027-01-05", "7850.00", "USD", "", "6150", "CC-110", "R. Patel", "Y", "Open"], ["AP-08"]),
    (["INV-50105", "V1999", "Quick Print Solutions", "2026-12-07", "2027-01-06", "640.00", "USD", "", "6100", "CC-210", "R. Patel", "Y", "Open"], ["AP-02"]),
    (["INV-50106", "V1005", "Summit IT Partners", "2026-11-23", "2026-12-23", "4300.00", "USD", "PO-7766", "7100", "CC-400", "J. Ortiz", "N", "Open"], ["AP-11"]),
    (["INV-50107", "V1006", "Garden State Utilities", "2026-11-15", "2026-12-15", "2180.40", "USD", "", "5100", "CC-110", "M. Chen", "Y", "Open"], ["AP-13"]),
    (["INV-50101", "V1001", "Northwind Paper Co.", "2026-12-01", "2026-12-31", "1250.00", "USD", "PO-7781", "6100", "CC-210", "R. Patel", "Y", "Open"], ["AP-03", "AP-12"]),
    (["INV-50109", "V1007", "Metro Courier Group", "2026-12-08", "2027-01-07", "-250.00", "USD", "", "5200", "CC-300", "M. Chen", "Y", "Open"], ["AP-04"]),
    (["INV-50110", "V1008", "Lakeside Catering", "2026-12-09", "2027-01-08", "980.00", "US$", "", "6150", "CC-210", "R. Patel", "Y", "Open"], ["AP-05"]),
    (["INV-50111", "V1009", "Pioneer Safety Supply", "2026-12-10", "2026-12-05", "1420.00", "USD", "", "5100", "CC-110", "J. Ortiz", "Y", "Paid"], ["AP-06"]),
    (["INV-50112", "V1010", "Crescent Legal LLP", "2027-01-15", "2027-02-14", "3600.00", "USD", "", "6200", "CC-500", "J. Ortiz", "Y", "Open"], ["AP-07"]),
    (["INV-50113", "V1002", "Delta Freight Services", "2026-12-11", "2027-01-10", "2275.00", "USD", "", "9999", "CC-300", "M. Chen", "Y", "Open"], ["AP-09"]),
    (["INV-50114", "V1011", "Atlas Equipment Rental", "2026-12-08", "2027-01-07", "3980.00", "USD", "", "7100", "CC-400", "J. Ortiz", "Y", "Open"], []),
    (["INV-50114A", "V1011", "Atlas Equipment Rental", "2026-12-08", "2027-01-07", "3,980.00", "USD", "", "7100", "CC-400", "J. Ortiz", "Y", "Open"], ["AP-12"]),
    (["INV-50116", "V1012", "Bright Path Staffing", "2026-12-12", "2027-01-11", "2,300", "usd", "", "6100", "CC-500", "R. Patel", "Yes", "Open"], []),
    (["", "V1001", "Northwind Paper Co.", "2026-12-13", "2027-01-12", "415.00", "USD", "", "6100", "CC-210", "R. Patel", "Y", "Open"], ["AP-01"]),
    (["INV-50118", "V1004", "Harbor Point Janitorial", "12/14/2026", "01/13/2027", "1100.00", "USD", "", "6150", "CC-110", "r. patel", "Y", "paid"], []),
    (["INV-50119", "V1005", "Summit IT Partners", "2026-12-14", "2027-01-13", "2650.00", "USD", "", "7100", "CC-400", "J. Ortiz", "Y", "Open"], []),
    (["INV-50120", "V1006", "Garden State Utilities", "2026-11-22", "2026-12-22", "12,500.00", "USD", "PO-7811", "5100", "CC-110", "J. Ortiz", "no", "Open"], ["AP-11"]),
]

# ---------------------------------------------------------------------------
# Imaging orders
# ---------------------------------------------------------------------------
IM_COLS = ["order_id", "accession", "mrn", "patient_dob", "sex", "modality", "exam_code", "priority", "ordered_at",
           "scheduled_at", "performed_at", "ordering_npi", "department", "contrast", "egfr", "pregnancy_status"]
N1, N2, N3, N4 = npi("104729381"), npi("119934576"), npi("132085547"), npi("145612398")
IM = [
    (["ORD-90001", "ACC26120001", mrn(), "1958-04-12", "M", "XR", "XR-CHEST-2V", "ROUTINE", "2026-12-20 14:10", "2026-12-21 09:00", "", N1, "Outpatient", "N", "", ""], []),
    (["ORD-90002", "ACC26120002", mrn(), "1990-07-03", "F", "CT", "CT-ABD-PEL", "STAT", "2026-12-21 05:30", "2026-12-21 06:00", "", N2, "ED", "Y", "72", "Not pregnant"], ["IM-10"]),
    (["ORD-90003", "ACC26120003", mrn(), "1971-11-30", "M", "MR", "MR-BRAIN", "URGENT", "2026-12-20 02:00", "2026-12-21 10:00", "", N3, "Inpatient", "N", "", ""], ["IM-11"]),
    (["ORD-90004", "ACC26120004", mrn(), "1949-02-17", "M", "CT", "CT-HEAD", "ROUTINE", "2026-12-20 11:00", "2026-12-21 13:00", "", N1, "Outpatient", "Y", "", ""], ["IM-12"]),
    (["ORD-90005", "ACC26120005", mrn(), "1952-09-08", "M", "CT", "CT-CHEST", "ROUTINE", "2026-12-20 12:30", "2026-12-21 14:00", "", N4, "Outpatient", "Y", "24", ""], ["IM-13"]),
    (["ORD-90006", "ACC26120001", mrn(), "1983-01-25", "M", "XR", "XR-KNEE-3V", "ROUTINE", "2026-12-20 15:00", "2026-12-21 10:30", "", N2, "Outpatient", "N", "", ""], ["IM-02"]),
    (["ORD-90007", "ACC26120007", "MRN12345", "1977-06-14", "M", "US", "US-ABD", "ROUTINE", "2026-12-20 09:20", "2026-12-21 11:00", "", N3, "Outpatient", "N", "", ""], ["IM-03"]),
    (["ORD-90008", "ACC26120008", mrn(), "2031-05-02", "M", "XR", "XR-HAND-3V", "ROUTINE", "2026-12-20 10:05", "2026-12-21 11:30", "", N1, "Outpatient", "N", "", ""], ["IM-04"]),
    (["ORD-90009", "ACC26120009", mrn(), "1966-03-19", "M", "CAT", "CT-HEAD", "ROUTINE", "2026-12-20 13:40", "2026-12-21 15:00", "", N4, "Outpatient", "N", "", ""], ["IM-05", "IM-07"]),
    (["ORD-90010", "ACC26120010", mrn(), "1995-12-01", "M", "XR", "XR-CHEST-2V", "ASAP", "2026-12-21 06:10", "2026-12-21 08:30", "", N2, "ED", "N", "", ""], ["IM-06"]),
    (["ORD-90011", "ACC26120011", mrn(), "1988-08-22", "M", "MR", "CT-HEAD", "ROUTINE", "2026-12-20 16:20", "2026-12-21 16:00", "", N3, "Outpatient", "N", "", ""], ["IM-07"]),
    (["ORD-90012", "ACC26120012", mrn(), "1961-10-10", "M", "XR", "XR-SPINE-L", "ROUTINE", "2026-12-20 08:45", "2026-12-21 09:30", "", "1234567890", "Outpatient", "N", "", ""], ["IM-08"]),
    (["ORD-90013", "ACC26120013", mrn(), "1979-05-05", "M", "US", "US-RENAL", "ROUTINE", "2026-12-20 16:00", "2026-12-20 15:00", "", N1, "Inpatient", "N", "", ""], ["IM-09"]),
    (["ORD-90014", "ACC26120014", mrn(), "1993-02-28", "F", "CT", "CT-SINUS", "ROUTINE", "2026-12-20 10:30", "2026-12-21 12:00", "", N4, "Outpatient", "N", "", ""], ["IM-14"]),
    (["ORD-90015", "ACC26120015", mrn(), "1957-07-07", "M", "XR", "XR-PELVIS", "ROUTINE", "2026-12-20 10:00", "2026-12-20 10:30", "2026-12-20 09:15", N2, "Inpatient", "N", "", ""], ["IM-15"]),
    (["ORD-90016", "ACC26120016", mrn(), "2001-09-14", "M", "XR", "XR-WRIST-3V", "STAT", "2026-12-21 07:40", "2026-12-21 07:45", "", N3, "ED", "N", "", ""], []),
    (["ORD-90017", "ACC26120017", mrn(), "1945-12-24", "M", "CT", "CT-HEAD", "STAT", "2026-12-21 04:00", "2026-12-21 04:10", "2026-12-21 04:50", N1, "ED", "N", "", ""], []),
    (["ORD-90018", "ACC26120018", mrn(), "1969-04-02", "M", "xr", "XR-SHOULDER", "routine", "12/20/2026 3:15 PM", "12/21/2026 10:15 AM", "", N4, "Outpatient", "no", "", ""], []),
    (["ORD-90019", "ACC26120019", mrn(), "1984-11-11", "F", "US", "US-ABD", "ROUTINE", "2026-12-20 11:45", "2026-12-21 13:30", "", N2, "Outpatient", "N", "", ""], []),
    (["ORD-90020", "ACC26120020", mrn(), "1950-01-30", "M", "NM", "NM-BONE", "ROUTINE", "2026-12-20 09:00", "2026-12-21 08:30", "", N3, "Outpatient", "N", "", ""], []),
    (["ORD-90021", "", mrn(), "1972-03-03", "M", "XR", "XR-ANKLE-3V", "ROUTINE", "2026-12-20 17:10", "2026-12-21 09:45", "", N1, "Outpatient", "N", "", ""], ["IM-01"]),
    (["ORD-90022", "ACC26120022", mrn(), "1986-06-06", "F", "CT", "CT-ABD-PEL", "URGENT", "2026-12-21 01:00", "2026-12-21 09:00", "", N4, "Inpatient", "Y", "65", "Not pregnant"], []),
]

FEEDS = [
    ("Freight shipments", "freight_shipments_20261221.csv", FREIGHT_COLS, FREIGHT, 0),
    ("AP invoices", "ap_invoices_20261221.csv", AP_COLS, AP, 0),
    ("Imaging orders", "imaging_orders_20261221.csv", IM_COLS, IM, 0),
]


def write_feed(path: Path, cols: list[str], rows: list) -> None:
    with path.open("w", newline="") as f:
        f.write(",".join(cols) + "\r\n")
        for values, _ in rows:
            out = []
            for v in values:
                if "Summit Fitness, Inc" == v:
                    out.append(v)  # deliberately unquoted: this row splits into an extra value
                elif any(ch in v for ch in ',"'):
                    out.append('"' + v.replace('"', '""') + '"')
                else:
                    out.append(v)
            f.write(",".join(out) + "\r\n")


def main() -> None:
    INBOX.mkdir(exist_ok=True)
    TESTS.mkdir(exist_ok=True)
    expected = []
    for feed, filename, cols, rows, _ in FEEDS:
        write_feed(INBOX / filename, cols, rows)
        key_index = 0
        for i, (values, rules) in enumerate(rows, start=1):
            for rule in rules:
                expected.append({"feed": feed, "row": i + 1, "key": values[key_index], "rule": rule})
    with (TESTS / "expected_issues.csv").open("w", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=["feed", "row", "key", "rule"])
        writer.writeheader()
        writer.writerows(expected)
    print(f"Wrote 3 feeds to {INBOX} and {len(expected)} expected issues to tests/expected_issues.csv")


if __name__ == "__main__":
    main()
