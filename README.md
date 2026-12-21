# Excel VBA Data QA Automation

One Excel workbook that checks incoming data files before anyone works from them. It picks up every new CSV in an inbox folder and cleans what it safely can. It checks each row against rules kept on a sheet. Then it puts what needs action today at the top, with the owner and the next step.

The same engine runs three made-up feeds: freight shipments, accounts payable invoices and hospital imaging orders.

![Urgent sheet after a sample run](docs/urgent_sheet.png)

## What it does

1. **Picks up new files.** Every CSV in `inbox/` whose name matches a feed on the Feeds sheet. After the run, each file moves to `archive/`.
2. **Checks the file itself.** It flags missing columns and columns nobody expects. It also flags rows with too many or too few values, such as a comma inside an unquoted name.
3. **Cleans values and logs every change.** It removes extra spaces and fixes case. It turns mixed dates (12/20/2026, 20-Dec-2026, Dec 13, 2026) into 2026-12-20. It turns "$18,450.00" into 18450 and "Yes"/"no" into Y/N. The Changes sheet keeps every before and after.
4. **Checks every row against the Rules sheet.** The sample has 46 rules across the three feeds, built from 15 check types.
5. **Flags what is urgent.** Rules marked Urgent go to the Urgent sheet, worst first. An HTML alert is saved in `outbox/`. **Email urgent list** opens an Outlook draft to the owners; it never sends.
6. **Leaves an audit trail.** Run_Log records each file: rows, pass/warn/fail, issues, values cleaned and where the file went.

## Rules live in the workbook, not in the code

Adding or changing a check means editing a row on the Rules sheet. No VBA change is needed.

![Rules sheet](docs/rules_sheet.png)

For example, "a STAT imaging order not done within an hour" is one row:

| Field | Check | Parameter | When | Severity | Urgent |
|---|---|---|---|---|---|
| ordered_at | OLDER_THAN_HOURS | 1 | priority=STAT; performed_at= | High | Y |

The check types:

| Check | Flags a row when |
|---|---|
| REQUIRED | the field is blank |
| PATTERN | the value doesn't match a pattern such as `SHP-####` |
| ONE_OF | the value is not on a list on the Lists sheet |
| NUMBER_RANGE, LESS_THAN, GREATER_THAN | a number is out of bounds, or not a number |
| DATE | the value is not a real date (2026-02-30), or is in the future |
| DATE_ORDER | one date is earlier than another, such as delivered before arrived |
| PREFIX_OF | an exam code doesn't match the order's modality |
| UNIQUE | the same value, or the same mix of fields, appears twice |
| NPI | a provider NPI fails its check digit |
| OLDER_THAN_HOURS, BEFORE_AS_OF, DUE_WITHIN_DAYS | something waits too long, has passed, or is due soon |
| FLAG | the When condition alone, such as a customs hold |

`When` limits a rule to the rows it applies to: `amount>10000`, `arrived_on<>` (not blank), `sex=F; modality=CT`.

## Sample run

Run as of Mon Dec 21, 2026 08:00. Each feed has clean rows, rows that only need cleaning and rows with one seeded problem.

| Feed | Rows | Passed | Warnings | Failed | Issues | Urgent | Values cleaned |
|---|---:|---:|---:|---:|---:|---:|---:|
| Freight shipments | 25 | 9 | 5 | 11 | 18 | 5 | 8 |
| AP invoices | 20 | 6 | 4 | 10 | 15 | 4 | 11 |
| Imaging orders | 22 | 7 | 4 | 11 | 16 | 4 | 5 |
| **Total** | **67** | **22** | **13** | **32** | **49** | **13** | **24** |

What it caught:

- **Freight:** customs holds, last free days that passed with freight still at the terminal, a shipment listed twice, a weight of 0, an ETA of Feb 30, a delivery before arrival and a row split by a comma in the consignee name.
- **AP invoices:** the same invoice sent twice, a vendor missing from the vendor master, an $18,400 invoice with no approver and a $7,850 invoice with no PO. It also caught invoices due in 1 to 2 days that are not approved, a past-due unpaid invoice and a due date before the invoice date.
- **Imaging orders:** a STAT order waiting 2.5 hours, an urgent order waiting 30 hours, and contrast ordered with no eGFR or with an eGFR of 24. It also caught an NPI that fails its check digit, a duplicate accession number, a CT exam code on an MR order and a female CT patient with no pregnancy status.

![Control sheet](docs/control_sheet.png)

On each feed sheet, the cleaned rows carry a QA status, and the problem cells are highlighted:

![Freight sheet](docs/freight_sheet.png)

The workbook after this run, without macros, is in [`sample_output/`](sample_output/), along with the alert it wrote.

## Try it

1. Download the repo (**Code > Download ZIP**) and unzip it. Keep `DataQA_Automation.xlsm` next to the `inbox` folder.
2. Windows blocks macros in files downloaded from the internet. Right-click the .xlsm, choose **Properties**, tick **Unblock** and click OK. Microsoft explains this [here](https://learn.microsoft.com/en-us/microsoft-365-apps/security/internet-macros-blocked).
3. Open it and click **Enable Content**. On the Control sheet, click **Run QA**, then start on the Urgent sheet.
4. **Reset demo** moves the sample files back to the inbox and clears the results.

On a Mac, Excel may ask for permission to open the inbox folder. If the workbook sits in a OneDrive folder, type the local inbox and archive paths in B7 and B8.

## Use it on your own files

1. Add the feed on the Feeds sheet: file name prefix, data sheet, key field, owner and owner email.
2. Add a sheet with the data sheet's name.
3. List the feed's columns on the Fields sheet, each with a clean type.
4. Add rules on the Rules sheet.

## How it's built and tested

- **`src/`** holds the VBA as plain .bas files, so the code is easy to read and compare on GitHub. It is pure VBA with no library references. The only Windows-only part is the optional Outlook draft.
- **`build/build_workbook.py`** builds the .xlsm from `src/` and the rule tables.
- **47 self-tests** live in the workbook (**Run self-tests**). They cover CSV parsing, 13 date cases including impossible dates, money formats, NPI check digits, cleaning, When conditions and each time-based check.
- **`build/test_in_libreoffice.py`** runs the macros headless in LibreOffice. It checks that the sample run finds exactly the 49 seeded issues, no more and no fewer. It also checks that the files were archived, the alert was written and Reset demo restores the inbox.

```bash
pip install xlsxwriter ms-ovba openpyxl
python build/generate_feeds.py        # rebuilds the three sample feeds and tests/expected_issues.csv
python build/build_workbook.py        # builds DataQA_Automation.xlsm from src/
python build/test_in_libreoffice.py   # needs LibreOffice
```

## Project layout

| Path | What it is |
|---|---|
| `DataQA_Automation.xlsm` | The workbook |
| `src/modMain.bas` | Buttons: Run QA, self-tests, email draft, reset |
| `src/modQA.bas` | The engine: read, clean, check, write each feed |
| `src/modReport.bas` | Exceptions, Urgent, Changes, Run_Log, Control summary, alert |
| `src/modUtil.bas` | CSV reader, date and number parsing, NPI check, file helpers |
| `src/modTests.bas` | The 47 self-tests |
| `inbox/` | The three sample feeds |
| `build/` | Workbook builder, sample data generator, LibreOffice test, screenshots |
| `tests/expected_issues.csv` | The 49 issues the sample run must find |

## Notes

- All data is synthetic. No real patients, vendors, providers or shipments. MRNs are invented, and the NPIs are generated so they pass the check digit.
- Thresholds such as eGFR 30, $5,000 for a PO and $10,000 for an approver are examples on the Rules sheet. Set them to your own policy.
- Built for Excel 2016 or later on Windows and Mac. Tested by running every macro in LibreOffice's VBA mode.

## About

Built by Ehi Eromosele. I have 8+ years in data quality and analytics, including data validation and cleanup work at Curinos. I also spent 4+ years in freight operations at DSV Air & Sea, and I'm training in radiography, where the imaging checks come from.

More projects: [Freight Import Tracker and Freight Bill Audit](https://github.com/ehi58/freight-import-tracker) and [Shipment Intake and Weight Check](https://github.com/ehi58/shipment-intake-weight-check).
