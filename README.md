# Subcontractor Payment Compliance & Document Control System (SPCDS)

A single-file, macro-free Excel workbook for subcontractor payment compliance and document control.

## Files

- `Subcontractor Payment Compliance & Document Control System.xlsx` - final workbook (10 sheets, Excel Tables, formulas, data validation, conditional formatting, 4 charts, sample data).
- `QA Report.md` - QA summary: hardening changes, executed tests, technical checks, tested boundary capacity, limitations, and manual steps.
- `work/build.py` - generator script (Python + openpyxl).
- `work/qa.py` and `work/qa_hr_auth.py`, `work/qa_hr_scope.py`, `work/qa_hr_fin.py`, `work/qa_bd.py` - QA harness and hardening/boundary test modules.
- `work/qa_results.json`, `work/qa.log` - raw structured results and run log (recalculation with LibreOffice Calc 26.2 headless).
- `work/qa_out/tests/` - QA copies used for executed tests.
- `work/backup/` - recoverable backups: pre-hardening workbook, generator, QA harness, report generator, QA report, and README; earlier pre-exception-correction and pre-upgrade backups.

## Key behavior

- Document Register is the source of truth for documents. Only `Active` records match; `Superseded`, `Archived`, and `Void` records are ignored.
- W-9 and COI are subcontractor-level documents (blank Related Payment Request). Invoice, Conditional Lien Waiver, and Unconditional Lien Waiver are payment-request-level documents.
- Multiple Active matches return `Ambiguous` and block eligibility.
- Compliance Checklist has one row per Payment Request (rows 4-203) with W-9, COI, Invoice, Conditional LW, and Unconditional LW blocks. Adding a Payment Request requires no manual checklist rows.
- Eligibility accepts only `Approved` and `Not Required` document results. `Expiring Soon` is configurable in Settings.
- Payment Requests has separate calculated fields: Document Compliance Result, Exception Status, Final Document Eligibility, Document Exception Result, Financial Validation Result, Data Quality Validation Result, and Overall Operational Status. Final Document Eligibility is document-only. Overall Operational Status distinguishes Data Quality Failure, Financial Validation Failure, Documents Still Blocked, Documents Accepted by Exception, Documents Compliant, and Review Required.
- Approval Tracker uses Approval / Exception Decision (`Approved` = ordinary payment approval; `Approved Exception` = exception authorization only, not payment approval) and shows Decision Interpretation. Pending, Under Review, On Hold, and Rejected never authorize an exception.
- Exceptions apply only with exactly one approval row, valid unique existing Payment Request ID, Approval Status = Approved Exception, Exception Approved? = Yes, Decision Date, Decision By, Exception Reason, Exception Scope, Exception Authorized By, Exception Approval Date, and a valid scope matching an actual blocking requirement. Failure to meet any condition fails closed.
- Controlled document scopes (W-9 Only, COI Only, Invoice Only, Conditional Lien Waiver Only, Unconditional Lien Waiver Only) waive only the matching requirement. Full Request Override - All Documents is explicit, waives all five document requirements only, keeps the original compliance result visible, and never bypasses Ambiguous records, Data Issue, duplicate IDs, unknown Subcontractor IDs, missing required data, or financial validation.
- Financial validation is independent of document exceptions. It checks negative amounts, missing/zero requested amounts, paid above approved, approved above requested, rejected requests with amounts, Paid status requirements (approved/paid amounts, payment date, payment reference), Paid below approved, Partially Paid conflicts, payment status without approved amount, paid amount with non-payment status, Approved status with paid amount warning, and approved totals above contract. No financial override is supported.
- Audit Log is manual and has columns for Payment Request ID, Date, Record Type, Previous/New Status, Action Type, Recorded By, Authorizing Person (typed), Explanation, and Related Approval / Document Reference. It is not tamper-proof. Typed names are not verified identities. Recorded By, Authorizing Person, and approving person can differ.
- No macros, VBA, external links, APIs, passwords, or credentials.

## Capacity and testing

| Sheet | Rows | Records | Tested boundary evidence |
|---|---|---|---|
| Subcontractors | 4-203 | 200 | first blank, row 103, row 203 |
| Payment Requests | 4-203 | 200 | row 22, row 103, row 203, duplicate rows 202-203 |
| Compliance Checklist | 4-203 | 200 (one per Payment Request row) | rows 22, 103, 203 |
| Document Register | 4-1003 | 1,000 | first blank rows, rows 503-506, rows 1000-1003, Invoice at row 1003 |
| Approval Tracker | 4-203 | 200 | rows 22, 103, 203, duplicate rows 202-203 |
| Follow-ups | 4-203 | 200 | first blank, row 103, row 203 |
| Audit Log | 4-503 | 500 | first blank, row 253, row 503 |

First, middle, and last supported rows were tested, including an exception at row 203. A full-capacity load test with every documented row populated at once was NOT performed; do not describe the workbook as full-load tested.

## Verification and limitations

- QA used LibreOffice Calc 26.2 headless recalculation. Microsoft Excel was not available. Excel recalculation, dropdown behavior, protection behavior, visual layout, chart rendering, and older Excel versions were not verified in Excel.
- The workbook is an operational tracking tool. It is not legal advice and does not certify document validity or compliance. Human review is required.
- Manual Audit Log entries are not tamper-proof. Typed authorization names are not identity verification. Use your organization's approval controls.
- Final Document Eligibility can show Approved Exception while Financial Validation Result or Data Quality Validation Result shows a failure; Overall Operational Status shows the failure category.
- Adding capacity beyond the documented rows requires extending tables, formulas, validations, conditional formatting, and Dashboard ranges. Do not insert, move, or delete rows because Checklist rows map one-to-one with Payment Requests rows.
