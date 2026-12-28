"""Builds QA Report.md from work/qa_results.json and the final workbook."""
import json, os, re
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FINAL = os.path.join(ROOT, "Subcontractor Payment Compliance & Document Control System.xlsx")
with open(os.path.join(ROOT, "work", "qa_results.json"), encoding="utf-8") as f:
    data = json.load(f)

def esc(v):
    return str(v).replace("|", "\\|").replace("\n", " ").replace("\r", " ")

# workbook-derived facts
wb = openpyxl.load_workbook(FINAL)
formula_count = 0; max_len = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                formula_count += 1; max_len = max(max_len, len(c.value))

base_note = "Baseline recalculated copy was not found."
if os.path.exists(os.path.join(ROOT, "work", "qa_out", "tests", "calc", "T01.xlsx")):
    ob = openpyxl.load_workbook(os.path.join(ROOT, "work", "qa_out", "tests", "calc", "T01.xlsx"), data_only=True)
    d = ob["Dashboard"]
    def dv(label):
        for r in range(1, 200):
            if d.cell(r, 1).value == label:
                return d.cell(r, 2).value
        return None
    pr = ob["Payment Requests"]
    def pval(pid, col):
        for r in range(4, 204):
            if pr.cell(r, 1).value == pid:
                return pr.cell(r, col).value
        return None
    base_note = (f"Baseline recalculated snapshot (LibreOffice, {data['date']}): {dv('Total Subcontractors')} subcontractors, {dv('Total Payment Requests')} payment requests; "
                 f"Eligible Payment Requests (Documents Compliant) {dv('Eligible Payment Requests')}; Payment Requests Approved by Exception {dv('Payment Requests Approved by Exception')}; "
                 f"Blocked Payment Requests (Final Document Eligibility) {dv('Blocked Payment Requests')}; Document Exceptions Applied (Document-Level) {dv('Document Exceptions Applied (Document-Level)')}; "
                 f"Financial Validation Failures {dv('Financial Validation Failures')}; Data Quality Failures {dv('Data Quality Failures')}; Overall - Documents Still Blocked {dv('Overall - Documents Still Blocked')}; "
                 f"Requested {dv('Total Requested Amount (non-rejected)'):,.2f}, Approved {dv('Total Approved Amount (non-rejected)'):,.2f}, Paid {dv('Total Paid Amount (non-rejected)'):,.2f}, "
                 f"Outstanding {dv('Total Outstanding Amount'):,.2f}, Remaining Contract Balance {dv('Total Remaining Contract Balance'):,.2f}; document requirements not approved {dv('Document Requirements Not Approved')}; overdue follow-ups {dv('Overdue Follow-Ups') if dv('Overdue Follow-Ups') is not None else dv('Overdue Follow-ups')}. "
                 f"PR-018 (valid W-9 Only exception): Document Compliance Result `{pval('PR-018', 13)}`, Exception Status `{pval('PR-018', 14)}`, Final Document Eligibility `{pval('PR-018', 15)}`, Document Exception Result `{pval('PR-018', 25)}`, Financial Validation Result `{pval('PR-018', 26)}`, Data Quality Validation Result `{pval('PR-018', 27)}`, Overall Operational Status `{pval('PR-018', 28)}`. "
                 f"PR-001: Overall Operational Status `{pval('PR-001', 28)}`; PR-015: `{pval('PR-015', 28)}`; PR-017: `{pval('PR-017', 28)}`.")

lines = []
A = lines.append
A("# QA Report - Subcontractor Payment Compliance & Document Control System (SPCDS)")
A("")
A(f"QA date: {data['date']}  ")
A("Workbook: `Subcontractor Payment Compliance & Document Control System.xlsx`  ")
A("Calculation engine used for QA: LibreOffice Calc 26.2.2.2 (headless open/recalculate/save round-trip).  ")
A("Workbook generation: Python 3.12 with openpyxl 3.1.5.  ")
A("QA copies: `work/qa_out/tests/` (each copy is edited, recalculated by LibreOffice, then read back).  ")
A("Raw results: `work/qa_results.json`.")
A("")
A("## 1. Release-readiness summary")
A("")
A(f"- Functional QA tests passed: **{data['passed']} of {len(data['tests'])}**.")
A(f"- Functional QA tests failed: **{data['failed']}**.")
A(f"- Technical checks passed: **{len(data['technical']) - data['tech_failed']} of {len(data['technical'])}** (failed: **{data['tech_failed']}**).")
A("- Tests not performed: Microsoft Excel opening/recalculation/UI checks; visual layout/print/screenshot review; full-capacity load test with all documented rows populated at once; multi-user/co-authoring; older Excel versions.")
A("- Tested capacity: first available rows, middle rows, and last supported rows (rows 203 / 1003 / 503), including documents at Document Register row 1003, duplicate IDs and duplicate approvals at rows 202-203, and an exception on a request at row 203. A full 200/200/1,000/200/200/500 load test was NOT performed.")
A("- Remaining limitations: manual Audit Log is not tamper-proof; typed names are not verified identities; workbook is not legal advice and does not certify document validity; document exceptions never bypass financial or data-quality failures; Final Document Eligibility is document-only while Overall Operational Status shows the combined category.")
A("")
A("## 2. Hardening changes implemented")
A("")
A("### Separate status fields")
A("- Payment Requests now has separate calculated columns: Document Compliance Result (M), Exception Status (N), Final Document Eligibility (O), Document Exception Result (Y), Financial Validation Result (Z), Data Quality Validation Result (AA), and Overall Operational Status (AB). Existing columns A-X are preserved.")
A("- Overall Operational Status applies this precedence: Data Quality Failure, Financial Validation Failure, Documents Still Blocked, Documents Accepted by Exception, Documents Compliant, Review Required. It is not a payment approval or a payment status.")
A("- Final Document Eligibility is document-only. It can show Approved Exception while Financial Validation Result or Data Quality Validation Result shows a failure; Overall Operational Status shows the failure category.")
A("- Financial Validation Result checks negative amounts, missing/zero requested amounts, paid above approved, approved above requested, rejected requests with amounts, Paid status requirements (approved/paid amounts, payment date, payment reference), Paid below approved, Partially Paid conflicts, payment status without approved amount, paid amount with non-payment status, Approved status with paid amount (warning), and approved subcontractor totals above contract. It does not depend on document exceptions.")
A("- Data Quality Validation Result checks Duplicate Request ID, unknown or missing Subcontractor ID, and missing required request fields (Request ID, Subcontractor ID, Project, Billing Period, Invoice Number, Submission/Due Dates, Payment Status).")
A("### Approval and exception semantics")
A("- Approval Tracker column E is relabelled Approval / Exception Decision and column O is Final Document Eligibility (auto). New column T Decision Interpretation states what the decision means.")
A("- Ordinary Approved means a payment approval decision; it never authorizes a document exception. Approved Exception means exception authorization only; it is not payment approval. Pending, Under Review, On Hold, and Rejected never authorize an exception. The interpretation column also warns when ordinary Approved exists while documents are blocked.")
A("- Exception authorization still requires ALL of: exactly one Approval Tracker row; valid unique existing Payment Request ID; Approval Status = Approved Exception; Exception Approved? = Yes; Decision Date, Decision By, Exception Reason, Exception Scope, Exception Authorized By, and Exception Approval Date populated; and a valid scope matching an actual blocking requirement. Failures fail closed.")
A("- Document-specific scopes waive only their exact requirement. Full Request Override - All Documents is explicit, waives all five document requirements only, keeps the original compliance result visible, and never bypasses duplicate IDs, ambiguous records, unknown subcontractor IDs, missing/invalid required data, or financial validation failures.")
A("### Audit Log")
A("- Audit Log has 13 columns: Audit ID, Date, Related Record ID, Record Type, Previous Status, New Status, User / Reviewer, Explanation, Payment Request ID, Action Type, Recorded By, Authorizing Person (typed), Related Approval / Document Reference. Rows 4-503 are unlocked inputs; table `tblAudit` covers A3:M503.")
A("- The sheet legend and User Guide state that entries are manual, Excel cannot auto-log without macros, manual entries are not tamper-proof, typists may differ from authorizers/approvers, and typed names are not verified identities.")
A("### Dashboard and documentation")
A("- Dashboard metrics now use Overall Operational Status for Eligible Payment Requests (Documents Compliant) and Payment Requests Approved by Exception (Documents Accepted by Exception); adds Document Exceptions Applied (Document-Level), Financial Validation Failures, Data Quality Failures, and Overall - Documents Still Blocked.")
A("- A new Operational Status Summary table shows counts for Data Quality Failure, Financial Validation Failure, Documents Still Blocked, Documents Accepted by Exception, Documents Compliant, Review Required. Existing 4 charts and their summary tables remain intact.")
A("- User Guide, Settings definitions/notes/legal text, and README were updated to match the formulas. The workbook keeps 10 worksheets, sample data, tables, styling, validations, protection, conditional formatting, and documented capacities; no VBA, macros, external APIs, or external links.")
A("")
A("## 3. Previously fixed issues preserved")
A("- Strict allowlist eligibility: only Approved and Not Required pass; Expiring Soon is accepted only when the Settings policy is No; Missing, Received - Awaiting Review, Rejected, Needs Revision, Expired, strict Expiring Soon, Ambiguous, and Data Issue - Missing Expiry block.")
A("- One-row-per-payment-request Compliance Checklist rows 4-203; subcontractor-level W-9/COI matching with blank Related Payment Request; Active-only document matching; ambiguous active matches block.")
A("- Duplicate IDs, wrong subcontractor links, wrong request links, and data-quality issues remain visible and blocking.")
A("- Approval records never change original document results and never mark payments paid.")
A("")
A("## 4. Executed functional tests")
A("")
A("| ID | Test | Input change | Expected | Actual | Relevant cells | Result |")
A("|---|---|---|---|---|---|---|")
for t in data["tests"]:
    A(f"| {esc(t['id'])} | {esc(t['name'])} | {esc(t['input'])} | {esc(t['expected'])} | {esc(t['actual'])} | {esc(t.get('cells',''))} | **{esc(t['status'])}** |")
A("")
A("Test groups: original compliance/financial/scalability tests T01-T30 (32 runs including T10a/T10b and T16a/T16b); exception regression EX-01 to EX-25; mandatory hardening tests HR-01 to HR-44 with HR-23A-E and HR-24A-E covering every document-specific scope; boundary tests BD-01 to BD-07. Each run edits a fresh copy, recalculates with LibreOffice Calc, and reads back values. Failures are shown above and are not hidden.")
A("Runs: " + str(len(data["tests"])) + " total. All test results above were observed after LibreOffice recalculation, not inferred from formulas.")
A("")
A("## 5. Technical verification (executed)")
A("")
A("| Check | Result | Detail |")
A("|---|---|---|")
for c in data["technical"]:
    A(f"| {esc(c['name'])} | **{esc(c['status'])}** | {esc(c['detail'])} |")
A("")
A("Workbook-derived checks:")
A(f"- Delivered workbook contains {formula_count:,} formulas; longest formula is {max_len:,} characters (Excel limit is 8,192). Formula parenthesis scan, #REF!/#NAME? scan, external-link/VBA scan, and LibreOffice error scan are in the technical table above.")
A(f"- {base_note}")
A("- Tables: `tblSubcontractors` A3:W203, `tblPaymentRequests` A3:AB203, `tblDocuments` A3:N1003, `tblCompliance` A3:AK203, `tblApprovals` A3:T203, `tblFollowups` A3:I203, `tblAudit` A3:M503.")
A("- Named ranges: `SubcontractorIDs` and `PaymentRequestIDs` use OFFSET/COUNTA over rows 4-203. Charts (4) retain titled series and Dashboard summary references.")
A("")
A("## 6. Tests and checks NOT performed")
A("")
A("- **Microsoft Excel was not available.** Opening the workbook in Excel, repair messages, Excel recalculation, table auto-expansion, dropdown behavior of named-range lists, validation alerts, sheet protection behavior, and visual chart/conditional-format rendering were NOT verified in Excel.")
A("- Visual layout, print setup, page appearance, and screenshot review were not performed.")
A("- **Full-capacity load testing was not performed.** Boundary rows were tested, but not all 200 subcontractors, 200 payment requests, 200 approvals, 200 follow-ups, 500 audit rows, and 1,000 document rows populated and recalculated together.")
A("- Compatibility with older Excel versions was not tested in Excel. Formulas were scanned for Microsoft 365-only functions and none were found.")
A("- Multi-user editing, SharePoint/OneDrive co-authoring, and password-protected protection were not tested.")
A("- Dashboard chart rendering/labels were checked structurally in the XLSX chart XML; charts were not visually inspected in Excel.")
A("")
A("## 7. Tested capacity and documented limits")
A("")
A("| Sheet / table | Data rows supported | Records | Boundary evidence |")
A("|---|---|---|---|")
A("| Subcontractors (`tblSubcontractors`) | 4-203 | 200 | BD-01 first blank row 22; BD-02 row 103; BD-03/06/07 row 203 |")
A("| Payment Requests (`tblPaymentRequests`) | 4-203 | 200 | BD-01 row 22; BD-02 row 103; BD-03/06/07 row 203; BD-05 duplicate rows 202-203 |")
A("| Compliance Checklist (`tblCompliance`) | 4-203 | 200 (one per Payment Requests row) | Pulled values checked at rows 22, 103, 203 |")
A("| Document Register (`tblDocuments`) | 4-1003 | 1,000 | BD-01 first blank rows; BD-02 rows 503-506; BD-03 rows 1000-1003; BD-04 Invoice at row 1003; BD-06 COI at row 1002 |")
A("| Approval Tracker (`tblApprovals`) | 4-203 | 200 | BD-01 row 22; BD-02 row 103; BD-03/06/07 row 203; BD-05 duplicate approval rows 202-203 |")
A("| Follow-ups (`tblFollowups`) | 4-203 | 200 | BD-01 first blank row; BD-02 row 103; BD-03/07 row 203 |")
A("| Audit Log (`tblAudit`) | 4-503 | 500 | BD-01 first blank row; BD-02 row 253; BD-03/07 row 503 |")
A("")
A("Records entered outside these rows are not included in formulas, validations, conditional formatting, or Dashboard metrics. Adding capacity requires extending table refs, formulas, validations, conditional formatting, and Dashboard ranges.")
A("")
A("## 8. Remaining limitations and manual steps")
A("")
A("- The workbook is not legal advice and does not certify document validity or compliance. Human review is required.")
A("- The Audit Log is manual and is not tamper-proof. Typed names (Decision By, Exception Authorized By, Recorded By, Authorizing Person) are not verified identities. Recorded By, Authorizing Person, and approving person can be different people; the workbook cannot prove identity or authority.")
A("- Original Document Compliance Result and Compliance Checklist overall result remain document-only and unchanged by exceptions. If other blockers remain, Final Document Eligibility stays blocked and Document Exception Result shows Authorized - Other Blockers Remain (<scope>).")
A("- Document exceptions never waive financial controls, duplicate IDs, unknown Subcontractor IDs, missing required data, Ambiguous records, or Data Issue - Missing Expiry. No financial override is supported.")
A("- Rows must not be inserted, moved, or deleted because Checklist rows map one-to-one with Payment Requests rows. Formulas use COUNTIF/MATCH (case-insensitive; avoid wildcards in IDs).")
A("- Sample data is fictional and dates age over time; sample expiry statuses change as the calendar advances.")
A("- The workbook is an operational tracking tool, not a legally certified compliance system.")
A("")
A("Manual steps:")
A("1. Add each subcontractor in the first blank row of Subcontractors.")
A("2. Register W-9, COI, invoices, and lien waivers in Document Register (blank Related Payment Request for W-9/COI).")
A("3. Complete human review and set Review Status; enter COI expiration dates.")
A("4. Enter payment requests in Payment Requests; adjust Required flags on the matching Compliance Checklist row where contract terms differ.")
A("5. Record approval/exception decisions in Approval Tracker. For exceptions: exactly one row, Approved Exception, Exception Approved? = Yes, complete Decision Date/By, Reason, Scope, Authorized By, Approval Date, and a scope matching a real blocker.")
A("6. Enter Paid Amount, Payment Status, Payment Date, and Payment Reference when paying; check Financial Validation Result and Overall Operational Status.")
A("7. Add manual Audit Log rows with Payment Request ID, Date, Action Type, Recorded By, description, and related approval/document reference; maintain Follow-ups.")
A("8. Use Review > Unprotect Sheet (no password) only when customizing structure or formulas.")
A("")
A("## 9. Deliverables and backups")
A("")
A("- Final workbook: `Subcontractor Payment Compliance & Document Control System.xlsx`")
A("- Generator: `work/build.py`")
A("- QA harness: `work/qa.py`, `work/qa_hr_auth.py`, `work/qa_hr_scope.py`, `work/qa_hr_fin.py`, `work/qa_bd.py`; raw results: `work/qa_results.json`; copies: `work/qa_out/tests/`")
A("- Pre-hardening backup: `work/backup/Subcontractor Payment Compliance & Document Control System - pre-hardening.xlsx`, `build_pre_hardening.py`, `qa_pre_hardening.py`, `make_report_pre_hardening.py`, `QA_Report_pre_hardening.md`, `README_pre_hardening.md`")
A("- Earlier backups: pre-exception-correction files and pre-upgrade files in `work/backup/`.")

out = os.path.join(ROOT, "QA Report.md")
with open(out, "w", encoding="utf-8") as f:
    f.write("\n".join(lines) + "\n")
print("WROTE", out)
