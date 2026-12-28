"""SPCDS generator - Subcontractor Payment Compliance & Document Control System.

Builds the single-file, macro-free workbook. All calculated values are Excel formulas.
Capacity: 200 subcontractors, 200 payment requests, 200 approvals, 200 follow-ups,
1,000 document records, 500 audit rows.
"""
import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList

wb = Workbook()
if "Sheet" in wb.sheetnames:
    del wb["Sheet"]

# ---------------------------------------------------------------- constants
NAVY = "1F3864"; BLUE = "2E5C8A"; CALC = "595959"; REVIEW = "C55A11"
LIGHT = "DCE6F1"; GREEN = "E2EFDA"; GREEN_T = "375623"; RED = "FCE4EC"; RED_T = "9C0006"
AMBER = "FFF2CC"; AMBER_T = "7F6000"; GREY = "F2F2F2"; WHITE = "FFFFFF"
thin = Side(style="thin", color="BFBFBF"); BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
CUR = '"$"#,##0.00'
DATEF = "mm/dd/yyyy"

R1, R2 = 4, 203            # Subcontractors / Payment Requests / Compliance / Approvals / Follow-ups
D1, D2 = 4, 1003           # Document Register
A1, A2 = 4, 503            # Audit Log

S_SUB = "'Subcontractors'"; S_PR = "'Payment Requests'"; S_DOC = "'Document Register'"
S_COMP = "'Compliance Checklist'"; S_APP = "'Approval Tracker'"; S_FU = "'Follow-ups'"
S_AUD = "'Audit Log'"; S_SET = "'Settings'"

SUB_ID_R = f"{S_SUB}!$A${R1}:$A${R2}"
SUB_CONTRACT_R = f"{S_SUB}!$G${R1}:$G${R2}"
SUB_W9_R = f"{S_SUB}!$H${R1}:$H${R2}"
SUB_INS_R = f"{S_SUB}!$I${R1}:$I${R2}"
SUB_TOTREQ_R = f"{S_SUB}!$K${R1}:$K${R2}"
SUB_TOTAPP_R = f"{S_SUB}!$L${R1}:$L${R2}"
SUB_TOTPAID_R = f"{S_SUB}!$M${R1}:$M${R2}"
SUB_OUT_R = f"{S_SUB}!$N${R1}:$N${R2}"
SUB_REM_R = f"{S_SUB}!$O${R1}:$O${R2}"
SUB_WARN_R = f"{S_SUB}!$P${R1}:$P${R2}"

PR_ID_R = f"{S_PR}!$A${R1}:$A${R2}"
PR_SUB_R = f"{S_PR}!$B${R1}:$B${R2}"
PR_REQ_R = f"{S_PR}!$F${R1}:$F${R2}"
PR_APP_R = f"{S_PR}!$G${R1}:$G${R2}"
PR_PAID_R = f"{S_PR}!$H${R1}:$H${R2}"
PR_STATUS_R = f"{S_PR}!$K${R1}:$K${R2}"
PR_OUT_R = f"{S_PR}!$L${R1}:$L${R2}"
PR_RESULT_R = f"{S_PR}!$M${R1}:$M${R2}"
PR_EXCSTATUS_R = f"{S_PR}!$N${R1}:$N${R2}"
PR_FINAL_R = f"{S_PR}!$O${R1}:$O${R2}"
PR_WARN_R = f"{S_PR}!$U${R1}:$U${R2}"
PR_EXCRES_R = f"{S_PR}!$Y${R1}:$Y${R2}"
PR_FIN_R = f"{S_PR}!$Z${R1}:$Z${R2}"
PR_DQ_R = f"{S_PR}!$AA${R1}:$AA${R2}"
PR_OVERALL_R = f"{S_PR}!$AB${R1}:$AB${R2}"

DOC_ID_R = f"{S_DOC}!$A${D1}:$A${D2}"
DOC_SUB_R = f"{S_DOC}!$B${D1}:$B${D2}"
DOC_PR_R = f"{S_DOC}!$C${D1}:$C${D2}"
DOC_EXP_R = f"{S_DOC}!$G${D1}:$G${D2}"
DOC_REV_R = f"{S_DOC}!$H${D1}:$H${D2}"
DOC_STATE_R = f"{S_DOC}!$I${D1}:$I${D2}"
DOC_KEY_R = f"{S_DOC}!$M${D1}:$M${D2}"
DOC_DQ_R = f"{S_DOC}!$N${D1}:$N${D2}"

COMP_REQ_R = f"{S_COMP}!$D${R1}:$H${R2}"      # five Required (Y/N) columns
COMP_B_R = f"{S_COMP}!$B${R1}:$B${R2}"
COMP_RESULT_R = f"{S_COMP}!$AH${R1}:$AH${R2}"
COMP_BLOCK_R = f"{S_COMP}!$AI${R1}:$AI${R2}"
COMP_RES_COLS = [f"{S_COMP}!$M${R1}:$M${R2}", f"{S_COMP}!$R${R1}:$R${R2}",
                 f"{S_COMP}!$W${R1}:$W${R2}", f"{S_COMP}!$AB${R1}:$AB${R2}",
                 f"{S_COMP}!$AG${R1}:$AG${R2}"]
COMP_W9_R = f"{S_COMP}!$M${R1}:$M${R2}"
COMP_COI_R = f"{S_COMP}!$R${R1}:$R${R2}"
COMP_INV_R = f"{S_COMP}!$W${R1}:$W${R2}"
COMP_CLW_R = f"{S_COMP}!$AB${R1}:$AB${R2}"
COMP_UCLW_R = f"{S_COMP}!$AG${R1}:$AG${R2}"

# Controlled exception scope values (Settings list + dropdown)
SCOPE_W9 = "W-9 Only"
SCOPE_COI = "COI Only"
SCOPE_INV = "Invoice Only"
SCOPE_CLW = "Conditional Lien Waiver Only"
SCOPE_UCLW = "Unconditional Lien Waiver Only"
SCOPE_FULL = "Full Request Override - All Documents"
SCOPES = [SCOPE_W9, SCOPE_COI, SCOPE_INV, SCOPE_CLW, SCOPE_UCLW, SCOPE_FULL]

# Exact exception status values (used across Approval Tracker, Payment Requests, Dashboard)
EXC_NONE = "No Exception"
EXC_MULTI = "Review - Multiple Approval Records"
EXC_INCOMPLETE = "Exception Incomplete - Not Applied"
EXC_VALID = "Exception Approved - Human Override"
EXC_NOT_FOUND = "Exception Not Authorized - Payment Request ID Missing or Duplicate"
EXC_NOT_APPROVED = "Exception Not Authorized - Approval Status Is Not Approved Exception"
EXC_NOT_YES = "Exception Not Authorized - Exception Approved? Is Not Yes"
EXC_INVALID_SCOPE = "Exception Not Authorized - Invalid Exception Scope"
EXC_SCOPE_MISMATCH = "Exception Not Applied - Scope Does Not Match Blocking Requirement"

APP_ID_R = f"{S_APP}!$A${R1}:$A${R2}"
APP_PR_R = f"{S_APP}!$B${R1}:$B${R2}"
APP_STATUS_R = f"{S_APP}!$E${R1}:$E${R2}"
APP_EXCYES_R = f"{S_APP}!$H${R1}:$H${R2}"
APP_EXCREASON_R = f"{S_APP}!$I${R1}:$I${R2}"
APP_EXCSCOPE_R = f"{S_APP}!$J${R1}:$J${R2}"
APP_EXCAUTH_R = f"{S_APP}!$K${R1}:$K${R2}"
APP_EXCSTATUS_R = f"{S_APP}!$P${R1}:$P${R2}"
APP_WARN_R = f"{S_APP}!$R${R1}:$R${R2}"

FU_OVERDUE_R = f"{S_FU}!$H${R1}:$H${R2}"
AUD_REC_R = f"{S_AUD}!$D${A1}:$D${A2}"

TODAY = "TODAY()"

# ---------------------------------------------------------------- helpers
def style_title(ws, cell, text):
    ws[cell] = text
    ws[cell].font = Font(size=14, bold=True, color=NAVY)

def legend(ws, text):
    ws["A2"] = text
    ws["A2"].font = Font(italic=True, size=9, color="595959")

def header_row(ws, row, headers, kinds):
    fills = {"in": BLUE, "calc": CALC, "rev": REVIEW}
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=i + 1, value=h)
        c.font = Font(bold=True, color=WHITE, size=10)
        c.fill = PatternFill("solid", fgColor=fills[kinds[i]])
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = 46

def put(ws, r, c, v, fmt=None, wrap=False, bold=False, fill=None, center=False):
    cell = ws.cell(row=r, column=c, value=v)
    if fmt:
        cell.number_format = fmt
    if wrap or center:
        cell.alignment = Alignment(wrap_text=wrap, vertical="top", horizontal="center" if center else "general")
    if bold:
        cell.font = Font(bold=True)
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    cell.border = BORDER
    return cell

def set_format(ws, col, r1, r2, fmt, center=False):
    for r in range(r1, r2 + 1):
        c = ws[f"{col}{r}"]
        c.number_format = fmt
        if center:
            c.alignment = Alignment(horizontal="center", vertical="top")

def unlock(ws, cols, r1, r2):
    for col in cols:
        for r in range(r1, r2 + 1):
            ws[f"{col}{r}"].protection = Protection(locked=False)

def add_list_dv(ws, source, ranges, title, prompt, error, allow_blank=True):
    dv = DataValidation(type="list", formula1=source, allow_blank=allow_blank)
    dv.promptTitle = title; dv.prompt = prompt; dv.showInputMessage = bool(prompt)
    dv.errorTitle = title; dv.error = error; dv.showErrorMessage = True; dv.errorStyle = "stop"
    ws.add_data_validation(dv)
    for rng in ranges:
        dv.add(rng)
    return dv

def add_decimal_dv(ws, ranges, title, error):
    dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    dv.errorTitle = title; dv.error = error; dv.showErrorMessage = True; dv.errorStyle = "stop"
    ws.add_data_validation(dv)
    for rng in ranges:
        dv.add(rng)

def add_date_dv(ws, rng):
    dv = DataValidation(type="date", operator="between", formula1="36526", formula2="73050", allow_blank=True)
    dv.errorTitle = "Date"; dv.error = "Enter a valid date between 2000 and 2100."
    dv.showErrorMessage = True; dv.errorStyle = "stop"
    ws.add_data_validation(dv); dv.add(rng)

def cell_fill(color):
    return PatternFill("solid", bgColor=color)

def eq_rule(text, bg, fg=None, bold=False):
    return CellIsRule(operator="equal", formula=[f'"{text}"'], fill=cell_fill(bg),
                      font=Font(color=fg or "000000", bold=bold))

def if_(cond, a, b):
    """Nested IF helper to keep generated formula parentheses exact."""
    return f"IF({cond},{a},{b})"

def protect(ws):
    if ws.title == "Settings":
        return
    ws.protection.sheet = True
    ws.protection.autoFilter = False
    ws.protection.sort = False
    ws.protection.formatCells = False
    ws.protection.formatColumns = False
    ws.protection.formatRows = False
    ws.protection.selectLockedCells = False
    ws.protection.selectUnlockedCells = False

def doc_result(req, cnt, review, exp, mode, thr):
    """Nested IF returning one strict status for one document requirement.
    mode: require = expiry date mandatory when Approved (COI)
          optional = expiry checked only when a date is entered
          ignore = expiration not evaluated (W-9 when tracking is off)
          w9 = expiration evaluated only when Settings W-9 tracking is Yes
    """
    if mode == "ignore":
        approved = '"Approved"'
    elif mode == "require":
        approved = (f'IF(OR({exp}="",{exp}=0),"Data Issue - Missing Expiry",'
                    f'IF({exp}<{TODAY},"Expired",IF({exp}<={TODAY}+{thr},"Expiring Soon","Approved")))')
    elif mode == "w9":
        approved = (f'IF({TRACK_W9}="Yes",IF(OR({exp}="",{exp}=0),"Data Issue - Missing Expiry",'
                    f'IF({exp}<{TODAY},"Expired",IF({exp}<={TODAY}+{thr},"Expiring Soon","Approved"))),"Approved")')
    else:
        approved = (f'IF(OR({exp}="",{exp}=0),"Approved",'
                    f'IF({exp}<{TODAY},"Expired",IF({exp}<={TODAY}+{thr},"Expiring Soon","Approved")))')
    return (f'IF({req}<>"Yes","Not Required",IF({cnt}=0,"Missing",IF({cnt}>1,"Ambiguous",'
            f'IF({review}="Missing","Missing",IF({review}="Rejected","Rejected",'
            f'IF({review}="Needs Revision","Needs Revision",'
            f'IF({review}<>"Approved","Received - Awaiting Review",{approved})))))))')

# ================================================================ SETTINGS
wsS = wb.create_sheet("Settings")
style_title(wsS, "A1", "Settings - Editable Lists, Thresholds, Policies, and Definitions")
wsS["A2"] = "Edit lists and thresholds on this sheet. Lists feed dropdowns. Thresholds and policies feed formulas. Do not delete header rows."
wsS["A2"].font = Font(italic=True, size=9, color="595959")

lists = [
    ("Payment Status", ["Submitted", "Under Review", "Approved", "Partially Paid", "Paid", "Rejected", "On Hold"]),
    ("Document Type", ["Invoice", "W-9", "Conditional Lien Waiver", "Unconditional Lien Waiver",
                       "Certificate of Insurance", "Contract", "Change Order", "Other"]),
    ("Review Status", ["Received - Awaiting Review", "Pending Review", "Under Review", "Approved",
                       "Rejected", "Needs Revision", "Missing"]),
    ("Record State", ["Active", "Superseded", "Archived", "Void"]),
    ("Follow-up Status", ["Open", "In Progress", "Closed"]),
    ("Yes/No", ["Yes", "No"]),
    ("Project", ["Project A - Office Tower", "Project B - Hospital Wing", "Project C - School Renovation"]),
    ("Reviewer", ["J. Miller", "S. Patel", "R. Chen", "A. Gomez"]),
    ("Approval Status", ["Pending", "Under Review", "Approved", "Approved Exception", "Rejected", "On Hold"]),
    ("Exception Scope", SCOPES),
    ("Compliance Result (reference)", ["Approved", "Missing", "Received - Awaiting Review", "Rejected",
                                       "Needs Revision", "Expired", "Expiring Soon", "Ambiguous",
                                       "Data Issue - Missing Expiry", "Not Required"]),
    ("Record Type", ["Subcontractor", "Payment Request", "Document", "Compliance", "Approval",
                     "Follow-up", "Settings", "Audit"]),
    ("Audit Action Type", ["Approval Decision", "Exception Authorization", "Document Review",
                           "Document Registration", "Payment Update", "Follow-Up", "Data Correction", "Other"]),
]
LIST_H, LIST_S = 4, 5
cols_letters = [chr(ord("A") + i) for i in range(len(lists))]
list_ranges = {}
for i, (name, vals) in enumerate(lists):
    col = cols_letters[i]
    hc = wsS[f"{col}{LIST_H}"]; hc.value = name
    hc.font = Font(bold=True, color=WHITE, size=10)
    hc.fill = PatternFill("solid", fgColor=BLUE)
    hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    hc.border = BORDER
    for j, v in enumerate(vals):
        cell = wsS[f"{col}{LIST_S + j}"]; cell.value = v; cell.border = BORDER
    list_ranges[name] = f"Settings!${col}${LIST_S}:${col}${LIST_S + len(vals) - 1}"
    wsS.column_dimensions[col].width = 22
wsS.row_dimensions[LIST_H].height = 34
maxlen = max(len(v) for _, v in lists)
THR = LIST_S + maxlen + 2
wsS[f"A{THR}"] = "Warning Thresholds and Eligibility Policies"
wsS[f"A{THR}"].font = Font(bold=True, size=12, color=NAVY)
thresholds = [
    ("Insurance / COI expiring within (days)", 30),
    ("Other documents expiring within (days)", 30),
    ("Block eligibility when a document is Expiring Soon (Yes/No)", "Yes"),
    ("Track W-9 expiration date (Yes/No)", "No"),
]
for i, (label, val) in enumerate(thresholds):
    r = THR + 1 + i
    a = wsS[f"A{r}"]; a.value = label; a.border = BORDER
    a.alignment = Alignment(wrap_text=True, vertical="center")
    b = wsS[f"B{r}"]; b.value = val; b.border = BORDER
    b.alignment = Alignment(horizontal="center", vertical="center")
    wsS.row_dimensions[r].height = 28
THR_INS = f"Settings!$B${THR + 1}"
THR_DOC = f"Settings!$B${THR + 2}"
BLOCK_EXP = f"Settings!$B${THR + 3}"
TRACK_W9 = f"Settings!$B${THR + 4}"
dv = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=False)
dv.errorTitle = "Days"; dv.error = "Enter a whole number of days (0 or more)."; dv.showErrorMessage = True; dv.errorStyle = "stop"
wsS.add_data_validation(dv); dv.add(f"B{THR + 1}:B{THR + 2}")
for r in range(THR + 1, THR + 3):
    wsS[f"B{r}"].number_format = "0"
add_list_dv(wsS, list_ranges["Yes/No"], [f"B{THR + 3}", f"B{THR + 4}"], "Yes or No",
            "Select Yes or No.", "Select Yes or No from the list.")
NOTE_R = THR + 6
notes = [
    "COI: an Approved Certificate of Insurance always needs an expiration date. A missing date shows 'Data Issue - Missing Expiry' and blocks eligibility.",
    "Invoices, lien waivers, and W-9: expiration is checked only when a date is entered (W-9 only when 'Track W-9 expiration date' is Yes).",
    "'Block eligibility when a document is Expiring Soon' = Yes treats Expiring Soon as blocking. Select No to allow payment while the document is flagged for renewal.",
    "Exception Scope: W-9 Only, COI Only, Invoice Only, Conditional Lien Waiver Only, and Unconditional Lien Waiver Only each waive only the matching document requirement. The scope must match a blocking requirement or the exception is not applied. Full Request Override - All Documents is a separate, explicit scope that bypasses all five document requirements only, never Ambiguous records, Data Issue, duplicate IDs, unknown Subcontractor IDs, or financial warnings.",
    "Exception authorization: Pending, Rejected, Under Review, Approved, or On Hold Approval Status with exception fields is not authorized. Missing Decision Date, Decision By, Reason, Scope, Authorizing Person, or Approval Date is not authorized. Multiple approval rows are not authorized.",
    "Approval decision meaning: Approval Status = Approved is an ordinary payment approval decision and never authorizes an exception. Approval Status = Approved Exception is an exception authorization only. It is not a payment approval and never marks a payment as paid. Payment Status is the separate payment lifecycle.",
    "Document exceptions affect Final Document Eligibility only. Financial Validation Result, Data Quality Validation Result, and Overall Operational Status are calculated separately. A document exception never clears a financial failure or a data quality failure.",
    "Audit Log is manual and not tamper-proof. Typed names in User / Reviewer, Recorded By, Authorizing Person, and Decision By are not verified identities. The person who records an entry, the person who authorizes an exception, and the person who approves a payment can be different people.",
]
for i, t in enumerate(notes):
    r = NOTE_R + i
    wsS[f"A{r}"] = t
    wsS[f"A{r}"].font = Font(italic=True, size=9, color="595959")
    wsS[f"A{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    wsS.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
    wsS.row_dimensions[r].height = 24

# Definitions on the right (columns O:P)
defs = [
    ("Approved", "Reviewer accepted the document. Accepted for eligibility when the expiration check also passes."),
    ("Missing", "No Active document record matches, or the matching record has Review Status 'Missing'. Blocks."),
    ("Received - Awaiting Review", "A record exists but human review is not complete (Review Status Pending Review, Under Review, or Received - Awaiting Review). Blocks."),
    ("Rejected", "Reviewer rejected the document. Blocks. Obtain a corrected document."),
    ("Needs Revision", "Reviewer requires correction. Blocks. Counted with Rejected Documents."),
    ("Expired", "Approved document is past its expiration date. Blocks."),
    ("Expiring Soon", "Approved document expires within the Settings threshold. Blocks only when the Expiring Soon policy is Yes."),
    ("Ambiguous", "More than one Active document record matches the requirement. Blocks until duplicates are archived, superseded, voided, or corrected."),
    ("Data Issue - Missing Expiry", "Approved COI (or W-9 when tracking is enabled) has no expiration date. Blocks."),
    ("Not Required", "The requirement is set to No for this row. Accepted."),
    ("Superseded / Archived / Void", "Document Register Record State values that are excluded from matching. Only 'Active' records are considered."),
    ("Eligible for Approval", "Every required document result is Approved or Not Required (plus Expiring Soon when the policy allows). No blocking issue exists."),
    ("Blocked - ...", "At least one required document is not acceptable. The Blocking Issues column lists each problem."),
    ("Approved Exception", "Final Document Eligibility label for a valid exception that waives the scoped document requirement and leaves every other requirement acceptable. The original Document Compliance Result stays visible. It is a human override, not proof of document compliance, and it is not a payment approval."),
    ("Document Exception Result", "None, Applied - <scope>, Authorized - Other Blockers Remain (<scope>), Not Applied - <reason>, or Not Applied - Data Quality or Duplicate ID. Shows whether a valid exception actually changed Final Document Eligibility."),
    ("Final Document Eligibility", "Document-only result after an authorized scoped exception. Values: Eligible for Approval, Approved Exception, or Blocked - ... . It never includes financial validation or data quality approval."),
    ("Financial Validation Result", "Independent financial check for the payment request: negative amounts, missing or zero requested amount, paid above approved, approved above requested, rejected request with amounts, Paid / Partially Paid / Approved status conflicts, missing payment date or reference, and approved totals above subcontractor contract amount. OK means no financial issue. A document exception never changes this result."),
    ("Data Quality Validation Result", "Independent request data check: Duplicate Request ID, Subcontractor ID not found or missing, Missing required request data (Project, Billing Period, Invoice Number, Submission Date, Due Date), or OK. A document exception never bypasses this result."),
    ("Overall Operational Status", "One summary category: Data Quality Failure, Financial Validation Failure, Documents Still Blocked, Documents Accepted by Exception, or Documents Compliant. Precedence is in that order. It is not a payment approval or payment status."),
    ("Exception Scope (document-specific)", "W-9 Only, COI Only, Invoice Only, Conditional Lien Waiver Only, or Unconditional Lien Waiver Only. Waives only that one document requirement. Every other required document must still pass. The scope must match a blocking requirement or the exception is not applied."),
    ("Full Request Override - All Documents", "Separate, explicit scope that bypasses all five document requirements. It never bypasses Ambiguous records, Data Issue - Missing Expiry, duplicate IDs, unknown Subcontractor IDs, or financial validation. Shows a clear warning when applied."),
    ("Exception not applied", "Pending, Rejected, Under Review, Approved, or On Hold Approval Status with exception fields is not authorized. Missing Decision Date, Decision By, Reason, Scope, Authorizing Person, or Approval Date is not authorized. Multiple approval rows are not authorized."),
    ("Approval Status (Approval Tracker)", "Human decision. Approved = ordinary payment approval decision; it never authorizes an exception. Approved Exception = exception authorization only; it is not a payment approval and never marks a payment as paid. Pending, Under Review, On Hold, and Rejected never authorize an exception."),
    ("Payment Status (Payment Requests)", "Payment lifecycle status. It is separate from compliance eligibility and approval. Paid requires an approved amount, a paid amount, a payment date, and a payment reference."),
]
wsS["O3"] = "Status Definitions"; wsS["O3"].font = Font(bold=True, size=12, color=NAVY)
for j, h in enumerate(["Status", "Definition"]):
    c = wsS.cell(row=4, column=15 + j, value=h)
    c.font = Font(bold=True, color=WHITE); c.fill = PatternFill("solid", fgColor=BLUE); c.border = BORDER
for i, (s, d) in enumerate(defs):
    r = 5 + i
    wsS.cell(row=r, column=15, value=s).border = BORDER
    wsS.cell(row=r, column=15).alignment = Alignment(wrap_text=True, vertical="top")
    wsS.cell(row=r, column=16, value=d).border = BORDER
    wsS.cell(row=r, column=16).alignment = Alignment(wrap_text=True, vertical="top")
wsS.column_dimensions["O"].width = 34
wsS.column_dimensions["P"].width = 85

LEGAL_R = NOTE_R + len(notes) + 2
legal = [
    ("Financial Definitions", [
        "Requested Amount = amount billed on the payment request. Approved Amount = amount approved for payment. Paid Amount = amount already paid.",
        "Outstanding Balance = Approved Amount - Paid Amount. One row per payment request prevents double counting.",
        "Subcontractor totals and Dashboard totals exclude payment requests with Payment Status 'Rejected'.",
        "Remaining Contract Balance = Contract Amount - Total Approved (non-rejected). A negative value triggers a visible warning on Subcontractors and a Financial Validation Result failure on related Payment Requests.",
        "Financial Validation Result is calculated independently of document eligibility and exception status. A document exception never changes it. No financial override is supported.",
    ]),
    ("Exception Rules", [
        "An exception is applied only when Approval Tracker has exactly one row for the Payment Request, the Payment Request ID exists and is unique, Approval Status = Approved Exception, Exception Approved? = Yes, and Decision Date, Decision By, Exception Reason, Exception Scope, Exception Authorized By, and Exception Approval Date are all filled.",
        "Pending, Rejected, Under Review, Approved, or On Hold Approval Status with exception fields does NOT authorize an exception. Missing Decision Date, Decision By, Reason, Scope, Authorizing Person, or Approval Date does NOT authorize an exception. Multiple approval rows are NOT authorized.",
        "Exception Scope is operational. W-9 Only, COI Only, Invoice Only, Conditional Lien Waiver Only, and Unconditional Lien Waiver Only waive only the matching document requirement. Every other required document must pass its normal check. If the scope does not match an actual blocking requirement, the exception is not applied.",
        "Full Request Override - All Documents is a separate, explicit scope. It bypasses all five document requirements only. It never bypasses Ambiguous records, Data Issue - Missing Expiry, duplicate IDs, unknown Subcontractor IDs, or financial validation.",
        "Document exceptions never waive financial validation: approved above requested, paid above approved, approved above contract, duplicate IDs, missing Subcontractor IDs, negative amounts, or invalid payment status combinations. No financial override is supported.",
        "An exception never changes the original document results in Document Register or the Document Compliance Result column. It is a human override, not proof of document compliance. It changes Final Document Eligibility only when its scope covers all remaining document blockers.",
        "Approval Status = Approved is an ordinary payment approval decision and never authorizes an exception. Approval Status = Approved Exception is an exception authorization only and is not a payment approval. The Approval Tracker Decision Interpretation column states this explicitly. Payment Status remains the payment lifecycle.",
        "The workbook cannot verify the identity or authority of the person who records an exception. Typed names are not identity verification. Authorization is a manual control.",
    ]),
    ("Legal Safeguards and Limitations", [
        "This workbook is an operational tracking tool. It does not certify legal validity of documents and does not provide legal advice.",
        "Invoices, W-9 forms, lien waivers, and certificates of insurance require human review. Automated checks flag missing, pending, rejected, expired, and ambiguous items only.",
        "Lien waiver rules vary by jurisdiction and contract. Set the Conditional and Unconditional Lien Waiver requirements per payment request.",
        "The Audit Log is manual. Excel cannot record changes automatically without macros. Manual entries are not tamper-proof and can be edited or deleted by anyone with file access.",
        "Typed names in Decision By, Authorizing Person, Recorded By, and User / Reviewer are not verified identities. The person recording an entry, the person authorizing an exception, and the person approving a payment can be different people. Use your organization's controls outside this workbook.",
        "No macros, external links, APIs, passwords, API keys, banking credentials, or login secrets are stored in this workbook.",
    ]),
    ("Capacity and Row Rules", [
        "Documented capacity: 200 Subcontractors (rows 4-203), 200 Payment Requests (rows 4-203), 200 Compliance Checklist rows, 1,000 Document Register rows (rows 4-1003), 200 Approval Tracker rows, 200 Follow-up rows, 500 Audit Log rows.",
        "Tested boundary rows: first blank rows, middle rows (103, 253, 503), last rows (203, 1003, 503), duplicate IDs/approvals at rows 202-203, and a valid exception at Payment Request row 203. A full load with all documented rows populated at once was NOT run.",
        "Compliance Checklist has one pre-built row for each Payment Requests row. Adding a Payment Request in the first blank row automatically fills its checklist row. Do not insert or delete rows.",
        "Enter new records in the first blank row inside each table. To retire a record, clear its input cells (and set Document Register Record State to Archived or Superseded instead of deleting).",
        "Data sheets are protected without a password to guard formula cells. Use Review > Unprotect Sheet to customize.",
    ]),
]
r = LEGAL_R
for title, lines in legal:
    wsS[f"A{r}"] = title; wsS[f"A{r}"].font = Font(bold=True, size=12, color=NAVY); r += 1
    for line in lines:
        wsS[f"A{r}"] = line
        wsS[f"A{r}"].alignment = Alignment(wrap_text=True, vertical="top")
        wsS.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
        wsS.row_dimensions[r].height = 30
        r += 1
    r += 1

DV_PAYMENT = list_ranges["Payment Status"]; DV_DOCTYPE = list_ranges["Document Type"]
DV_REVIEW = list_ranges["Review Status"]; DV_STATE = list_ranges["Record State"]
DV_FOLLOWUP = list_ranges["Follow-up Status"]; DV_YESNO = list_ranges["Yes/No"]
DV_PROJECT = list_ranges["Project"]; DV_REVIEWER = list_ranges["Reviewer"]
DV_APPROVAL = list_ranges["Approval Status"]; DV_EXSCOPE = list_ranges["Exception Scope"]
DV_RECORDTYPE = list_ranges["Record Type"]; DV_ACTION = list_ranges["Audit Action Type"]

# Named ranges for ID dropdowns (dynamic, ignore blank rows)
wb.defined_names.add(DefinedName("SubcontractorIDs",
    attr_text=f"OFFSET(Subcontractors!$A${R1},0,0,MAX(1,COUNTA(Subcontractors!$A${R1}:$A${R2})),1)"))
wb.defined_names.add(DefinedName("PaymentRequestIDs",
    attr_text=f"OFFSET('Payment Requests'!$A${R1},0,0,MAX(1,COUNTA('Payment Requests'!$A${R1}:$A${R2})),1)"))

# ================================================================ SUBCONTRACTORS
wsSub = wb.create_sheet("Subcontractors")
style_title(wsSub, "A1", "Subcontractors")
legend(wsSub, "Blue header = user input. Grey header = calculated (locked). W-9 and Insurance status are derived from the active Document Register records. Rows 4-203.")
SUB_H = 3
sub_headers = ["Subcontractor ID", "Company Name", "Contact Name", "Email", "Phone", "Project", "Contract Amount",
               "W-9 Status (auto)", "Insurance Status (auto)", "Insurance Expiration (auto)", "Total Requested (auto)",
               "Total Approved (auto)", "Total Paid (auto)", "Outstanding Balance (auto)",
               "Remaining Contract Balance (auto)", "Validation Warning (auto)", "Notes",
               "W-9 Matches (auto)", "COI Matches (auto)", "W-9 Review (auto)", "COI Review (auto)",
               "COI Expiry Raw (auto)", "W-9 Expiry Raw (auto)"]
sub_kinds = ["in"] * 7 + ["calc"] * 9 + ["in"] + ["calc"] * 6
header_row(wsSub, SUB_H, sub_headers, sub_kinds)

subs = [
    ("SC-001", "Apex Electrical LLC", "John Smith", "john@apexelec.com", "555-0101", "Project A - Office Tower", 125000),
    ("SC-002", "Beta Plumbing Inc", "Maria Lopez", "maria@betaplumb.com", "555-0102", "Project A - Office Tower", 89000),
    ("SC-003", "Carter HVAC Services", "David Carter", "david@carterhvac.com", "555-0103", "Project B - Hospital Wing", 105000),
    ("SC-004", "Delta Concrete Co", "Priya Singh", "priya@deltaco.com", "555-0104", "Project B - Hospital Wing", 140000),
    ("SC-005", "Evergreen Roofing LLC", "Tom Brown", "tom@evergreenroof.com", "555-0105", "Project C - School Renovation", 78000),
    ("SC-006", "Falcon Drywall Inc", "Lisa Wang", "lisa@falconwall.com", "555-0106", "Project C - School Renovation", 62000),
    ("SC-007", "Granite Masonry Ltd", "Ahmed Khan", "ahmed@granitemason.com", "555-0107", "Project A - Office Tower", 95000),
    ("SC-008", "Highline Glass Co", "Sara Lee", "sara@highlineglass.com", "555-0108", "Project C - School Renovation", 71000),
    ("SC-009", "Ironwood Steel Erectors", "Ben Carter", "ben@ironwoodsteel.com", "555-0109", "Project A - Office Tower", 110000),
    ("SC-010", "Juniper Painting Co", "Nina Patel", "nina@juniperpaint.com", "555-0110", "Project B - Hospital Wing", 52000),
    ("SC-011", "Kestrel Interiors LLC", "Omar Diaz", "omar@kestrelint.com", "555-0111", "Project C - School Renovation", 68000),
    ("SC-012", "Linden Glazing Inc", "Grace Kim", "grace@lindenglass.com", "555-0112", "Project C - School Renovation", 65000),
]
for i, s in enumerate(subs):
    r = R1 + i
    for c, v in enumerate(s[:6], start=1):
        put(wsSub, r, c, v)
    put(wsSub, r, 7, s[6], fmt=CUR)
    put(wsSub, r, 17, "")

for r in range(R1, R2 + 1):
    keyW9 = f'$A{r}&"|W-9|SUB"'
    keyCOI = f'$A{r}&"|Certificate of Insurance|SUB"'
    put(wsSub, r, 18, f'=IF($A{r}="","",COUNTIF({DOC_KEY_R},{keyW9}))', center=True)
    put(wsSub, r, 19, f'=IF($A{r}="","",COUNTIF({DOC_KEY_R},{keyCOI}))', center=True)
    put(wsSub, r, 20, f'=IF($R{r}=1,IFERROR(INDEX({DOC_REV_R},MATCH({keyW9},{DOC_KEY_R},0)),""),"")')
    put(wsSub, r, 21, f'=IF($S{r}=1,IFERROR(INDEX({DOC_REV_R},MATCH({keyCOI},{DOC_KEY_R},0)),""),"")')
    put(wsSub, r, 22, f'=IF($S{r}=1,IFERROR(IF(INDEX({DOC_EXP_R},MATCH({keyCOI},{DOC_KEY_R},0))="","",INDEX({DOC_EXP_R},MATCH({keyCOI},{DOC_KEY_R},0))),""),"")', fmt=DATEF)
    put(wsSub, r, 23, f'=IF($R{r}=1,IFERROR(IF(INDEX({DOC_EXP_R},MATCH({keyW9},{DOC_KEY_R},0))="","",INDEX({DOC_EXP_R},MATCH({keyW9},{DOC_KEY_R},0))),""),"")', fmt=DATEF)
    w9 = doc_result('"Yes"', f"$R{r}", f"$T{r}", f"$W{r}", "w9", THR_DOC)
    coi = doc_result('"Yes"', f"$S{r}", f"$U{r}", f"$J{r}", "require", THR_INS)
    put(wsSub, r, 8, f'=IF($A{r}="","",{w9})')
    put(wsSub, r, 9, f'=IF($A{r}="","",{coi})')
    put(wsSub, r, 10, f'=IF($A{r}="","",IF($V{r}="","",$V{r}))', fmt=DATEF)
    put(wsSub, r, 11, f'=IF($A{r}="","",SUMIFS({PR_REQ_R},{PR_SUB_R},$A{r},{PR_STATUS_R},"<>Rejected"))', fmt=CUR)
    put(wsSub, r, 12, f'=IF($A{r}="","",SUMIFS({PR_APP_R},{PR_SUB_R},$A{r},{PR_STATUS_R},"<>Rejected"))', fmt=CUR)
    put(wsSub, r, 13, f'=IF($A{r}="","",SUMIFS({PR_PAID_R},{PR_SUB_R},$A{r},{PR_STATUS_R},"<>Rejected"))', fmt=CUR)
    put(wsSub, r, 14, f'=IF($A{r}="","",$L{r}-$M{r})', fmt=CUR)
    put(wsSub, r, 15, f'=IF($A{r}="","",$G{r}-$L{r})', fmt=CUR)
    warn = (f'=IF($A{r}="","",'
            f'IF(COUNTIF({SUB_ID_R},$A{r})>1,"Duplicate Subcontractor ID",'
            f'IF($G{r}="","Contract amount not entered",'
            f'IF($G{r}<0,"Contract amount cannot be negative",'
            f'IF(AND($L{r}>$G{r},$G{r}>0),"Approved amounts exceed contract amount",'
            f'IF($M{r}>$L{r},"Paid amounts exceed approved amounts",'
            f'IF(AND($M{r}>$G{r},$G{r}>0),"Paid amounts exceed contract amount",'
            f'"OK")))))))')
    put(wsSub, r, 16, warn)

set_format(wsSub, "G", R1, R2, CUR)
set_format(wsSub, "J", R1, R2, DATEF)
set_format(wsSub, "V", R1, R2, DATEF)
set_format(wsSub, "W", R1, R2, DATEF)
for col in ("R", "S", "T", "U", "V", "W"):
    wsSub.column_dimensions[col].hidden = True

add_list_dv(wsSub, DV_PROJECT, [f"F{R1}:F{R2}"], "Project", "Select a project from Settings.", "Select a project from the list.")
add_decimal_dv(wsSub, [f"G{R1}:G{R2}"], "Contract Amount", "Enter a contract amount of 0 or more.")

for col in ("H", "I"):
    rng = f"{col}{R1}:{col}{R2}"
    wsSub.conditional_formatting.add(rng, eq_rule("Approved", GREEN, GREEN_T, True))
    for t in ("Missing", "Rejected", "Needs Revision", "Expired", "Ambiguous", "Data Issue - Missing Expiry"):
        wsSub.conditional_formatting.add(rng, eq_rule(t, RED, RED_T, True))
    for t in ("Expiring Soon", "Received - Awaiting Review"):
        wsSub.conditional_formatting.add(rng, eq_rule(t, AMBER, AMBER_T, True))
wsSub.conditional_formatting.add(f"J{R1}:J{R2}", FormulaRule(formula=[f'AND($J{R1}<>"",$J{R1}<{TODAY})'], fill=cell_fill(RED)))
wsSub.conditional_formatting.add(f"J{R1}:J{R2}", FormulaRule(formula=[f'AND($J{R1}<>"",$J{R1}>={TODAY},$J{R1}<={TODAY}+{THR_INS})'], fill=cell_fill(AMBER)))
wsSub.conditional_formatting.add(f"O{R1}:O{R2}", FormulaRule(formula=[f'AND($A{R1}<>"",$O{R1}<0)'], fill=cell_fill(RED), font=Font(color=RED_T, bold=True)))
wsSub.conditional_formatting.add(f"P{R1}:P{R2}", FormulaRule(formula=[f'AND($P{R1}<>"",$P{R1}<>"OK")'], fill=cell_fill(AMBER), font=Font(color=AMBER_T, bold=True)))

tab = Table(displayName="tblSubcontractors", ref=f"A{SUB_H}:W{R2}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
wsSub.add_table(tab)
for col, w in zip("ABCDEFGHIJKLMNOPQ", [16, 26, 18, 28, 12, 28, 16, 22, 22, 16, 16, 16, 16, 16, 18, 34, 28]):
    wsSub.column_dimensions[col].width = w
wsSub.freeze_panes = "C4"
wsSub.sheet_properties.tabColor = "2E5C8A"
unlock(wsSub, ["A", "B", "C", "D", "E", "F", "G", "Q"], R1, R2)

# ================================================================ PAYMENT REQUESTS
wsPR = wb.create_sheet("Payment Requests")
style_title(wsPR, "A1", "Payment Requests")
legend(wsPR, "Blue/Orange header = user input. Grey header = calculated (locked). Document Compliance Result comes from Compliance Checklist and never changes. Final Document Eligibility is document-only: it adds an authorized exception only when its scope waives the matching blocking document. Financial Validation Result, Data Quality Validation Result, and Overall Operational Status are separate. Financial warnings are never waived. Rows 4-203.")
PR_H = 3
pr_headers = ["Request ID", "Subcontractor ID", "Project", "Billing Period", "Invoice Number", "Requested Amount",
              "Approved Amount", "Paid Amount", "Submission Date", "Due Date", "Payment Status", "Outstanding Balance (auto)",
              "Document Compliance Result (auto)", "Exception Status (auto)", "Final Document Eligibility (auto)",
              "Exception Authorized By (auto)", "Exception Scope (auto)", "Exception Reason (auto)",
              "Approval / Exception Decision (auto)", "Approval Conflict Warning (auto)", "Validation / Financial Warning (auto)",
              "Payment Date", "Payment Reference", "Notes",
              "Document Exception Result (auto)", "Financial Validation Result (auto)", "Data Quality Validation Result (auto)",
              "Overall Operational Status (auto)"]
pr_kinds = ["in"] * 11 + ["calc"] * 10 + ["in"] * 3 + ["calc"] * 4
header_row(wsPR, PR_H, pr_headers, pr_kinds)

d = datetime.date
prs = [
    ("PR-001", "SC-001", "Project A - Office Tower", "2026-10", "INV-1001", 45000, 45000, 45000, d(2026, 10, 5), d(2026, 10, 20), "Paid", d(2026, 10, 18), "ACH-2026-1018", ""),
    ("PR-002", "SC-001", "Project A - Office Tower", "2026-11", "INV-1002", 32000, 30000, 0, d(2026, 11, 8), d(2026, 11, 25), "Under Review", None, None, "Lien waiver awaiting review"),
    ("PR-003", "SC-002", "Project A - Office Tower", "2026-09", "INV-2001", 28000, 28000, 28000, d(2026, 9, 10), d(2026, 9, 30), "Paid", d(2026, 9, 28), "CHK-44120", ""),
    ("PR-004", "SC-002", "Project A - Office Tower", "2026-10", "INV-2002", 19000, 0, 0, d(2026, 10, 15), d(2026, 10, 31), "Submitted", None, None, "Lien waiver not received"),
    ("PR-005", "SC-003", "Project B - Hospital Wing", "2026-10", "INV-3001", 52000, 50000, 25000, d(2026, 10, 20), d(2026, 11, 5), "Partially Paid", d(2026, 11, 2), "ACH-2026-1102", "Second release pending"),
    ("PR-006", "SC-003", "Project B - Hospital Wing", "2026-11", "INV-3002", 41000, 41000, 0, d(2026, 11, 12), d(2026, 11, 30), "Approved", None, None, "Awaiting payment; unconditional waiver required"),
    ("PR-007", "SC-004", "Project B - Hospital Wing", "2026-09", "INV-4001", 36000, 36000, 36000, d(2026, 9, 5), d(2026, 9, 20), "Paid", d(2026, 9, 19), "ACH-2026-0919", "W-9 later marked missing - follow up"),
    ("PR-008", "SC-004", "Project B - Hospital Wing", "2026-11", "INV-4002", 27000, 0, 0, d(2026, 11, 18), d(2026, 12, 5), "Submitted", None, None, "W-9 and COI outstanding"),
    ("PR-009", "SC-005", "Project C - School Renovation", "2026-10", "INV-5001", 60000, 58000, 58000, d(2026, 10, 1), d(2026, 10, 20), "Paid", d(2026, 10, 18), "ACH-2026-1018B", ""),
    ("PR-010", "SC-006", "Project C - School Renovation", "2026-11", "INV-6001", 33000, 33000, 0, d(2026, 11, 20), d(2026, 12, 10), "Approved", None, None, "W-9 missing"),
    ("PR-011", "SC-007", "Project A - Office Tower", "2026-11", "INV-7001", 22000, 0, 0, d(2026, 11, 25), d(2026, 12, 15), "Submitted", None, None, "Invoice rejected - corrected invoice requested"),
    ("PR-012", "SC-008", "Project C - School Renovation", "2026-11", "INV-8001", 48000, 0, 0, d(2026, 11, 22), d(2026, 12, 10), "Submitted", None, None, "Lien waiver needs revision"),
    ("PR-013", "SC-012", "Project C - School Renovation", "2026-11", "INV-1201", 24000, 0, 0, d(2026, 11, 26), d(2026, 12, 15), "Submitted", None, None, "COI expired"),
    ("PR-014", "SC-009", "Project A - Office Tower", "2026-12", "INV-9001", 28000, 0, 0, d(2026, 12, 1), d(2026, 12, 20), "Submitted", None, None, "COI expires soon"),
    ("PR-015", "SC-010", "Project B - Hospital Wing", "2026-12", "INV-1010", 15000, 0, 0, d(2026, 12, 2), d(2026, 12, 20), "Submitted", None, None, "COI missing expiration date"),
    ("PR-016", "SC-011", "Project C - School Renovation", "2026-12", "INV-1101", 16000, 0, 0, d(2026, 12, 3), d(2026, 12, 22), "Submitted", None, None, "COI not received"),
    ("PR-017", "SC-003", "Project B - Hospital Wing", "2026-12", "INV-3003", 18000, 0, 0, d(2026, 12, 5), d(2026, 12, 23), "Submitted", None, None, "Duplicate invoice records"),
    ("PR-018", "SC-006", "Project C - School Renovation", "2026-12", "INV-6002", 12000, 0, 0, d(2026, 12, 8), d(2026, 12, 28), "Submitted", None, None, "Approved exception requested"),
]
for i, p in enumerate(prs):
    r = R1 + i
    for c, v in enumerate(p[:11], start=1):
        fmt = CUR if c in (6, 7, 8) else (DATEF if c in (9, 10) else None)
        put(wsPR, r, c, v, fmt=fmt)
    put(wsPR, r, 22, p[11], fmt=DATEF)
    put(wsPR, r, 23, p[12])
    put(wsPR, r, 24, p[13], wrap=True)

for r in range(R1, R2 + 1):
    put(wsPR, r, 12, f'=IF($A{r}="","",IF($G{r}="",0,$G{r})-IF($H{r}="",0,$H{r}))', fmt=CUR)
    put(wsPR, r, 13, f'=IF($A{r}="","",IFERROR(INDEX({COMP_RESULT_R},MATCH($A{r},{COMP_B_R},0)),"Blocked - Data Issue"))')
    put(wsPR, r, 14, f'=IF($A{r}="","",IF(COUNTIF({APP_PR_R},$A{r})>1,"{EXC_MULTI}",IFERROR(INDEX({APP_EXCSTATUS_R},MATCH($A{r},{APP_PR_R},0)),"{EXC_NONE}")))')
    put(wsPR, r, 16, f'=IF($A{r}="","",IF($N{r}="{EXC_VALID}",IFERROR(INDEX({APP_EXCAUTH_R},MATCH($A{r},{APP_PR_R},0)),""),""))')
    put(wsPR, r, 17, f'=IF($A{r}="","",IF($N{r}="{EXC_VALID}",IFERROR(INDEX({APP_EXCSCOPE_R},MATCH($A{r},{APP_PR_R},0)),""),""))')
    put(wsPR, r, 18, f'=IF($A{r}="","",IF($N{r}="{EXC_VALID}",IFERROR(INDEX({APP_EXCREASON_R},MATCH($A{r},{APP_PR_R},0)),""),""))', wrap=True)
    put(wsPR, r, 19, f'=IF($A{r}="","",IF(COUNTIF({APP_PR_R},$A{r})>1,"Multiple Approval Records",IFERROR(INDEX({APP_STATUS_R},MATCH($A{r},{APP_PR_R},0)),"Not Submitted")))')
    # Final Eligibility: a valid exception waives only its scoped document requirement.
    def comp_lookup(rng):
        return f'IFERROR(INDEX({rng},MATCH($A{r},{COMP_B_R},0)),"")'
    def res_ok(v):
        return f'OR({v}="Approved",{v}="Not Required",AND({v}="Expiring Soon",{BLOCK_EXP}="No"))'
    w9r = comp_lookup(COMP_W9_R); coir = comp_lookup(COMP_COI_R); invr = comp_lookup(COMP_INV_R)
    clwr = comp_lookup(COMP_CLW_R); uclwr = comp_lookup(COMP_UCLW_R)
    data_block = f'OR($M{r}="Blocked - Data Issue",$M{r}="Blocked - Ambiguous Records",$AA{r}<>"OK")'
    def waived(scope, v):
        return f'IF(OR($Q{r}="{scope}",$Q{r}="{SCOPE_FULL}"),TRUE,{res_ok(v)})'
    all_ok = (f'AND({waived(SCOPE_W9, w9r)},{waived(SCOPE_COI, coir)},{waived(SCOPE_INV, invr)},'
              f'{waived(SCOPE_CLW, clwr)},{waived(SCOPE_UCLW, uclwr)})')
    final_f = if_(f'$A{r}=""', '""',
                if_(f'$M{r}="Eligible for Approval"', '"Eligible for Approval"',
                  if_(f'$N{r}<>"{EXC_VALID}"', f'$M{r}',
                    if_(data_block, f'$M{r}',
                      if_(all_ok, '"Approved Exception"', f'$M{r}')))))
    put(wsPR, r, 15, "=" + final_f)
    valid_msg = if_(f'$Q{r}="{SCOPE_FULL}"',
                    '"Full Request Override bypasses all five document requirements - human override only, not proof of document compliance"',
                    if_(f'$O{r}="Approved Exception"',
                        '"Exception authorized - human override only, not proof of document compliance; original compliance result preserved"',
                        if_(f'$M{r}="Eligible for Approval"',
                            '"Exception is valid but not needed - documents are already eligible"',
                            f'"Exception authorized for "&$Q{r}&" but other document requirements remain blocking - see Compliance Checklist"')))
    not_auth = (f'OR($N{r}="{EXC_NOT_FOUND}",$N{r}="{EXC_NOT_APPROVED}",'
                f'$N{r}="{EXC_NOT_YES}",$N{r}="{EXC_INVALID_SCOPE}")')
    t = if_(f'$A{r}=""', '""',
          if_(f'COUNTIF({APP_PR_R},$A{r})>1', '"Multiple approval records for this request - resolve"',
            if_(f'$N{r}="{EXC_VALID}"', valid_msg,
              if_(f'$N{r}="{EXC_INCOMPLETE}"', '"Exception is incomplete - not authorized and not applied"',
                if_(f'$N{r}="{EXC_SCOPE_MISMATCH}"', '"Exception scope does not match a blocking requirement - not applied"',
                  if_(not_auth, f'"Exception is not authorized - not applied ("&$N{r}&")"',
                    if_(f'$N{r}="{EXC_MULTI}"', '"Multiple approval records for this request - exception not authorized"',
                      if_(f'AND(OR($K{r}="Approved",$K{r}="Partially Paid",$K{r}="Paid"),$O{r}<>"Eligible for Approval",$O{r}<>"Approved Exception")',
                          f'"Payment status is "&$K{r}&" while eligibility is "&$O{r}&" - review required"',
                        if_(f'AND($S{r}="Approved",LEFT($M{r},7)="Blocked")',
                            '"Approval Tracker shows Approved but documents are blocked - approval does not override compliance"',
                            '"OK"')))))))))
    put(wsPR, r, 20, "=" + t, wrap=True)
    u = (f'=IF($A{r}="","",'
         f'IF(COUNTIF({PR_ID_R},$A{r})>1,"Duplicate Request ID",'
         f'IF(COUNTIF({SUB_ID_R},$B{r})=0,"Subcontractor ID not found",'
         f'IF(OR($F{r}<0,$G{r}<0,$H{r}<0),"Amount cannot be negative",'
         f'IF(OR($F{r}="",$F{r}=0),"Requested amount is missing or zero",'
         f'IF($H{r}>$G{r},"Paid amount exceeds approved amount",'
         f'IF($G{r}>$F{r},"Approved amount exceeds requested amount (document exception does not waive financial control)",'
         f'IF(AND($K{r}="Rejected",OR($G{r}>0,$H{r}>0)),"Rejected request must have zero approved and paid amounts",'
         f'IF(AND($K{r}="Paid",OR($H{r}<=0,$G{r}<=0)),"Paid status requires an approved amount and a paid amount",'
         f'IF(AND($K{r}="Paid",OR($V{r}="",$W{r}="")),"Paid status requires a payment date and payment reference",'
         f'IF(AND($K{r}="Paid",$H{r}<$G{r}),"Paid status but paid amount is below approved amount",'
         f'IF(AND($K{r}="Partially Paid",OR($H{r}<=0,$G{r}<=0,$H{r}>=$G{r})),"Partially Paid status conflicts with paid amount",'
         f'IF(AND(OR($K{r}="Approved",$K{r}="Partially Paid",$K{r}="Paid"),OR($G{r}="",$G{r}<=0)),"Approved payment status requires an approved amount greater than zero",'
         f'IF(AND($H{r}>0,NOT(OR($K{r}="Approved",$K{r}="Partially Paid",$K{r}="Paid"))),"Paid amount recorded but status is not Approved, Partially Paid, or Paid",'
         f'IF(AND($K{r}="Approved",$H{r}>0),"Paid amount recorded - update payment status","OK")))))))))))))))')
    put(wsPR, r, 21, u, wrap=True)
    # Independent financial validation, data quality validation, document exception result, and overall status.
    contract_bad = f'AND($B{r}<>"",IFERROR(INDEX({SUB_REM_R},MATCH($B{r},{SUB_ID_R},0))<0,FALSE))'
    z_f = if_(f'$A{r}=""', '""',
          if_(f'OR($F{r}<0,$G{r}<0,$H{r}<0)', '"Financial Failure - Amount cannot be negative"',
           if_(f'OR($F{r}="",$F{r}=0)', '"Financial Failure - Requested amount is missing or zero"',
            if_(f'$H{r}>$G{r}', '"Financial Failure - Paid amount exceeds approved amount"',
             if_(f'$G{r}>$F{r}', '"Financial Failure - Approved amount exceeds requested amount"',
              if_(f'AND($K{r}="Rejected",OR($G{r}>0,$H{r}>0))', '"Financial Failure - Rejected request must have zero approved and paid amounts"',
               if_(f'AND($K{r}="Paid",OR($H{r}<=0,$G{r}<=0))', '"Financial Failure - Paid status requires an approved amount and a paid amount"',
                if_(f'AND($K{r}="Paid",OR($V{r}="",$W{r}=""))', '"Financial Failure - Paid status requires a payment date and payment reference"',
                 if_(f'AND($K{r}="Paid",$H{r}<$G{r})', '"Financial Failure - Paid status with paid amount below approved amount"',
                  if_(f'AND($K{r}="Partially Paid",OR($H{r}<=0,$G{r}<=0,$H{r}>=$G{r}))', '"Financial Failure - Partially Paid status conflicts with paid amount"',
                   if_(f'AND(OR($K{r}="Approved",$K{r}="Partially Paid",$K{r}="Paid"),OR($G{r}="",$G{r}<=0))', '"Financial Failure - Payment status requires an approved amount greater than zero"',
                    if_(f'AND($H{r}>0,NOT(OR($K{r}="Approved",$K{r}="Partially Paid",$K{r}="Paid")))', '"Financial Failure - Paid amount recorded with status not Approved, Partially Paid, or Paid"',
                     if_(f'AND($K{r}="Approved",$H{r}>0)', '"Financial Warning - Paid amount recorded - update payment status"',
                      if_(contract_bad, '"Financial Failure - Approved totals exceed subcontractor contract amount"', '"OK"'))))))))))))))
    put(wsPR, r, 26, "=" + z_f, wrap=True)
    aa_f = if_(f'$A{r}=""', '""',
             if_(f'COUNTIF({PR_ID_R},$A{r})>1', '"Duplicate Request ID"',
               if_(f'COUNTIF({SUB_ID_R},$B{r})<>1', '"Subcontractor ID not found or missing"',
                 if_(f'OR($B{r}="",$C{r}="",$D{r}="",$E{r}="",$F{r}="",$I{r}="",$J{r}="",$K{r}="")', '"Missing required request data"',
                   '"OK"'))))
    put(wsPR, r, 27, "=" + aa_f, wrap=True)
    y_f = if_(f'$A{r}=""', '""',
           if_(f'$N{r}="{EXC_NONE}"', '"None"',
            if_(f'$N{r}="{EXC_VALID}"',
              if_(f'$O{r}="Approved Exception"', f'"Applied - "&$Q{r}',
                if_(f'OR($AA{r}<>"OK",$M{r}="Blocked - Data Issue",$M{r}="Blocked - Ambiguous Records")', '"Not Applied - Data Quality or Duplicate ID"',
                  f'"Authorized - Other Blockers Remain ("&$Q{r}&")"')),
              f'"Not Applied - "&$N{r}')))
    put(wsPR, r, 25, "=" + y_f, wrap=True)
    ab_f = if_(f'$A{r}=""', '""',
            if_(f'OR($AA{r}<>"OK",$M{r}="Blocked - Data Issue",$M{r}="Blocked - Ambiguous Records")', '"Data Quality Failure"',
             if_(f'$Z{r}<>"OK"', '"Financial Validation Failure"',
              if_(f'LEFT($O{r},7)="Blocked"', '"Documents Still Blocked"',
               if_(f'$O{r}="Approved Exception"', '"Documents Accepted by Exception"',
                if_(f'$O{r}="Eligible for Approval"', '"Documents Compliant"', '"Review Required"'))))))
    put(wsPR, r, 28, "=" + ab_f, wrap=True)

for col in ("F", "G", "H"):
    set_format(wsPR, col, R1, R2, CUR)
for col in ("I", "J", "V"):
    set_format(wsPR, col, R1, R2, DATEF)
add_list_dv(wsPR, "SubcontractorIDs", [f"B{R1}:B{R2}"], "Subcontractor ID", "Select an existing Subcontractor ID.", "Select an existing Subcontractor ID. Add the subcontractor first.")
add_list_dv(wsPR, DV_PROJECT, [f"C{R1}:C{R2}"], "Project", "Select a project.", "Select a project from the list.")
add_list_dv(wsPR, DV_PAYMENT, [f"K{R1}:K{R2}"], "Payment Status", "Select the payment status.", "Select a payment status from the list.")
add_decimal_dv(wsPR, [f"F{R1}:F{R2}", f"G{R1}:G{R2}", f"H{R1}:H{R2}"], "Amount", "Enter an amount of 0 or more.")
for rng in (f"I{R1}:I{R2}", f"J{R1}:J{R2}", f"V{R1}:V{R2}"):
    add_date_dv(wsPR, rng)
wsPR.conditional_formatting.add(f"J{R1}:J{R2}", FormulaRule(formula=[f'AND($J{R1}<>"",$J{R1}<{TODAY},$K{R1}<>"Paid",$K{R1}<>"Rejected")'], fill=cell_fill(RED), font=Font(color=RED_T, bold=True)))
wsPR.conditional_formatting.add(f"L{R1}:L{R2}", FormulaRule(formula=[f'AND($A{R1}<>"",$L{R1}<0)'], fill=cell_fill(RED), font=Font(color=RED_T, bold=True)))
wsPR.conditional_formatting.add(f"K{R1}:K{R2}", eq_rule("Paid", GREEN, GREEN_T, True))
wsPR.conditional_formatting.add(f"K{R1}:K{R2}", eq_rule("Approved", LIGHT))
wsPR.conditional_formatting.add(f"K{R1}:K{R2}", eq_rule("Rejected", RED, RED_T, True))
for col in ("M", "O"):
    rng = f"{col}{R1}:{col}{R2}"
    wsPR.conditional_formatting.add(rng, eq_rule("Eligible for Approval", GREEN, GREEN_T, True))
    wsPR.conditional_formatting.add(rng, eq_rule("Approved Exception", AMBER, AMBER_T, True))
    wsPR.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT({col}{R1},7)="Blocked"'], fill=cell_fill(RED), font=Font(color=RED_T, bold=True)))
wsPR.conditional_formatting.add(f"N{R1}:N{R2}", FormulaRule(formula=[f'AND($N{R1}<>"",$N{R1}<>"No Exception",$N{R1}<>"Exception Approved - Human Override")'], fill=cell_fill(AMBER), font=Font(color=AMBER_T, bold=True)))
for col in ("T", "U"):
    wsPR.conditional_formatting.add(f"{col}{R1}:{col}{R2}", FormulaRule(formula=[f'AND(${col}{R1}<>"",${col}{R1}<>"OK")'], fill=cell_fill(AMBER), font=Font(color=AMBER_T, bold=True)))
for col in ("Z", "AA"):
    wsPR.conditional_formatting.add(f"{col}{R1}:{col}{R2}", FormulaRule(formula=[f'AND(${col}{R1}<>"",${col}{R1}<>"OK")'], fill=cell_fill(RED), font=Font(color=RED_T, bold=True)))
wsPR.conditional_formatting.add(f"AB{R1}:AB{R2}", eq_rule("Documents Compliant", GREEN, GREEN_T, True))
wsPR.conditional_formatting.add(f"AB{R1}:AB{R2}", eq_rule("Documents Accepted by Exception", AMBER, AMBER_T, True))
for t in ("Documents Still Blocked", "Financial Validation Failure", "Data Quality Failure"):
    wsPR.conditional_formatting.add(f"AB{R1}:AB{R2}", eq_rule(t, RED, RED_T, True))
wsPR.conditional_formatting.add(f"Y{R1}:Y{R2}", FormulaRule(formula=[f'LEFT($Y{R1},7)="Applied"'], fill=cell_fill(AMBER), font=Font(color=AMBER_T, bold=True)))
tab = Table(displayName="tblPaymentRequests", ref=f"A{PR_H}:AB{R2}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
wsPR.add_table(tab)
for col, w in zip("ABCDEFGHIJKLMNOPQRSTUVWXYZAB", [12, 16, 26, 12, 12, 15, 15, 13, 13, 12, 16, 15, 26, 26, 24, 22, 18, 30, 20, 38, 44, 13, 18, 30, 38, 48, 46, 46]):
    wsPR.column_dimensions[col].width = w
wsPR.freeze_panes = "C4"
wsPR.sheet_properties.tabColor = "2E5C8A"
unlock(wsPR, ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "V", "W", "X"], R1, R2)

# ================================================================ DOCUMENT REGISTER
wsDoc = wb.create_sheet("Document Register")
style_title(wsDoc, "A1", "Document Register")
legend(wsDoc, "Authoritative source for every document. Leave Related Payment Request blank for subcontractor-level W-9 and COI. Only Active records are matched. Human review is required. Rows 4-1003.")
DOC_H = 3
doc_headers = ["Document ID", "Subcontractor ID", "Related Payment Request", "Document Type", "Document Reference",
               "Received Date", "Expiration Date", "Review Status", "Record State", "Reviewer Notes",
               "Human Review Required", "Document ID Check (auto)", "Lookup Key (auto)", "Data Quality Check (auto)"]
doc_kinds = ["in"] * 11 + ["calc"] * 3
header_row(wsDoc, DOC_H, doc_headers, doc_kinds)

docs = [
    # SC-001
    ("SC-001", "PR-001", "Invoice", "INV-1001", d(2026, 10, 5), None, "Approved", "Active", "Matches invoice"),
    ("SC-001", None, "W-9", "W9-001", d(2026, 1, 10), None, "Approved", "Active", "On file"),
    ("SC-001", "PR-001", "Conditional Lien Waiver", "LW-001", d(2026, 10, 18), None, "Approved", "Active", ""),
    ("SC-001", None, "Certificate of Insurance", "COI-001", d(2026, 3, 1), d(2027, 3, 15), "Approved", "Active", "Valid period"),
    ("SC-001", "PR-001", "Invoice", "INV-1001-DRAFT", d(2026, 10, 2), None, "Approved", "Superseded", "Old draft - superseded by INV-1001; ignored"),
    ("SC-001", "PR-002", "Invoice", "INV-1002", d(2026, 11, 8), None, "Approved", "Active", ""),
    ("SC-001", "PR-002", "Conditional Lien Waiver", "LW-1002", d(2026, 11, 26), None, "Received - Awaiting Review", "Active", "Awaiting legal review"),
    # SC-002
    ("SC-002", None, "W-9", "W9-002", d(2026, 2, 1), None, "Approved", "Active", ""),
    ("SC-002", "PR-003", "Invoice", "INV-2001", d(2026, 9, 10), None, "Approved", "Active", ""),
    ("SC-002", "PR-003", "Conditional Lien Waiver", "LW-002", d(2026, 9, 28), None, "Approved", "Active", ""),
    ("SC-002", None, "Certificate of Insurance", "COI-002", d(2026, 3, 15), d(2027, 2, 15), "Approved", "Active", ""),
    ("SC-002", "PR-004", "Invoice", "INV-2002", d(2026, 10, 15), None, "Under Review", "Active", ""),
    # SC-003
    ("SC-003", None, "W-9", "W9-003", d(2026, 3, 5), None, "Approved", "Active", ""),
    ("SC-003", None, "Certificate of Insurance", "COI-003", d(2026, 4, 20), d(2027, 4, 20), "Approved", "Active", ""),
    ("SC-003", "PR-005", "Invoice", "INV-3001", d(2026, 10, 20), None, "Approved", "Active", ""),
    ("SC-003", "PR-005", "Conditional Lien Waiver", "LW-003", d(2026, 10, 28), None, "Approved", "Active", ""),
    ("SC-003", "PR-006", "Invoice", "INV-3002", d(2026, 11, 12), None, "Approved", "Active", ""),
    ("SC-003", "PR-006", "Conditional Lien Waiver", "LW-3002", d(2026, 11, 25), None, "Approved", "Active", ""),
    ("SC-003", "PR-006", "Unconditional Lien Waiver", "ULW-3002", d(2026, 11, 28), None, "Approved", "Active", "Required for final release on this request"),
    ("SC-003", "PR-017", "Invoice", "INV-3003", d(2026, 12, 5), None, "Approved", "Active", "Duplicate invoice record A"),
    ("SC-003", "PR-017", "Invoice", "INV-3003", d(2026, 12, 5), None, "Under Review", "Active", "Duplicate invoice record B"),
    ("SC-003", "PR-017", "Invoice", "INV-3003-OLD", d(2026, 12, 1), None, "Approved", "Superseded", "Superseded draft; ignored"),
    ("SC-003", "PR-017", "Conditional Lien Waiver", "LW-3003", d(2026, 12, 6), None, "Approved", "Active", ""),
    # SC-004
    ("SC-004", None, "W-9", None, None, None, "Missing", "Active", "W-9 not received"),
    ("SC-004", None, "Certificate of Insurance", "COI-004", d(2026, 2, 1), d(2026, 11, 30), "Approved", "Active", "COI expired - renewal requested"),
    ("SC-004", "PR-007", "Invoice", "INV-4001", d(2026, 9, 5), None, "Approved", "Active", ""),
    ("SC-004", "PR-007", "Conditional Lien Waiver", "LW-004", d(2026, 9, 18), None, "Approved", "Active", ""),
    ("SC-004", "PR-008", "Invoice", "INV-4002", d(2026, 11, 18), None, "Approved", "Active", ""),
    ("SC-004", "PR-008", "Conditional Lien Waiver", "LW-4002", d(2026, 11, 30), None, "Approved", "Active", ""),
    # SC-005
    ("SC-005", None, "W-9", "W9-005", d(2026, 1, 2), None, "Approved", "Active", ""),
    ("SC-005", None, "Certificate of Insurance", "COI-005", d(2026, 5, 1), d(2027, 6, 30), "Approved", "Active", ""),
    ("SC-005", "PR-009", "Invoice", "INV-5001", d(2026, 10, 1), None, "Approved", "Active", ""),
    ("SC-005", "PR-009", "Conditional Lien Waiver", "LW-005", d(2026, 10, 15), None, "Approved", "Active", ""),
    # SC-006
    ("SC-006", None, "Certificate of Insurance", "COI-006", d(2026, 7, 1), d(2027, 1, 10), "Approved", "Active", "Renewal requested"),
    ("SC-006", "PR-010", "Invoice", "INV-6001", d(2026, 11, 20), None, "Approved", "Active", ""),
    ("SC-006", "PR-010", "Conditional Lien Waiver", "LW-6001", d(2026, 12, 1), None, "Approved", "Active", ""),
    ("SC-006", "PR-018", "Invoice", "INV-6002", d(2026, 12, 8), None, "Approved", "Active", ""),
    ("SC-006", "PR-018", "Conditional Lien Waiver", "LW-6002", d(2026, 12, 9), None, "Approved", "Active", ""),
    # SC-007
    ("SC-007", None, "W-9", "W9-007", d(2026, 2, 15), None, "Approved", "Active", ""),
    ("SC-007", None, "Certificate of Insurance", "COI-007", d(2026, 4, 1), d(2027, 7, 1), "Approved", "Active", ""),
    ("SC-007", "PR-011", "Invoice", "INV-7001", d(2026, 11, 25), None, "Rejected", "Active", "Wrong amount - resubmission required"),
    ("SC-007", "PR-011", "Conditional Lien Waiver", "LW-7001", d(2026, 11, 28), None, "Approved", "Active", ""),
    # SC-008
    ("SC-008", None, "W-9", "W9-008", d(2026, 2, 20), None, "Approved", "Active", ""),
    ("SC-008", None, "Certificate of Insurance", "COI-008", d(2026, 7, 1), d(2027, 4, 1), "Approved", "Active", ""),
    ("SC-008", "PR-012", "Invoice", "INV-8001", d(2026, 11, 22), None, "Approved", "Active", ""),
    ("SC-008", "PR-012", "Conditional Lien Waiver", "LW-8001", d(2026, 11, 29), None, "Needs Revision", "Active", "Missing notary signature block"),
    # SC-009
    ("SC-009", None, "W-9", "W9-009", d(2026, 3, 1), None, "Approved", "Active", ""),
    ("SC-009", None, "Certificate of Insurance", "COI-009", d(2026, 7, 10), d(2027, 1, 15), "Approved", "Active", "Renewal requested"),
    ("SC-009", "PR-014", "Invoice", "INV-9001", d(2026, 12, 1), None, "Approved", "Active", ""),
    ("SC-009", "PR-014", "Conditional Lien Waiver", "LW-9001", d(2026, 12, 10), None, "Approved", "Active", ""),
    # SC-010
    ("SC-010", None, "W-9", "W9-010", d(2026, 2, 10), None, "Approved", "Active", ""),
    ("SC-010", None, "Certificate of Insurance", "COI-010", d(2026, 8, 1), None, "Approved", "Active", "Expiration date not entered"),
    ("SC-010", "PR-015", "Invoice", "INV-1010", d(2026, 12, 2), None, "Approved", "Active", ""),
    ("SC-010", "PR-015", "Conditional Lien Waiver", "LW-1010", d(2026, 12, 9), None, "Approved", "Active", ""),
    # SC-011
    ("SC-011", None, "W-9", "W9-011", d(2026, 3, 12), None, "Approved", "Active", ""),
    ("SC-011", "PR-016", "Invoice", "INV-1101", d(2026, 12, 3), None, "Approved", "Active", ""),
    ("SC-011", "PR-016", "Conditional Lien Waiver", "LW-1101", d(2026, 12, 10), None, "Approved", "Active", ""),
    # SC-012
    ("SC-012", None, "W-9", "W9-012", d(2026, 3, 15), None, "Approved", "Active", ""),
    ("SC-012", None, "Certificate of Insurance", "COI-012", d(2026, 1, 1), d(2026, 12, 1), "Approved", "Active", "COI expired"),
    ("SC-012", "PR-013", "Invoice", "INV-1201", d(2026, 11, 26), None, "Approved", "Active", ""),
    ("SC-012", "PR-013", "Conditional Lien Waiver", "LW-1201", d(2026, 12, 2), None, "Approved", "Active", ""),
]
for i, dd in enumerate(docs):
    r = D1 + i
    put(wsDoc, r, 1, f"DOC-{i + 1:03d}")
    put(wsDoc, r, 2, dd[0])
    put(wsDoc, r, 3, dd[1])
    put(wsDoc, r, 4, dd[2])
    put(wsDoc, r, 5, dd[3])
    put(wsDoc, r, 6, dd[4], fmt=DATEF)
    put(wsDoc, r, 7, dd[5], fmt=DATEF)
    put(wsDoc, r, 8, dd[6])
    put(wsDoc, r, 9, dd[7])
    put(wsDoc, r, 10, dd[8], wrap=True)
    put(wsDoc, r, 11, "Yes")

for r in range(D1, D2 + 1):
    put(wsDoc, r, 12, f'=IF($A{r}="","",IF(COUNTIF({DOC_ID_R},$A{r})>1,"Duplicate ID","OK"))', center=True)
    put(wsDoc, r, 13, f'=IF(OR($B{r}="",$D{r}="",$I{r}<>"Active"),"",$B{r}&"|"&$D{r}&"|"&IF($C{r}="","SUB",$C{r}))')
    dq = (f'=IF($A{r}="","",'
          f'IF(OR($B{r}="",$D{r}="",$H{r}="",$I{r}=""),"Missing required field (Subcontractor ID, Document Type, Review Status, or Record State)",'
          f'IF(COUNTIF({SUB_ID_R},$B{r})=0,"Subcontractor ID not found",'
          f'IF(COUNTIF({DOC_ID_R},$A{r})>1,"Duplicate Document ID",'
          f'IF($I{r}<>"Active","Archived/Inactive record - not used for compliance",'
          f'IF(AND($C{r}<>"",COUNTIF({PR_ID_R},$C{r})=0),"Related Payment Request not found",'
          f'IF(AND($C{r}<>"",COUNTIF({PR_ID_R},$C{r})>0,IFERROR(INDEX({PR_SUB_R},MATCH($C{r},{PR_ID_R},0)),"")<>$B{r}),"Related Payment Request belongs to another subcontractor",'
          f'IF(AND($D{r}="W-9",$C{r}<>""),"W-9 is subcontractor-level - leave Related Payment Request blank",'
          f'IF(AND($D{r}="Certificate of Insurance",$C{r}<>""),"COI is subcontractor-level - leave Related Payment Request blank",'
          f'IF(AND(OR($D{r}="Invoice",$D{r}="Conditional Lien Waiver",$D{r}="Unconditional Lien Waiver"),$C{r}=""),"Payment-request-level document needs a Related Payment Request",'
          f'IF(AND($D{r}="Certificate of Insurance",$H{r}="Approved",OR($G{r}="",$G{r}=0)),"Approved COI has no expiration date",'
          f'IF(AND($D{r}="W-9",$H{r}="Approved",OR($G{r}="",$G{r}=0),{TRACK_W9}="Yes"),"Approved W-9 has no expiration date (W-9 tracking enabled)",'
          f'IF(AND($G{r}<>"",$G{r}<{TODAY},$H{r}="Approved"),"Approved document is expired",'
          f'IF(COUNTIF({DOC_KEY_R},$M{r})>1,"Duplicate active match - requirement shows Ambiguous","OK"))))))))))))))')
    put(wsDoc, r, 14, dq, wrap=True)

set_format(wsDoc, "F", D1, D2, DATEF)
set_format(wsDoc, "G", D1, D2, DATEF)
wsDoc.column_dimensions["M"].hidden = True
add_list_dv(wsDoc, "SubcontractorIDs", [f"B{D1}:B{D2}"], "Subcontractor ID", "Select an existing Subcontractor ID.", "Select an existing Subcontractor ID. Add the subcontractor first.")
add_list_dv(wsDoc, "PaymentRequestIDs", [f"C{D1}:C{D2}"], "Payment Request", "Select the related Payment Request, or leave blank for W-9 and COI.", "Select an existing Payment Request ID, or leave blank.")
add_list_dv(wsDoc, DV_DOCTYPE, [f"D{D1}:D{D2}"], "Document Type", "Select the document type.", "Select a document type from the list.")
add_list_dv(wsDoc, DV_REVIEW, [f"H{D1}:H{D2}"], "Review Status", "Select the human review result.", "Select a review status from the list.")
add_list_dv(wsDoc, DV_STATE, [f"I{D1}:I{D2}"], "Record State", "Active records are matched. Superseded, Archived, and Void records are ignored.", "Select a record state from the list.")
add_list_dv(wsDoc, DV_YESNO, [f"K{D1}:K{D2}"], "Human Review Required", "Yes or No.", "Select Yes or No.")
for rng in (f"F{D1}:F{D2}", f"G{D1}:G{D2}"):
    add_date_dv(wsDoc, rng)
wsDoc.conditional_formatting.add(f"G{D1}:G{D2}", FormulaRule(formula=[f'AND($G{D1}<>"",$G{D1}<{TODAY})'], fill=cell_fill(RED)))
wsDoc.conditional_formatting.add(f"G{D1}:G{D2}", FormulaRule(formula=[f'AND($G{D1}<>"",$G{D1}>={TODAY},$G{D1}<={TODAY}+{THR_DOC})'], fill=cell_fill(AMBER)))
wsDoc.conditional_formatting.add(f"H{D1}:H{D2}", eq_rule("Approved", GREEN, GREEN_T, True))
for t in ("Missing", "Rejected"):
    wsDoc.conditional_formatting.add(f"H{D1}:H{D2}", eq_rule(t, RED, RED_T, True))
for t in ("Received - Awaiting Review", "Pending Review", "Under Review", "Needs Revision"):
    wsDoc.conditional_formatting.add(f"H{D1}:H{D2}", eq_rule(t, AMBER, AMBER_T, True))
wsDoc.conditional_formatting.add(f"I{D1}:I{D2}", eq_rule("Superseded", GREY))
wsDoc.conditional_formatting.add(f"I{D1}:I{D2}", eq_rule("Archived", GREY))
wsDoc.conditional_formatting.add(f"I{D1}:I{D2}", eq_rule("Void", GREY))
wsDoc.conditional_formatting.add(f"N{D1}:N{D2}", FormulaRule(formula=[f'AND($N{D1}<>"",$N{D1}<>"OK",LEFT($N{D1},7)<>"Archive")'], fill=cell_fill(AMBER), font=Font(color=AMBER_T, bold=True)))
tab = Table(displayName="tblDocuments", ref=f"A{DOC_H}:N{D2}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
wsDoc.add_table(tab)
for col, w in zip("ABCDEFGHIJKLMN", [12, 16, 20, 26, 20, 13, 13, 26, 12, 34, 14, 14, 28, 44]):
    wsDoc.column_dimensions[col].width = w
wsDoc.freeze_panes = "C4"
wsDoc.sheet_properties.tabColor = "2E5C8A"
unlock(wsDoc, ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K"], D1, D2)

# ================================================================ COMPLIANCE CHECKLIST
from openpyxl.utils import get_column_letter as _cl
wsComp = wb.create_sheet("Compliance Checklist")
style_title(wsComp, "A1", "Compliance Checklist")
legend(wsComp, "One row per Payment Request row (rows 4-203). Each required document status is calculated from Document Register. Blue/Orange header = input, grey = calculated. Do not insert or delete rows.")
COMP_H = 3
comp_headers = ["Compliance ID (auto)", "Payment Request ID (auto)", "Subcontractor ID (auto)",
                "W-9 Required", "COI Required", "Invoice Required", "Conditional Lien Waiver Required", "Unconditional Lien Waiver Required",
                "W-9 Match Count", "W-9 Document ID", "W-9 Review Status", "W-9 Expiration", "W-9 Result",
                "COI Match Count", "COI Document ID", "COI Review Status", "COI Expiration", "COI Result",
                "Invoice Match Count", "Invoice Document ID", "Invoice Review Status", "Invoice Expiration", "Invoice Result",
                "Conditional LW Match Count", "Conditional LW Document ID", "Conditional LW Review Status", "Conditional LW Expiration", "Conditional LW Result",
                "Unconditional LW Match Count", "Unconditional LW Document ID", "Unconditional LW Review Status", "Unconditional LW Expiration", "Unconditional LW Result",
                "Overall Compliance Result (auto)", "Blocking Issues (auto)", "Required Action (auto)", "Notes"]
comp_kinds = ["calc"] * 3 + ["in"] * 5 + ["calc"] * 28 + ["in"]
header_row(wsComp, COMP_H, comp_headers, comp_kinds)

blocks = [
    ("W-9", "D", 9, "w9", THR_DOC, 'W-9'),
    ("COI", "E", 14, "require", THR_INS, 'Certificate of Insurance'),
    ("Invoice", "F", 19, "optional", THR_DOC, 'Invoice'),
    ("Conditional LW", "G", 24, "optional", THR_DOC, 'Conditional Lien Waiver'),
    ("Unconditional LW", "H", 29, "optional", THR_DOC, 'Unconditional Lien Waiver'),
]
for r in range(R1, R2 + 1):
    put(wsComp, r, 1, f'=IF($B{r}="","","CP-"&TEXT(ROW()-3,"000"))')
    put(wsComp, r, 2, f"=IF('Payment Requests'!$A{r}=\"\",\"\",'Payment Requests'!$A{r})")
    put(wsComp, r, 3, f'=IF($B{r}="\",\"\",\'Payment Requests\'!$B{r})')
    put(wsComp, r, 4, "Yes")
    put(wsComp, r, 5, "Yes")
    put(wsComp, r, 6, "Yes")
    put(wsComp, r, 7, "Yes")
    put(wsComp, r, 8, "Yes" if r == R1 + 5 else "No")   # PR-006 requires Unconditional Lien Waiver
    for label, req_col, start, mode, thr, dtype in blocks:
        c_cnt, c_id, c_rev, c_exp, c_res = start, start + 1, start + 2, start + 3, start + 4
        L = _cl(c_cnt); Li = _cl(c_id); Lr = _cl(c_rev); Le = _cl(c_exp)
        doc_lvl = dtype in ("W-9", "Certificate of Insurance")
        key = f'$C{r}&"|{dtype}|"&' + ('"SUB"' if doc_lvl else f'$B{r}')
        put(wsComp, r, c_cnt, f'=IF(OR($B{r}="",${req_col}{r}<>"Yes"),"",COUNTIF({DOC_KEY_R},{key}))', center=True)
        put(wsComp, r, c_id, f'=IF(OR($B{r}="",${req_col}{r}<>"Yes",${L}{r}<>1),"",IFERROR(INDEX({DOC_ID_R},MATCH({key},{DOC_KEY_R},0)),""))')
        put(wsComp, r, c_rev, f'=IF(OR($B{r}="",${req_col}{r}<>"Yes",${L}{r}<>1),"",IFERROR(INDEX({DOC_REV_R},MATCH({key},{DOC_KEY_R},0)),""))')
        put(wsComp, r, c_exp, f'=IF(OR($B{r}="",${req_col}{r}<>"Yes",${L}{r}<>1),"",IFERROR(IF(INDEX({DOC_EXP_R},MATCH({key},{DOC_KEY_R},0))="","",INDEX({DOC_EXP_R},MATCH({key},{DOC_KEY_R},0))),""))', fmt=DATEF)
        res = doc_result(f"${req_col}{r}", f"${L}{r}", f"${Lr}{r}", f"${Le}{r}", mode, thr)
        put(wsComp, r, c_res, f'=IF($B{r}="","",{res})')
    R = [f"$M{r}", f"$R{r}", f"$W{r}", f"$AB{r}", f"$AG{r}"]
    def s_eq(txt):
        return "(" + "+".join(f'({c}="{txt}")' for c in R) + ")"
    dataissue = s_eq("Data Issue - Missing Expiry"); amb = s_eq("Ambiguous"); missing = s_eq("Missing")
    expired = s_eq("Expired"); expiring = s_eq("Expiring Soon"); rejected = f'({s_eq("Rejected")}+{s_eq("Needs Revision")})'
    pending = s_eq("Received - Awaiting Review")
    accepted = f'({s_eq("Approved")}+{s_eq("Not Required")}+IF({BLOCK_EXP}="No",{expiring},0))'
    overall = (f'=IF($B{r}="","",'
               f'IF({dataissue}>0,"Blocked - Data Issue",'
               f'IF({amb}>0,"Blocked - Ambiguous Records",'
               f'IF({missing}>0,"Blocked - Missing Documents",'
               f'IF({expired}>0,"Blocked - Expired Documents",'
               f'IF(AND({BLOCK_EXP}="Yes",{expiring}>0),"Blocked - Expiring Soon",'
               f'IF({rejected}>0,"Blocked - Rejected Documents",'
               f'IF({pending}>0,"Blocked - Pending Review",'
               f'IF({accepted}>=COUNTIF($D{r}:$H{r},"Yes"),"Eligible for Approval","Blocked - Review Required")))))))))')
    put(wsComp, r, 34, overall)
    issue_parts = [
        ("$D", "$M", "W-9"), ("$E", "$R", "COI"), ("$F", "$W", "Invoice"),
        ("$G", "$AB", "Conditional Lien Waiver"), ("$H", "$AG", "Unconditional Lien Waiver"),
    ]
    concat = "&".join(f'IF(AND({rc}{r}="Yes",{sc}{r}<>"Approved"),"{lbl}: "&{sc}{r}&"; ","")' for rc, sc, lbl in issue_parts)
    put(wsComp, r, 35, f'=IF($B{r}="","",IF(TRIM({concat})="","None",TRIM({concat})))', wrap=True)
    action = (f'=IF($B{r}="","",'
              f'IF($AH{r}="Eligible for Approval","No action required. All required documents are approved.",'
              f'IF($AH{r}="Blocked - Data Issue","Approved COI or W-9 has no expiration date. Enter the expiration date or correct the review status.",'
              f'IF($AH{r}="Blocked - Ambiguous Records","Multiple Active document records match. Archive, supersede, or correct the duplicate records in Document Register.",'
              f'IF($AH{r}="Blocked - Missing Documents","Obtain and register the missing document, or correct the Subcontractor ID, Document Type, or Related Payment Request.",'
              f'IF($AH{r}="Blocked - Expired Documents","Obtain a renewed document and register it as Approved, or correct the expiration date.",'
              f'IF($AH{r}="Blocked - Expiring Soon","Request renewal. Current policy blocks payment when a document is expiring soon (Settings).",'
              f'IF($AH{r}="Blocked - Rejected Documents","Review rejected or needs-revision documents. Obtain a corrected document and complete human review.",'
              f'IF($AH{r}="Blocked - Pending Review","Complete human review of the received document in Document Register.","Review required.")))))))))')
    put(wsComp, r, 36, action, wrap=True)
    put(wsComp, r, 37, "")

for col in ("D", "E", "F", "G", "H"):
    add_list_dv(wsComp, DV_YESNO, [f"{col}{R1}:{col}{R2}"], "Required", "Yes = required for this payment request.", "Select Yes or No.")
set_format(wsComp, "L", R1, R2, DATEF)
for col in ("Q", "V", "AA", "AF"):
    set_format(wsComp, col, R1, R2, DATEF)
for res_col in ("M", "R", "W", "AB", "AG"):
    rng = f"{res_col}{R1}:{res_col}{R2}"
    wsComp.conditional_formatting.add(rng, eq_rule("Approved", GREEN, GREEN_T, True))
    wsComp.conditional_formatting.add(rng, eq_rule("Not Required", GREY))
    for t in ("Missing", "Rejected", "Needs Revision", "Expired", "Ambiguous", "Data Issue - Missing Expiry"):
        wsComp.conditional_formatting.add(rng, eq_rule(t, RED, RED_T, True))
    for t in ("Expiring Soon", "Received - Awaiting Review"):
        wsComp.conditional_formatting.add(rng, eq_rule(t, AMBER, AMBER_T, True))
wsComp.conditional_formatting.add(f"AH{R1}:AH{R2}", eq_rule("Eligible for Approval", GREEN, GREEN_T, True))
wsComp.conditional_formatting.add(f"AH{R1}:AH{R2}", FormulaRule(formula=[f'LEFT($AH{R1},7)="Blocked"'], fill=cell_fill(RED), font=Font(color=RED_T, bold=True)))
wsComp.conditional_formatting.add(f"AI{R1}:AI{R2}", FormulaRule(formula=[f'AND($AI{R1}<>"",$AI{R1}<>"None")'], fill=cell_fill(RED), font=Font(color=RED_T)))
tab = Table(displayName="tblCompliance", ref=f"A{COMP_H}:AK{R2}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
wsComp.add_table(tab)
widths = {"A": 16, "B": 16, "C": 16, "D": 10, "E": 10, "F": 10, "G": 14, "H": 16, "AK": 28}
for i in range(9, 34):
    widths[_cl(i)] = 15
for col, w in widths.items():
    wsComp.column_dimensions[col].width = w
wsComp.column_dimensions["AH"].width = 26
wsComp.column_dimensions["AI"].width = 44
wsComp.column_dimensions["AJ"].width = 48
wsComp.freeze_panes = "D4"
wsComp.sheet_properties.tabColor = "548235"
unlock(wsComp, ["D", "E", "F", "G", "H", "AK"], R1, R2)

# ================================================================ APPROVAL TRACKER
wsApp = wb.create_sheet("Approval Tracker")
style_title(wsApp, "A1", "Approval Tracker")
legend(wsApp, "Approval decisions and exception authorization. One approval row per Payment Request. Blue/Orange header = input, grey = calculated. Approval / Exception Decision: Approved = ordinary payment approval decision (never authorizes an exception); Approved Exception = exception authorization only (not a payment approval). An exception applies only with one approval row, status Approved Exception, complete decision and exception fields, and a scope that matches a blocking requirement. An exception is a human override, not proof of document compliance. Rows 4-203.")
APP_H = 3
app_headers = ["Approval ID", "Payment Request ID", "Subcontractor ID (auto)", "Assigned Reviewer", "Approval / Exception Decision",
               "Decision Date", "Decision By", "Exception Approved? (Yes/No)", "Exception Reason", "Exception Scope",
               "Exception Authorized By", "Exception Approval Date", "Exception Notes", "Document Compliance Result (auto)",
               "Final Document Eligibility (auto)", "Exception Status (auto)", "Exception Data Check (auto)", "Validation / Exception Notice (auto)", "Comments", "Decision Interpretation (auto)"]
app_kinds = ["in", "in", "calc", "in", "in", "in", "in", "rev", "rev", "rev", "rev", "rev", "rev", "calc", "calc", "calc", "calc", "calc", "in", "calc"]
header_row(wsApp, APP_H, app_headers, app_kinds)

apps = [
    ("AP-001", "PR-001", "J. Miller", "Approved", d(2026, 10, 12), "J. Miller", "No", None, None, None, None, None, "All documents reviewed"),
    ("AP-002", "PR-002", "S. Patel", "Under Review", None, None, "No", None, None, None, None, None, "Lien waiver pending legal review"),
    ("AP-003", "PR-003", "J. Miller", "Approved", d(2026, 9, 18), "J. Miller", "No", None, None, None, None, None, ""),
    ("AP-004", "PR-004", "R. Chen", "Pending", None, None, "Yes", None, "W-9 Only", None, None, None, "Exception started but not authorized - must not unlock eligibility"),
    ("AP-005", "PR-005", "A. Gomez", "Approved", d(2026, 10, 28), "A. Gomez", "No", None, None, None, None, None, "Partial payment released"),
    ("AP-006", "PR-006", "S. Patel", "Approved", d(2026, 11, 20), "S. Patel", "No", None, None, None, None, None, "Ready for payment"),
    ("AP-007", "PR-007", "J. Miller", "Approved", d(2026, 9, 12), "J. Miller", "No", None, None, None, None, None, "Paid in full"),
    ("AP-008", "PR-008", "R. Chen", "Pending", None, None, "No", None, None, None, None, None, "W-9 and COI outstanding"),
    ("AP-009", "PR-009", "A. Gomez", "Approved", d(2026, 10, 15), "A. Gomez", "No", None, None, None, None, None, ""),
    ("AP-010", "PR-010", "S. Patel", "Approved", d(2026, 11, 28), "S. Patel", "No", None, None, None, None, None, "Approved before W-9 update - see conflict warning"),
    ("AP-011", "PR-011", "R. Chen", "Pending", None, None, "No", None, None, None, None, None, "Invoice rejected"),
    ("AP-012", "PR-012", "J. Miller", "Under Review", None, None, "No", None, None, None, None, None, "Lien waiver needs revision"),
    ("AP-013", "PR-013", "R. Chen", "Pending", None, None, "No", None, None, None, None, None, "COI expired"),
    ("AP-014", "PR-014", "S. Patel", "Pending", None, None, "No", None, None, None, None, None, "COI renewal requested"),
    ("AP-015", "PR-015", "A. Gomez", "Pending", None, None, "No", None, None, None, None, None, "COI expiration date missing"),
    ("AP-016", "PR-016", "J. Miller", "Pending", None, None, "No", None, None, None, None, None, "COI not received"),
    ("AP-017", "PR-017", "R. Chen", "Under Review", None, None, "No", None, None, None, None, None, "Duplicate invoices under review"),
    ("AP-018", "PR-018", "S. Patel", "Approved Exception", d(2026, 12, 9), "S. Patel", "Yes",
     "W-9 not yet received; vendor verified in tax portal", "W-9 Only", "S. Patel (Compliance Manager)", d(2026, 12, 9),
     "Human override approved for this payment only. W-9 follow-up remains open.", "Exception documented for PR-018"),
]
for i, a in enumerate(apps):
    r = R1 + i
    put(wsApp, r, 1, a[0])
    put(wsApp, r, 2, a[1])
    put(wsApp, r, 4, a[2])
    put(wsApp, r, 5, a[3])
    put(wsApp, r, 6, a[4], fmt=DATEF)
    put(wsApp, r, 7, a[5])
    put(wsApp, r, 8, a[6])
    put(wsApp, r, 9, a[7], wrap=True)
    put(wsApp, r, 10, a[8])
    put(wsApp, r, 11, a[9])
    put(wsApp, r, 12, a[10], fmt=DATEF)
    put(wsApp, r, 13, a[11], wrap=True)
    put(wsApp, r, 19, a[12], wrap=True)

for r in range(R1, R2 + 1):
    put(wsApp, r, 3, f'=IF($B{r}="","",IFERROR(INDEX({PR_SUB_R},MATCH($B{r},{PR_ID_R},0)),"Unknown Request"))')
    put(wsApp, r, 14, f'=IF($B{r}="","",IFERROR(INDEX({PR_RESULT_R},MATCH($B{r},{PR_ID_R},0)),"Payment Request not found"))')
    put(wsApp, r, 15, f'=IF($B{r}="","",IFERROR(INDEX({PR_FINAL_R},MATCH($B{r},{PR_ID_R},0)),"Payment Request not found"))')
    # Exception Status: exact authorization and scope checks. Any failed condition leaves Final Eligibility blocked.
    def app_res(rng):
        return f'IFERROR(INDEX({rng},MATCH($B{r},{COMP_B_R},0)),"")'
    def app_ok(v):
        return f'OR({v}="Approved",{v}="Not Required",AND({v}="Expiring Soon",{BLOCK_EXP}="No"))'
    w9 = app_res(COMP_W9_R); coi = app_res(COMP_COI_R); inv = app_res(COMP_INV_R)
    clw = app_res(COMP_CLW_R); uclw = app_res(COMP_UCLW_R); overall = app_res(COMP_RESULT_R)
    scope_valid = "OR(" + ",".join(f'$J{r}="{s}"' for s in SCOPES) + ")"
    scope_match = (f'OR(AND($J{r}="{SCOPE_W9}",NOT({app_ok(w9)})),'
                   f'AND($J{r}="{SCOPE_COI}",NOT({app_ok(coi)})),'
                   f'AND($J{r}="{SCOPE_INV}",NOT({app_ok(inv)})),'
                   f'AND($J{r}="{SCOPE_CLW}",NOT({app_ok(clw)})),'
                   f'AND($J{r}="{SCOPE_UCLW}",NOT({app_ok(uclw)})),'
                   f'AND($J{r}="{SCOPE_FULL}",{overall}<>"Eligible for Approval"))')
    has_detail = f'OR($I{r}<>"",$J{r}<>"",$K{r}<>"",$L{r}<>"")'
    p_f = if_(f'$B{r}=""', '""',
          if_(f'COUNTIF({APP_PR_R},$B{r})>1', f'"{EXC_MULTI}"',
            if_(f'COUNTIF({PR_ID_R},$B{r})<>1', f'"{EXC_NOT_FOUND}"',
              if_(f'AND($H{r}<>"Yes",$E{r}<>"Approved Exception",NOT({has_detail}))', f'"{EXC_NONE}"',
                if_(f'$E{r}<>"Approved Exception"', f'"{EXC_NOT_APPROVED}"',
                  if_(f'$H{r}<>"Yes"', f'"{EXC_NOT_YES}"',
                    if_(f'OR($F{r}="",$G{r}="",$I{r}="",$J{r}="",$K{r}="",$L{r}="")', f'"{EXC_INCOMPLETE}"',
                      if_(f'NOT({scope_valid})', f'"{EXC_INVALID_SCOPE}"',
                        if_(f'NOT({scope_match})', f'"{EXC_SCOPE_MISMATCH}"',
                          f'"{EXC_VALID}"')))))))))
    put(wsApp, r, 16, "=" + p_f)
    missing = (f'TRIM(IF($F{r}="","Decision Date; ","")&IF($G{r}="","Decision By; ","")'
               f'&IF($I{r}="","Exception Reason; ","")&IF($J{r}="","Exception Scope; ","")'
               f'&IF($K{r}="","Authorized By; ","")&IF($L{r}="","Exception Approval Date; ",""))')
    put(wsApp, r, 17, f'=IF($B{r}="","",IF(AND($H{r}<>"Yes",$E{r}<>"Approved Exception"),"Not an exception",IF({missing}="","Complete - all required fields entered","Missing: "&{missing})))', wrap=True)
    decision_msg = '"Decision date and Decision By are required for this approval status"'
    approved_blocked_msg = '"Documents are blocked but Approval Status is Approved - approval does not override compliance"'
    none_checks = if_(f'AND(OR($E{r}="Approved",$E{r}="Rejected"),OR($F{r}="",$G{r}=""))', decision_msg,
                   if_(f'AND($E{r}="Approved",LEFT($O{r},7)="Blocked")', approved_blocked_msg, '"OK"'))
    valid_r = if_(f'$J{r}="{SCOPE_FULL}"',
                  '"Exception recorded - Full Request Override bypasses all five document requirements; human override only, not proof of document compliance"',
                  '"Exception recorded - human override only, not proof of document compliance"')
    warn = if_(f'$B{r}=""', '""',
           if_(f'COUNTIF({APP_ID_R},$A{r})>1', '"Duplicate Approval ID"',
             if_(f'COUNTIF({APP_PR_R},$B{r})>1', '"Multiple approval records for this Payment Request - resolve"',
               if_(f'COUNTIF({PR_ID_R},$B{r})<>1', '"Payment Request ID not found or not unique"',
                 if_(f'$P{r}="{EXC_VALID}"', valid_r,
                   if_(f'$P{r}="{EXC_INCOMPLETE}"', '"Approved Exception requires Decision Date, Decision By, Exception Reason, Exception Scope, Exception Authorized By, and Exception Approval Date - exception incomplete and not applied"',
                     if_(f'$P{r}="{EXC_NOT_APPROVED}"', '"Exception fields are completed but Approval Status is not Approved Exception - exception not authorized"',
                       if_(f'$P{r}="{EXC_NOT_YES}"', '"Approval Status is Approved Exception but Exception Approved? is not Yes - exception not authorized"',
                         if_(f'$P{r}="{EXC_INVALID_SCOPE}"', '"Exception Scope is not a valid scope from Settings - exception not authorized"',
                           if_(f'$P{r}="{EXC_SCOPE_MISMATCH}"', '"Exception scope does not match a blocking document requirement - exception not applied"',
                             if_(f'$P{r}="{EXC_MULTI}"', '"Multiple approval records for this Payment Request - exception not authorized"',
                               if_(f'$P{r}="{EXC_NONE}"', none_checks,
                                 if_(f'$P{r}="{EXC_NOT_FOUND}"', '"Payment Request ID not found or not unique - exception not authorized"', '"OK"')))))))))))))
    put(wsApp, r, 18, "=" + warn, wrap=True)
    interp = if_(f'$B{r}=""', '""',
              if_(f'COUNTIF({APP_PR_R},$B{r})>1', '"Multiple approval records - decision conflict"',
               if_(f'$E{r}="Approved Exception"', '"Exception authorization only - not payment approval"',
                if_(f'$E{r}="Approved"',
                 if_(f'LEFT($O{r},7)="Blocked"', '"Payment approved (ordinary) but documents blocked - approval does not override compliance"',
                  '"Payment approved (ordinary) - documents must still comply"'),
                 if_(f'$E{r}="Rejected"', '"Payment rejected"',
                  if_(f'OR($E{r}="Pending",$E{r}="Under Review",$E{r}="On Hold")', '"No payment approval decision yet"',
                   '"No payment approval decision"'))))))
    put(wsApp, r, 20, "=" + interp, wrap=True)

for col in ("F", "L"):
    set_format(wsApp, col, R1, R2, DATEF)
add_list_dv(wsApp, "PaymentRequestIDs", [f"B{R1}:B{R2}"], "Payment Request ID", "Select the Payment Request being approved.", "Select an existing Payment Request ID.")
add_list_dv(wsApp, DV_REVIEWER, [f"D{R1}:D{R2}"], "Reviewer", "Select the assigned reviewer.", "Select a reviewer from the list.")
add_list_dv(wsApp, DV_APPROVAL, [f"E{R1}:E{R2}"], "Approval / Exception Decision", "Approved = ordinary payment approval decision (never authorizes an exception). Approved Exception = exception authorization only, not payment approval. Pending, Under Review, On Hold, and Rejected never authorize an exception.", "Select an approval status from the list.")
add_list_dv(wsApp, DV_YESNO, [f"H{R1}:H{R2}"], "Exception Approved?", "Yes starts an exception. It applies only with one approval row, Approval Status = Approved Exception, and complete Decision Date, Decision By, Reason, Scope, Authorized By, and Approval Date.", "Select Yes or No.")
add_list_dv(wsApp, DV_EXSCOPE, [f"J{R1}:J{R2}"], "Exception Scope", "Select the exception scope. A document scope waives only that requirement; Full Request Override bypasses all five document requirements.", "Select an exception scope from the list.")
for rng in (f"F{R1}:F{R2}", f"L{R1}:L{R2}"):
    add_date_dv(wsApp, rng)
wsApp.conditional_formatting.add(f"E{R1}:E{R2}", eq_rule("Approved", GREEN, GREEN_T, True))
wsApp.conditional_formatting.add(f"E{R1}:E{R2}", eq_rule("Approved Exception", AMBER, AMBER_T, True))
wsApp.conditional_formatting.add(f"E{R1}:E{R2}", eq_rule("Rejected", RED, RED_T, True))
wsApp.conditional_formatting.add(f"P{R1}:P{R2}", eq_rule(EXC_VALID, AMBER, AMBER_T, True))
wsApp.conditional_formatting.add(f"P{R1}:P{R2}", FormulaRule(formula=[f'AND($P{R1}<>"",$P{R1}<>"{EXC_NONE}",$P{R1}<>"{EXC_VALID}")'], fill=cell_fill(RED), font=Font(color=RED_T, bold=True)))
wsApp.conditional_formatting.add(f"O{R1}:O{R2}", eq_rule("Eligible for Approval", GREEN, GREEN_T, True))
wsApp.conditional_formatting.add(f"O{R1}:O{R2}", eq_rule("Approved Exception", AMBER, AMBER_T, True))
wsApp.conditional_formatting.add(f"O{R1}:O{R2}", FormulaRule(formula=[f'LEFT($O{R1},7)="Blocked"'], fill=cell_fill(RED), font=Font(color=RED_T, bold=True)))
wsApp.conditional_formatting.add(f"R{R1}:R{R2}", FormulaRule(formula=[f'AND($R{R1}<>"",$R{R1}<>"OK",LEFT($R{R1},9)<>"Exception")'], fill=cell_fill(AMBER), font=Font(color=AMBER_T, bold=True)))
tab = Table(displayName="tblApprovals", ref=f"A{APP_H}:T{R2}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
wsApp.add_table(tab)
for col, w in zip("ABCDEFGHIJKLMNOPQRST", [12, 16, 16, 14, 22, 13, 14, 12, 32, 20, 24, 16, 32, 26, 26, 28, 30, 44, 34, 48]):
    wsApp.column_dimensions[col].width = w
wsApp.freeze_panes = "C4"
wsApp.sheet_properties.tabColor = "C55A11"
unlock(wsApp, ["A", "B", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "S"], R1, R2)

# ================================================================ FOLLOW-UPS
wsFu = wb.create_sheet("Follow-ups")
style_title(wsFu, "A1", "Follow-ups")
legend(wsFu, "Follow-up actions for missing, expired, rejected, or pending items. Overdue? is calculated from Due Date and Status. Rows 4-203.")
FU_H = 3
fu_headers = ["Follow-up ID", "Subcontractor ID", "Related Payment Request", "Missing / Problem Item", "Follow-up Date", "Due Date", "Follow-up Status", "Overdue? (auto)", "Notes"]
header_row(wsFu, FU_H, fu_headers, ["in"] * 7 + ["calc", "in"])
fus = [
    ("FU-001", "SC-004", None, "Missing W-9", d(2026, 12, 2), d(2026, 12, 12), "Open", "W-9 submission requested"),
    ("FU-002", "SC-004", None, "Expired COI", d(2026, 12, 2), d(2026, 12, 12), "Open", "COI renewal requested"),
    ("FU-003", "SC-006", None, "Missing W-9", d(2026, 11, 25), d(2026, 12, 5), "In Progress", "W-9 submission requested"),
    ("FU-004", "SC-006", "PR-010", "Payment on hold - W-9 missing", d(2026, 11, 25), d(2026, 12, 5), "Open", "Do not release payment"),
    ("FU-005", "SC-007", "PR-011", "Rejected invoice - resubmission", d(2026, 12, 1), d(2026, 12, 10), "Open", "Corrected invoice requested"),
    ("FU-006", "SC-011", None, "Missing COI", d(2026, 12, 3), d(2026, 12, 17), "Open", "COI not received"),
    ("FU-007", "SC-012", None, "Expired COI", d(2026, 12, 1), d(2026, 12, 10), "Open", "COI renewal requested"),
    ("FU-008", "SC-009", None, "COI renewal", d(2026, 12, 10), d(2026, 12, 18), "Open", "COI expires 01/15/2027"),
    ("FU-009", "SC-010", None, "COI expiration date missing", d(2026, 12, 2), d(2026, 12, 16), "Open", "Request current COI with expiration date"),
    ("FU-010", "SC-003", "PR-017", "Duplicate invoice records", d(2026, 12, 6), d(2026, 12, 15), "Open", "Archive or supersede the wrong invoice record"),
    ("FU-011", "SC-006", "PR-018", "W-9 follow-up after exception", d(2026, 12, 9), d(2027, 1, 8), "Open", "Exception approved 12/09/2026; W-9 still required"),
    ("FU-012", "SC-008", "PR-012", "Lien waiver needs revision", d(2026, 12, 3), d(2027, 1, 5), "In Progress", "Notary signature block missing"),
]
for i, f in enumerate(fus):
    r = R1 + i
    put(wsFu, r, 1, f[0]); put(wsFu, r, 2, f[1]); put(wsFu, r, 3, f[2])
    put(wsFu, r, 4, f[3]); put(wsFu, r, 5, f[4], fmt=DATEF); put(wsFu, r, 6, f[5], fmt=DATEF)
    put(wsFu, r, 7, f[6]); put(wsFu, r, 9, f[7], wrap=True)
for r in range(R1, R2 + 1):
    put(wsFu, r, 8, f'=IF($A{r}="","",IF(AND($G{r}<>"Closed",$F{r}<{TODAY}),"Yes","No"))', center=True)
set_format(wsFu, "E", R1, R2, DATEF)
set_format(wsFu, "F", R1, R2, DATEF)
add_list_dv(wsFu, "SubcontractorIDs", [f"B{R1}:B{R2}"], "Subcontractor ID", "Select the subcontractor.", "Select an existing Subcontractor ID.")
add_list_dv(wsFu, "PaymentRequestIDs", [f"C{R1}:C{R2}"], "Payment Request", "Optional related payment request.", "Select an existing Payment Request ID, or leave blank.")
add_list_dv(wsFu, DV_FOLLOWUP, [f"G{R1}:G{R2}"], "Follow-up Status", "Select the follow-up status. Close the item when resolved.", "Select a follow-up status from the list.")
for rng in (f"E{R1}:E{R2}", f"F{R1}:F{R2}"):
    add_date_dv(wsFu, rng)
wsFu.conditional_formatting.add(f"H{R1}:H{R2}", eq_rule("Yes", RED, RED_T, True))
wsFu.conditional_formatting.add(f"F{R1}:F{R2}", FormulaRule(formula=[f'AND($F{R1}<>"",$F{R1}<{TODAY},$G{R1}<>"Closed")'], fill=cell_fill(RED)))
tab = Table(displayName="tblFollowups", ref=f"A{FU_H}:I{R2}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
wsFu.add_table(tab)
for col, w in zip("ABCDEFGHI", [14, 16, 18, 30, 13, 12, 16, 10, 40]):
    wsFu.column_dimensions[col].width = w
wsFu.freeze_panes = "C4"
wsFu.sheet_properties.tabColor = "7F7F7F"
unlock(wsFu, ["A", "B", "C", "D", "E", "F", "G", "I"], R1, R2)

# ================================================================ AUDIT LOG
wsAu = wb.create_sheet("Audit Log")
style_title(wsAu, "A1", "Audit Log")
legend(wsAu, "Manual audit record. Excel cannot auto-log changes without macros. Typed names are not verified identities and manual entries are not tamper-proof. Recorded By = person entering the row; Authorizing Person = person who authorized the exception or approval; User / Reviewer = related reviewer. Rows 4-503.")
AU_H = 3
au_headers = ["Audit ID", "Date", "Related Record ID", "Record Type", "Previous Status", "New Status", "User / Reviewer", "Explanation",
              "Payment Request ID", "Action Type", "Recorded By", "Authorizing Person (typed)", "Related Approval / Document Reference"]
header_row(wsAu, AU_H, au_headers, ["in"] * 13)
aus = [
    ("AU-001", d(2026, 10, 12), "PR-001", "Payment Request", "Submitted", "Approved", "J. Miller", "All documents reviewed and approved", "PR-001", "Approval Decision", "J. Miller", "J. Miller", "AP-001"),
    ("AU-002", d(2026, 9, 18), "PR-003", "Payment Request", "Submitted", "Approved", "J. Miller", "Invoice and lien waiver approved", "PR-003", "Approval Decision", "J. Miller", "J. Miller", "AP-003"),
    ("AU-003", d(2026, 10, 28), "PR-005", "Payment Request", "Submitted", "Approved", "A. Gomez", "Partial payment released", "PR-005", "Approval Decision", "A. Gomez", "A. Gomez", "AP-005"),
    ("AU-004", d(2026, 11, 20), "PR-006", "Payment Request", "Under Review", "Approved", "S. Patel", "Unconditional lien waiver received", "PR-006", "Approval Decision", "S. Patel", "S. Patel", "AP-006"),
    ("AU-005", d(2026, 11, 28), "PR-010", "Payment Request", "Under Review", "Approved", "S. Patel", "Approved; W-9 outstanding noted", "PR-010", "Approval Decision", "S. Patel", "S. Patel", "AP-010"),
    ("AU-006", d(2026, 12, 1), "SC-012", "Document", "Approved", "Expired", "R. Chen", "COI expired - renewal requested", "", "Document Review", "R. Chen", "", "COI-012"),
    ("AU-007", d(2026, 12, 2), "SC-004", "Document", "Received", "Missing", "R. Chen", "W-9 not received", "", "Document Review", "R. Chen", "", "W9-004"),
    ("AU-008", d(2026, 12, 3), "SC-011", "Document", "Received", "Missing", "R. Chen", "No COI on file", "", "Document Review", "R. Chen", "", "COI-011"),
    ("AU-009", d(2026, 12, 6), "PR-017", "Document", "Approved", "Ambiguous", "R. Chen", "Duplicate active invoice records found", "PR-017", "Document Review", "R. Chen", "", "INV-3003"),
    ("AU-010", d(2026, 12, 9), "PR-018", "Payment Request", "Submitted", "Approved Exception", "S. Patel", "Exception approved for W-9 only; human override, not document compliance", "PR-018", "Exception Authorization", "S. Patel", "S. Patel (Compliance Manager)", "AP-018"),
]
for i, a in enumerate(aus):
    r = A1 + i
    for c, v in enumerate(a[:8], start=1):
        put(wsAu, r, c, v, fmt=DATEF if c == 2 else None, wrap=(c == 8))
    for c, v in enumerate(a[8:], start=9):
        put(wsAu, r, c, v, wrap=(c == 13))
set_format(wsAu, "B", A1, A2, DATEF)
add_list_dv(wsAu, DV_RECORDTYPE, [f"D{A1}:D{A2}"], "Record Type", "Select the record type.", "Select a record type from the list.")
add_list_dv(wsAu, "PaymentRequestIDs", [f"I{A1}:I{A2}"], "Payment Request ID", "Optional related Payment Request ID. Leave blank for non-request records.", "Select an existing Payment Request ID, or leave blank.")
add_list_dv(wsAu, DV_ACTION, [f"J{A1}:J{A2}"], "Action Type", "Select the action type.", "Select an action type from the list.")
add_date_dv(wsAu, f"B{A1}:B{A2}")
tab = Table(displayName="tblAudit", ref=f"A{AU_H}:M{A2}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
wsAu.add_table(tab)
for col, w in zip("ABCDEFGHIJKLM", [10, 12, 16, 18, 18, 18, 16, 52, 16, 22, 16, 26, 30]):
    wsAu.column_dimensions[col].width = w
wsAu.freeze_panes = "B4"
wsAu.sheet_properties.tabColor = "7F7F7F"
unlock(wsAu, ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M"], A1, A2)

# ================================================================ DASHBOARD
wsD = wb.create_sheet("Dashboard")
style_title(wsD, "A1", "Dashboard - Subcontractor Payment Compliance & Document Control")
wsD["A2"] = "All metrics and charts read the full data ranges (rows 4-203; Document Register 4-1003). They update when records change. This sheet is protected."
wsD["A2"].font = Font(italic=True, size=9, color="595959")
wsD["A4"] = "Key Metrics"; wsD["A4"].font = Font(bold=True, size=12, color=NAVY)
header_row(wsD, 5, ["Metric", "Value"], ["calc", "calc"])

def count_any(val):
    return "=" + "+".join(f'COUNTIF({rng},"{val}")' for rng in COMP_RES_COLS)

not_approved = "=" + "+".join(f'SUMPRODUCT(({rng}<>"")*({rng}<>"Approved")*({rng}<>"Not Required"))' for rng in COMP_RES_COLS)
rejected_docs = "=" + "+".join(f'(COUNTIF({rng},"Rejected")+COUNTIF({rng},"Needs Revision"))' for rng in COMP_RES_COLS)
metrics = [
    ("Total Subcontractors", f"=COUNTA({SUB_ID_R})"),
    ("Total Payment Requests", f"=COUNTA({PR_ID_R})"),
    ("Eligible Payment Requests", f'=COUNTIF({PR_OVERALL_R},"Documents Compliant")'),
    ("Payment Requests Approved by Exception", f'=COUNTIF({PR_OVERALL_R},"Documents Accepted by Exception")'),
    ("Blocked Payment Requests", f'=COUNTIF({PR_FINAL_R},"Blocked*")'),
    ("Document Exceptions Applied (Document-Level)", f'=COUNTIF({PR_FINAL_R},"Approved Exception")'),
    ("Financial Validation Failures", f'=SUMPRODUCT(({PR_ID_R}<>"")*({PR_FIN_R}<>"OK")*({PR_FIN_R}<>""))'),
    ("Data Quality Failures", f'=COUNTIF({PR_OVERALL_R},"Data Quality Failure")'),
    ("Overall - Documents Still Blocked", f'=COUNTIF({PR_OVERALL_R},"Documents Still Blocked")'),
    ("Total Requested Amount (non-rejected)", f'=SUMIFS({PR_REQ_R},{PR_STATUS_R},"<>Rejected")'),
    ("Total Approved Amount (non-rejected)", f'=SUMIFS({PR_APP_R},{PR_STATUS_R},"<>Rejected")'),
    ("Total Paid Amount (non-rejected)", f'=SUMIFS({PR_PAID_R},{PR_STATUS_R},"<>Rejected")'),
    ("Total Outstanding Amount", f'=SUMIFS({PR_OUT_R},{PR_STATUS_R},"<>Rejected")'),
    ("Total Remaining Contract Balance", f"=SUM({SUB_REM_R})"),
    ("Pending Approvals", f'=COUNTIF({APP_STATUS_R},"Pending")+COUNTIF({APP_STATUS_R},"Under Review")'),
    ("Document Requirements Not Approved", not_approved),
    ("Missing Documents", count_any("Missing")),
    ("Documents Pending Review", count_any("Received - Awaiting Review")),
    ("Expired Documents", count_any("Expired")),
    ("Documents Expiring Soon", count_any("Expiring Soon")),
    ("Rejected / Needs Revision Documents", rejected_docs),
    ("Ambiguous Document Matches", count_any("Ambiguous")),
    ("Documents with Missing Expiry (Data Issue)", count_any("Data Issue - Missing Expiry")),
    ("Overdue Follow-ups", f'=COUNTIF({FU_OVERDUE_R},"Yes")'),
    ("Payment Request Validation Warnings", f'=SUMPRODUCT(({PR_ID_R}<>"")*({PR_WARN_R}<>"OK")*({PR_WARN_R}<>""))'),
    ("Subcontractor Validation Warnings", f'=SUMPRODUCT(({SUB_ID_R}<>"")*({SUB_WARN_R}<>"OK")*({SUB_WARN_R}<>""))'),
    ("Approval Validation Warnings", f'=SUMPRODUCT(({APP_ID_R}<>"")*({APP_WARN_R}<>"OK")*({APP_WARN_R}<>"")*(LEFT({APP_WARN_R},18)<>"Exception recorded"))'),
    ("Document Register Data Quality Warnings", f'=SUMPRODUCT(({DOC_ID_R}<>"")*({DOC_DQ_R}<>"OK")*({DOC_DQ_R}<>"")*(LEFT({DOC_DQ_R},7)<>"Archive"))'),
]
metric_rows = {}
r = 6
for name, frm in metrics:
    put(wsD, r, 1, name)
    c = put(wsD, r, 2, frm)
    if "Amount" in name or "Balance" in name:
        c.number_format = CUR
    metric_rows[name] = r
    r += 1
for name, rr in metric_rows.items():
    low = name.lower()
    if any(k in low for k in ["blocked", "warning", "failure", "overdue", "missing", "expired", "ambiguous", "data issue", "not approved", "pending review", "rejected"]):
        wsD.conditional_formatting.add(f"B{rr}", CellIsRule(operator="greaterThan", formula=["0"], fill=cell_fill(RED), font=Font(color=RED_T, bold=True)))
    if "eligible" in low:
        wsD.conditional_formatting.add(f"B{rr}", CellIsRule(operator="greaterThan", formula=["0"], fill=cell_fill(GREEN), font=Font(color=GREEN_T, bold=True)))
    if "exception" in low:
        wsD.conditional_formatting.add(f"B{rr}", CellIsRule(operator="greaterThan", formula=["0"], fill=cell_fill(AMBER), font=Font(color=AMBER_T, bold=True)))
r += 1

# Payment Status Summary
wsD.cell(row=r, column=1, value="Payment Status Summary").font = Font(bold=True, size=12, color=NAVY); r += 1
header_row(wsD, r, ["Payment Status", "Requests", "Approved Amount", "Paid Amount"], ["calc"] * 4); PSS_HDR = r; r += 1; PSS_START = r
for st in ["Submitted", "Under Review", "Approved", "Partially Paid", "Paid", "Rejected", "On Hold"]:
    put(wsD, r, 1, st)
    put(wsD, r, 2, f'=COUNTIF({PR_STATUS_R},"{st}")')
    app_f = 0 if st == "Rejected" else f'=SUMIFS({PR_APP_R},{PR_STATUS_R},"{st}")'
    paid_f = 0 if st == "Rejected" else f'=SUMIFS({PR_PAID_R},{PR_STATUS_R},"{st}")'
    put(wsD, r, 3, app_f, fmt=CUR); put(wsD, r, 4, paid_f, fmt=CUR)
    r += 1
PSS_END = r - 1
put(wsD, r, 1, "Total", bold=True)
put(wsD, r, 2, f"=SUM(B{PSS_START}:B{PSS_END})", bold=True)
put(wsD, r, 3, f"=SUM(C{PSS_START}:C{PSS_END})", fmt=CUR, bold=True)
put(wsD, r, 4, f"=SUM(D{PSS_START}:D{PSS_END})", fmt=CUR, bold=True)
r += 2

# Document Compliance Summary
wsD.cell(row=r, column=1, value="Document Requirements Summary").font = Font(bold=True, size=12, color=NAVY); r += 1
header_row(wsD, r, ["Document Requirement Result", "Count"], ["calc", "calc"]); DCS_HDR = r; r += 1; DCS_START = r
doc_statuses = ["Approved", "Not Required", "Missing", "Received - Awaiting Review", "Rejected", "Needs Revision",
                "Expired", "Expiring Soon", "Ambiguous", "Data Issue - Missing Expiry"]
for st in doc_statuses:
    put(wsD, r, 1, st); put(wsD, r, 2, count_any(st)); r += 1
DCS_END = r - 1
put(wsD, r, 1, "Total required-document checks", bold=True)
put(wsD, r, 2, f"=SUM(B{DCS_START}:B{DCS_END})", bold=True)
r += 2

# Eligibility Summary
wsD.cell(row=r, column=1, value="Eligibility Summary").font = Font(bold=True, size=12, color=NAVY); r += 1
header_row(wsD, r, ["Eligibility Result", "Payment Requests"], ["calc", "calc"]); ELS_HDR = r; r += 1; ELS_START = r
elig_statuses = ["Eligible for Approval", "Approved Exception", "Blocked - Missing Documents", "Blocked - Pending Review",
                 "Blocked - Rejected Documents", "Blocked - Expired Documents", "Blocked - Expiring Soon",
                 "Blocked - Ambiguous Records", "Blocked - Data Issue"]
for st in elig_statuses:
    put(wsD, r, 1, st); put(wsD, r, 2, f'=COUNTIF({PR_FINAL_R},"{st}")'); r += 1
put(wsD, r, 1, "Other / Unclassified")
put(wsD, r, 2, f"=COUNTA({PR_ID_R})-SUM(B{ELS_START}:B{r - 1})")
r += 1
ELS_END = r - 1
put(wsD, r, 1, "Total", bold=True); put(wsD, r, 2, f"=SUM(B{ELS_START}:B{ELS_END})", bold=True)
r += 2

# Financial Summary
wsD.cell(row=r, column=1, value="Financial Summary").font = Font(bold=True, size=12, color=NAVY); r += 1
header_row(wsD, r, ["Financial Metric", "Amount (USD)"], ["calc", "calc"]); FT_HDR = r; r += 1; FT_START = r
ft = [("Requested (non-rejected)", "Total Requested Amount (non-rejected)"),
      ("Approved (non-rejected)", "Total Approved Amount (non-rejected)"),
      ("Paid (non-rejected)", "Total Paid Amount (non-rejected)"),
      ("Outstanding", "Total Outstanding Amount"),
      ("Remaining Contract Balance", "Total Remaining Contract Balance")]
for label, key in ft:
    put(wsD, r, 1, label); put(wsD, r, 2, f'=B{metric_rows[key]}', fmt=CUR); r += 1
FT_END = r - 1
r += 2

# Overall Operational Status Summary
wsD.cell(row=r, column=1, value="Operational Status Summary").font = Font(bold=True, size=12, color=NAVY); r += 1
header_row(wsD, r, ["Overall Operational Status", "Payment Requests"], ["calc", "calc"]); OSS_HDR = r; r += 1; OSS_START = r
for st in ["Data Quality Failure", "Financial Validation Failure", "Documents Still Blocked",
           "Documents Accepted by Exception", "Documents Compliant", "Review Required"]:
    put(wsD, r, 1, st); put(wsD, r, 2, f'=COUNTIF({PR_OVERALL_R},"{st}")'); r += 1
OSS_END = r - 1
put(wsD, r, 1, "Total", bold=True); put(wsD, r, 2, f"=SUM(B{OSS_START}:B{OSS_END})", bold=True)
r += 2

# ---------------------------------------------------------------- charts
pie = PieChart(); pie.title = "Payment Requests by Payment Status"
pie.add_data(Reference(wsD, min_col=2, min_row=PSS_HDR, max_row=PSS_END), titles_from_data=True)
pie.set_categories(Reference(wsD, min_col=1, min_row=PSS_START, max_row=PSS_END))
pie.dataLabels = DataLabelList(); pie.dataLabels.showVal = True
pie.height = 8.5; pie.width = 18; pie.legend.position = "r"
wsD.add_chart(pie, "E5")

bar1 = BarChart(); bar1.type = "col"; bar1.title = "Payment Requests by Eligibility Result"
bar1.add_data(Reference(wsD, min_col=2, min_row=ELS_HDR, max_row=ELS_END), titles_from_data=True)
bar1.set_categories(Reference(wsD, min_col=1, min_row=ELS_START, max_row=ELS_END))
bar1.y_axis.title = "Payment Requests"; bar1.height = 8.5; bar1.width = 18; bar1.legend = None
wsD.add_chart(bar1, "E22")

bar2 = BarChart(); bar2.type = "bar"; bar2.title = "Document Requirements by Result Status"
bar2.add_data(Reference(wsD, min_col=2, min_row=DCS_HDR, max_row=DCS_END), titles_from_data=True)
bar2.set_categories(Reference(wsD, min_col=1, min_row=DCS_START, max_row=DCS_END))
bar2.y_axis.title = "Required-document checks"; bar2.height = 9; bar2.width = 18; bar2.legend = None
wsD.add_chart(bar2, "E39")

bar3 = BarChart(); bar3.type = "col"; bar3.title = "Financial Summary (USD)"
bar3.add_data(Reference(wsD, min_col=2, min_row=FT_HDR, max_row=FT_END), titles_from_data=True)
bar3.set_categories(Reference(wsD, min_col=1, min_row=FT_START, max_row=FT_END))
bar3.y_axis.title = "USD"; bar3.height = 8.5; bar3.width = 18; bar3.legend = None
wsD.add_chart(bar3, "E57")

for col, w in zip("ABCD", [44, 18, 20, 16]):
    wsD.column_dimensions[col].width = w
wsD.freeze_panes = "A6"
wsD.sheet_properties.tabColor = "1F3864"

# ================================================================ USER GUIDE
wsU = wb.create_sheet("User Guide")
style_title(wsU, "A1", "User Guide - Subcontractor Payment Compliance & Document Control System")
legend(wsU, "Read this guide before you use the workbook. Sample data is fictional. Do not store passwords, API keys, or banking credentials in this workbook.")
guide = [
    ("h", "1. What this workbook does and does not do"),
    ("p", "This workbook tracks subcontractors, payment requests, documents, human review, approvals, exceptions, payments, and follow-ups. It uses Excel Tables and standard formulas only. It contains no macros, external links, or external database connections."),
    ("p", "It does not certify legal validity of any document and does not provide legal advice. Invoices, W-9 forms, lien waivers, and certificates of insurance need human review. Automated checks only flag missing, pending, rejected, expired, expiring, ambiguous, or incomplete items."),
    ("h", "2. Recommended workflow (onboarding to payment)"),
    ("p", "1) Add the subcontractor on Subcontractors. 2) Register the W-9 and Certificate of Insurance on Document Register with Related Payment Request blank. 3) Complete human review by setting Review Status (usually to Approved). 4) Create the payment request on Payment Requests in the next blank row. 5) Register the Invoice and Conditional/Unconditional Lien Waiver with the Related Payment Request ID. 6) Complete review of each document. 7) Check Document Compliance Result, Document Exception Result, Final Document Eligibility, Financial Validation Result, Data Quality Validation Result, and Overall Operational Status on Payment Requests. 8) Record the human decision on Approval Tracker (Approved = ordinary payment approval; Approved Exception = exception authorization only, not payment approval). 9) Pay and update Paid Amount, Payment Status, Payment Date, and Payment Reference. 10) Add manual Audit Log entries and close Follow-ups."),
    ("h", "3. How to add a subcontractor"),
    ("p", "Go to Subcontractors and use the first blank row inside the table (rows 4-203). Enter a unique Subcontractor ID (letters, digits, and hyphens; do not use * or ?), company name, contact, email, phone, project, and contract amount. W-9 Status, Insurance Status, Insurance Expiration, totals, balances, and warnings are calculated. A new subcontractor shows W-9 Missing and Insurance Missing until matching Active documents exist. No Compliance Checklist row is needed for a subcontractor."),
    ("h", "4. How to create a payment request"),
    ("p", "Go to Payment Requests and use the first blank row (rows 4-203). Select the Subcontractor ID and Project, enter billing period, invoice number, requested amount, approved amount (0 until approved), paid amount (0 until paid), dates, payment status, and notes. Do not type in grey calculated columns. Compliance Checklist has one permanent row for every Payment Requests row, so the checklist row fills automatically. By default W-9, COI, Invoice, and Conditional Lien Waiver are required and Unconditional Lien Waiver is not. Change the Required (Yes/No) columns on Compliance Checklist for the request if your contract needs different documents."),
    ("h", "5. How to record documents"),
    ("p", "Go to Document Register and use the first blank row (rows 4-1003). Enter a unique Document ID, Subcontractor ID, Related Payment Request (blank for W-9 and Certificate of Insurance), Document Type, reference, Received Date, Expiration Date, Review Status, Record State, and notes. Only records with Record State = Active are matched. Use Superseded, Archived, or Void for old or withdrawn records instead of deleting or overwriting them."),
    ("p", "Always set Review Status by human review: Received - Awaiting Review, Pending Review, Under Review, Approved, Rejected, Needs Revision, or Missing. A received document is not accepted until Review Status is Approved. COI must be Approved with an expiration date. W-9 expiration is ignored unless 'Track W-9 expiration date' is Yes in Settings."),
    ("h", "6. How document matching works"),
    ("p", "W-9 and COI are subcontractor-level documents. They match on Subcontractor ID + Document Type + blank Related Payment Request. Invoices, Conditional Lien Waivers, and Unconditional Lien Waivers are payment-request-level documents. They match on Subcontractor ID + Document Type + Related Payment Request ID. Matching is exact. A document for another subcontractor or another payment request never satisfies a requirement. If a requirement has no Active match, the result is Missing. If it has more than one Active match, the result is Ambiguous, never 'first' or 'last'."),
    ("h", "7. How compliance eligibility is calculated"),
    ("p", "Compliance Checklist calculates each of the five required-document results for the payment request row: W-9, COI, Invoice, Conditional Lien Waiver, and Unconditional Lien Waiver. Only these results are accepted: Approved, and Not Required. Expiring Soon is also accepted only when 'Block eligibility when a document is Expiring Soon' is No in Settings. Every other result blocks: Missing, Received - Awaiting Review, Rejected, Needs Revision, Expired, Expiring Soon (under strict policy), Ambiguous, and Data Issue - Missing Expiry."),
    ("p", "Payment Requests shows Document Compliance Result (from the checklist) and Final Document Eligibility. Blocked reasons appear in this order: Data Issue, Ambiguous Records, Missing Documents, Expired Documents, Expiring Soon (when policy is Yes), Rejected Documents (Rejected and Needs Revision), Pending Review. The Blocking Issues column lists every failing requirement and its exact status. Paying attention to the order matters only for the label; any listed issue blocks eligibility."),
    ("p", "Document Compliance Result and the Compliance Checklist overall result never include exceptions. Only Final Document Eligibility on Payment Requests and Approval Tracker applies a valid exception. Final Document Eligibility is document-only."),
    ("p", "Payment Requests also calculates Document Exception Result, Financial Validation Result, Data Quality Validation Result, and Overall Operational Status. Document Exception Result shows None, Applied - <scope>, Authorized - Other Blockers Remain (<scope>), or Not Applied - <reason>. Financial Validation Result checks amounts and payment status independently of document exceptions. Data Quality Validation Result checks Duplicate Request ID, unknown or missing Subcontractor ID, and missing required request fields. Overall Operational Status uses this order: Data Quality Failure, Financial Validation Failure, Documents Still Blocked, Documents Accepted by Exception, Documents Compliant. It is not a payment approval and not a payment status."),
    ("h", "8. How approvals and exceptions work"),
    ("p", "Approval Tracker holds the human decision and exception fields. The Approval / Exception Decision column has separate meanings. Approved is an ordinary payment approval decision; it never authorizes an exception. Approved Exception is an exception authorization only; it is not a payment approval and never marks a payment as paid. Pending, Under Review, On Hold, and Rejected never authorize an exception. The Decision Interpretation column states the meaning. Payment Status on Payment Requests is the separate payment lifecycle. An approval record never changes document results and a payment request does not become eligible because an approval row exists."),
    ("p", "An exception is applied only when ALL of these conditions are true: there is exactly one Approval Tracker row for the Payment Request; the Payment Request ID exists and is unique; Approval Status = Approved Exception; Exception Approved? = Yes; Decision Date and Decision By are filled; Exception Reason, Exception Scope, Exception Authorized By, and Exception Approval Date are filled; and the selected Exception Scope matches an actual blocking document requirement. If any condition fails, the exception is not authorized and Final Document Eligibility stays at the original Document Compliance Result. Pending or Rejected Approval Status with complete exception fields is NOT authorized."),
    ("p", "Exception Scope is operational. Select W-9 Only, COI Only, Invoice Only, Conditional Lien Waiver Only, or Unconditional Lien Waiver Only. A document-specific exception waives only that one requirement. Every other required document must still pass its normal check. For example, an Invoice Only exception never bypasses a missing W-9 or an expired COI. If the scope does not match a blocking requirement, the exception creates no eligibility."),
    ("p", "Full Request Override - All Documents is a separate, explicit scope. It bypasses all five document requirements, and the workbook shows a clear warning. It still does not bypass Ambiguous records, Data Issue - Missing Expiry, duplicate IDs, unknown Subcontractor IDs, missing required data, or financial validation. Document exceptions never waive financial controls (approved above requested, paid above approved, approved above contract, negative amounts, or invalid payment status combinations). No financial override is supported. Overall Operational Status shows a financial or data-quality failure even when the documents are accepted through an exception."),
    ("p", "When a valid exception covers every remaining document blocker, Final Document Eligibility shows Approved Exception and Document Exception Result shows Applied - <scope>. The original Document Compliance Result stays visible and unchanged. If other blockers remain, Final Document Eligibility stays blocked and Document Exception Result shows Authorized - Other Blockers Remain (<scope>). An exception is a human override, not proof of document compliance. The workbook cannot verify the identity or authority of the person who records it."),
    ("h", "9. Audit trail and accountability"),
    ("p", "Audit Log is a manual record. Excel cannot log changes automatically without macros. Manual entries are not tamper-proof and can be edited or deleted by anyone with file access. For each important change, add Audit ID, Date, Related Record ID, Record Type, Previous Status, New Status, User / Reviewer, Explanation, Payment Request ID, Action Type, Recorded By, Authorizing Person (typed), and Related Approval / Document Reference where available."),
    ("p", "Recorded By is the person who typed the audit row. Authorizing Person is the person named as authorizing an exception or approval. Decision By on Approval Tracker is the person named as making the approval or exception decision. User / Reviewer is the related reviewer. These can be different people. Typed names are not verified identities. The workbook cannot prove who clicked a cell or whether a person had authority. Use your organization's approval controls and signed records outside this workbook."),
    ("h", "10. How to record partial and full payments"),
    ("p", "Approved Amount is the amount approved for payment. Paid Amount is the amount already paid. Outstanding Balance = Approved Amount - Paid Amount. For a partial payment, enter Paid Amount less than the approved amount and set Payment Status to Partially Paid. For a full payment, enter Paid Amount equal to Approved Amount, set Payment Status to Paid, and fill Payment Date and Payment Reference. Paid status requires an approved amount, a paid amount, a payment date, and a payment reference. Never enter requested amounts as paid amounts. Rejected requests must have zero approved and paid amounts. Financial warnings are independent of document exceptions: an exception never hides an approved amount above requested, a paid amount above approved, or an approved amount above contract."),
    ("h", "11. How to resolve duplicate or conflicting records"),
    ("p", "When Document Register has two or more Active records with the same Subcontractor ID, Document Type, and Related Payment Request, the requirement shows Ambiguous and blocks eligibility. Review the records. If one is obsolete, set its Record State to Superseded, Archived, or Void. If a record has the wrong subcontractor, request, or type, correct it. Do not delete rows. The Document Register Data Quality Check column also flags duplicate Document IDs, W-9 or COI records linked to a payment request, payment-request documents with no request, wrong subcontractor links, and approved documents with missing or expired dates."),
    ("h", "12. How to interpret Dashboard metrics"),
    ("p", "Eligible Payment Requests counts Overall Operational Status = Documents Compliant. Payment Requests Approved by Exception counts Overall Operational Status = Documents Accepted by Exception. Blocked Payment Requests counts all Final Document Eligibility results starting Blocked. Document Exceptions Applied (Document-Level) counts Final Document Eligibility = Approved Exception even when a financial or data-quality failure exists. Financial Validation Failures counts non-OK Financial Validation Result values. Data Quality Failures counts Overall Operational Status = Data Quality Failure. Overall - Documents Still Blocked counts the overall blocked category. The Operational Status Summary table shows all five overall categories. Document counts are counts of the five requirement results per payment request, so each requirement is counted once. Total Requested, Approved, Paid, and Outstanding exclude payment requests whose Payment Status is Rejected. One row per payment request prevents double counting. Warning metrics count non-OK validation messages. Charts read the summary tables on the Dashboard, and those tables read the full data ranges, so charts update without editing chart ranges."),
    ("h", "13. How to add new records safely"),
    ("p", "Enter records in the first blank row inside each Excel Table. Do not insert, move, or delete rows, because Compliance Checklist rows are matched to Payment Requests rows one-to-one. Do not overwrite formula cells in grey columns. To remove a record from use, clear its input cells or set Document Register Record State to Archived or Superseded. If you must undo a change, use Ctrl+Z before closing the file."),
    ("p", "Documented capacity: Subcontractors rows 4-203 (200 records); Payment Requests rows 4-203 (200 records); Compliance Checklist rows 4-203 (one per Payment Request row); Document Register rows 4-1003 (1,000 records); Approval Tracker rows 4-203 (200 records); Follow-ups rows 4-203 (200 records); Audit Log rows 4-503 (500 records). Records outside these ranges are not included in formulas, validations, or the Dashboard."),
    ("p", "Data sheets are protected without a password to guard formula cells while input cells stay editable. To change structure or formulas, use Review > Unprotect Sheet. The Settings sheet is not protected so you can edit lists, thresholds, and policies. If you edit a list, keep values in the same columns and use the exact text shown."),
    ("h", "14. Known limitations and compatibility notes"),
    ("p", "- The Audit Log is manual and is not tamper-proof. Excel cannot log changes automatically without macros."),
    ("p", "- Human review is mandatory. The workbook cannot read PDFs, verify signatures, or certify legal validity. It is not legal advice and does not certify document compliance."),
    ("p", "- Lien waiver rules vary by jurisdiction and contract. Set Conditional and Unconditional requirements per payment request."),
    ("p", "- The workbook cannot prove who recorded an exception, who authorized it, or who approved a payment. Typed names are not verified identities. Use your organization's approval controls."),
    ("p", "- Financial override is not supported. A document exception never waives financial validation, duplicate IDs, invalid Subcontractor IDs, Ambiguous records, or Data Issue - Missing Expiry."),
    ("p", "- Final Document Eligibility is document-only. It can show Approved Exception while Financial Validation Result or Data Quality Validation Result shows a failure. Overall Operational Status shows the failure category and is not a payment approval."),
    ("p", "- Capacity was tested at boundary rows only: first blank rows, middle rows (103/253/503), last rows (203/1003/503), duplicate IDs and approvals at rows 202-203, documents at Document Register row 1003, and a valid exception at Payment Request row 203. A full load with all 200 subcontractors, 200 payment requests, 1,000 documents, 200 approvals, 200 follow-ups, and 500 audit rows was NOT run."),
    ("p", "- Formulas use standard functions (IF, COUNTIF, COUNTIFS, SUMIFS, INDEX, MATCH, SUMPRODUCT, TODAY, TRIM, LEFT, IFERROR) and avoid Microsoft 365-only functions such as XLOOKUP, FILTER, or LET."),
    ("p", "- Formulas were recalculated and tested in LibreOffice Calc 26.2 with openpyxl-generated files. Microsoft Excel was not available for testing, so visual appearance, chart rendering, dropdown behavior, and sheet protection were not verified in Microsoft Excel."),
    ("p", "- The sample dates were chosen around December 2026. As time passes, sample documents expire and dashboard counts change. That is expected data aging, not a formula error."),
    ("p", "- No passwords, API keys, banking credentials, or login secrets are stored. Sample data is fictional."),
    ("h", "15. Troubleshooting"),
    ("p", "- A payment request shows Blocked even though documents exist: open Compliance Checklist and read Blocking Issues. Common causes: Review Status is not Approved; Related Payment Request is blank on an invoice or lien waiver; the document is linked to another subcontractor or request; the record is Superseded/Archived/Void; a W-9 or COI has a Related Payment Request filled when it should be blank; an Approved COI has no expiration date."),
    ("p", "- Ambiguous result: more than one Active record matches. Archive, supersede, void, or correct the extra record."),
    ("p", "- Insurance or W-9 status looks wrong on Subcontractors: check the Active document's Subcontractor ID, Document Type spelling (exact list value), Related Payment Request (blank for W-9 and COI), Review Status, and Expiration Date."),
    ("p", "- An exception does not show as Approved Exception: check that Approval Tracker has exactly one row for the request; Approval Status = Approved Exception; Exception Approved? = Yes; Decision Date, Decision By, Exception Reason, Exception Scope, Exception Authorized By, and Exception Approval Date are filled; the Payment Request ID exists; and the scope matches a blocking requirement. An Invoice Only exception does not bypass a missing W-9 or an expired COI. Read Exception Status and Approval Conflict Warning."),
    ("p", "- A payment warning appears: read Validation / Financial Warning, Financial Validation Result, and Overall Operational Status. Typical fixes: reconcile approved amount against requested amount and contract amount; do not pay more than approved; fill Payment Date and Payment Reference before setting Paid; update status after payment. A document exception does not clear these warnings."),
    ("p", "- Overall Operational Status shows Financial Validation Failure or Data Quality Failure: read Financial Validation Result and Data Quality Validation Result. These failures are independent of Final Document Eligibility and cannot be waived by an exception."),
    ("p", "- A dropdown is empty or rejects an ID: add the subcontractor or payment request first. ID lists show existing records only."),
    ("p", "- A new record is not in the Dashboard: confirm it is inside rows 4-203 (Document Register 4-1003) and has a unique ID."),
    ("p", "- A formula cell will not accept typing: the sheet is protected. Use the input columns (blue/orange headers). To customize, use Review > Unprotect Sheet (no password)."),
]
r = 4
for kind, text in guide:
    cell = wsU.cell(row=r, column=1, value=text)
    cell.alignment = Alignment(wrap_text=True, vertical="top")
    if kind == "h":
        cell.font = Font(bold=True, size=12, color=NAVY)
    else:
        cell.font = Font(size=10)
    r += 1
wsU.column_dimensions["A"].width = 130
wsU.freeze_panes = "A4"

# ---------------------------------------------------------------- order, protection, save
order = ["Dashboard", "Subcontractors", "Payment Requests", "Document Register", "Compliance Checklist",
         "Approval Tracker", "Follow-ups", "Audit Log", "Settings", "User Guide"]
wb._sheets.sort(key=lambda s: order.index(s.title))
for ws in wb:
    protect(ws)
wb.active = 0
wb.calculation.fullCalcOnLoad = True
wb.properties.title = "Subcontractor Payment Compliance & Document Control System"
wb.properties.subject = "Subcontractor payment compliance and document control tracker"
wb.properties.creator = "SPCDS"
wb.properties.description = "Macro-free Excel tracker. Human review required. Not a legal compliance certification."
out = "/workspace/chats/493f7c427183061c685e5355/Subcontractor Payment Compliance & Document Control System.xlsx"
wb.save(out)
print("SAVED", out)
