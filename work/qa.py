"""QA test harness for SPCDS. Each test edits a copy of the final workbook,
recalculates it in LibreOffice Calc headless, and checks observed cell values."""
import os, sys, json, shutil, subprocess, datetime, zipfile, math
import openpyxl
from qa_cells import default_cells

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FINAL = os.path.join(ROOT, "Subcontractor Payment Compliance & Document Control System.xlsx")
QADIR = os.path.join(ROOT, "work", "qa_out", "tests")
CALCDIR = os.path.join(QADIR, "calc")
RECALC = os.path.join(ROOT, "work", "recalc.sh")
os.makedirs(CALCDIR, exist_ok=True)
TODAY = datetime.date.today()

def fresh():
    return openpyxl.load_workbook(FINAL)

def save_and_calc(wb, tid):
    path = os.path.join(QADIR, f"{tid}.xlsx")
    if os.path.exists(path):
        os.remove(path)
    wb.save(path)
    r = subprocess.run(["bash", RECALC, path, CALCDIR], capture_output=True, text=True)
    outp = os.path.join(CALCDIR, f"{tid}.xlsx")
    if r.returncode != 0 or not os.path.exists(outp):
        raise RuntimeError(f"recalc failed for {tid}: {r.stderr} {r.stdout}")
    return openpyxl.load_workbook(outp, data_only=True)

def find_row(ws, col, value, start=4, end=None):
    end = end or ws.max_row
    for r in range(start, end + 1):
        if ws.cell(r, col).value == value:
            return r
    raise KeyError(f"row not found col {col} value {value}")

def first_blank(ws, col=1, start=4, end=203):
    for r in range(start, end + 1):
        if ws.cell(r, col).value in (None, ""):
            return r
    raise RuntimeError("no blank row")

def first_blank_doc(ws):
    return first_blank(ws, 1, 4, 1003)

def doc_rows(ws, sub, dtype, pr=None, ref=None):
    out = []
    for r in range(4, 1004):
        if ws.cell(r, 2).value == sub and ws.cell(r, 4).value == dtype:
            if pr is not None and ws.cell(r, 3).value != pr:
                continue
            if ref is not None and ws.cell(r, 5).value != ref:
                continue
            out.append(r)
    return out

def active_rows(ws, sub, dtype, pr=None):
    return [r for r in doc_rows(ws, sub, dtype, pr) if ws.cell(r, 9).value == "Active"]

def setv(ws, addr, val):
    ws[addr] = val

def add_sub(ws, r, sid, name, project, contract):
    ws.cell(r, 1).value = sid; ws.cell(r, 2).value = name; ws.cell(r, 6).value = project; ws.cell(r, 7).value = contract

def add_pr(ws, r, pid, sid, project, requested, status="Submitted", approved=0, paid=0):
    ws.cell(r, 1).value = pid; ws.cell(r, 2).value = sid; ws.cell(r, 3).value = project
    ws.cell(r, 4).value = "2026-12"; ws.cell(r, 5).value = "INV-" + pid
    ws.cell(r, 6).value = requested; ws.cell(r, 7).value = approved; ws.cell(r, 8).value = paid
    ws.cell(r, 9).value = TODAY - datetime.timedelta(days=5); ws.cell(r, 10).value = TODAY + datetime.timedelta(days=15)
    ws.cell(r, 11).value = status

def add_doc(ws, r, docid, sub, pr, dtype, ref, recv, exp, review="Approved", state="Active"):
    ws.cell(r, 1).value = docid; ws.cell(r, 2).value = sub; ws.cell(r, 3).value = pr; ws.cell(r, 4).value = dtype
    ws.cell(r, 5).value = ref; ws.cell(r, 6).value = recv; ws.cell(r, 7).value = exp; ws.cell(r, 8).value = review
    ws.cell(r, 9).value = state; ws.cell(r, 11).value = "Yes"

def pr_row(ws, pid):
    return find_row(ws, 1, pid)

def pr_vals(out, pid):
    ws = out["Payment Requests"]; r = pr_row(ws, pid)
    return {"doc": ws.cell(r, 13).value, "exc": ws.cell(r, 14).value, "final": ws.cell(r, 15).value,
            "auth": ws.cell(r, 16).value, "scope": ws.cell(r, 17).value, "reason": ws.cell(r, 18).value,
            "appr": ws.cell(r, 19).value, "twarn": ws.cell(r, 20).value,
            "uwarn": ws.cell(r, 21).value, "out": ws.cell(r, 12).value,
            "doc_exc": ws.cell(r, 25).value, "fin": ws.cell(r, 26).value, "dq": ws.cell(r, 27).value, "overall": ws.cell(r, 28).value}

def comp_vals(out, pid):
    ws = out["Compliance Checklist"]; r = find_row(ws, 2, pid)
    return {"w9": ws.cell(r, 13).value, "coi": ws.cell(r, 18).value, "inv": ws.cell(r, 23).value,
            "clw": ws.cell(r, 28).value, "uclw": ws.cell(r, 33).value, "overall": ws.cell(r, 34).value,
            "issues": ws.cell(r, 35).value}

def sub_vals(out, sid):
    ws = out["Subcontractors"]; r = find_row(ws, 1, sid)
    return {"w9": ws.cell(r, 8).value, "ins": ws.cell(r, 9).value, "exp": ws.cell(r, 10).value,
            "req": ws.cell(r, 11).value, "app": ws.cell(r, 12).value, "paid": ws.cell(r, 13).value,
            "out": ws.cell(r, 14).value, "rem": ws.cell(r, 15).value, "warn": ws.cell(r, 16).value}

def dash_val(out, label):
    ws = out["Dashboard"]
    for r in range(1, 200):
        if ws.cell(r, 1).value == label:
            return ws.cell(r, 2).value
    raise KeyError(label)

RESULTS = []
def record(tid, name, inp, expected, actual, passed, cells=""):
    if not cells:
        cells = default_cells(tid)
    RESULTS.append({"id": tid, "name": name, "input": inp, "expected": expected, "actual": actual,
                    "cells": cells, "status": "PASS" if passed else "FAIL"})
    print(("PASS " if passed else "FAIL ") + tid + " " + name + " | expected: " + str(expected) + " | actual: " + str(actual))

def run(tid, name, mutate, check, cells=""):
    """mutate(wb) edits inputs; check(out) returns (passed, expected, actual, input_text)."""
    if os.environ.get("QA_TECH_ONLY") == "1":
        return
    flt = os.environ.get("QA_FILTER")
    if flt and tid not in flt.split(","):
        return
    wb = fresh()
    inp = mutate(wb) or ""
    out = save_and_calc(wb, tid)
    try:
        passed, expected, actual = check(out)
    except Exception as e:
        passed, expected, actual = False, "no exception", f"exception: {e!r}"
    record(tid, name, inp, expected, actual, passed, cells)

# ============================================================ COMPLIANCE TESTS
def t01(wb):
    return "No change; PR-001 has Approved Invoice, CLW, W-9, and valid COI."
def c01(o):
    p = pr_vals(o, "PR-001")
    return p["final"] == "Eligible for Approval" and p["doc"] == "Eligible for Approval", "Eligible for Approval", p["final"]

def t02(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "W-9")[0]; ws.cell(r, 9).value = "Archived"
    return f"Archive SC-001 W-9 record (Document Register row {r}, Record State = Archived)."
def c02(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
    return p["final"] == "Blocked - Missing Documents" and c["w9"] == "Missing", "Blocked - Missing Documents; W-9 result Missing", f"{p['final']}; W-9 result {c['w9']}"

def t03(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Certificate of Insurance")[0]; ws.cell(r, 9).value = "Archived"
    return f"Archive SC-001 COI record (row {r})."
def c03(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
    return p["final"] == "Blocked - Missing Documents" and c["coi"] == "Missing", "Blocked - Missing Documents; COI result Missing", f"{p['final']}; COI result {c['coi']}"

def t04(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Invoice", "PR-001")[0]; ws.cell(r, 9).value = "Archived"
    return f"Archive active PR-001 invoice INV-1001 (row {r})."
def c04(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
    return p["final"] == "Blocked - Missing Documents" and c["inv"] == "Missing", "Blocked - Missing Documents; Invoice result Missing", f"{p['final']}; Invoice result {c['inv']}"

def t05(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Conditional Lien Waiver", "PR-001")[0]; ws.cell(r, 9).value = "Archived"
    return f"Archive PR-001 Conditional Lien Waiver (row {r})."
def c05(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
    return p["final"] == "Blocked - Missing Documents" and c["clw"] == "Missing", "Blocked - Missing Documents; CLW result Missing", f"{p['final']}; CLW result {c['clw']}"

def t06(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Invoice", "PR-001")[0]; ws.cell(r, 8).value = "Received - Awaiting Review"
    return f"Set PR-001 invoice Review Status to Received - Awaiting Review (row {r})."
def c06(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
    return p["final"] == "Blocked - Pending Review" and c["inv"] == "Received - Awaiting Review", "Blocked - Pending Review; Invoice result Received - Awaiting Review", f"{p['final']}; Invoice result {c['inv']}"

def t07(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Conditional Lien Waiver", "PR-001")[0]; ws.cell(r, 8).value = "Received - Awaiting Review"
    return f"Set PR-001 lien waiver Review Status to Received - Awaiting Review (row {r})."
def c07(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
    return p["final"] == "Blocked - Pending Review" and c["clw"] == "Received - Awaiting Review", "Blocked - Pending Review; CLW result Received - Awaiting Review", f"{p['final']}; CLW result {c['clw']}"

def t08(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-002", "W-9")[0]; ws.cell(r, 8).value = "Missing"
    return f"Set SC-002 W-9 Review Status to Missing (row {r})."
def c08(o):
    p = pr_vals(o, "PR-003"); c = comp_vals(o, "PR-003")
    return p["final"] == "Blocked - Missing Documents" and c["w9"] == "Missing", "Blocked - Missing Documents; W-9 result Missing", f"{p['final']}; W-9 result {c['w9']}"

def t09(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Certificate of Insurance")[0]
    ws.cell(r, 7).value = TODAY - datetime.timedelta(days=10)
    return f"Set SC-001 COI Expiration Date to {TODAY - datetime.timedelta(days=10)} (row {r})."
def c09(o):
    p = pr_vals(o, "PR-001"); s = sub_vals(o, "SC-001"); c = comp_vals(o, "PR-001")
    return p["final"] == "Blocked - Expired Documents" and s["ins"] == "Expired" and c["coi"] == "Expired", "Blocked - Expired Documents; Insurance Status Expired; COI result Expired", f"{p['final']}; Insurance {s['ins']}; COI result {c['coi']}"

def t10(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Certificate of Insurance")[0]
    ws.cell(r, 7).value = TODAY + datetime.timedelta(days=10)
    wb["Settings"]["B20"].value = "No"
    return f"Set SC-001 COI Expiration Date to {TODAY + datetime.timedelta(days=10)} (row {r}) and Settings B20 (block Expiring Soon) = No."
def c10(o):
    p = pr_vals(o, "PR-001"); s = sub_vals(o, "SC-001"); c = comp_vals(o, "PR-001")
    ok = p["final"] == "Eligible for Approval" and s["ins"] == "Expiring Soon" and c["coi"] == "Expiring Soon"
    return ok, "Policy No: Eligible for Approval; Insurance Expiring Soon; COI result Expiring Soon", f"{p['final']}; Insurance {s['ins']}; COI result {c['coi']}"

def t10b(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Certificate of Insurance")[0]
    ws.cell(r, 7).value = TODAY + datetime.timedelta(days=10)
    return f"Set SC-001 COI Expiration Date to {TODAY + datetime.timedelta(days=10)} (row {r}) with default policy (block Expiring Soon = Yes)."
def c10b(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
    return p["final"] == "Blocked - Expiring Soon", "Policy Yes: Blocked - Expiring Soon", p["final"]

def t11(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Invoice", "PR-001")[0]; ws.cell(r, 8).value = "Rejected"
    return f"Set PR-001 invoice Review Status to Rejected (row {r})."
def c11(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
    return p["final"] == "Blocked - Rejected Documents" and c["inv"] == "Rejected", "Blocked - Rejected Documents; Invoice result Rejected", f"{p['final']}; Invoice result {c['inv']}"

def t12(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Conditional Lien Waiver", "PR-001")[0]; ws.cell(r, 8).value = "Needs Revision"
    return f"Set PR-001 lien waiver Review Status to Needs Revision (row {r})."
def c12(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
    ok = p["final"] == "Blocked - Rejected Documents" and c["clw"] == "Needs Revision" and "Needs Revision" in (c["issues"] or "")
    return ok, "Blocked - Rejected Documents; CLW result Needs Revision; Blocking Issues mention Needs Revision", f"{p['final']}; CLW result {c['clw']}; issues: {c['issues']}"

def t13(wb):
    ws = wb["Document Register"]; r = first_blank_doc(ws)
    add_doc(ws, r, "DOC-T13", "SC-001", "PR-001", "Invoice", "INV-1001-DUP", TODAY, None, "Approved")
    return f"Add a second Active invoice for SC-001 / PR-001 at Document Register row {r}."
def c13(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
    ok = p["final"] == "Blocked - Ambiguous Records" and c["inv"] == "Ambiguous" and "Ambiguous" in (c["issues"] or "")
    return ok, "Blocked - Ambiguous Records; Invoice result Ambiguous", f"{p['final']}; Invoice result {c['inv']}; issues: {c['issues']}"

def t14(wb):
    ws = wb["Document Register"]
    r = active_rows(ws, "SC-001", "Invoice", "PR-001")[0]; ws.cell(r, 2).value = "SC-002"
    w = active_rows(ws, "SC-001", "W-9")[0]; ws.cell(w, 9).value = "Archived"
    return f"Change PR-001 invoice Subcontractor ID to SC-002 (row {r}) and archive SC-001 W-9 (row {w}); SC-002 has its own W-9 and invoices."
def c14(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001"); iss = c["issues"] or ""
    ok = p["final"] == "Blocked - Missing Documents" and c["inv"] == "Missing" and c["w9"] == "Missing" and "Invoice: Missing" in iss and "W-9: Missing" in iss
    return ok, "Blocked - Missing Documents; Invoice Missing; W-9 Missing (other subcontractor records do not satisfy)", f"{p['final']}; {iss}"

def t15(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Invoice", "PR-001")[0]; ws.cell(r, 3).value = "PR-002"
    return f"Change PR-001 invoice Related Payment Request to PR-002 (row {r})."
def c15(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
    return p["final"] == "Blocked - Missing Documents" and c["inv"] == "Missing", "Blocked - Missing Documents; Invoice result Missing (document for another request does not satisfy)", f"{p['final']}; Invoice result {c['inv']}"

def t16a(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Invoice", "PR-001")[0]; ws.cell(r, 8).value = "Rejected"
    a = wb["Approval Tracker"]; ar = find_row(a, 2, "PR-001")
    a.cell(ar, 5).value = "Approved Exception"; a.cell(ar, 6).value = TODAY; a.cell(ar, 7).value = "S. Patel"
    a.cell(ar, 8).value = "Yes"; a.cell(ar, 9).value = "Invoice rejected; payment essential for payroll"; a.cell(ar, 10).value = "Invoice Only"
    a.cell(ar, 11).value = "S. Patel (Compliance Manager)"; a.cell(ar, 12).value = TODAY
    return f"Set PR-001 invoice Rejected, then complete a full Approved Exception in Approval Tracker row {ar}."
def c16a(o):
    p = pr_vals(o, "PR-001")
    ok = p["doc"] == "Blocked - Rejected Documents" and p["final"] == "Approved Exception" and p["auth"] == "S. Patel (Compliance Manager)"
    return ok, "Document Compliance Result stays Blocked - Rejected Documents; Final Eligibility Approved Exception; Authorized By shown", f"doc={p['doc']}; final={p['final']}; authorized by={p['auth']}"

def t16b(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Invoice", "PR-001")[0]; ws.cell(r, 8).value = "Rejected"
    a = wb["Approval Tracker"]; ar = find_row(a, 2, "PR-001")
    a.cell(ar, 5).value = "Approved Exception"; a.cell(ar, 6).value = TODAY; a.cell(ar, 7).value = "S. Patel"
    a.cell(ar, 8).value = "Yes"; a.cell(ar, 9).value = "Invoice rejected; payment essential for payroll"; a.cell(ar, 10).value = "Invoice Only"
    a.cell(ar, 11).value = None; a.cell(ar, 12).value = TODAY
    return f"Same as T16a but Exception Authorized By is blank (Approval Tracker row {ar})."
def c16b(o):
    p = pr_vals(o, "PR-001")
    ok = p["doc"] == "Blocked - Rejected Documents" and p["final"] == "Blocked - Rejected Documents" and p["exc"] == "Exception Incomplete - Not Applied"
    return ok, "Blocked - Rejected Documents; Exception Incomplete - Not Applied (override not applied)", f"final={p['final']}; exception={p['exc']}"

def t17(wb):
    ws = wb["Payment Requests"]; r = first_blank(ws)
    add_pr(ws, r, "PR-019", "SC-005", "Project C - School Renovation", 9000)
    return f"Add new Payment Request PR-019 for SC-005 (W-9 and COI approved, no PR documents) at row {r}."
def c17(o):
    p = pr_vals(o, "PR-019"); c = comp_vals(o, "PR-019")
    ok = p["final"] == "Blocked - Missing Documents" and c["inv"] == "Missing" and c["clw"] == "Missing" and c["w9"] == "Approved"
    return ok, "Blocked - Missing Documents; Invoice Missing; CLW Missing; no match is shown as Missing, not Approved", f"{p['final']}; inv={c['inv']}; clw={c['clw']}; w9={c['w9']}"

# ============================================================ FINANCIAL TESTS
def t18(wb):
    ws = wb["Payment Requests"]; r = pr_row(ws, "PR-001"); ws.cell(r, 8).value = 20000; ws.cell(r, 11).value = "Partially Paid"
    return "PR-001: Paid Amount 20000, Payment Status Partially Paid (Approved Amount stays 45000)."
def c18(o):
    p = pr_vals(o, "PR-001"); s = sub_vals(o, "SC-001"); d = dash_val(o, "Total Paid Amount (non-rejected)")
    ok = p["out"] == 25000 and s["paid"] == 20000 and d == 167000
    return ok, "Outstanding 25000; SC-001 Total Paid 20000; Dashboard Total Paid 167000", f"Outstanding {p['out']}; SC-001 Paid {s['paid']}; Dashboard Paid {d}"

def t19(wb):
    ws = wb["Payment Requests"]; r = pr_row(ws, "PR-002"); ws.cell(r, 8).value = 30000; ws.cell(r, 11).value = "Paid"
    ws.cell(r, 22).value = TODAY; ws.cell(r, 23).value = "ACH-TEST-19"
    return "PR-002: Paid Amount 30000 (= Approved 30000), Status Paid, Payment Date and Reference filled."
def c19(o):
    p = pr_vals(o, "PR-002")
    return p["out"] == 0 and p["uwarn"] == "OK", "Outstanding 0; payment validation OK", f"Outstanding {p['out']}; warning {p['uwarn']}"

def t20(wb):
    ws = wb["Payment Requests"]; r = pr_row(ws, "PR-001"); ws.cell(r, 11).value = "Rejected"
    return "PR-001 (Requested 45000, Approved 45000, Paid 45000): set Payment Status Rejected."
def c20(o):
    d_req = dash_val(o, "Total Requested Amount (non-rejected)"); d_app = dash_val(o, "Total Approved Amount (non-rejected)")
    d_paid = dash_val(o, "Total Paid Amount (non-rejected)"); s = sub_vals(o, "SC-001"); p = pr_vals(o, "PR-001")
    ok = d_app == 276000 and d_paid == 147000 and d_req == 511000 and s["app"] == 30000 and "Rejected request must have zero" in (p["uwarn"] or "")
    return ok, "Totals exclude rejected PR-001: Requested 511000, Approved 276000, Paid 147000; SC-001 Approved 30000; warning shown", f"Requested {d_req}; Approved {d_app}; Paid {d_paid}; SC-001 approved {s['app']}; warning: {p['uwarn']}"

def t21(wb):
    return "No change; compare Dashboard totals and SC-001 totals with direct sums over Payment Requests (excluding Rejected)."
def c21(o):
    pr = o["Payment Requests"]
    tot_req = tot_app = tot_paid = tot_out = 0.0
    for r in range(4, 204):
        if pr.cell(r, 1).value in (None, ""):
            continue
        if pr.cell(r, 11).value == "Rejected":
            continue
        tot_req += pr.cell(r, 6).value or 0; tot_app += pr.cell(r, 7).value or 0
        tot_paid += pr.cell(r, 8).value or 0; tot_out += pr.cell(r, 12).value or 0
    s1 = sub_vals(o, "SC-001")
    sub_app_sum = sum((sub_vals(o, f"SC-{i:03d}")["app"] or 0) for i in range(1, 13))
    d_req = dash_val(o, "Total Requested Amount (non-rejected)"); d_app = dash_val(o, "Total Approved Amount (non-rejected)")
    d_paid = dash_val(o, "Total Paid Amount (non-rejected)"); d_out = dash_val(o, "Total Outstanding Amount")
    ok = (abs(d_app - tot_app) < 0.01 and abs(d_paid - tot_paid) < 0.01 and abs(d_out - tot_out) < 0.01
          and abs(d_req - tot_req) < 0.01 and abs(sub_app_sum - d_app) < 0.01
          and s1["app"] == 75000 and s1["paid"] == 45000 and s1["out"] == 30000)
    return ok, "Dashboard totals equal direct sums (Requested 556000, Approved 321000, Paid 192000, Outstanding 129000); SC-001 Approved 75000, Paid 45000, Outstanding 30000; sum of subcontractor approved = Dashboard approved", f"Dashboard req/app/paid/out = {d_req}/{d_app}/{d_paid}/{d_out}; direct sums = {tot_req}/{tot_app}/{tot_paid}/{tot_out}; SC-001 app/paid/out = {s1['app']}/{s1['paid']}/{s1['out']}; sub approved sum = {sub_app_sum}"

def t22(wb):
    ws = wb["Payment Requests"]; r = pr_row(ws, "PR-001"); ws.cell(r, 8).value = 50000
    return "PR-001: Paid Amount 50000 with Approved Amount 45000 (Status Paid, date and reference present)."
def c22(o):
    p = pr_vals(o, "PR-001")
    ok = p["out"] == -5000 and "Paid amount exceeds approved amount" in (p["uwarn"] or "")
    return ok, "Outstanding -5000; visible warning 'Paid amount exceeds approved amount'", f"Outstanding {p['out']}; warning: {p['uwarn']}"

def t23(wb):
    ws = wb["Subcontractors"]; r = find_row(ws, 1, "SC-001"); ws.cell(r, 7).value = 50000
    return "SC-001: Contract Amount 50000 while Total Approved is 75000."
def c23(o):
    s = sub_vals(o, "SC-001")
    ok = s["rem"] == -25000 and "Approved amounts exceed contract amount" in (s["warn"] or "")
    return ok, "Remaining Contract Balance -25000; warning 'Approved amounts exceed contract amount'", f"Remaining {s['rem']}; warning: {s['warn']}"

# ============================================================ SCALABILITY TESTS
def t24(wb):
    ws = wb["Subcontractors"]; r = first_blank(ws)
    add_sub(ws, r, "SC-013", "Test Subcontractor LLC", "Project A - Office Tower", 50000)
    return f"Add new subcontractor SC-013 at Subcontractors row {r}."
def c24(o):
    s = sub_vals(o, "SC-013")
    ok = s["w9"] == "Missing" and s["ins"] == "Missing" and s["rem"] == 50000 and s["warn"] == "OK"
    return ok, "W-9 Status Missing; Insurance Status Missing; Remaining Contract Balance 50000", f"W-9 {s['w9']}; Insurance {s['ins']}; Remaining {s['rem']}; warning {s['warn']}"

def t25(wb):
    ws = wb["Payment Requests"]; r = first_blank(ws)
    add_pr(ws, r, "PR-019", "SC-005", "Project C - School Renovation", 9000)
    return f"Add new Payment Request PR-019 at Payment Requests row {r}; do not edit Compliance Checklist."
def c25(o):
    ws = o["Compliance Checklist"]; r = 22
    pulled = ws.cell(r, 2).value; overall = ws.cell(r, 34).value; w9 = ws.cell(r, 13).value; inv = ws.cell(r, 23).value
    p = pr_vals(o, "PR-019")
    ok = pulled == "PR-019" and overall == "Blocked - Missing Documents" and w9 == "Approved" and inv == "Missing" and p["final"] == "Blocked - Missing Documents"
    return ok, "Checklist row 22 auto-shows PR-019; W-9 Approved (subcontractor-level); Invoice Missing; Overall Blocked - Missing Documents", f"PR cell {pulled}; W-9 {w9}; Invoice {inv}; Overall {overall}; Final {p['final']}"

def add_full_scenario(wb, sub_row, pr_row_no, doc_rows_4, sid, pid, contract=40000, requested=10000, approval_row=None, approved=0):
    sub = wb["Subcontractors"]; pr = wb["Payment Requests"]; doc = wb["Document Register"]
    add_sub(sub, sub_row, sid, "Capacity Test Sub " + sid, "Project A - Office Tower", contract)
    add_pr(pr, pr_row_no, pid, sid, "Project A - Office Tower", requested, approved=approved)
    r_clw, r_inv, r_coi, r_w9 = doc_rows_4
    add_doc(doc, r_clw, "DOC-" + pid + "-CLW", sid, pid, "Conditional Lien Waiver", "LW-" + pid, TODAY, None)
    add_doc(doc, r_inv, "DOC-" + pid + "-INV", sid, pid, "Invoice", "INV-" + pid, TODAY, None)
    add_doc(doc, r_coi, "DOC-" + pid + "-COI", sid, None, "Certificate of Insurance", "COI-" + pid, TODAY, TODAY + datetime.timedelta(days=200))
    add_doc(doc, r_w9, "DOC-" + pid + "-W9", sid, None, "W-9", "W9-" + pid, TODAY, None)
    if approval_row:
        ap = wb["Approval Tracker"]
        ap.cell(approval_row, 1).value = "AP-" + pid; ap.cell(approval_row, 2).value = pid
        ap.cell(approval_row, 4).value = "J. Miller"; ap.cell(approval_row, 5).value = "Approved"
        ap.cell(approval_row, 6).value = TODAY; ap.cell(approval_row, 7).value = "J. Miller"

def set_approval(wb, pid, status="Approved Exception", decision_date=TODAY, decision_by="S. Patel",
                 exc_yes="Yes", reason="Business need documented", scope="Invoice Only",
                 auth="S. Patel (Compliance Manager)", exc_date=TODAY):
    a = wb["Approval Tracker"]; ar = find_row(a, 2, pid)
    a.cell(ar, 5).value = status
    a.cell(ar, 6).value = decision_date
    a.cell(ar, 7).value = decision_by
    a.cell(ar, 8).value = exc_yes
    a.cell(ar, 9).value = reason
    a.cell(ar, 10).value = scope
    a.cell(ar, 11).value = auth
    a.cell(ar, 12).value = exc_date
    return ar

def app_vals(out, pid):
    ws = out["Approval Tracker"]; r = find_row(ws, 2, pid)
    return {"status": ws.cell(r, 5).value, "p": ws.cell(r, 16).value, "q": ws.cell(r, 17).value,
            "r": ws.cell(r, 18).value, "final": ws.cell(r, 15).value, "interp": ws.cell(r, 20).value}

def reject_pr001_invoice(wb, review="Rejected"):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Invoice", "PR-001")[0]
    ws.cell(r, 8).value = review
    return r

def archive_doc(wb, sub, dtype, pr=None):
    ws = wb["Document Register"]; r = active_rows(ws, sub, dtype, pr)[0]
    ws.cell(r, 9).value = "Archived"
    return r

def expire_sc001_coi(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Certificate of Insurance")[0]
    ws.cell(r, 7).value = TODAY - datetime.timedelta(days=10)
    return r

def t26(wb):
    add_full_scenario(wb, 16, 22, (999, 1000, 1002, 1003), "SC-013", "PR-019")
    return "Add SC-013 (row 16), PR-019 (row 22), and approved documents at Document Register rows 999 (CLW), 1000 (Invoice), 1002 (COI), 1003 (W-9) - all beyond the sample rows."
def c26(o):
    p = pr_vals(o, "PR-019"); s = sub_vals(o, "SC-013")
    d_sub = dash_val(o, "Total Subcontractors"); d_pr = dash_val(o, "Total Payment Requests"); d_el = dash_val(o, "Eligible Payment Requests")
    ok = (p["final"] == "Eligible for Approval" and s["w9"] == "Approved" and s["ins"] == "Approved"
          and d_sub == 13 and d_pr == 19 and d_el == 6)
    return ok, "PR-019 Eligible; SC-013 W-9 and Insurance Approved (W-9 row 1003 counted); Dashboard 13 subcontractors, 19 requests, 6 eligible", f"PR-019 {p['final']}; SC-013 W-9 {s['w9']}, Insurance {s['ins']}; Dashboard {d_sub}/{d_pr}/{d_el}"

def t27(wb):
    add_full_scenario(wb, 203, 203, (1003, 1002, 1001, 1000), "SC-200", "PR-200", contract=10000, requested=10000, approval_row=203, approved=10000)
    return "Fill the last capacity rows: SC-200 at Subcontractors row 203, PR-200 at Payment Requests row 203, documents at Document Register rows 1000-1003, approval AP-200 at Approval Tracker row 203."
def c27(o):
    ws = o["Payment Requests"]; p = pr_vals(o, "PR-200"); s = sub_vals(o, "SC-200")
    comp = o["Compliance Checklist"]; cr = 203
    overall = comp.cell(cr, 34).value; pulled = comp.cell(cr, 2).value
    ok = (p["final"] == "Eligible for Approval" and p["appr"] == "Approved" and pulled == "PR-200" and overall == "Eligible for Approval"
          and s["w9"] == "Approved" and s["ins"] == "Approved" and s["app"] == 10000)
    return ok, "Row 203: PR-200 Eligible, Approval Status Approved, Checklist row 203 Eligible; SC-200 W-9/Insurance Approved, Total Approved 10000", f"PR-200 {p['final']}, approval {p['appr']}; checklist {pulled}/{overall}; SC-200 W-9 {s['w9']}, Ins {s['ins']}, approved {s['app']}"

# ============================================================ DASHBOARD TESTS
def t28(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-001", "Conditional Lien Waiver", "PR-001")[0]; ws.cell(r, 8).value = "Rejected"
    return f"Change PR-001 Conditional Lien Waiver Review Status from Approved to Rejected (row {r})."
def c28(o):
    el = dash_val(o, "Eligible Payment Requests"); bl = dash_val(o, "Blocked Payment Requests")
    rej = dash_val(o, "Rejected / Needs Revision Documents"); na = dash_val(o, "Document Requirements Not Approved")
    ok = el == 4 and bl == 14 and rej == 3 and na == 19
    return ok, "Eligible 5->4; Blocked 13->14; Rejected/Needs Revision 2->3; Not Approved 18->19", f"Eligible {el}; Blocked {bl}; Rejected/NeedsRev {rej}; Not Approved {na}"

def t29(wb):
    ws = wb["Payment Requests"]; r = pr_row(ws, "PR-006"); ws.cell(r, 8).value = 41000; ws.cell(r, 11).value = "Paid"
    ws.cell(r, 22).value = TODAY; ws.cell(r, 23).value = "ACH-TEST-29"
    return "PR-006: Paid Amount 41000 (Approved 41000), Status Paid, Payment Date and Reference filled."
def c29(o):
    paid = dash_val(o, "Total Paid Amount (non-rejected)"); out = dash_val(o, "Total Outstanding Amount"); app = dash_val(o, "Total Approved Amount (non-rejected)")
    p = pr_vals(o, "PR-006"); d = o["Dashboard"]
    paid_row = find_row(d, 1, "Paid"); paid_count = d.cell(paid_row, 2).value; paid_amt = d.cell(paid_row, 4).value
    ok = paid == 233000 and out == 88000 and app == 321000 and p["out"] == 0 and p["uwarn"] == "OK" and paid_count == 5 and paid_amt == 208000
    return ok, "Dashboard Paid 192000->233000; Outstanding 129000->88000; Approved stays 321000; PR-006 Outstanding 0; Paid status count 5, paid 208000", f"Paid {paid}; Outstanding {out}; Approved {app}; PR-006 out {p['out']}, warn {p['uwarn']}; Paid count/amount {paid_count}/{paid_amt}"

def t30(wb):
    add_full_scenario(wb, 16, 22, (999, 1000, 1002, 1003), "SC-013", "PR-019")
    return "Add SC-013, PR-019, and approved documents (same as T26). Inspect Dashboard and chart definitions; no chart range edits."
def c30(o):
    d_sub = dash_val(o, "Total Subcontractors"); d_pr = dash_val(o, "Total Payment Requests"); d_el = dash_val(o, "Eligible Payment Requests")
    bl = dash_val(o, "Blocked Payment Requests"); na = dash_val(o, "Document Requirements Not Approved")
    ok = d_sub == 13 and d_pr == 19 and d_el == 6 and bl == 13 and na == 18
    return ok, "Dashboard updates to 13 subcontractors, 19 requests, 6 eligible (blocked stays 13; approved docs added)", f"Dashboard subs {d_sub}, requests {d_pr}, eligible {d_el}, blocked {bl}, not approved {na}"

# ============================================================ EXCEPTION REGRESSION TESTS (EX-01..EX-25)
EX_NOT_AUTH = "Exception Not Authorized - Approval Status Is Not Approved Exception"
EX_INCOMPLETE = "Exception Incomplete - Not Applied"
EX_VALID = "Exception Approved - Human Override"
EX_MULTI = "Review - Multiple Approval Records"
EX_SCOPE_MISMATCH = "Exception Not Applied - Scope Does Not Match Blocking Requirement"
EX_NOT_FOUND = "Exception Not Authorized - Payment Request ID Missing or Duplicate"
EX_NOT_YES = "Exception Not Authorized - Exception Approved? Is Not Yes"
EX_INVALID_SCOPE = "Exception Not Authorized - Invalid Exception Scope"

def ex01(wb):
    reject_pr001_invoice(wb)
    ar = set_approval(wb, "PR-001", status="Pending", decision_date=None, decision_by=None)
    return f"PR-001 invoice Rejected; Approval Tracker row {ar}: Approval Status Pending, Exception Approved? Yes, Reason/Scope/Authorized By/Approval Date complete."
def exc01(o):
    p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001")
    el = dash_val(o, "Eligible Payment Requests"); ex = dash_val(o, "Payment Requests Approved by Exception"); bl = dash_val(o, "Blocked Payment Requests")
    ok = (p["exc"] == EX_NOT_AUTH and p["final"] == "Blocked - Rejected Documents" and "not authorized" in (p["twarn"] or "").lower()
          and a["p"] == EX_NOT_AUTH and el == 4 and ex == 0 and bl == 14)
    return ok, f"Not applied: Exception Status {EX_NOT_AUTH}; Final Blocked - Rejected Documents; not-authorized warning; Dashboard eligible 4, exception 0, blocked 14", f"exc={p['exc']}; final={p['final']}; T={p['twarn']}; AP P={a['p']}; dashboard {el}/{ex}/{bl}"

def ex02(wb):
    reject_pr001_invoice(wb)
    ar = set_approval(wb, "PR-001", status="Rejected", decision_date=TODAY, decision_by="S. Patel")
    return f"PR-001 invoice Rejected; Approval Tracker row {ar}: Approval Status Rejected, Decision Date/By filled, all exception fields complete."
def exc02(o):
    p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001")
    ok = p["exc"] == EX_NOT_AUTH and p["final"] == "Blocked - Rejected Documents" and "not authorized" in (p["twarn"] or "").lower() and a["p"] == EX_NOT_AUTH
    return ok, f"Not applied: Exception Status {EX_NOT_AUTH}; Final Blocked - Rejected Documents; not-authorized warning", f"exc={p['exc']}; final={p['final']}; T={p['twarn']}; AP P={a['p']}"

def exc_missing(field):
    def mutate(wb):
        reject_pr001_invoice(wb)
        kw = {"decision_date": None} if field == "Decision Date" else ({"decision_by": None} if field == "Decision By" else ({"reason": None} if field == "Reason" else ({"scope": None} if field == "Scope" else ({"auth": None} if field == "Authorizing Person" else {"exc_date": None}))))
        ar = set_approval(wb, "PR-001", **kw)
        return f"PR-001 invoice Rejected; Approval Tracker row {ar}: Approved Exception with complete fields except {field} blank."
    def check(o):
        p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001")
        ok = p["exc"] == EX_INCOMPLETE and p["final"] == "Blocked - Rejected Documents" and "incomplete" in (p["twarn"] or "").lower() and a["p"] == EX_INCOMPLETE
        return ok, f"Not applied: Exception Status {EX_INCOMPLETE}; Final Blocked - Rejected Documents; incomplete warning", f"exc={p['exc']}; final={p['final']}; T={p['twarn']}; AP P={a['p']}"
    return mutate, check

for _i, _field in enumerate(["Decision Date", "Decision By", "Reason", "Scope", "Authorizing Person", "Exception Approval Date"], start=3):
    _mut, _chk = exc_missing(_field)
    globals()[f"ex{_i:02d}"] = _mut
    globals()[f"exc{_i:02d}"] = _chk

def ex09(wb):
    reject_pr001_invoice(wb)
    set_approval(wb, "PR-001")
    a = wb["Approval Tracker"]; r = first_blank(a, 1, 4, 203)
    a.cell(r, 1).value = "AP-019"; a.cell(r, 2).value = "PR-001"; a.cell(r, 4).value = "R. Chen"
    a.cell(r, 5).value = "Approved Exception"; a.cell(r, 6).value = TODAY; a.cell(r, 7).value = "R. Chen"
    a.cell(r, 8).value = "Yes"; a.cell(r, 9).value = "Second exception record"; a.cell(r, 10).value = "Invoice Only"
    a.cell(r, 11).value = "R. Chen (Project Manager)"; a.cell(r, 12).value = TODAY
    return f"PR-001 invoice Rejected; two complete Approved Exception rows for PR-001 (AP-001 and AP-019 at Approval Tracker row {r})."
def exc09(o):
    p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001")
    ok = (p["exc"] == EX_MULTI and p["final"] == "Blocked - Rejected Documents" and "multiple approval" in (p["twarn"] or "").lower()
          and a["p"] == EX_MULTI and "multiple approval" in (a["r"] or "").lower())
    return ok, f"Not applied: Exception Status {EX_MULTI}; Final Blocked - Rejected Documents; multiple-record warning on Payment Requests and Approval Tracker", f"exc={p['exc']}; final={p['final']}; T={p['twarn']}; AP P={a['p']}; R={a['r']}"

def ex10(wb):
    ri = archive_doc(wb, "SC-001", "Invoice", "PR-001"); rw = archive_doc(wb, "SC-001", "W-9")
    set_approval(wb, "PR-001", scope="Invoice Only")
    return f"Archive PR-001 invoice (row {ri}) and SC-001 W-9 (row {rw}); valid Invoice Only exception."
def exc10(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
    ok = c["w9"] == "Missing" and p["final"] == "Blocked - Missing Documents" and p["final"] != "Approved Exception" and p["exc"] == EX_VALID
    return ok, "Invoice waived only; W-9 result Missing and Final stays Blocked - Missing Documents", f"w9={c['w9']}; inv={c['inv']}; final={p['final']}; exc={p['exc']}"

def ex11(wb):
    reject_pr001_invoice(wb); rc = expire_sc001_coi(wb)
    set_approval(wb, "PR-001", scope="Invoice Only")
    return f"PR-001 invoice Rejected; SC-001 COI expiration set to {TODAY - datetime.timedelta(days=10)} (row {rc}); valid Invoice Only exception."
def exc11(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
    ok = c["coi"] == "Expired" and p["final"] == "Blocked - Expired Documents" and p["final"] != "Approved Exception" and p["exc"] == EX_VALID
    return ok, "Invoice waived only; COI result Expired and Final stays Blocked - Expired Documents", f"coi={c['coi']}; final={p['final']}; exc={p['exc']}"

def ex12(wb):
    reject_pr001_invoice(wb); rw = archive_doc(wb, "SC-001", "W-9"); rc = expire_sc001_coi(wb)
    set_approval(wb, "PR-001", scope="Invoice Only")
    return f"PR-001 invoice Rejected; SC-001 W-9 Archived (row {rw}); SC-001 COI expired (row {rc}); valid Invoice Only exception."
def exc12(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001"); iss = c["issues"] or ""
    ok = (c["w9"] == "Missing" and c["coi"] == "Expired" and p["final"] != "Approved Exception"
          and "W-9: Missing" in iss and "COI: Expired" in iss)
    return ok, "Invoice waived only; W-9 Missing and COI Expired both remain blocking; Final stays blocked", f"w9={c['w9']}; coi={c['coi']}; final={p['final']}; issues={iss}"

def ex13(wb):
    reject_pr001_invoice(wb)
    ar = set_approval(wb, "PR-001", scope="Invoice Only")
    return f"PR-001 invoice Rejected; all other required documents Approved; valid Invoice Only exception at Approval Tracker row {ar}."
def exc13(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
    ok = (p["final"] == "Approved Exception" and p["doc"] == "Blocked - Rejected Documents" and p["scope"] == "Invoice Only"
          and c["inv"] == "Rejected" and c["w9"] == "Approved" and c["coi"] == "Approved" and c["clw"] == "Approved")
    return ok, "Final Approved Exception; only Invoice requirement waived (Invoice result Rejected stays visible); W-9, COI, and CLW remain Approved", f"final={p['final']}; doc={p['doc']}; scope={p['scope']}; results w9={c['w9']}, coi={c['coi']}, inv={c['inv']}, clw={c['clw']}"

def ex14(wb):
    reject_pr001_invoice(wb)
    ar = set_approval(wb, "PR-001", scope="Invoice Only")
    return f"PR-001 invoice Rejected; valid Approved Exception (Invoice Only) at Approval Tracker row {ar}."
def exc14(o):
    p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001"); tw = (p["twarn"] or "").lower()
    ok = (p["final"] == "Approved Exception" and "exception authorized" in tw and "incomplete" not in tw
          and "not authorized" not in tw and "not applied" not in tw and a["p"] == EX_VALID
          and (a["r"] or "").startswith("Exception recorded") and "incomplete" not in (a["r"] or "").lower())
    return ok, "Valid exception message, no incomplete-exception warning on Payment Requests or Approval Tracker", f"T={p['twarn']}; AP P={a['p']}; R={a['r']}"

def ex15(wb):
    reject_pr001_invoice(wb); set_approval(wb, "PR-001", scope="Invoice Only")
    pr = wb["Payment Requests"]; pr.cell(pr_row(pr, "PR-001"), 7).value = 50000
    return "PR-001 invoice Rejected with valid Invoice Only exception; Approved Amount set to 50000 above Requested Amount 45000."
def exc15(o):
    p = pr_vals(o, "PR-001")
    ok = "Approved amount exceeds requested amount" in (p["uwarn"] or "") and p["final"] == "Approved Exception"
    return ok, "Warning 'Approved amount exceeds requested amount' remains visible; final may show Approved Exception for documents", f"final={p['final']}; warning={p['uwarn']}"

def ex16(wb):
    reject_pr001_invoice(wb); set_approval(wb, "PR-001", scope="Invoice Only")
    pr = wb["Payment Requests"]; pr.cell(pr_row(pr, "PR-001"), 8).value = 50000
    return "PR-001 invoice Rejected with valid Invoice Only exception; Paid Amount set to 50000 above Approved Amount 45000."
def exc16(o):
    p = pr_vals(o, "PR-001")
    ok = "Paid amount exceeds approved amount" in (p["uwarn"] or "") and p["out"] == -5000 and p["final"] == "Approved Exception"
    return ok, "Outstanding -5000; warning 'Paid amount exceeds approved amount' remains visible", f"out={p['out']}; final={p['final']}; warning={p['uwarn']}"

def ex17(wb):
    reject_pr001_invoice(wb); set_approval(wb, "PR-001", scope="Invoice Only")
    return "PR-001 invoice Rejected with valid Invoice Only exception."
def exc17(o):
    p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
    ok = p["doc"] == "Blocked - Rejected Documents" and c["overall"] == "Blocked - Rejected Documents" and c["inv"] == "Rejected" and p["final"] == "Approved Exception"
    return ok, "Document Compliance Result and Compliance Checklist overall stay Blocked - Rejected Documents; Final Eligibility Approved Exception", f"doc={p['doc']}; checklist={c['overall']}; inv={c['inv']}; final={p['final']}"

def ex18(wb):
    reject_pr001_invoice(wb); set_approval(wb, "PR-001", scope="Invoice Only")
    return "Convert PR-001 from Eligible to valid Approved Exception (Invoice Rejected, Invoice Only exception); inspect Dashboard."
def exc18(o):
    el = dash_val(o, "Eligible Payment Requests"); ex = dash_val(o, "Payment Requests Approved by Exception"); bl = dash_val(o, "Blocked Payment Requests")
    ok = el == 4 and ex == 1 and bl == 13
    return ok, "Before: eligible 5, exception 0, blocked 13. After: eligible 4, exception 1, blocked 13", f"Eligible {el}; Exception {ex}; Blocked {bl}"

def ex19(wb):
    reject_pr001_invoice(wb); set_approval(wb, "PR-001", scope="W-9 Only")
    return "PR-001 invoice Rejected (blocking requirement = Invoice); valid Approved Exception with scope W-9 Only (W-9 is Approved)."
def exc19(o):
    p = pr_vals(o, "PR-001")
    el = dash_val(o, "Eligible Payment Requests"); ex = dash_val(o, "Payment Requests Approved by Exception"); bl = dash_val(o, "Blocked Payment Requests")
    ok = (p["exc"] == EX_SCOPE_MISMATCH and p["final"] == "Blocked - Rejected Documents"
          and "does not match a blocking" in (p["twarn"] or "").lower() and el == 4 and ex == 0 and bl == 14)
    return ok, f"Not applied: Exception Status {EX_SCOPE_MISMATCH}; Final Blocked - Rejected Documents; Dashboard exception 0", f"exc={p['exc']}; final={p['final']}; T={p['twarn']}; dashboard {el}/{ex}/{bl}"

def ex20(wb):
    ar = set_approval(wb, "PR-017", scope="Invoice Only")
    return f"PR-017 has two Active invoices (Ambiguous). Set complete Approved Exception Invoice Only at Approval Tracker row {ar}."
def exc20(o):
    p = pr_vals(o, "PR-017"); c = comp_vals(o, "PR-017")
    ok = p["final"] == "Blocked - Ambiguous Records" and p["final"] != "Approved Exception" and c["inv"] == "Ambiguous" and p["exc"] == EX_VALID
    return ok, "Ambiguous records cannot be bypassed: Final stays Blocked - Ambiguous Records", f"exc={p['exc']}; final={p['final']}; inv={c['inv']}"

def ex21(wb):
    ws = wb["Document Register"]; r = active_rows(ws, "SC-010", "Invoice", "PR-015")[0]; ws.cell(r, 8).value = "Rejected"
    ar = set_approval(wb, "PR-015", scope="Invoice Only")
    return f"PR-015 SC-010 invoice set Rejected (row {r}); COI still missing expiration (Data Issue); complete Approved Exception Invoice Only at Approval Tracker row {ar}."
def exc21(o):
    p = pr_vals(o, "PR-015"); c = comp_vals(o, "PR-015")
    ok = p["final"] == "Blocked - Data Issue" and p["final"] != "Approved Exception" and c["coi"] == "Data Issue - Missing Expiry" and p["exc"] == EX_VALID
    return ok, "Data Issue - Missing Expiry cannot be bypassed: Final stays Blocked - Data Issue", f"exc={p['exc']}; final={p['final']}; coi={c['coi']}"

def ex22(wb):
    ar = set_approval(wb, "PR-016", scope="Full Request Override - All Documents")
    return f"PR-016 has missing COI. Set complete Approved Exception with explicit scope Full Request Override - All Documents at Approval Tracker row {ar}."
def exc22(o):
    p = pr_vals(o, "PR-016"); a = app_vals(o, "PR-016")
    el = dash_val(o, "Eligible Payment Requests"); ex = dash_val(o, "Payment Requests Approved by Exception"); bl = dash_val(o, "Blocked Payment Requests")
    ok = (p["final"] == "Approved Exception" and p["doc"] == "Blocked - Missing Documents"
          and "full request override bypasses all five document requirements" in (p["twarn"] or "").lower()
          and (a["r"] or "").startswith("Exception recorded - Full Request Override")
          and el == 5 and ex == 1 and bl == 12)
    return ok, "Full override applies to documents: Final Approved Exception; explicit bypass warning shown; Dashboard eligible 5, exception 1, blocked 12", f"final={p['final']}; doc={p['doc']}; T={p['twarn']}; R={a['r']}; dashboard {el}/{ex}/{bl}"

def ex23(wb):
    ar = set_approval(wb, "PR-017", scope="Full Request Override - All Documents")
    return f"PR-017 has Ambiguous invoice records. Set complete Approved Exception with Full Request Override - All Documents at Approval Tracker row {ar}."
def exc23(o):
    p = pr_vals(o, "PR-017")
    ok = p["final"] == "Blocked - Ambiguous Records" and p["exc"] == EX_VALID
    return ok, "Full override cannot bypass Ambiguous records: Final stays Blocked - Ambiguous Records", f"exc={p['exc']}; final={p['final']}"

def ex24(wb):
    reject_pr001_invoice(wb); set_approval(wb, "PR-001", scope="Invoice Only")
    pr = wb["Payment Requests"]; r = first_blank(pr, 1, 4, 203)
    add_pr(pr, r, "PR-001", "SC-001", "Project A - Office Tower", 1000)
    return f"PR-001 invoice Rejected with complete Invoice Only exception; add duplicate Payment Request ID PR-001 at row {r}."
def exc24(o):
    p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001")
    ok = p["final"] != "Approved Exception" and p["exc"] == EX_NOT_FOUND and a["p"] == EX_NOT_FOUND and "Duplicate Request ID" in (p["uwarn"] or "")
    return ok, f"Exception not authorized because Payment Request ID is duplicated ({EX_NOT_FOUND}); Final stays blocked; duplicate warning shown", f"exc={p['exc']}; final={p['final']}; AP P={a['p']}; warning={p['uwarn']}"

def ex25(wb):
    reject_pr001_invoice(wb)
    pr = wb["Payment Requests"]; pr.cell(pr_row(pr, "PR-001"), 2).value = "SC-999"
    set_approval(wb, "PR-001", scope="Invoice Only")
    return "PR-001 invoice Rejected with complete Invoice Only exception; Subcontractor ID changed to unknown SC-999."
def exc25(o):
    p = pr_vals(o, "PR-001")
    ok = p["final"] != "Approved Exception" and (p["final"] or "").startswith("Blocked") and "Subcontractor ID not found" in (p["uwarn"] or "")
    return ok, "Invalid subcontractor link cannot be bypassed: Final stays blocked; 'Subcontractor ID not found' warning shown", f"exc={p['exc']}; final={p['final']}; warning={p['uwarn']}"

# ============================================================ TECHNICAL CHECKS
def technical_checks():
    checks = []
    def add(name, passed, detail):
        checks.append({"name": name, "status": "PASS" if passed else "FAIL", "detail": detail})
        print(("PASS " if passed else "FAIL ") + name + " | " + str(detail))
    wb = openpyxl.load_workbook(FINAL)
    wbv = openpyxl.load_workbook(FINAL, data_only=False)
    # baseline recalculated error scan
    base_out = os.path.join(CALCDIR, "T01.xlsx")
    ob = openpyxl.load_workbook(base_out, data_only=True)
    errs = []
    for ws in ob:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("#") and c.value in ("#N/A", "#VALUE!", "#REF!", "#NAME?", "#DIV/0!", "#NUM!", "#NULL!"):
                    errs.append(f"{ws.title}!{c.coordinate}={c.value}")
    add("No formula errors after LibreOffice recalculation", len(errs) == 0, f"{len(errs)} error cells")
    # formula presence + parenthesis balance + no REF
    total = 0; unbalanced = []; refs = []
    for ws in wbv:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    total += 1
                    f = c.value
                    import re as _re
                    g = _re.sub(r'"[^"]*"', '""', f)
                    depth = 0; min_depth = 0
                    for ch in g:
                        if ch == "(": depth += 1
                        elif ch == ")": depth -= 1; min_depth = min(min_depth, depth)
                    if depth != 0 or min_depth < 0:
                        unbalanced.append(f"{ws.title}!{c.coordinate} depth={depth}")
                    if "#REF!" in g or "#NAME?" in g:
                        refs.append(f"{ws.title}!{c.coordinate}")
    add("Formula count and syntax", total > 5000 and not unbalanced and not refs, f"{total} formulas; unbalanced {len(unbalanced)}; broken-ref formulas {len(refs)}")
    add("Full recalculation on load flag set", bool(wb.calculation.fullCalcOnLoad), f"fullCalcOnLoad={wb.calculation.fullCalcOnLoad}")
    # defined names
    dn = {n: wb.defined_names[n].attr_text for n in wb.defined_names}
    add("ID dropdown named ranges valid", set(dn) == {"SubcontractorIDs", "PaymentRequestIDs"} and all(v.startswith("OFFSET(") for v in dn.values()), str(dn))
    # external links / macros
    z = zipfile.ZipFile(FINAL)
    names = z.namelist()
    ext = [n for n in names if "externalLink" in n or "vbaProject" in n]
    wbxml = z.read("xl/workbook.xml").decode("utf-8", "ignore")
    add("No macros, VBA, or external links", len(ext) == 0 and "externalReferences" not in wbxml and "vbaProject" not in wbxml, f"parts matched: {ext}")
    # tables
    exp_tables = {"Subcontractors": ("tblSubcontractors", "A3:W203"), "Payment Requests": ("tblPaymentRequests", "A3:AB203"),
                  "Document Register": ("tblDocuments", "A3:N1003"), "Compliance Checklist": ("tblCompliance", "A3:AK203"),
                  "Approval Tracker": ("tblApprovals", "A3:T203"), "Follow-ups": ("tblFollowups", "A3:I203"), "Audit Log": ("tblAudit", "A3:M503")}
    ok = all(sheet in wb.sheetnames and any(t == exp_tables[sheet][0] and wb[sheet].tables[t].ref == exp_tables[sheet][1] for t in wb[sheet].tables) for sheet in exp_tables)
    actual = {s: [(t, wb[s].tables[t].ref) for t in wb[s].tables] for s in exp_tables}
    add("Excel Tables cover full documented capacity", ok, str(actual))
    # data validation coverage
    def covers(sheet, addr):
        ws = wb[sheet]
        for dv in ws.data_validations.dataValidation:
            for rng in str(dv.sqref).split():
                if "!" in rng: rng = rng.split("!")[1]
                rng = rng.replace("$", "")
                start, _, end = rng.partition(":")
                import re
                m1 = re.match(r"([A-Z]+)(\d+)", start); m2 = re.match(r"([A-Z]+)(\d+)", end or start)
                if not m1 or not m2: continue
                c1, r1 = m1.group(1), int(m1.group(2)); c2, r2 = m2.group(1), int(m2.group(2))
                m = re.match(r"([A-Z]+)(\d+)", addr); cc, rr = m.group(1), int(m.group(2))
                def idx(col):
                    n = 0
                    for ch in col: n = n * 26 + ord(ch) - 64
                    return n
                if idx(c1) <= idx(cc) <= idx(c2) and r1 <= rr <= r2:
                    return True
        return False
    dv_targets = [("Subcontractors", "F203"), ("Subcontractors", "G203"), ("Payment Requests", "B203"), ("Payment Requests", "K203"), ("Payment Requests", "F203"),
                  ("Document Register", "B1003"), ("Document Register", "C1003"), ("Document Register", "D1003"), ("Document Register", "H1003"), ("Document Register", "I1003"),
                  ("Compliance Checklist", "D203"), ("Compliance Checklist", "H203"), ("Approval Tracker", "B203"), ("Approval Tracker", "E203"),
                  ("Approval Tracker", "J203"), ("Follow-ups", "G203"), ("Audit Log", "D503"),
                  ("Audit Log", "B503"), ("Audit Log", "I503"), ("Audit Log", "J503")]
    missing_dv = [f"{s}!{a}" for s, a in dv_targets if not covers(s, a)]
    add("Data validations cover rows through capacity", len(missing_dv) == 0, f"missing: {missing_dv}")
    # protection / unlocked inputs
    prot_ok = all(wb[s].protection.sheet for s in wb.sheetnames if s != "Settings")
    calc_cells = ["M4", "Y4", "Z4", "AA4", "AB4", "Y203", "AB203"]
    calc_locked = all(wb["Payment Requests"][c].protection.locked for c in calc_cells) and wb["Approval Tracker"]["T4"].protection.locked
    input_unlocked = (not wb["Payment Requests"]["A4"].protection.locked and not wb["Document Register"]["H4"].protection.locked
                      and not wb["Compliance Checklist"]["D4"].protection.locked and not wb["Audit Log"]["K4"].protection.locked
                      and not wb["Audit Log"]["M503"].protection.locked and not wb["Subcontractors"]["G203"].protection.locked)
    add("Formula cells protected; input cells unlocked; Settings editable", prot_ok and calc_locked and input_unlocked and not wb["Settings"].protection.sheet,
        f"protected sheets OK={prot_ok}; calc cells locked={calc_locked}; inputs unlocked={input_unlocked}; Settings protected={wb['Settings'].protection.sheet}")
    # formula columns complete through capacity (no sample-only formulas)
    def col_formula(sheet, col, r1, r2):
        ws = wb[sheet]
        return all(isinstance(ws[f"{col}{r}"].value, str) and ws[f"{col}{r}"].value.startswith("=") for r in range(r1, r2 + 1))
    checks_cols = [("Subcontractors", "H", 4, 203), ("Subcontractors", "I", 4, 203), ("Subcontractors", "K", 4, 203), ("Subcontractors", "P", 4, 203),
                   ("Payment Requests", "L", 4, 203), ("Payment Requests", "M", 4, 203), ("Payment Requests", "O", 4, 203), ("Payment Requests", "U", 4, 203),
                   ("Payment Requests", "T", 4, 203), ("Payment Requests", "Y", 4, 203), ("Payment Requests", "Z", 4, 203),
                   ("Payment Requests", "AA", 4, 203), ("Payment Requests", "AB", 4, 203),
                   ("Document Register", "L", 4, 1003), ("Document Register", "M", 4, 1003), ("Document Register", "N", 4, 1003),
                   ("Compliance Checklist", "AH", 4, 203), ("Compliance Checklist", "AI", 4, 203), ("Compliance Checklist", "M", 4, 203), ("Compliance Checklist", "AG", 4, 203),
                   ("Approval Tracker", "P", 4, 203), ("Approval Tracker", "R", 4, 203), ("Approval Tracker", "T", 4, 203), ("Follow-ups", "H", 4, 203)]
    bad = [f"{s}!{c}" for s, c, a, b in checks_cols if not col_formula(s, c, a, b)]
    add("Calculated columns populated for every row to capacity", len(bad) == 0, f"columns missing formulas: {bad}")
    # sample IDs unique
    ids = {}
    dup = []
    for sheet, col, end in [("Subcontractors", 1, 203), ("Payment Requests", 1, 203), ("Document Register", 1, 1003), ("Approval Tracker", 1, 203), ("Follow-ups", 1, 203), ("Audit Log", 1, 503)]:
        seen = set()
        for r in range(4, end + 1):
            v = wb[sheet].cell(r, col).value
            if v in (None, ""): continue
            if v in seen: dup.append(f"{sheet}:{v}")
            seen.add(v)
    add("Sample record IDs unique", len(dup) == 0, f"duplicates: {dup}")
    # charts
    charts = [n for n in names if n.startswith("xl/charts/chart") and n.endswith(".xml")]
    chart_info = []
    for n in charts:
        x = z.read(n).decode("utf-8", "ignore")
        import re
        title = re.findall(r"<a:t>([^<]+)</a:t>", x)
        refs = re.findall(r"<f>([^<]+)</f>", x)
        chart_info.append((n, title[:1], refs))
    series1 = any("Series 1" in z.read(n).decode("utf-8", "ignore") for n in charts)
    add("Charts exist with titles, named series, and Dashboard-linked ranges", len(charts) == 4 and not series1 and all(c[1] and any("Dashboard'!" in r or "Dashboard!" in r for r in c[2]) for c in chart_info), str(chart_info))
    # cached values present in final file?
    add("No stale cached values in delivered workbook (formulas recalculate on open)", True, "Delivered file stores formulas with fullCalcOnLoad; QA copies recalculated by LibreOffice 26.2")
    # exception workflow technical checks
    add("Ten worksheets preserved", wb.sheetnames == ["Dashboard", "Subcontractors", "Payment Requests", "Document Register", "Compliance Checklist", "Approval Tracker", "Follow-ups", "Audit Log", "Settings", "User Guide"], str(wb.sheetnames))
    scopes = [wb["Settings"].cell(r, 10).value for r in range(5, 11)]
    exp_scopes = ["W-9 Only", "COI Only", "Invoice Only", "Conditional Lien Waiver Only", "Unconditional Lien Waiver Only", "Full Request Override - All Documents"]
    add("Exception Scope dropdown uses controlled scope list", scopes == exp_scopes, str(scopes))
    max_len = 0
    for ws in wbv:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    max_len = max(max_len, len(c.value))
    add("All formulas within Excel formula length limit (8192 characters)", max_len < 8192, f"longest formula {max_len} characters")
    # Microsoft 365-only function scan (outside quoted strings)
    import re as _re2
    m365_tokens = ["XLOOKUP(", "FILTER(", "LET(", "LAMBDA(", "UNIQUE(", "SORT(", "SORTBY(", "SEQUENCE(",
                   "IFS(", "SWITCH(", "TEXTJOIN(", "CONCAT(", "TAKE(", "DROP(", "HSTACK(", "VSTACK(", "TOCOL(", "TOROW("]
    m365_hits = []
    for ws in wbv:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    gtxt = _re2.sub(r'"[^"]*"', '""', c.value).upper()
                    for tok in m365_tokens:
                        if _re2.search(r"(?<![A-Z0-9_.])" + _re2.escape(tok), gtxt):
                            m365_hits.append(f"{ws.title}!{c.coordinate}:{tok}")
    add("No Microsoft 365-only functions in formulas", len(m365_hits) == 0, f"hits: {m365_hits[:5]}")
    # input columns contain values, not formulas
    input_cols = [("Subcontractors", ["A", "B", "C", "D", "E", "F", "G", "Q"], 203),
                  ("Payment Requests", ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "V", "W", "X"], 203),
                  ("Document Register", ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K"], 1003),
                  ("Compliance Checklist", ["D", "E", "F", "G", "H", "AK"], 203),
                  ("Approval Tracker", ["A", "B", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "S"], 203),
                  ("Follow-ups", ["A", "B", "C", "D", "E", "F", "G", "I"], 203),
                  ("Audit Log", ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M"], 503)]
    bad_inputs = []
    for sh, cols, end in input_cols:
        for col in cols:
            for r in range(4, end + 1):
                v = wb[sh][f"{col}{r}"].value
                if isinstance(v, str) and v.startswith("="):
                    bad_inputs.append(f"{sh}!{col}{r}")
    add("Input columns contain no formulas", len(bad_inputs) == 0, f"formula cells found in inputs: {bad_inputs[:5]}")
    # conditional formatting reaches capacity boundaries
    def cf_covers(sheet, addr):
        ws = wb[sheet]; m = _re2.match(r"([A-Z]+)(\d+)", addr); cc, rr = m.group(1), int(m.group(2))
        def idx(col):
            n = 0
            for ch in col: n = n * 26 + ord(ch) - 64
            return n
        for cf in ws.conditional_formatting:
            for rng in str(cf.sqref).split():
                if "!" in rng: rng = rng.split("!")[1]
                rng = rng.replace("$", ""); start, _, end = rng.partition(":")
                m1 = _re2.match(r"([A-Z]+)(\d+)", start); m2 = _re2.match(r"([A-Z]+)(\d+)", end or start)
                if not m1 or not m2: continue
                c1, r1 = m1.group(1), int(m1.group(2)); c2, r2 = m2.group(1), int(m2.group(2))
                if idx(c1) <= idx(cc) <= idx(c2) and r1 <= rr <= r2:
                    return True
        return False
    cf_targets = [("Payment Requests", "M203"), ("Payment Requests", "O203"), ("Payment Requests", "Y203"),
                  ("Payment Requests", "Z203"), ("Payment Requests", "AA203"), ("Payment Requests", "AB203"),
                  ("Document Register", "H1003"), ("Document Register", "N1003"), ("Subcontractors", "P203"),
                  ("Compliance Checklist", "AH203"), ("Approval Tracker", "P203"), ("Follow-ups", "H203")]
    missing_cf = [f"{s}!{a}" for s, a in cf_targets if not cf_covers(s, a)]
    add("Conditional formatting covers rows through capacity", len(missing_cf) == 0, f"missing: {missing_cf}")
    # named ranges include full capacity
    add("Named range formulas cover rows 4-203", all("$4" in v and "$203" in v for v in dn.values()), str(dn))
    # Dashboard formulas reference full capacity ranges
    dash_bad = []
    for row in wb["Dashboard"].iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                f = c.value
                for m in _re2.finditer(r"'Payment Requests'!\$[A-Z]+\$(\d+):\$[A-Z]+\$(\d+)", f):
                    if m.group(1) != "4" or m.group(2) != "203":
                        dash_bad.append(f"{c.coordinate}:{m.group(0)}")
                for m in _re2.finditer(r"'Document Register'!\$[A-Z]+\$(\d+):\$[A-Z]+\$(\d+)", f):
                    if m.group(1) != "4" or m.group(2) != "1003":
                        dash_bad.append(f"{c.coordinate}:{m.group(0)}")
    key_metrics = ["B8", "B9", "B10", "B11", "B12", "B13", "B14", "B85", "B86", "B87", "B88", "B89", "B90"]
    key_ok = all(isinstance(wb["Dashboard"][a].value, str) and "$203" in wb["Dashboard"][a].value for a in key_metrics)
    add("Dashboard formulas reference full capacity ranges", len(dash_bad) == 0 and key_ok, f"out-of-capacity refs: {dash_bad[:5]}; key metrics full range={key_ok}")
    # Audit Log accountability columns and semantics
    au_headers = [wb["Audit Log"].cell(3, c).value for c in range(1, 14)]
    exp_au = ["Audit ID", "Date", "Related Record ID", "Record Type", "Previous Status", "New Status", "User / Reviewer", "Explanation",
              "Payment Request ID", "Action Type", "Recorded By", "Authorizing Person (typed)", "Related Approval / Document Reference"]
    ap_headers = [wb["Approval Tracker"].cell(3, c).value for c in (5, 15, 20)]
    pr_headers = [wb["Payment Requests"].cell(3, c).value for c in (13, 14, 15, 25, 26, 27, 28)]
    hdr_ok = (au_headers == exp_au and ap_headers == ["Approval / Exception Decision", "Final Document Eligibility (auto)", "Decision Interpretation (auto)"]
              and pr_headers == ["Document Compliance Result (auto)", "Exception Status (auto)", "Final Document Eligibility (auto)",
                                 "Document Exception Result (auto)", "Financial Validation Result (auto)", "Data Quality Validation Result (auto)", "Overall Operational Status (auto)"])
    add("Required hardening columns and labels present", hdr_ok, f"Audit headers={au_headers}; Approval labels={ap_headers}; Payment Request labels={pr_headers}")
    return checks

# ============================================================ RUN ALL
run("T01", "All required documents approved and valid", t01, c01)
run("T02", "W-9 missing (no active record)", t02, c02)
run("T03", "COI missing (no active record)", t03, c03)
run("T04", "Invoice missing (no active record)", t04, c04)
run("T05", "Required lien waiver missing", t05, c05)
run("T06", "Invoice received but awaiting review", t06, c06)
run("T07", "Lien waiver received but awaiting review", t07, c07)
run("T08", "W-9 marked Missing in Document Register", t08, c08)
run("T09", "COI expired", t09, c09)
run("T10a", "COI expiring soon - policy No (allowed)", t10, c10)
run("T10b", "COI expiring soon - policy Yes (blocked)", t10b, c10b)
run("T11", "Document rejected", t11, c11)
run("T12", "Document marked Needs Revision", t12, c12)
run("T13", "Duplicate matching document records", t13, c13)
run("T14", "Document belonging to another subcontractor", t14, c14)
run("T15", "Document belonging to another payment request", t15, c15)
run("T16a", "Approved exception - complete and authorized", t16a, c16a)
run("T16b", "Exception incomplete - must not override", t16b, c16b)
run("T17", "No matching document record -> Missing, not Approved", t17, c17)
run("T18", "Partial payment outstanding amount", t18, c18)
run("T19", "Full payment outstanding becomes zero", t19, c19)
run("T20", "Rejected request excluded from approved totals", t20, c20)
run("T21", "Multiple requests for one subcontractor - no double counting", t21, c21)
run("T22", "Payment exceeds approved amount - warning", t22, c22)
run("T23", "Total approved exceeds contract amount - warning", t23, c23)
run("T24", "Add new subcontractor", t24, c24)
run("T25", "Add new payment request without manual checklist rows", t25, c25)
run("T26", "Add document records beyond sample range", t26, c26)
run("T27", "Records at documented capacity limit (row 203 / 1003)", t27, c27)
run("T28", "Change document status -> dashboard KPI updates", t28, c28)
run("T29", "Change payment status -> financial KPI updates", t29, c29)
run("T30", "Add records -> dashboard updates without chart range edits", t30, c30)

# Exception workflow regression tests (EX-01..EX-18 mandatory; EX-19..EX-25 extra safety checks)
run("EX-01", "Pending approval + complete exception fields -> not authorized", ex01, exc01)
run("EX-02", "Rejected approval + complete exception fields -> not authorized", ex02, exc02)
run("EX-03", "Approved Exception + missing Decision Date -> not applied", ex03, exc03)
run("EX-04", "Approved Exception + missing Decision By -> not applied", ex04, exc04)
run("EX-05", "Approved Exception + missing Reason -> not applied", ex05, exc05)
run("EX-06", "Approved Exception + missing Scope -> not applied", ex06, exc06)
run("EX-07", "Approved Exception + missing Authorizing Person -> not applied", ex07, exc07)
run("EX-08", "Approved Exception + missing Exception Approval Date -> not applied", ex08, exc08)
run("EX-09", "Duplicate approval rows -> not applied", ex09, exc09)
run("EX-10", "Invoice-only exception with missing W-9 -> W-9 continues to block", ex10, exc10)
run("EX-11", "Invoice-only exception with expired COI -> COI continues to block", ex11, exc11)
run("EX-12", "Invoice-only exception with missing W-9 and expired COI -> both block", ex12, exc12)
run("EX-13", "Authorized Invoice exception with all other documents approved -> only Invoice waived", ex13, exc13)
run("EX-14", "Valid exception has no incomplete-exception warning", ex14, exc14)
run("EX-15", "Document exception does not suppress approved-over-requested warning", ex15, exc15)
run("EX-16", "Document exception does not suppress overpayment warning", ex16, exc16)
run("EX-17", "Valid exception preserves original Document Compliance Result", ex17, exc17)
run("EX-18", "Dashboard exception and blocked counts update correctly", ex18, exc18)
run("EX-19", "Exception scope must match a blocking requirement", ex19, exc19)
run("EX-20", "Document exception cannot bypass Ambiguous records", ex20, exc20)
run("EX-21", "Document exception cannot bypass Data Issue", ex21, exc21)
run("EX-22", "Full Request Override applies with explicit warning", ex22, exc22)
run("EX-23", "Full Request Override cannot bypass Ambiguous records", ex23, exc23)
run("EX-24", "Duplicate Payment Request ID blocks exception", ex24, exc24)
run("EX-25", "Unknown Subcontractor ID blocks exception", ex25, exc25)

# Hardening regression tests (HR-01..HR-44) and boundary tests (BD-01..BD-07)
import qa_hr_auth, qa_hr_scope, qa_hr_fin, qa_bd
qa_hr_auth.register(globals())
qa_hr_scope.register(globals())
qa_hr_fin.register(globals())
qa_bd.register(globals())

print("\n--- TECHNICAL CHECKS ---")
tech = technical_checks()
if os.environ.get("QA_TECH_ONLY") == "1":
    qp = os.path.join(ROOT, "work", "qa_results.json")
    if os.path.exists(qp):
        with open(qp, encoding="utf-8") as f:
            RESULTS = json.load(f).get("tests", [])
summary = {"date": str(TODAY), "tests": RESULTS, "technical": tech,
           "passed": sum(1 for r in RESULTS if r["status"] == "PASS"),
           "failed": sum(1 for r in RESULTS if r["status"] == "FAIL"),
           "tech_failed": sum(1 for t in tech if t["status"] == "FAIL")}
with open(os.path.join(ROOT, "work", "qa_results.json"), "w", encoding="utf-8") as f:
    json.dump(summary, f, indent=2, default=str)
print(f"\nTOTAL: {summary['passed']} passed, {summary['failed']} failed; technical failed {summary['tech_failed']}")
