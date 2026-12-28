"""HR-31..HR-44: financial isolation and consistency regression tests."""


def register(g):
    run = g["run"]; pr_vals = g["pr_vals"]; app_vals = g["app_vals"]; comp_vals = g["comp_vals"]
    dash_val = g["dash_val"]; set_approval = g["set_approval"]; reject_pr001_invoice = g["reject_pr001_invoice"]
    find_row = g["find_row"]; pr_row = g["pr_row"]
    EX_VALID = g["EX_VALID"]; EX_INCOMPLETE = g["EX_INCOMPLETE"]

    def invoice_exception(wb, pid="PR-001", scope="Invoice Only"):
        reject_pr001_invoice(wb)
        return set_approval(wb, pid, scope=scope)

    def fin_check(o, exp_fin, exp_uwarn_frag=""):
        p = pr_vals(o, "PR-001")
        ok = (p["final"] == "Approved Exception" and p["doc_exc"] == "Applied - Invoice Only"
              and p["fin"] == exp_fin and p["overall"] == "Financial Validation Failure"
              and p["dq"] == "OK" and p["doc"] == "Blocked - Rejected Documents"
              and (not exp_uwarn_frag or exp_uwarn_frag in (p["uwarn"] or "")))
        return ok, f"Document exception still applies (Final Approved Exception); Financial Validation Result = {exp_fin}; Overall = Financial Validation Failure; warning remains visible", f"final={p['final']}; Y={p['doc_exc']}; Z={p['fin']}; AA={p['dq']}; AB={p['overall']}; U={p['uwarn']}"
    cells = "PR M4,O4,Y4,U4,Z4,AA4,AB4; AP J4; DR Invoice row"

    def hr31(wb):
        ar = invoice_exception(wb)
        pr = wb["Payment Requests"]; pr.cell(pr_row(pr, "PR-001"), 7).value = 50000
        return f"PR-001 invoice Rejected with Invoice Only exception (AP row {ar}); Approved Amount 50000 > Requested 45000."
    def hrc31(o):
        return fin_check(o, "Financial Failure - Approved amount exceeds requested amount", "Approved amount exceeds requested amount")
    run("HR-31", "Document exception + approved amount greater than requested", hr31, hrc31, cells)

    def hr32(wb):
        ar = invoice_exception(wb)
        pr = wb["Payment Requests"]; pr.cell(pr_row(pr, "PR-001"), 8).value = 50000
        return f"PR-001 invoice Rejected with Invoice Only exception (AP row {ar}); Paid Amount 50000 > Approved 45000."
    def hrc32(o):
        return fin_check(o, "Financial Failure - Paid amount exceeds approved amount", "Paid amount exceeds approved amount")
    run("HR-32", "Document exception + paid amount greater than approved", hr32, hrc32, cells)

    def hr33(wb):
        ar = invoice_exception(wb)
        sub = wb["Subcontractors"]; sub.cell(find_row(sub, 1, "SC-001"), 7).value = 50000
        return f"PR-001 invoice Rejected with Invoice Only exception (AP row {ar}); SC-001 Contract Amount reduced to 50000 below approved total 75000."
    def hrc33(o):
        return fin_check(o, "Financial Failure - Approved totals exceed subcontractor contract amount")
    run("HR-33", "Document exception + approved totals greater than contract balance", hr33, hrc33, cells + "; Subcontractors G4,P4")

    def hr34(wb):
        ar = invoice_exception(wb)
        pr = wb["Payment Requests"]; pr.cell(pr_row(pr, "PR-001"), 6).value = -1000
        return f"PR-001 invoice Rejected with Invoice Only exception (AP row {ar}); Requested Amount set to -1000."
    def hrc34(o):
        return fin_check(o, "Financial Failure - Amount cannot be negative", "negative")
    run("HR-34", "Document exception + negative financial amount", hr34, hrc34, cells)

    def hr35(wb):
        ar = invoice_exception(wb)
        pr = wb["Payment Requests"]; r = pr_row(pr, "PR-001"); pr.cell(r, 11).value = "On Hold"; pr.cell(r, 8).value = 45000
        return f"PR-001 invoice Rejected with Invoice Only exception (AP row {ar}); Payment Status On Hold with Paid Amount 45000 (invalid status combination)."
    def hrc35(o):
        return fin_check(o, "Financial Failure - Paid amount recorded with status not Approved, Partially Paid, or Paid")
    run("HR-35", "Document exception + invalid payment status combination", hr35, hrc35, cells + "; PR K4,H4")

    def hr36(wb):
        ar = invoice_exception(wb)
        pr = wb["Payment Requests"]; r = pr_row(pr, "PR-001"); pr.cell(r, 11).value = "Paid"; pr.cell(r, 8).value = 45000; pr.cell(r, 22).value = None
        return f"PR-001 invoice Rejected with Invoice Only exception (AP row {ar}); Status Paid, Paid 45000, Approved 45000, Payment Date blank."
    def hrc36(o):
        return fin_check(o, "Financial Failure - Paid status requires a payment date and payment reference", "payment date and payment reference")
    run("HR-36", "Document exception + Paid status with missing payment date", hr36, hrc36, cells + "; PR K4,H4,V4")

    def hr37(wb):
        ar = invoice_exception(wb)
        pr = wb["Payment Requests"]; r = pr_row(pr, "PR-001"); pr.cell(r, 11).value = "Paid"; pr.cell(r, 8).value = 45000; pr.cell(r, 23).value = None
        return f"PR-001 invoice Rejected with Invoice Only exception (AP row {ar}); Status Paid, Paid 45000, Approved 45000, Payment Reference blank."
    def hrc37(o):
        return fin_check(o, "Financial Failure - Paid status requires a payment date and payment reference", "payment date and payment reference")
    run("HR-37", "Document exception + Paid status with missing payment reference", hr37, hrc37, cells + "; PR K4,H4,W4")

    def hr38(wb):
        ar = set_approval(wb, "PR-016", scope="COI Only")
        return f"PR-016 has missing COI; edit only Approval Tracker row {ar} to complete Approved Exception COI Only; do not edit Payment Requests."
    def hrc38(o):
        p = pr_vals(o, "PR-016"); a = app_vals(o, "PR-016")
        ok = (p["final"] == "Approved Exception" and a["final"] == "Approved Exception"
              and p["exc"] == EX_VALID and a["p"] == EX_VALID
              and p["doc_exc"] == "Applied - COI Only" and p["scope"] == "COI Only"
              and p["overall"] == "Documents Accepted by Exception")
        return ok, "Approval Tracker approval is reflected in Payment Requests: both show final Approved Exception and Applied - COI Only", f"PR final={p['final']}; AP final={a['final']}; PR exc={p['exc']}; AP P={a['p']}; Y={p['doc_exc']}; AB={p['overall']}"
    run("HR-38", "Exception approved in Approval Tracker is reflected in Payment Requests", hr38, hrc38, "AP E16?/row for PR-016, O,P,Q; PR O16,Y16,AB16")

    def hr39(wb):
        ar = invoice_exception(wb)
        a = wb["Approval Tracker"]; a.cell(ar, 11).value = None
        return f"PR-001 invoice Rejected; start from valid Invoice Only exception then clear Exception Authorized By at Approval Tracker row {ar}."
    def hrc39(o):
        p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001"); tw = (p["twarn"] or "").lower()
        ok = (p["final"] == "Blocked - Rejected Documents" and p["exc"] == EX_INCOMPLETE
              and p["doc_exc"] == "Not Applied - " + EX_INCOMPLETE and a["p"] == EX_INCOMPLETE
              and p["overall"] == "Documents Still Blocked"
              and "incomplete" in tw and "authorized - human override" not in tw
              and a["final"] != "Approved Exception")
        return ok, "Invalid authorization is reflected everywhere: Payment Requests and Approval Tracker both show exception incomplete, not applied", f"PR final={p['final']}; exc={p['exc']}; Y={p['doc_exc']}; AB={p['overall']}; AP P={a['p']}; AP final={a['final']}; T={p['twarn']}"
    run("HR-39", "Payment Requests and Approval Tracker agree when authorization is invalidated", hr39, hrc39, "AP K4,P4,O4; PR N4,O4,Y4,AB4,T4")

    def hr40(wb):
        ar = set_approval(wb, "PR-016", scope="COI Only")
        return f"PR-016 missing COI (blocked baseline); complete valid COI Only exception at Approval Tracker row {ar}; inspect Dashboard."
    def hrc40(o):
        el = dash_val(o, "Eligible Payment Requests"); ex = dash_val(o, "Payment Requests Approved by Exception")
        bl = dash_val(o, "Blocked Payment Requests"); dex = dash_val(o, "Document Exceptions Applied (Document-Level)")
        ob = dash_val(o, "Overall - Documents Still Blocked"); ff = dash_val(o, "Financial Validation Failures")
        dq = dash_val(o, "Data Quality Failures")
        ok = el == 5 and ex == 1 and bl == 12 and dex == 1 and ob == 10 and ff == 0 and dq == 2
        return ok, "Dashboard after valid doc-specific exception: eligible 5, approved by exception 1, blocked (document) 12, document-level exceptions 1, overall still blocked 10, financial failures 0, data quality 2", f"eligible={el}; exception={ex}; blocked={bl}; doc-level={dex}; overall blocked={ob}; financial failures={ff}; data quality={dq}"
    run("HR-40", "Dashboard exception count after valid document-specific exception", hr40, hrc40, "Dashboard metrics B8:B14 and Operational Status Summary rows 85-90")

    def hr41(wb):
        rw = g["archive_doc"](wb, "SC-001", "W-9"); ri = reject_pr001_invoice(wb)
        ar = set_approval(wb, "PR-001", scope="W-9 Only")
        return f"PR-001 has missing W-9 (row {rw}) and rejected Invoice (row {ri}); valid W-9 Only exception (AP row {ar}) partially resolves request."
    def hrc41(o):
        p = pr_vals(o, "PR-001")
        el = dash_val(o, "Eligible Payment Requests"); ex = dash_val(o, "Payment Requests Approved by Exception")
        bl = dash_val(o, "Blocked Payment Requests"); dex = dash_val(o, "Document Exceptions Applied (Document-Level)")
        ob = dash_val(o, "Overall - Documents Still Blocked")
        ok = (p["final"] == "Blocked - Missing Documents" and p["doc_exc"] == "Authorized - Other Blockers Remain (W-9 Only)"
              and p["overall"] == "Documents Still Blocked"
              and el == 4 and ex == 0 and bl == 14 and dex == 0 and ob == 12)
        return ok, "Partially resolved request stays blocked and is not counted as approved by exception: eligible 4, exception 0, blocked 14, doc-level 0, overall still blocked 12", f"PR final={p['final']}; Y={p['doc_exc']}; AB={p['overall']}; dashboard eligible={el}; exception={ex}; blocked={bl}; doc-level={dex}; overall blocked={ob}"
    run("HR-41", "Dashboard blocked count after partially resolved request", hr41, hrc41, "PR O4,Y4,AB4; Dashboard metrics B8:B14, Operational Status Summary")

    def hr42(wb):
        ar = invoice_exception(wb)
        return f"PR-001 invoice Rejected; valid Invoice Only exception at Approval Tracker row {ar}."
    def hrc42(o):
        p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
        ok = (p["doc"] == "Blocked - Rejected Documents" and c["overall"] == "Blocked - Rejected Documents"
              and c["inv"] == "Rejected" and p["final"] == "Approved Exception"
              and p["doc_exc"] == "Applied - Invoice Only" and p["overall"] == "Documents Accepted by Exception")
        return ok, "Original Document Compliance Result and Compliance Checklist overall remain Blocked - Rejected Documents; only Final Document Eligibility shows Approved Exception", f"doc={p['doc']}; checklist={c['overall']}; inv={c['inv']}; final={p['final']}; Y={p['doc_exc']}; AB={p['overall']}"
    run("HR-42", "Original Document Compliance Result remains unchanged after exception", hr42, hrc42, "PR M4,O4,Y4,AB4; Checklist AH4,W4")

    def hr43(wb):
        ar = invoice_exception(wb)
        return f"PR-001 invoice Rejected; valid Invoice Only exception at Approval Tracker row {ar}; inspect warning text."
    def hrc43(o):
        p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001"); tw = (p["twarn"] or "").lower()
        ok = (p["final"] == "Approved Exception" and p["exc"] == EX_VALID and a["p"] == EX_VALID
              and p["uwarn"] == "OK" and p["doc_exc"] == "Applied - Invoice Only"
              and "incomplete" not in tw and "not authorized" not in tw and "not applied" not in tw
              and "exception authorized" in tw)
        return ok, "Valid exception shows authorization message only; no incomplete-exception warning; payment validation OK", f"T={p['twarn']}; U={p['uwarn']}; AP P={a['p']}; Y={p['doc_exc']}"
    run("HR-43", "Valid exception does not generate an incomplete-exception warning", hr43, hrc43, "PR T4,Y4,U4; AP P4,R4")

    def hr44(wb):
        reject_pr001_invoice(wb)
        ar = set_approval(wb, "PR-001", auth=None, scope="Invoice Only")
        return f"PR-001 invoice Rejected; Approval Tracker row {ar} Approved Exception with Exception Authorized By blank (incomplete)."
    def hrc44(o):
        p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001"); tw = (p["twarn"] or "").lower(); rw = (a["r"] or "").lower()
        ok = (p["exc"] == EX_INCOMPLETE and p["final"] == "Blocked - Rejected Documents"
              and p["doc_exc"] == "Not Applied - " + EX_INCOMPLETE and a["p"] == EX_INCOMPLETE
              and "incomplete" in tw and "authorized - human override" not in tw
              and "exception incomplete and not applied" in rw
              and "exception authorized - human override" not in rw)
        return ok, "Incomplete exception shows incomplete warning only; no authorization success message on Payment Requests or Approval Tracker", f"exc={p['exc']}; final={p['final']}; Y={p['doc_exc']}; T={p['twarn']}; AP P={a['p']}; R={a['r']}"
    run("HR-44", "Incomplete exception never generates an authorization success message", hr44, hrc44, "PR N4,O4,Y4,T4; AP P4,R4; Checklist AH4")
