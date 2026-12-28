"""HR-01..HR-13: mandatory exception authorization regression tests."""


def register(g):
    run = g["run"]; pr_vals = g["pr_vals"]; app_vals = g["app_vals"]; comp_vals = g["comp_vals"]
    dash_val = g["dash_val"]; set_approval = g["set_approval"]; reject_pr001_invoice = g["reject_pr001_invoice"]
    first_blank = g["first_blank"]; add_pr = g["add_pr"]; TODAY = g["TODAY"]
    EX_NOT_AUTH = g["EX_NOT_AUTH"]; EX_INCOMPLETE = g["EX_INCOMPLETE"]; EX_MULTI = g["EX_MULTI"]
    EX_NOT_FOUND = g["EX_NOT_FOUND"]

    def hr01(wb):
        reject_pr001_invoice(wb)
        ar = set_approval(wb, "PR-001", status="Pending", decision_date=None, decision_by=None)
        return f"PR-001 invoice Rejected; Approval Tracker row {ar} Pending with complete exception fields."
    def hrc01(o):
        p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001")
        ok = (p["exc"] == EX_NOT_AUTH and p["final"] == "Blocked - Rejected Documents"
              and p["doc_exc"] == "Not Applied - " + EX_NOT_AUTH
              and p["overall"] == "Documents Still Blocked" and a["p"] == EX_NOT_AUTH
              and a["interp"] == "No payment approval decision yet"
              and dash_val(o, "Payment Requests Approved by Exception") == 0)
        return ok, "Not authorized; Final blocked; Document Exception Result Not Applied; Overall Documents Still Blocked; interpretation says no payment approval yet", f"exc={p['exc']}; final={p['final']}; Y={p['doc_exc']}; AB={p['overall']}; AP P={a['p']}; interp={a['interp']}"
    run("HR-01", "Pending + complete exception fields -> not authorized", hr01, hrc01, "AP E4:F4,AP P4,T4; PR N4,O4,Y4,AB4; Dashboard exception metric")

    def hr02(wb):
        reject_pr001_invoice(wb)
        ar = set_approval(wb, "PR-001", status="Rejected", decision_date=TODAY, decision_by="S. Patel")
        return f"PR-001 invoice Rejected; Approval Tracker row {ar} Rejected with complete exception fields."
    def hrc02(o):
        p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001")
        ok = (p["exc"] == EX_NOT_AUTH and p["final"] == "Blocked - Rejected Documents"
              and p["doc_exc"] == "Not Applied - " + EX_NOT_AUTH
              and p["overall"] == "Documents Still Blocked" and a["p"] == EX_NOT_AUTH
              and a["interp"] == "Payment rejected")
        return ok, "Not authorized; Final blocked; Overall Documents Still Blocked; interpretation says payment rejected", f"exc={p['exc']}; final={p['final']}; Y={p['doc_exc']}; AB={p['overall']}; AP P={a['p']}; interp={a['interp']}"
    run("HR-02", "Rejected + complete exception fields -> not authorized", hr02, hrc02, "AP E4,AP P4,T4; PR N4,O4,Y4,AB4")

    def make_missing(field, label):
        def mutate(wb):
            reject_pr001_invoice(wb)
            key = {"Decision Date": "decision_date", "Decision By": "decision_by", "Reason": "reason",
                   "Scope": "scope", "Authorizing Person": "auth", "Exception Approval Date": "exc_date"}[label]
            ar = set_approval(wb, "PR-001", **{key: None})
            return f"PR-001 invoice Rejected; Approval Tracker row {ar} Approved Exception with {label} blank."
        def check(o):
            p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
            tw = (p["twarn"] or "").lower()
            ok = (p["exc"] == EX_INCOMPLETE and p["final"] == "Blocked - Rejected Documents"
                  and p["doc_exc"] == "Not Applied - " + EX_INCOMPLETE
                  and p["overall"] == "Documents Still Blocked" and a["p"] == EX_INCOMPLETE
                  and "incomplete" in tw and "authorized - human override" not in tw
                  and c["overall"] == "Blocked - Rejected Documents")
            return ok, f"Not applied: {EX_INCOMPLETE}; Final blocked; Overall Documents Still Blocked; incomplete warning only", f"exc={p['exc']}; final={p['final']}; Y={p['doc_exc']}; AB={p['overall']}; AP P={a['p']}; T={p['twarn']}"
        return mutate, check

    for tid, label in [("HR-03", "Decision Date"), ("HR-04", "Decision By"), ("HR-05", "Reason"),
                       ("HR-06", "Scope"), ("HR-07", "Authorizing Person"), ("HR-08", "Exception Approval Date")]:
        mut, chk = make_missing(tid, label)
        run(tid, f"Approved Exception + missing {label} -> not applied", mut, chk, "AP E4/G4/I4/J4/K4/L4, P4,R4; PR N4,O4,Y4,AB4")

    def hr09(wb):
        reject_pr001_invoice(wb)
        set_approval(wb, "PR-001")
        a = wb["Approval Tracker"]; r = first_blank(a, 1, 4, 203)
        a.cell(r, 1).value = "AP-019"; a.cell(r, 2).value = "PR-001"; a.cell(r, 4).value = "R. Chen"
        a.cell(r, 5).value = "Approved Exception"; a.cell(r, 6).value = TODAY; a.cell(r, 7).value = "R. Chen"
        a.cell(r, 8).value = "Yes"; a.cell(r, 9).value = "Second exception record"; a.cell(r, 10).value = "Invoice Only"
        a.cell(r, 11).value = "R. Chen (Project Manager)"; a.cell(r, 12).value = TODAY
        return f"PR-001 invoice Rejected; duplicate complete Approved Exception rows at Approval Tracker rows 4 and {r}."
    def hrc09(o):
        p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001")
        ok = (p["exc"] == EX_MULTI and p["final"] == "Blocked - Rejected Documents"
              and p["doc_exc"] == "Not Applied - " + EX_MULTI
              and p["overall"] == "Documents Still Blocked" and a["p"] == EX_MULTI
              and "Multiple approval records" in (p["twarn"] or ""))
        return ok, f"Not applied: {EX_MULTI}; Final blocked; Overall Documents Still Blocked", f"exc={p['exc']}; final={p['final']}; Y={p['doc_exc']}; AB={p['overall']}; AP P={a['p']}; T={p['twarn']}"
    run("HR-09", "Duplicate approval rows -> not applied", hr09, hrc09, "Approval Tracker rows 4 and 22; PR N4,O4,Y4,AB4,T4")

    def hr10(wb):
        a = wb["Approval Tracker"]; r = first_blank(a, 1, 4, 203)
        a.cell(r, 1).value = "AP-019"; a.cell(r, 2).value = "PR-999"; a.cell(r, 4).value = "R. Chen"
        a.cell(r, 5).value = "Approved Exception"; a.cell(r, 6).value = TODAY; a.cell(r, 7).value = "R. Chen"
        a.cell(r, 8).value = "Yes"; a.cell(r, 9).value = "Unknown request"; a.cell(r, 10).value = "Full Request Override - All Documents"
        a.cell(r, 11).value = "R. Chen (Project Manager)"; a.cell(r, 12).value = TODAY
        return f"Add complete Approved Exception for unknown Payment Request ID PR-999 at Approval Tracker row {r}."
    def hrc10(o):
        ws = o["Approval Tracker"]; r = g["find_row"](ws, 2, "PR-999")
        p = pr_vals(o, "PR-001")
        ok = (ws.cell(r, 16).value == EX_NOT_FOUND and p["final"] == "Eligible for Approval"
              and dash_val(o, "Payment Requests Approved by Exception") == 0)
        return ok, f"Unknown request is not authorized ({EX_NOT_FOUND}); PR-001 and Dashboard unaffected", f"AP row {r} P={ws.cell(r,16).value}; PR-001 final={p['final']}; dashboard exception={dash_val(o, 'Payment Requests Approved by Exception')}"
    run("HR-10", "Unknown Payment Request ID -> not authorized", hr10, hrc10, "Approval Tracker row 22, P22; PR O4; Dashboard exception metric")

    def hr11(wb):
        reject_pr001_invoice(wb); set_approval(wb, "PR-001", scope="Invoice Only")
        pr = wb["Payment Requests"]; r = first_blank(pr, 1, 4, 203)
        add_pr(pr, r, "PR-001", "SC-001", "Project A - Office Tower", 1000)
        return f"PR-001 invoice Rejected with valid Invoice Only exception; add duplicate Payment Request ID PR-001 at row {r}."
    def hrc11(o):
        p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001")
        ok = (p["exc"] == EX_NOT_FOUND and p["final"] != "Approved Exception"
              and p["doc_exc"] == "Not Applied - " + EX_NOT_FOUND
              and p["dq"] == "Duplicate Request ID" and p["overall"] == "Data Quality Failure"
              and a["p"] == EX_NOT_FOUND
              and dash_val(o, "Document Exceptions Applied (Document-Level)") == 0)
        return ok, "Duplicate Request ID blocks authorization; Overall Data Quality Failure; no document exception counted", f"exc={p['exc']}; final={p['final']}; Y={p['doc_exc']}; AA={p['dq']}; AB={p['overall']}; AP P={a['p']}"
    run("HR-11", "Duplicate Payment Request ID -> exception not authorized", hr11, hrc11, "PR rows 4 and 22, N4,O4,Y4,AA4,AB4; AP P4; Dashboard doc-exception metric")

    def hr12(wb):
        reject_pr001_invoice(wb)
        ar = set_approval(wb, "PR-001", status="Approved", scope="Invoice Only")
        return f"PR-001 invoice Rejected; Approval Tracker row {ar} uses ordinary Approved with exception fields populated."
    def hrc12(o):
        p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001")
        ok = (p["exc"] == EX_NOT_AUTH and p["final"] == "Blocked - Rejected Documents"
              and p["doc_exc"] == "Not Applied - " + EX_NOT_AUTH
              and p["overall"] == "Documents Still Blocked"
              and a["interp"] == "Payment approved (ordinary) but documents blocked - approval does not override compliance")
        return ok, "Ordinary Approved does not authorize exception; interpretation distinguishes payment approval from exception authorization", f"exc={p['exc']}; final={p['final']}; Y={p['doc_exc']}; AB={p['overall']}; interp={a['interp']}; T={p['twarn']}"
    run("HR-12", "Ordinary Approved with exception fields -> not authorized", hr12, hrc12, "AP E4,T4; PR N4,O4,Y4,AB4,T4")

    def hr13(wb):
        reject_pr001_invoice(wb)
        ar = set_approval(wb, "PR-001", exc_yes="No", scope="Invoice Only")
        return f"PR-001 invoice Rejected; Approval Tracker row {ar} Approved Exception but Exception Approved? = No."
    def hrc13(o):
        p = pr_vals(o, "PR-001"); a = app_vals(o, "PR-001")
        ok = (p["exc"] == g["EX_NOT_YES"] and p["final"] == "Blocked - Rejected Documents"
              and p["doc_exc"] == "Not Applied - " + g["EX_NOT_YES"]
              and p["overall"] == "Documents Still Blocked" and a["p"] == g["EX_NOT_YES"])
        return ok, "Exception Approved? = No is not authorized; Final blocked; Overall Documents Still Blocked", f"exc={p['exc']}; final={p['final']}; Y={p['doc_exc']}; AB={p['overall']}; AP P={a['p']}"
    run("HR-13", "Approved Exception with Exception Approved? = No -> not authorized", hr13, hrc13, "AP E4,H4,P4; PR N4,O4,Y4,AB4")
