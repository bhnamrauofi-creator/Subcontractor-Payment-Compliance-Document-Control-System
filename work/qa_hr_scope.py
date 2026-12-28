"""HR-14..HR-30: mandatory exception scope regression tests."""


def register(g):
    run = g["run"]; pr_vals = g["pr_vals"]; comp_vals = g["comp_vals"]; dash_val = g["dash_val"]
    set_approval = g["set_approval"]; reject_pr001_invoice = g["reject_pr001_invoice"]
    archive_doc = g["archive_doc"]; expire_sc001_coi = g["expire_sc001_coi"]; add_pr = g["add_pr"]
    add_doc = g["add_doc"]; first_blank = g["first_blank"]; find_row = g["find_row"]
    TODAY = g["TODAY"]; datetime = g["datetime"]
    EX_VALID = g["EX_VALID"]; EX_SCOPE_MISMATCH = g["EX_SCOPE_MISMATCH"]
    EX_NOT_FOUND = g["EX_NOT_FOUND"]; EX_MULTI = g["EX_MULTI"]

    def cl_row(wb, pid="PR-001"):
        # Checklist column B is a formula referencing the same Payment Requests row; use the request row directly before recalculation.
        return find_row(wb["Payment Requests"], 1, pid)

    def require_uclw(wb, pid="PR-001"):
        ws = wb["Compliance Checklist"]; r = cl_row(wb, pid); ws.cell(r, 8).value = "Yes"; return r

    def add_uclw_doc(wb):
        ws = wb["Document Register"]; r = g["first_blank_doc"](ws)
        add_doc(ws, r, "DOC-UCLW-PR-001", "SC-001", "PR-001", "Unconditional Lien Waiver", "UCLW-TEST", TODAY, TODAY + datetime.timedelta(days=60))
        return r

    def ok_applied(o, pid="PR-001", scope="", exp_doc=""):
        p = pr_vals(o, pid)
        ok = (p["final"] == "Approved Exception" and p["doc"] == exp_doc and p["exc"] == EX_VALID
              and p["scope"] == scope and p["doc_exc"] == "Applied - " + scope
              and p["overall"] == "Documents Accepted by Exception")
        return p, ok, f"doc={p['doc']}; final={p['final']}; N={p['exc']}; Y={p['doc_exc']}; AB={p['overall']}; Z={p['fin']}"

    def ok_partial(o, pid="PR-001", scope="", exp_final=""):
        p = pr_vals(o, pid); c = comp_vals(o, pid)
        ok = (p["final"] == exp_final and p["exc"] == EX_VALID
              and p["doc_exc"] == f"Authorized - Other Blockers Remain ({scope})"
              and p["overall"] == "Documents Still Blocked")
        return p, c, ok, f"final={p['final']}; N={p['exc']}; Y={p['doc_exc']}; AB={p['overall']}; w9={c['w9']}; coi={c['coi']}; inv={c['inv']}; clw={c['clw']}; uclw={c['uclw']}"

    def hr14(wb):
        rw = archive_doc(wb, "SC-001", "W-9")
        ar = set_approval(wb, "PR-001", scope="W-9 Only")
        return f"Archive SC-001 W-9 (Document Register row {rw}); complete W-9 Only exception at Approval Tracker row {ar}."
    def hrc14(o):
        p, ok, d = ok_applied(o, "PR-001", "W-9 Only", "Blocked - Missing Documents")
        c = comp_vals(o, "PR-001")
        ok = ok and c["w9"] == "Missing" and c["coi"] == "Approved"
        return ok, "W-9 Only waives only missing W-9: Final Approved Exception; W-9 remains Missing; COI remains Approved; Overall Documents Accepted by Exception", d + f"; w9={c['w9']}; coi={c['coi']}"
    run("HR-14", "W-9 Only with missing W-9 -> applies only to W-9", hr14, hrc14, "PR M4,N4,O4,Y4,Q4,AB4; Checklist M4,R4; AP J4; DR W-9 row")

    def hr15(wb):
        rw = archive_doc(wb, "SC-001", "W-9"); rc = expire_sc001_coi(wb)
        ar = set_approval(wb, "PR-001", scope="W-9 Only")
        return f"Archive SC-001 W-9 (row {rw}) and expire SC-001 COI (row {rc}); complete W-9 Only exception at Approval Tracker row {ar}."
    def hrc15(o):
        p, c, ok, d = ok_partial(o, "PR-001", "W-9 Only", "Blocked - Missing Documents")
        ok = ok and c["w9"] == "Missing" and c["coi"] == "Expired"
        return ok, "W-9 Only leaves expired COI blocking: Final Blocked - Missing Documents; Y Authorized - Other Blockers Remain (W-9 Only); Overall Documents Still Blocked", d
    run("HR-15", "W-9 Only with missing W-9 and expired COI -> COI still blocks", hr15, hrc15, "PR O4,Y4,N4,AB4; Checklist M4,R4; AP J4")

    def hr16(wb):
        rc = expire_sc001_coi(wb)
        ar = set_approval(wb, "PR-001", scope="COI Only")
        return f"Expire SC-001 COI (row {rc}); complete COI Only exception at Approval Tracker row {ar}."
    def hrc16(o):
        p, ok, d = ok_applied(o, "PR-001", "COI Only", "Blocked - Expired Documents")
        c = comp_vals(o, "PR-001")
        ok = ok and c["coi"] == "Expired" and c["w9"] == "Approved"
        return ok, "COI Only waives only expired COI: Final Approved Exception; COI remains Expired; W-9 Approved", d + f"; w9={c['w9']}; coi={c['coi']}"
    run("HR-16", "COI Only with expired COI -> applies only to COI", hr16, hrc16, "PR M4,N4,O4,Y4,Q4,AB4; Checklist R4; AP J4; DR COI row")

    def hr17(wb):
        rw = archive_doc(wb, "SC-001", "W-9"); rc = expire_sc001_coi(wb)
        ar = set_approval(wb, "PR-001", scope="COI Only")
        return f"Expire SC-001 COI (row {rc}) and archive W-9 (row {rw}); complete COI Only exception at Approval Tracker row {ar}."
    def hrc17(o):
        p, c, ok, d = ok_partial(o, "PR-001", "COI Only", "Blocked - Missing Documents")
        ok = ok and c["coi"] == "Expired" and c["w9"] == "Missing"
        return ok, "COI Only leaves missing W-9 blocking: Final Blocked - Missing Documents; Y Authorized - Other Blockers Remain (COI Only); Overall Documents Still Blocked", d
    run("HR-17", "COI Only with expired COI and missing W-9 -> W-9 still blocks", hr17, hrc17, "PR O4,Y4,N4,AB4; Checklist M4,R4; AP J4")

    def hr18(wb):
        ri = reject_pr001_invoice(wb)
        ar = set_approval(wb, "PR-001", scope="Invoice Only")
        return f"Set PR-001 Invoice Review Status Rejected (Document Register row {ri}); complete Invoice Only exception at Approval Tracker row {ar}."
    def hrc18(o):
        p, ok, d = ok_applied(o, "PR-001", "Invoice Only", "Blocked - Rejected Documents")
        c = comp_vals(o, "PR-001")
        ok = ok and c["inv"] == "Rejected"
        return ok, "Invoice Only waives only rejected Invoice: Final Approved Exception; Invoice remains Rejected", d + f"; inv={c['inv']}"
    run("HR-18", "Invoice Only with rejected Invoice -> applies only to Invoice", hr18, hrc18, "PR M4,N4,O4,Y4,Q4,AB4; Checklist W4; AP J4; DR Invoice row")

    def hr19(wb):
        ri = reject_pr001_invoice(wb); rl = archive_doc(wb, "SC-001", "Conditional Lien Waiver", "PR-001")
        ar = set_approval(wb, "PR-001", scope="Invoice Only")
        return f"Reject PR-001 Invoice (row {ri}) and archive Conditional Lien Waiver (row {rl}); complete Invoice Only exception at Approval Tracker row {ar}."
    def hrc19(o):
        p, c, ok, d = ok_partial(o, "PR-001", "Invoice Only", "Blocked - Missing Documents")
        ok = ok and c["inv"] == "Rejected" and c["clw"] == "Missing"
        return ok, "Invoice Only leaves missing CLW blocking: Final Blocked - Missing Documents; Y Authorized - Other Blockers Remain (Invoice Only); Overall Documents Still Blocked", d
    run("HR-19", "Invoice Only with rejected Invoice and missing CLW -> CLW still blocks", hr19, hrc19, "PR O4,Y4,N4,AB4; Checklist W4,AB4; AP J4")

    def hr20(wb):
        rl = archive_doc(wb, "SC-001", "Conditional Lien Waiver", "PR-001")
        ar = set_approval(wb, "PR-001", scope="Conditional Lien Waiver Only")
        return f"Archive PR-001 Conditional Lien Waiver (row {rl}); complete Conditional Lien Waiver Only exception at Approval Tracker row {ar}."
    def hrc20(o):
        p, ok, d = ok_applied(o, "PR-001", "Conditional Lien Waiver Only", "Blocked - Missing Documents")
        c = comp_vals(o, "PR-001")
        ok = ok and c["clw"] == "Missing" and c["uclw"] == "Not Required"
        return ok, "CLW Only waives only missing CLW: Final Approved Exception; CLW remains Missing; UCLW Not Required", d + f"; clw={c['clw']}; uclw={c['uclw']}"
    run("HR-20", "Conditional Lien Waiver Only with missing CLW -> applies to CLW", hr20, hrc20, "PR N4,O4,Y4,Q4,AB4; Checklist AB4,AG4; AP J4")

    def hr21(wb):
        rq = require_uclw(wb)
        ar = set_approval(wb, "PR-001", scope="Conditional Lien Waiver Only")
        return f"Set PR-001 Unconditional Lien Waiver Required = Yes (Checklist row {rq}) with no UCLW document; complete Conditional Lien Waiver Only exception at Approval Tracker row {ar}."
    def hrc21(o):
        p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
        ok = (p["final"] == "Blocked - Missing Documents" and p["exc"] == EX_SCOPE_MISMATCH
              and c["clw"] == "Approved" and c["uclw"] == "Missing"
              and p["doc_exc"] == "Not Applied - " + EX_SCOPE_MISMATCH
              and p["overall"] == "Documents Still Blocked")
        return ok, "CLW Only cannot waive missing UCLW: scope mismatch; Final blocked; Overall Documents Still Blocked", f"final={p['final']}; exc={p['exc']}; Y={p['doc_exc']}; AB={p['overall']}; clw={c['clw']}; uclw={c['uclw']}"
    run("HR-21", "Conditional Lien Waiver Only with missing Unconditional LW -> not applied", hr21, hrc21, "Checklist H4,AB4,AG4; PR N4,O4,Y4,AB4; AP J4")

    def hr22(wb):
        rq = require_uclw(wb)
        ar = set_approval(wb, "PR-001", scope="Unconditional Lien Waiver Only")
        return f"Set PR-001 Unconditional Lien Waiver Required = Yes (Checklist row {rq}) with no UCLW document; complete Unconditional Lien Waiver Only exception at Approval Tracker row {ar}."
    def hrc22(o):
        p, ok, d = ok_applied(o, "PR-001", "Unconditional Lien Waiver Only", "Blocked - Missing Documents")
        c = comp_vals(o, "PR-001")
        ok = ok and c["uclw"] == "Missing" and c["clw"] == "Approved"
        return ok, "UCLW Only waives only missing UCLW: Final Approved Exception; UCLW remains Missing", d + f"; clw={c['clw']}; uclw={c['uclw']}"
    run("HR-22", "Unconditional Lien Waiver Only with missing UCLW -> applies to UCLW", hr22, hrc22, "Checklist H4,AB4,AG4; PR N4,O4,Y4,Q4,AB4; AP J4")

    # HR-23: every document-specific scope with no matching blocker
    def make_no_match(scope, blocker):
        def mutate(wb):
            if blocker == "invoice_rejected":
                r = reject_pr001_invoice(wb); desc = f"PR-001 Invoice Rejected (row {r})"
                exp_final = "Blocked - Rejected Documents"
            else:
                r = archive_doc(wb, "SC-001", "W-9"); desc = f"SC-001 W-9 Archived (row {r})"
                exp_final = "Blocked - Missing Documents"
            ar = set_approval(wb, "PR-001", scope=scope)
            return f"{desc}; no matching blocker for {scope}; complete {scope} exception at Approval Tracker row {ar}."
        def check(o):
            p = pr_vals(o, "PR-001")
            exp_final = "Blocked - Rejected Documents" if blocker == "invoice_rejected" else "Blocked - Missing Documents"
            ok = (p["exc"] == EX_SCOPE_MISMATCH and p["final"] == exp_final
                  and p["doc_exc"] == "Not Applied - " + EX_SCOPE_MISMATCH and p["overall"] == "Documents Still Blocked")
            return ok, f"Scope does not match a blocker: {EX_SCOPE_MISMATCH}; Final {exp_final}; Overall Documents Still Blocked", f"final={p['final']}; exc={p['exc']}; Y={p['doc_exc']}; AB={p['overall']}"
        return mutate, check
    for tid, label, scope, blocker in [
        ("HR-23A", "W-9 Only", "W-9 Only", "invoice_rejected"),
        ("HR-23B", "COI Only", "COI Only", "invoice_rejected"),
        ("HR-23C", "Invoice Only", "Invoice Only", "w9_missing"),
        ("HR-23D", "Conditional Lien Waiver Only", "Conditional Lien Waiver Only", "invoice_rejected"),
        ("HR-23E", "Unconditional Lien Waiver Only", "Unconditional Lien Waiver Only", "invoice_rejected")]:
        mut, chk = make_no_match(scope, blocker)
        run(tid, f"{label} with no matching blocker -> not applied", mut, chk, "PR N4,O4,Y4,AB4; AP J4; DR blocker row")

    # HR-24: every document-specific scope with a matching blocker and an unrelated blocker
    def make_unrelated(scope, setup):
        def mutate(wb):
            desc = setup(wb)
            ar = set_approval(wb, "PR-001", scope=scope)
            return f"{desc}; complete {scope} exception at Approval Tracker row {ar}; unrelated blocker remains."
        def check(o):
            p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
            ok = (p["exc"] == EX_VALID and p["final"].startswith("Blocked")
                  and p["doc_exc"] == f"Authorized - Other Blockers Remain ({scope})"
                  and p["overall"] == "Documents Still Blocked")
            extra = ""
            if scope == "W-9 Only": extra_ok = c["w9"] == "Missing" and c["coi"] == "Expired"
            elif scope == "COI Only": extra_ok = c["coi"] == "Expired" and c["w9"] == "Missing"
            elif scope == "Invoice Only": extra_ok = c["inv"] == "Rejected" and c["clw"] == "Missing"
            elif scope == "Conditional Lien Waiver Only": extra_ok = c["clw"] == "Missing" and c["uclw"] == "Missing"
            else: extra_ok = c["uclw"] == "Missing" and c["inv"] == "Rejected"
            ok = ok and extra_ok
            return ok, f"{scope} waives only its blocker; unrelated blocker remains: Final blocked; Y Authorized - Other Blockers Remain ({scope}); Overall Documents Still Blocked", f"final={p['final']}; N={p['exc']}; Y={p['doc_exc']}; AB={p['overall']}; w9={c['w9']}; coi={c['coi']}; inv={c['inv']}; clw={c['clw']}; uclw={c['uclw']}"
        return mutate, check

    def setup_w9(wb):
        rw = archive_doc(wb, "SC-001", "W-9"); rc = expire_sc001_coi(wb)
        return f"SC-001 W-9 Archived (row {rw}) and COI Expired (row {rc})"
    def setup_coi(wb):
        rc = expire_sc001_coi(wb); rw = archive_doc(wb, "SC-001", "W-9")
        return f"SC-001 COI Expired (row {rc}) and W-9 Archived (row {rw})"
    def setup_inv(wb):
        ri = reject_pr001_invoice(wb); rl = archive_doc(wb, "SC-001", "Conditional Lien Waiver", "PR-001")
        return f"PR-001 Invoice Rejected (row {ri}) and CLW Archived (row {rl})"
    def setup_clw(wb):
        rq = require_uclw(wb); rl = archive_doc(wb, "SC-001", "Conditional Lien Waiver", "PR-001")
        return f"PR-001 CLW Archived (row {rl}) and UCLW Required set Yes (Checklist row {rq}) with no UCLW"
    def setup_uclw(wb):
        rq = require_uclw(wb); ri = reject_pr001_invoice(wb)
        return f"PR-001 UCLW Required set Yes (Checklist row {rq}) with no UCLW and Invoice Rejected (row {ri})"

    for tid, label, scope, setup in [
        ("HR-24A", "W-9 Only", "W-9 Only", setup_w9),
        ("HR-24B", "COI Only", "COI Only", setup_coi),
        ("HR-24C", "Invoice Only", "Invoice Only", setup_inv),
        ("HR-24D", "Conditional Lien Waiver Only", "Conditional Lien Waiver Only", setup_clw),
        ("HR-24E", "Unconditional Lien Waiver Only", "Unconditional Lien Waiver Only", setup_uclw)]:
        mut, chk = make_unrelated(scope, setup)
        run(tid, f"{label} with matching blocker plus unrelated blocker -> unrelated still blocks", mut, chk, "PR N4,O4,Y4,AB4; Checklist results; AP J4")

    def hr25(wb):
        rw = archive_doc(wb, "SC-001", "W-9"); rc = expire_sc001_coi(wb); ri = reject_pr001_invoice(wb)
        ar = set_approval(wb, "PR-001", scope="Invoice Only")
        return f"Three blockers: W-9 Archived (row {rw}), COI Expired (row {rc}), Invoice Rejected (row {ri}); complete Invoice Only exception at Approval Tracker row {ar}."
    def hrc25(o):
        p, c, ok, d = ok_partial(o, "PR-001", "Invoice Only", "Blocked - Missing Documents")
        ok = ok and c["w9"] == "Missing" and c["coi"] == "Expired" and c["inv"] == "Rejected"
        return ok, "Only Invoice waived; W-9 Missing and COI Expired remain visible and blocking; Overall Documents Still Blocked", d
    run("HR-25", "Three simultaneous blockers with one document-specific exception", hr25, hrc25, "Checklist M4,R4,W4,AH4,AI4; PR N4,O4,Y4,AB4; AP J4")

    def hr26(wb):
        rw = archive_doc(wb, "SC-001", "W-9"); rc = expire_sc001_coi(wb); ri = reject_pr001_invoice(wb)
        ar = set_approval(wb, "PR-001", scope="Full Request Override - All Documents")
        return f"Three blockers: W-9 Archived (row {rw}), COI Expired (row {rc}), Invoice Rejected (row {ri}); complete Full Request Override - All Documents at Approval Tracker row {ar}."
    def hrc26(o):
        p, ok, d = ok_applied(o, "PR-001", "Full Request Override - All Documents", "Blocked - Missing Documents")
        c = comp_vals(o, "PR-001")
        ok = ok and p["fin"] == "OK" and p["dq"] == "OK" and c["w9"] == "Missing" and c["coi"] == "Expired" and c["inv"] == "Rejected" and "full request override bypasses all five document requirements" in (p["twarn"] or "").lower()
        return ok, "Full override waives all five document requirements with explicit warning; original compliance stays Blocked - Missing Documents; Overall Documents Accepted by Exception; financial/data quality OK", d + f"; w9={c['w9']}; coi={c['coi']}; inv={c['inv']}; T={p['twarn']}"
    run("HR-26", "Three simultaneous blockers with Full Request Override", hr26, hrc26, "PR M4,N4,O4,Y4,Q4,T4,Z4,AA4,AB4; Checklist M4,R4,W4,AH4; AP J4")

    def hr27(wb):
        doc = wb["Document Register"]; r = g["first_blank_doc"](doc)
        add_doc(doc, r, "DOC-HR27", "SC-001", "PR-001", "Invoice", "INV-HR27", TODAY, None)
        ar = set_approval(wb, "PR-001", scope="Full Request Override - All Documents")
        return f"Add duplicate Active PR-001 Invoice at Document Register row {r}; complete Full Request Override at Approval Tracker row {ar}."
    def hrc27(o):
        p = pr_vals(o, "PR-001"); c = comp_vals(o, "PR-001")
        ok = (p["final"] == "Blocked - Ambiguous Records" and p["final"] != "Approved Exception"
              and p["doc_exc"] == "Not Applied - Data Quality or Duplicate ID"
              and p["dq"] == "OK" and p["overall"] == "Data Quality Failure" and c["inv"] == "Ambiguous")
        return ok, "Full override cannot bypass ambiguous records: Final stays Blocked - Ambiguous Records; Overall Data Quality Failure", f"final={p['final']}; Y={p['doc_exc']}; AB={p['overall']}; inv={c['inv']}"
    run("HR-27", "Full Request Override with ambiguous document record -> blocked", hr27, hrc27, "DR new Invoice row; PR M4,N4,O4,Y4,AB4; Checklist W4")

    def hr28(wb):
        reject_pr001_invoice(wb)
        ar = set_approval(wb, "PR-001", scope="Full Request Override - All Documents")
        pr = wb["Payment Requests"]; r = first_blank(pr, 1, 4, 203)
        add_pr(pr, r, "PR-001", "SC-001", "Project A - Office Tower", 1000)
        return f"PR-001 invoice Rejected with Full Request Override (Approval Tracker row {ar}); add duplicate Payment Request ID PR-001 at row {r}."
    def hrc28(o):
        p = pr_vals(o, "PR-001")
        ok = (p["final"] != "Approved Exception" and p["final"].startswith("Blocked")
              and p["dq"] == "Duplicate Request ID" and p["overall"] == "Data Quality Failure"
              and p["doc_exc"] == "Not Applied - " + EX_NOT_FOUND and p["exc"] == EX_NOT_FOUND)
        return ok, "Full override never bypasses duplicate Request ID: Final blocked; Overall Data Quality Failure", f"final={p['final']}; exc={p['exc']}; Y={p['doc_exc']}; AA={p['dq']}; AB={p['overall']}"
    run("HR-28", "Full Request Override with duplicate Request ID -> blocked", hr28, hrc28, "PR rows 4 and 22, N4,O4,Y4,AA4,AB4; AP J4")

    def hr29(wb):
        reject_pr001_invoice(wb)
        pr = wb["Payment Requests"]; pr.cell(g["pr_row"](pr, "PR-001"), 2).value = "SC-999"
        ar = set_approval(wb, "PR-001", scope="Full Request Override - All Documents")
        return f"PR-001 invoice Rejected; Subcontractor ID changed to unknown SC-999; Full Request Override at Approval Tracker row {ar}."
    def hrc29(o):
        p = pr_vals(o, "PR-001")
        ok = (p["final"] != "Approved Exception" and p["final"].startswith("Blocked")
              and p["dq"] == "Subcontractor ID not found or missing" and p["overall"] == "Data Quality Failure"
              and (p["doc_exc"] or "").startswith("Not Applied"))
        return ok, "Full override never bypasses unknown Subcontractor ID: Final blocked; Overall Data Quality Failure", f"final={p['final']}; Y={p['doc_exc']}; AA={p['dq']}; AB={p['overall']}; U={p['uwarn']}"
    run("HR-29", "Full Request Override with unknown Subcontractor ID -> blocked", hr29, hrc29, "PR B4,N4,O4,Y4,AA4,AB4; AP J4")

    def hr30(wb):
        reject_pr001_invoice(wb)
        pr = wb["Payment Requests"]; pr.cell(g["pr_row"](pr, "PR-001"), 7).value = 50000
        ar = set_approval(wb, "PR-001", scope="Full Request Override - All Documents")
        return f"PR-001 invoice Rejected with Full Request Override (row {ar}); Approved Amount set to 50000 above Requested Amount 45000."
    def hrc30(o):
        p = pr_vals(o, "PR-001")
        ok = (p["final"] == "Approved Exception" and p["doc_exc"] == "Applied - Full Request Override - All Documents"
              and p["fin"] == "Financial Failure - Approved amount exceeds requested amount"
              and p["overall"] == "Financial Validation Failure"
              and "Approved amount exceeds requested amount" in (p["uwarn"] or ""))
        return ok, "Full override applies to documents only; Financial Validation Failure remains visible in Z and Overall; warning stays", f"final={p['final']}; Y={p['doc_exc']}; Z={p['fin']}; AB={p['overall']}; U={p['uwarn']}"
    run("HR-30", "Full Request Override with financial validation failure -> failure preserved", hr30, hrc30, "PR G4,O4,Y4,U4,Z4,AB4; AP J4")
