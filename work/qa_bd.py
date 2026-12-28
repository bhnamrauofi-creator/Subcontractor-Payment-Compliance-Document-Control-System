"""BD-01..BD-07: capacity and boundary tests (not a full-load test)."""


def register(g):
    run = g["run"]; pr_vals = g["pr_vals"]; app_vals = g["app_vals"]; comp_vals = g["comp_vals"]
    sub_vals = g["sub_vals"]; dash_val = g["dash_val"]; pr_row = g["pr_row"]; find_row = g["find_row"]
    first_blank = g["first_blank"]; first_blank_doc = g["first_blank_doc"]; active_rows = g["active_rows"]
    add_sub = g["add_sub"]; add_pr = g["add_pr"]; add_full_scenario = g["add_full_scenario"]
    set_approval = g["set_approval"]; TODAY = g["TODAY"]; datetime = g["datetime"]
    EX_NOT_FOUND = g["EX_NOT_FOUND"]

    def add_followup(wb, r, fid, sid, pid, item):
        ws = wb["Follow-ups"]
        ws.cell(r, 1).value = fid; ws.cell(r, 2).value = sid; ws.cell(r, 3).value = pid
        ws.cell(r, 4).value = item; ws.cell(r, 5).value = TODAY
        ws.cell(r, 6).value = TODAY + datetime.timedelta(days=10); ws.cell(r, 7).value = "Open"
        ws.cell(r, 9).value = "Boundary test follow-up"

    def add_audit(wb, r, aid, pid, action):
        ws = wb["Audit Log"]
        ws.cell(r, 1).value = aid; ws.cell(r, 2).value = TODAY; ws.cell(r, 3).value = pid
        ws.cell(r, 4).value = "Payment Request"; ws.cell(r, 5).value = "Submitted"
        ws.cell(r, 6).value = action; ws.cell(r, 7).value = "Test User"
        ws.cell(r, 8).value = "Boundary test audit entry"; ws.cell(r, 9).value = pid
        ws.cell(r, 10).value = "Approval Decision"; ws.cell(r, 11).value = "Test User"
        ws.cell(r, 12).value = "Test Approver (typed)"; ws.cell(r, 13).value = "AP-TEST"

    def work_ex_app(wb, r, aid, pid):
        ap = wb["Approval Tracker"]
        ap.cell(r, 1).value = aid; ap.cell(r, 2).value = pid; ap.cell(r, 4).value = "J. Miller"
        ap.cell(r, 5).value = "Approved"; ap.cell(r, 6).value = TODAY; ap.cell(r, 7).value = "J. Miller"

    def hr_blocker_ok(o, pid, final, overall, extra=""):
        p = pr_vals(o, pid)
        ok = p["final"] == final and p["overall"] == overall and p["fin"] == "OK" and p["dq"] == "OK"
        return p, ok, f"final={p['final']}; Y={p['doc_exc']}; Z={p['fin']}; AA={p['dq']}; AB={p['overall']}; U={p['uwarn']}" + extra

    def bd01(wb):
        doc = wb["Document Register"]; d0 = first_blank_doc(doc)
        add_full_scenario(wb, 22, 22, (d0, d0 + 1, d0 + 2, d0 + 3), "SC-013", "PR-019", approval_row=22)
        fu = wb["Follow-ups"]; fr = first_blank(fu, 1, 4, 203); add_followup(wb, fr, "FU-019", "SC-013", "PR-019", "Boundary first-row test item")
        au = wb["Audit Log"]; ar = first_blank(au, 1, 4, 503); add_audit(wb, ar, "AU-011", "PR-019", "Approval Decision")
        return f"Add SC-013/PR-019 at first blank rows 22, documents at first blank Document Register rows {d0}-{d0+3}, approval row 22, follow-up row {fr}, audit row {ar}."
    def bdc01(o):
        p = pr_vals(o, "PR-019"); s = sub_vals(o, "SC-013"); c = comp_vals(o, "PR-019"); a = app_vals(o, "PR-019")
        fu = o["Follow-ups"]; fr = find_row(fu, 1, "FU-019")
        ar = find_row(o["Audit Log"], 1, "AU-011")
        ok = (p["final"] == "Eligible for Approval" and p["overall"] == "Documents Compliant"
              and s["w9"] == "Approved" and s["ins"] == "Approved" and c["overall"] == "Eligible for Approval"
              and a["interp"] == "Payment approved (ordinary) - documents must still comply"
              and fu.cell(fr, 8).value == "No" and fu.cell(fr, 1).value == "FU-019"
              and o["Audit Log"].cell(ar, 9).value == "PR-019"
              and dash_val(o, "Total Subcontractors") == 13 and dash_val(o, "Total Payment Requests") == 19
              and dash_val(o, "Eligible Payment Requests") == 6)
        return ok, f"First blank rows work: PR-019 Eligible, checklist row 22, follow-up row {fr} overdue No, audit row {ar} stored, Dashboard 13/19/6", f"PR {p['final']}/{p['overall']}; SC-013 {s['w9']}/{s['ins']}; checklist {c['overall']}; AP interp={a['interp']}; FU{fr}={fu.cell(fr,8).value}; audit row {ar}={o['Audit Log'].cell(ar,9).value}; dashboard 13/19/6"
    run("BD-01", "First available data row on each sheet", bd01, bdc01, "Sub row22; PR row22; Checklist row22; Approval row22; DR first blank rows; Follow-ups first blank; Audit first blank")

    def bd02(wb):
        add_full_scenario(wb, 103, 103, (503, 504, 505, 506), "SC-103", "PR-103", approval_row=103)
        add_followup(wb, 103, "FU-103", "SC-103", "PR-103", "Boundary middle-row test item")
        add_audit(wb, 253, "AU-253", "PR-103", "Approval Decision")
        return "Add SC-103/PR-103 at row 103, documents at Document Register rows 503-506, approval row 103, follow-up row 103, audit row 253."
    def bdc02(o):
        p = pr_vals(o, "PR-103"); c = comp_vals(o, "PR-103"); a = app_vals(o, "PR-103")
        ok = (p["final"] == "Eligible for Approval" and p["overall"] == "Documents Compliant"
              and c["overall"] == "Eligible for Approval" and c["inv"] == "Approved"
              and a["interp"] == "Payment approved (ordinary) - documents must still comply"
              and o["Follow-ups"].cell(103, 8).value == "No" and o["Follow-ups"].cell(103, 1).value == "FU-103"
              and o["Audit Log"].cell(253, 9).value == "PR-103"
              and dash_val(o, "Total Subcontractors") == 13 and dash_val(o, "Total Payment Requests") == 19
              and dash_val(o, "Eligible Payment Requests") == 6)
        return ok, "Middle rows work: PR-103 Eligible, checklist row 103, documents rows 503-506, approval/follow-up row 103, audit row 253, Dashboard 13/19/6", f"PR {p['final']}; checklist {c['overall']}; inv={c['inv']}; AP interp={a['interp']}; FU103={o['Follow-ups'].cell(103,8).value}; audit253={o['Audit Log'].cell(253,9).value}"
    run("BD-02", "Middle of each capacity range (rows 103/503/253)", bd02, bdc02, "Sub row103; PR row103; Checklist row103; Approval row103; DR rows503-506; Follow-ups row103; Audit row253")

    def bd03(wb):
        add_full_scenario(wb, 203, 203, (1000, 1002, 1001, 1003), "SC-200", "PR-200", approval_row=203)
        add_followup(wb, 203, "FU-200", "SC-200", "PR-200", "Boundary last-row test item")
        add_audit(wb, 503, "AU-503", "PR-200", "Approval Decision")
        return "Add SC-200/PR-200 at last row 203, documents at Document Register rows 1000-1003, approval row 203, follow-up row 203, audit row 503."
    def bdc03(o):
        p = pr_vals(o, "PR-200"); c = comp_vals(o, "PR-200"); a = app_vals(o, "PR-200")
        ok = (p["final"] == "Eligible for Approval" and p["overall"] == "Documents Compliant"
              and c["overall"] == "Eligible for Approval" and a["interp"] == "Payment approved (ordinary) - documents must still comply"
              and o["Follow-ups"].cell(203, 8).value == "No" and o["Follow-ups"].cell(203, 1).value == "FU-200"
              and o["Audit Log"].cell(503, 9).value == "PR-200"
              and o["Document Register"].cell(1003, 5).value == "W9-PR-200"
              and dash_val(o, "Total Subcontractors") == 13 and dash_val(o, "Total Payment Requests") == 19
              and dash_val(o, "Eligible Payment Requests") == 6)
        return ok, "Last capacity rows work: PR-200/checklist row 203 Eligible, document at row 1003 used, approval/follow-up row 203, audit row 503, Dashboard 13/19/6", f"PR {p['final']}; checklist {c['overall']}; DR1003 ref={o['Document Register'].cell(1003,5).value}; FU203={o['Follow-ups'].cell(203,8).value}; audit503={o['Audit Log'].cell(503,9).value}"
    run("BD-03", "Last supported row on each sheet (203/1003/503)", bd03, bdc03, "Sub row203; PR row203; Checklist row203; Approval row203; DR rows1000-1003; Follow-ups row203; Audit row503")

    def bd04(wb):
        add_full_scenario(wb, 16, 22, (1000, 1003, 1001, 1002), "SC-013", "PR-019")
        return "Add SC-013 row 16 and PR-019 row 22; place PR-019 Invoice at final Document Register row 1003 (CLW 1000, COI 1001, W-9 1002)."
    def bdc04(o):
        p = pr_vals(o, "PR-019"); c = comp_vals(o, "PR-019")
        cl = o["Compliance Checklist"]; r = find_row(cl, 2, "PR-019"); inv_id = cl.cell(r, 20).value
        ok = (p["final"] == "Eligible for Approval" and p["overall"] == "Documents Compliant"
              and c["inv"] == "Approved" and inv_id == "DOC-PR-019-INV" and p["dq"] == "OK"
              and o["Document Register"].cell(1003, 1).value == "DOC-PR-019-INV"
              and dash_val(o, "Eligible Payment Requests") == 6)
        return ok, "Invoice at final Document Register row 1003 is matched and counted; PR-019 Eligible; Overall Documents Compliant", f"final={p['final']}; AB={p['overall']}; inv={c['inv']}; Invoice Document ID={inv_id}; DR1003={o['Document Register'].cell(1003,1).value}"
    run("BD-04", "Document record at final Document Register row 1003 linked to new request", bd04, bdc04, "DR row1003; Checklist row22 col20; PR row22 O22,AB22; Dashboard eligible metric")

    def bd05(wb):
        add_sub(wb["Subcontractors"], 202, "SC-201", "Boundary Duplicate Sub", "Project A - Office Tower", 50000)
        pr = wb["Payment Requests"]
        add_pr(pr, 202, "PR-201", "SC-201", "Project A - Office Tower", 1000)
        add_pr(pr, 203, "PR-201", "SC-201", "Project A - Office Tower", 1000)
        for r, aid in ((202, "AP-202"), (203, "AP-203")):
            a = wb["Approval Tracker"]
            a.cell(r, 1).value = aid; a.cell(r, 2).value = "PR-201"; a.cell(r, 4).value = "S. Patel"
            a.cell(r, 5).value = "Approved Exception"; a.cell(r, 6).value = TODAY; a.cell(r, 7).value = "S. Patel"
            a.cell(r, 8).value = "Yes"; a.cell(r, 9).value = "Boundary duplicate test"; a.cell(r, 10).value = "Full Request Override - All Documents"
            a.cell(r, 11).value = "S. Patel (Compliance Manager)"; a.cell(r, 12).value = TODAY
        return "Add SC-201 row 202, duplicate PR-201 at Payment Requests rows 202 and 203, and duplicate complete Full Override approval rows 202 and 203."
    def bdc05(o):
        pr = o["Payment Requests"]; ap = o["Approval Tracker"]
        rows = []
        for r in (202, 203):
            rows.append((r, pr.cell(r, 1).value, pr.cell(r, 14).value, pr.cell(r, 15).value, pr.cell(r, 25).value, pr.cell(r, 27).value, pr.cell(r, 28).value))
        ok = all(v[1] == "PR-201" and v[2] in (EX_NOT_FOUND, "Review - Multiple Approval Records")
                 and v[3] != "Approved Exception" and v[3].startswith("Blocked")
                 and v[4] == "Not Applied - " + v[2] and v[5] == "Duplicate Request ID" and v[6] == "Data Quality Failure" for v in rows)
        ok = ok and "Multiple approval records" in (ap.cell(202, 20).value or "") and "Multiple approval records" in (ap.cell(203, 20).value or "")
        ok = ok and dash_val(o, "Data Quality Failures") == 4
        return ok, "Duplicate IDs and duplicate approval rows at rows 202-203 are detected: both PR rows Data Quality Failure, exception not applied (multiple approval records / duplicate ID), approval interpretation shows conflict, Dashboard Data Quality Failures 4", f"rows={rows}; AP T202={ap.cell(202,20).value}; AP T203={ap.cell(203,20).value}; DQ failures={dash_val(o, 'Data Quality Failures')}"
    run("BD-05", "Duplicate IDs and duplicate approvals near capacity boundary (rows 202-203)", bd05, bdc05, "PR A202:A203,N,O,Y,AA,AB; AP rows202-203 T; Dashboard Data Quality Failures")

    def bd06(wb):
        add_full_scenario(wb, 203, 203, (1000, 1001, 1002, 1003), "SC-200", "PR-200", approval_row=203)
        doc = wb["Document Register"]; rc = active_rows(doc, "SC-200", "Certificate of Insurance")[0]
        doc.cell(rc, 9).value = "Archived"
        ar = set_approval(wb, "PR-200", scope="COI Only")
        return f"Add SC-200/PR-200 at row 203 with documents rows 1000-1003, archive SC-200 COI row {rc}, then complete COI Only exception at Approval Tracker row {ar}."
    def bdc06(o):
        p = pr_vals(o, "PR-200"); c = comp_vals(o, "PR-200")
        ok = (p["doc"] == "Blocked - Missing Documents" and p["final"] == "Approved Exception"
              and p["exc"] == "Exception Approved - Human Override" and p["scope"] == "COI Only"
              and p["doc_exc"] == "Applied - COI Only" and p["overall"] == "Documents Accepted by Exception"
              and c["overall"] == "Blocked - Missing Documents" and c["coi"] == "Missing"
              and dash_val(o, "Payment Requests Approved by Exception") == 1
              and dash_val(o, "Document Exceptions Applied (Document-Level)") == 1
              and dash_val(o, "Overall - Documents Still Blocked") == 11)
        return ok, "Exception at last row 203 works: Final Approved Exception, Y Applied - COI Only, Overall Documents Accepted by Exception; original compliance blocked; Dashboard exception 1, doc-level 1, overall blocked 11", f"final={p['final']}; doc={p['doc']}; Y={p['doc_exc']}; AB={p['overall']}; checklist={c['overall']}; coi={c['coi']}"
    run("BD-06", "Valid exception on request at last capacity row 203", bd06, bdc06, "PR row203 M,N,O,Y,AB; Checklist row203; AP row203 E/P/Q; DR row1002 archived; Dashboard metrics")

    def bd07(wb):
        add_sub(wb["Subcontractors"], 203, "SC-200", "Boundary Last Sub", "Project A - Office Tower", 50000)
        add_pr(wb["Payment Requests"], 203, "PR-200", "SC-200", "Project A - Office Tower", 10000, status="Approved", approved=10000)
        work_ex_app(wb, 203, "AP-200", "PR-200")
        add_followup(wb, 203, "FU-200", "SC-200", "PR-200", "Boundary no-document test")
        add_audit(wb, 503, "AU-503", "PR-200", "Approval Decision")
        return "Add SC-200/PR-200 at row 203 without documents; ordinary Approved at Approval row 203 (no exception); follow-up row 203; audit row 503."
    def bdc07(o):
        p = pr_vals(o, "PR-200"); a = app_vals(o, "PR-200"); c = comp_vals(o, "PR-200")
        ok = (p["final"] == "Blocked - Missing Documents" and p["overall"] == "Documents Still Blocked"
              and p["fin"] == "OK" and p["dq"] == "OK" and c["overall"] == "Blocked - Missing Documents"
              and a["interp"] == "Payment approved (ordinary) but documents blocked - approval does not override compliance"
              and ("review required" in (p["twarn"] or "").lower() or "approval does not override compliance" in (p["twarn"] or "").lower())
              and o["Follow-ups"].cell(203, 8).value == "No" and o["Audit Log"].cell(503, 9).value == "PR-200"
              and dash_val(o, "Blocked Payment Requests") == 14 and dash_val(o, "Overall - Documents Still Blocked") == 12
              and dash_val(o, "Payment Requests Approved by Exception") == 0)
        return ok, "Ordinary approval at row 203 does not override missing documents: Final blocked, Overall Documents Still Blocked, interpretation warns, follow-up/audit last rows work, Dashboard blocked 14 / overall blocked 12 / exception 0", f"final={p['final']}; AB={p['overall']}; interp={a['interp']}; T={p['twarn']}; FU203={o['Follow-ups'].cell(203,8).value}; audit503={o['Audit Log'].cell(503,9).value}"
    run("BD-07", "Ordinary approval at last row 203 does not override missing documents", bd07, bdc07, "Sub row203; PR row203 O,AB,T,Z,AA; AP row203 T; Follow-ups row203 H; Audit row503; Dashboard metrics")
