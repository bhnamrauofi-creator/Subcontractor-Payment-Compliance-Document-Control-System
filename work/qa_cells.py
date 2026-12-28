"""Relevant cell-reference labels for the original T/EX tests (new HR/BD tests pass cells explicitly)."""


def default_cells(tid):
    if tid.startswith("T"):
        if tid in ("T10a", "T10b"):
            return "PR M4,N4,O4; Settings B20; Checklist R4"
        if tid in ("T16a", "T16b"):
            return "PR M4,N4,O4,U4; AP E4,G4,H4,I4,J4,K4,L4,P4,R4; Checklist AH4"
        if tid == "T17":
            return "PR rows 22: M,N,O; Checklist row 22 AH"
        if tid == "T18":
            return "PR L4; SC-001 N; Dashboard Total Paid"
        if tid == "T19":
            return "PR L5,U5"
        if tid == "T20":
            return "PR K4,L4,U4; Dashboard amounts; SC-001 L,M"
        if tid == "T21":
            return "Dashboard amount metrics; SC-001 L,M,N,O; PR rows 4-21"
        if tid == "T22":
            return "PR L4,U4"
        if tid == "T23":
            return "Subcontractors O4,P4"
        if tid == "T24":
            return "Subcontractors row16 H,I,O,P"
        if tid == "T25":
            return "PR row22 M,O; Checklist row22 B,AH"
        if tid == "T26":
            return "PR row22 O; SC-013 row16 H,I; DR row1003; Dashboard B6:B8"
        if tid == "T27":
            return "PR row203; Checklist row203; SC-200 row203; DR rows1000-1003; AP row203; Dashboard B6:B8"
        if tid == "T28":
            return "PR row4 O; DR Invoice row; Dashboard B8:B10,B25"
        if tid == "T29":
            return "PR-006 L,U; Dashboard B15:B18; Payment Status Summary"
        if tid == "T30":
            return "Dashboard B6:B8,B21; chart XML ranges"
        return "PR M4,N4,O4,U4; Checklist AH4" + ("; Settings B20" if "10" in tid else "")
    if tid.startswith("EX-"):
        num = int(tid.split("-")[1])
        if num == 18:
            return "PR N4,O4,Y4,AB4; AP P4; Dashboard B8:B10"
        if num == 20:
            return "PR row20 N,O,Y,AB; Checklist row20 W; AP row20 P"
        if num == 21:
            return "PR row18 N,O,Y,AB; Checklist row18 R; AP row18 P"
        if num == 22:
            return "PR row19 M,N,O,Y,AB,T; AP row19 P,R,T; Dashboard B8:B10"
        if num == 23:
            return "PR row20 N,O,Y,AB; AP row20 P"
        if num == 24:
            return "PR rows 4 and 22 N,O,U,AA,AB; AP P4"
        if num == 25:
            return "PR B4,U4,N4,O4,Y4,AA4,AB4"
        if num == 14:
            return "PR N4,O4,T4,Y4,AB4; AP P4,R4"
        if num == 15:
            return "PR G4,O4,U4,Z4,AB4"
        if num == 16:
            return "PR H4,L4,U4,Z4,AB4"
        if num == 17:
            return "PR M4,O4,Y4,AB4; Checklist AH4,W4"
        if num == 19:
            return "PR N4,O4,T4,Y4,AB4; Dashboard B8:B10; Checklist W4"
        if num in (10, 11, 12, 13):
            return "PR N4,O4,Y4,AB4; Checklist results; AP J4; DR rows"
        if num in (3, 4, 5, 6, 7, 8, 9):
            return "PR N4,O4,T4,Y4,AB4; AP P4,Q4,R4"
        if num in (1, 2):
            return "PR N4,O4,T4,Y4,AB4; AP E4,P4,T4; Dashboard B8:B10"
        return "PR N4,O4,T4,Y4,AB4; AP E4,P4,R4,T4"
    if tid.startswith("HR-") or tid.startswith("BD-"):
        return "See test log cells field"
    return ""
