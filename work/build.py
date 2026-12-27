import openpyxl, datetime
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.chart import BarChart, PieChart, Reference

wb = openpyxl.Workbook()
if "Sheet" in wb.sheetnames: del wb["Sheet"]

NAVY="1F3864"; BLUE="2E5C8A"; LIGHT="DCE6F1"; GREEN="E2EFDA"; RED="FCE4EC"; AMBER="FFF2CC"; WHITE="FFFFFF"
thin=Side(style="thin",color="BFBFBF"); BORDER=Border(left=thin,right=thin,top=thin,bottom=thin)
def style_title(ws,cell,text):
    ws[cell]=text; ws[cell].font=Font(size=14,bold=True,color=NAVY)
def header_row(ws,row,headers):
    for i,h in enumerate(headers):
        c=ws.cell(row=row,column=i+1,value=h); c.font=Font(bold=True,color=WHITE,size=10)
        c.fill=PatternFill("solid",fgColor=BLUE); c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); c.border=BORDER
    ws.row_dimensions[row].height=30
def fill(ws,r,c,v,fmt=None,wrap=False):
    cell=ws.cell(row=r,column=c,value=v); 
    if fmt: cell.number_format=fmt
    if wrap: cell.alignment=Alignment(wrap_text=True,vertical="top")
    cell.border=BORDER; return cell
CUR='$#,##0'; DATEF='mm/dd/yyyy'

# ---- Settings ----
wsS=wb.create_sheet("Settings"); style_title(wsS,"A1","Settings - Editable Lists, Definitions, and Thresholds")
wsS["A2"]="Edit values below. They feed dropdowns and formulas. Do not delete header rows."; wsS["A2"].font=Font(italic=True,size=9,color="595959")
LIST_H=4; LIST_S=5
lists={"Payment Status":["Submitted","Under Review","Approved","Partially Paid","Paid","Rejected","On Hold"],
"Document Type":["Invoice","W-9","Lien Waiver","Certificate of Insurance","Contract","Change Order","Other"],
"Review Status":["Pending","Under Review","Approved","Rejected","Needs Revision"],
"Follow-up Status":["Open","In Progress","Closed","Overdue"],
"Insurance Status":["Active","Expiring Soon","Expired","Missing"],
"W-9 Status":["Received","Missing","Expired","Not Required"],
"Project":["Project A - Office Tower","Project B - Hospital Wing","Project C - School Renovation"],
"Reviewer":["J. Miller","S. Patel","R. Chen","A. Gomez"],
"Required (Y/N)":["Yes","No"],"Compliance Status":["Complete","Incomplete","Expired","Expiring Soon","Not Applicable"]}
cols=["A","B","C","D","E","F","G","H","I","J"]; list_ranges={}; ci=0
for name,vals in lists.items():
    col=cols[ci]; ci+=1
    wsS[f"{col}{LIST_H}"]=name
    for cell in [wsS[f"{col}{LIST_H}"]]:
        cell.font=Font(bold=True,color=WHITE,size=10); cell.fill=PatternFill("solid",fgColor=BLUE); cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); cell.border=BORDER
    for i,v in enumerate(vals):
        wsS[f"{col}{LIST_S+i}"]=v; wsS[f"{col}{LIST_S+i}"].border=BORDER
    list_ranges[name]=f"Settings!${col}${LIST_S}:${col}${LIST_S+len(vals)-1}"
    wsS.column_dimensions[col].width=22
THR=LIST_S+max(len(v) for v in lists.values())+2
wsS[f"A{THR}"]="Warning Thresholds"; wsS[f"A{THR}"].font=Font(bold=True,size=11,color=NAVY)
wsS[f"A{THR+1}"]="Insurance expiring within (days)"; wsS[f"B{THR+1}"]=30
wsS[f"A{THR+2}"]="Document expiring within (days)"; wsS[f"B{THR+2}"]=30
for r in range(THR+1,THR+3):
    wsS[f"A{r}"].border=BORDER; wsS[f"B{r}"].border=BORDER; wsS[f"B{r}"].alignment=Alignment(horizontal="center")
wsS.column_dimensions["A"].width=40
THR_INS=f"Settings!$B${THR+1}"; THR_DOC=f"Settings!$B${THR+2}"
DEF=THR+5
wsS[f"A{DEF}"]="Status Definitions"; wsS[f"A{DEF}"].font=Font(bold=True,size=11,color=NAVY)
defs=[("Submitted","Payment request received; not yet reviewed."),("Under Review","Reviewer is checking documents and amounts."),
("Approved","Request approved; payment may be scheduled."),("Partially Paid","Part of approved amount paid."),
("Paid","Full approved amount paid."),("Rejected","Request rejected; see comments."),("On Hold","Paused pending info."),
("Pending (doc)","Document awaiting human review."),("Approved (doc)","Document accepted by reviewer."),
("Needs Revision","Document requires correction/resubmission.")]
wsS[f"A{DEF+1}"]="Status"; wsS[f"B{DEF+1}"]="Definition"
for c in ("A","B"):
    wsS[f"{c}{DEF+1}"].font=Font(bold=True,color=WHITE); wsS[f"{c}{DEF+1}"].fill=PatternFill("solid",fgColor=BLUE); wsS[f"{c}{DEF+1}"].border=BORDER
for i,(s,d) in enumerate(defs):
    wsS[f"A{DEF+2+i}"]=s; wsS[f"B{DEF+2+i}"]=d
    for c in ("A","B"): wsS[f"{c}{DEF+2+i}"].border=BORDER
wsS.column_dimensions["B"].width=55
CAT=DEF+len(defs)+3
wsS[f"A{CAT}"]="Document Categories"; wsS[f"A{CAT}"].font=Font(bold=True,size=11,color=NAVY)
wsS[f"A{CAT+1}"]="Invoices, W-9 forms, lien waivers, and certificates of insurance require human review. Automated checks flag missing/expired items only; they do not certify legal validity."
wsS[f"A{CAT+1}"].alignment=Alignment(wrap_text=True); wsS.merge_cells(start_row=CAT+1,start_column=1,end_row=CAT+1,end_column=4); wsS.row_dimensions[CAT+1].height=30
DV_PAYMENT=list_ranges["Payment Status"]; DV_DOCTYPE=list_ranges["Document Type"]; DV_REVIEW=list_ranges["Review Status"]
DV_FOLLOWUP=list_ranges["Follow-up Status"]; DV_INSURANCE=list_ranges["Insurance Status"]; DV_W9=list_ranges["W-9 Status"]
DV_PROJECT=list_ranges["Project"]; DV_REVIEWER=list_ranges["Reviewer"]; DV_REQUIRED=list_ranges["Required (Y/N)"]; DV_COMPLIANCE=list_ranges["Compliance Status"]

# ---- Subcontractors ----
wsSub=wb.create_sheet("Subcontractors"); style_title(wsSub,"A1","Subcontractors")
wsSub["A2"]="Master list. Status fields manual; insurance expiration drives automated warnings."; wsSub["A2"].font=Font(italic=True,size=9,color="595959")
SUB_H=3
header_row(wsSub,SUB_H,["Subcontractor ID","Company Name","Contact Name","Email","Phone","Project","Contract Amount","W-9 Status","Insurance Status","Insurance Expiration Date","Notes"])
SUB_S=4
subs=[("SC-001","Apex Electrical LLC","John Smith","john@apexelec.com","555-0101","Project A - Office Tower",125000,"Received","Active",datetime.date(2027,3,15),"Primary electrical"),
("SC-002","Beta Plumbing Inc","Maria Lopez","maria@betaplumb.com","555-0102","Project A - Office Tower",89000,"Received","Expired",datetime.date(2026,12,10),"COI expired"),
("SC-003","Carter HVAC Services","David Carter","david@carterhvac.com","555-0103","Project B - Hospital Wing",105000,"Received","Expiring Soon",datetime.date(2027,1,10),"Renewal pending"),
("SC-004","Delta Concrete Co","Priya Singh","priya@deltaco.com","555-0104","Project B - Hospital Wing",140000,"Missing","Expired",datetime.date(2026,11,30),"W-9 missing"),
("SC-005","Evergreen Roofing LLC","Tom Brown","tom@evergreenroof.com","555-0105","Project C - School Renovation",78000,"Received","Active",datetime.date(2027,6,30),""),
("SC-006","Falcon Drywall Inc","Lisa Wang","lisa@falconwall.com","555-0106","Project C - School Renovation",62000,"Missing","Expiring Soon",datetime.date(2027,1,5),"W-9 missing"),
("SC-007","Granite Masonry Ltd","Ahmed Khan","ahmed@granitemason.com","555-0107","Project A - Office Tower",95000,"Missing","Missing",None,"No COI on file"),
("SC-008","Highline Glass Co","Sara Lee","sara@highlineglass.com","555-0108","Project C - School Renovation",71000,"Received","Active",datetime.date(2027,4,1),"")]
r=SUB_S
for s in subs:
    for c,v in enumerate(s, start=1):
        fmt=CUR if c==7 else (DATEF if c==10 else None)
        fill(wsSub,r,c,v,fmt=fmt,wrap=(c==11))
    r+=1
SUB_L=r-1
for col,rg in (("H",DV_W9),("I",DV_INSURANCE),("F",DV_PROJECT)):
    dv=DataValidation(type="list",formula1=rg,allow_blank=True); wsSub.add_data_validation(dv); dv.add(f"{col}{SUB_S}:{col}{SUB_L+50}")
wsSub.conditional_formatting.add(f"I{SUB_S}:I{SUB_L+50}",CellIsRule(operator="equal",formula=['"Expired"'],fill=PatternFill("solid",bgColor=RED),font=Font(color="9C0006",bold=True)))
wsSub.conditional_formatting.add(f"I{SUB_S}:I{SUB_L+50}",CellIsRule(operator="equal",formula=['"Expiring Soon"'],fill=PatternFill("solid",bgColor=AMBER),font=Font(color="7F6000",bold=True)))
wsSub.conditional_formatting.add(f"J{SUB_S}:J{SUB_L+50}",FormulaRule(formula=[f'AND($J{SUB_S}<>"",$J{SUB_S}<TODAY())'],fill=PatternFill("solid",bgColor=RED)))
wsSub.conditional_formatting.add(f"J{SUB_S}:J{SUB_L+50}",FormulaRule(formula=[f'AND($J{SUB_S}<>"",$J{SUB_S}<=TODAY()+{THR_INS},$J{SUB_S}>=TODAY())'],fill=PatternFill("solid",bgColor=AMBER)))
tab=Table(displayName="tblSubcontractors",ref=f"A{SUB_H}:K{SUB_L}"); tab.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True); wsSub.add_table(tab)
for col,w in zip("ABCDEFGHIJK",[16,24,18,26,12,26,15,12,16,16,28]): wsSub.column_dimensions[col].width=w
wsSub.freeze_panes="C4"

# ---- Payment Requests ----
wsPR=wb.create_sheet("Payment Requests"); style_title(wsPR,"A1","Payment Requests")
wsPR["A2"]="Linked to subcontractors by Subcontractor ID."; wsPR["A2"].font=Font(italic=True,size=9,color="595959")
PR_H=3
header_row(wsPR,PR_H,["Request ID","Subcontractor ID","Project","Billing Period","Invoice Number","Requested Amount","Approved Amount","Paid Amount","Submission Date","Due Date","Payment Status","Outstanding Balance","Notes"])
PR_S=4
prs=[("PR-001","SC-001","Project A - Office Tower","2026-10","INV-1001",45000,45000,45000,datetime.date(2026,10,5),datetime.date(2026,10,20),"Paid",""),
("PR-002","SC-001","Project A - Office Tower","2026-11","INV-1002",32000,30000,0,datetime.date(2026,11,8),datetime.date(2026,11,25),"Under Review","Pending doc review"),
("PR-003","SC-002","Project A - Office Tower","2026-09","INV-2001",28000,28000,28000,datetime.date(2026,9,10),datetime.date(2026,9,30),"Paid",""),
("PR-004","SC-002","Project A - Office Tower","2026-10","INV-2002",19000,0,0,datetime.date(2026,10,15),datetime.date(2026,10,31),"Submitted",""),
("PR-005","SC-003","Project B - Hospital Wing","2026-10","INV-3001",52000,50000,25000,datetime.date(2026,10,20),datetime.date(2026,11,5),"Partially Paid",""),
("PR-006","SC-003","Project B - Hospital Wing","2026-11","INV-3002",41000,41000,0,datetime.date(2026,11,12),datetime.date(2026,11,30),"Approved","Awaiting payment"),
("PR-007","SC-004","Project B - Hospital Wing","2026-09","INV-4001",36000,36000,36000,datetime.date(2026,9,5),datetime.date(2026,9,20),"Paid",""),
("PR-008","SC-004","Project B - Hospital Wing","2026-11","INV-4002",27000,0,0,datetime.date(2026,11,18),datetime.date(2026,12,5),"Submitted","Overdue"),
("PR-009","SC-005","Project C - School Renovation","2026-10","INV-5001",60000,58000,58000,datetime.date(2026,10,1),datetime.date(2026,10,20),"Paid",""),
("PR-010","SC-006","Project C - School Renovation","2026-11","INV-6001",33000,33000,0,datetime.date(2026,11,20),datetime.date(2026,12,10),"Approved","W-9 missing"),
("PR-011","SC-007","Project A - Office Tower","2026-11","INV-7001",22000,0,0,datetime.date(2026,11,25),datetime.date(2026,12,15),"Submitted","No COI"),
("PR-012","SC-008","Project C - School Renovation","2026-12","INV-8001",48000,0,0,datetime.date(2026,12,1),datetime.date(2026,12,31),"Submitted","")]
r=PR_S
for p in prs:
    fill(wsPR,r,1,p[0]); fill(wsPR,r,2,p[1]); fill(wsPR,r,3,p[2]); fill(wsPR,r,4,p[3]); fill(wsPR,r,5,p[4])
    fill(wsPR,r,6,p[5],fmt=CUR); fill(wsPR,r,7,p[6],fmt=CUR); fill(wsPR,r,8,p[7],fmt=CUR)
    fill(wsPR,r,9,p[8],fmt=DATEF); fill(wsPR,r,10,p[9],fmt=DATEF); fill(wsPR,r,11,p[10]); fill(wsPR,r,13,p[11],wrap=True)
    wsPR.cell(row=r,column=12,value=f"=G{r}-H{r}").number_format=CUR; wsPR.cell(row=r,column=12).border=BORDER
    r+=1
PR_L=r-1
for col,rg in (("K",DV_PAYMENT),("C",DV_PROJECT)):
    dv=DataValidation(type="list",formula1=rg,allow_blank=True); wsPR.add_data_validation(dv); dv.add(f"{col}{PR_S}:{col}{PR_L+50}")
wsPR.conditional_formatting.add(f"J{PR_S}:J{PR_L+50}",FormulaRule(formula=[f'AND($J{PR_S}<TODAY(),$H{PR_S}=0)'],fill=PatternFill("solid",bgColor=RED),font=Font(color="9C0006",bold=True)))
wsPR.conditional_formatting.add(f"K{PR_S}:K{PR_L+50}",CellIsRule(operator="equal",formula=['"Paid"'],fill=PatternFill("solid",bgColor=GREEN)))
wsPR.conditional_formatting.add(f"K{PR_S}:K{PR_L+50}",CellIsRule(operator="equal",formula=['"Approved"'],fill=PatternFill("solid",bgColor=LIGHT)))
tab=Table(displayName="tblPaymentRequests",ref=f"A{PR_H}:M{PR_L}"); tab.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True); wsPR.add_table(tab)
for col,w in zip("ABCDEFGHIJKLM",[12,16,26,12,12,15,15,12,14,12,16,16,22]): wsPR.column_dimensions[col].width=w
wsPR.freeze_panes="C4"

# ---- Document Register ----
wsDoc=wb.create_sheet("Document Register"); style_title(wsDoc,"A1","Document Register")
wsDoc["A2"]="All documents. Linked to subcontractor and optional payment request. Human review required."; wsDoc["A2"].font=Font(italic=True,size=9,color="595959")
DOC_H=3
header_row(wsDoc,DOC_H,["Document ID","Subcontractor ID","Related Payment Request","Document Type","Document Reference","Received Date","Expiration Date","Review Status","Reviewer Notes","Human Review Required"])
DOC_S=4
docs=[("DOC-001","SC-001","PR-001","Invoice","INV-1001",datetime.date(2026,10,5),None,"Approved","Matches invoice","Yes"),
("DOC-002","SC-001","","W-9","W9-001",datetime.date(2026,1,10),datetime.date(2027,1,10),"Approved","On file","Yes"),
("DOC-003","SC-001","PR-001","Lien Waiver","LW-001",datetime.date(2026,10,18),None,"Under Review","Pending legal review","Yes"),
("DOC-004","SC-001","","Certificate of Insurance","COI-001",datetime.date(2026,3,1),datetime.date(2027,3,15),"Approved","Valid period","Yes"),
("DOC-005","SC-002","PR-003","Invoice","INV-2001",datetime.date(2026,9,10),None,"Approved","","Yes"),
("DOC-006","SC-002","","W-9","W9-002",datetime.date(2026,2,1),datetime.date(2027,2,1),"Approved","","Yes"),
("DOC-007","SC-002","PR-003","Lien Waiver","LW-002",datetime.date(2026,9,28),None,"Approved","","Yes"),
("DOC-008","SC-002","","Certificate of Insurance","COI-002",datetime.date(2026,3,15),datetime.date(2026,12,10),"Under Review","Expired - renewal needed","Yes"),
("DOC-009","SC-003","PR-005","Invoice","INV-3001",datetime.date(2026,10,20),None,"Approved","","Yes"),
("DOC-010","SC-003","","W-9","W9-003",datetime.date(2026,3,5),datetime.date(2027,3,5),"Approved","","Yes"),
("DOC-011","SC-003","PR-005","Lien Waiver","LW-003",datetime.date(2026,10,28),None,"Pending","Awaiting review","Yes"),
("DOC-012","SC-003","","Certificate of Insurance","COI-003",datetime.date(2026,4,1),datetime.date(2027,1,10),"Approved","","Yes"),
("DOC-013","SC-004","PR-007","Invoice","INV-4001",datetime.date(2026,9,5),None,"Approved","","Yes"),
("DOC-014","SC-004","","W-9",None,None,None,"Missing","Not received","Yes"),
("DOC-015","SC-004","PR-007","Lien Waiver","LW-004",datetime.date(2026,9,18),None,"Approved","","Yes"),
("DOC-016","SC-004","","Certificate of Insurance","COI-004",datetime.date(2026,2,1),datetime.date(2026,11,30),"Rejected","Expired","Yes"),
("DOC-017","SC-005","PR-009","Invoice","INV-5001",datetime.date(2026,10,1),None,"Approved","","Yes"),
("DOC-018","SC-005","","W-9","W9-005",datetime.date(2026,1,2),datetime.date(2027,1,2),"Approved","","Yes"),
("DOC-019","SC-005","PR-009","Lien Waiver","LW-005",datetime.date(2026,10,15),None,"Approved","","Yes"),
("DOC-020","SC-005","","Certificate of Insurance","COI-005",datetime.date(2026,5,1),datetime.date(2027,6,30),"Approved","","Yes"),
("DOC-021","SC-006","PR-010","Invoice","INV-6001",datetime.date(2026,11,20),None,"Approved","","Yes"),
("DOC-022","SC-006","","Certificate of Insurance","COI-006",datetime.date(2026,6,1),datetime.date(2027,1,5),"Approved","","Yes"),
("DOC-023","SC-007","PR-011","Invoice","INV-7001",datetime.date(2026,11,25),None,"Under Review","","Yes"),
("DOC-024","SC-008","PR-012","Invoice","INV-8001",datetime.date(2026,12,1),None,"Under Review","","Yes"),
("DOC-025","SC-008","","Certificate of Insurance","COI-008",datetime.date(2026,7,1),datetime.date(2027,4,1),"Approved","","Yes")]
r=DOC_S
for d in docs:
    fill(wsDoc,r,1,d[0]); fill(wsDoc,r,2,d[1]); fill(wsDoc,r,3,d[2] if d[2] else "")
    fill(wsDoc,r,4,d[3]); fill(wsDoc,r,5,d[4] if d[4] else "")
    fill(wsDoc,r,6,d[5],fmt=DATEF); fill(wsDoc,r,7,d[6],fmt=DATEF)
    fill(wsDoc,r,8,d[7]); fill(wsDoc,r,9,d[8],wrap=True); fill(wsDoc,r,10,d[9])
    r+=1
DOC_L=r-1
for col,rg in (("D",DV_DOCTYPE),("H",DV_REVIEW)):
    dv=DataValidation(type="list",formula1=rg,allow_blank=True); wsDoc.add_data_validation(dv); dv.add(f"{col}{DOC_S}:{col}{DOC_L+50}")
wsDoc.conditional_formatting.add(f"G{DOC_S}:G{DOC_L+50}",FormulaRule(formula=[f'AND($G{DOC_S}<>"",$G{DOC_S}<TODAY())'],fill=PatternFill("solid",bgColor=RED)))
wsDoc.conditional_formatting.add(f"G{DOC_S}:G{DOC_L+50}",FormulaRule(formula=[f'AND($G{DOC_S}<>"",$G{DOC_S}<=TODAY()+{THR_DOC},$G{DOC_S}>=TODAY())'],fill=PatternFill("solid",bgColor=AMBER)))
wsDoc.conditional_formatting.add(f"H{DOC_S}:H{DOC_L+50}",CellIsRule(operator="equal",formula=['"Missing"'],fill=PatternFill("solid",bgColor=RED)))
wsDoc.conditional_formatting.add(f"H{DOC_S}:H{DOC_L+50}",CellIsRule(operator="equal",formula=['"Rejected"'],fill=PatternFill("solid",bgColor=RED)))
tab=Table(displayName="tblDocuments",ref=f"A{DOC_H}:J{DOC_L}"); tab.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True); wsDoc.add_table(tab)
for col,w in zip("ABCDEFGHIJ",[12,16,18,24,14,14,14,16,28,12]): wsDoc.column_dimensions[col].width=w
wsDoc.freeze_panes="C4"
print("part1 done")

# ---- Compliance Checklist ----
wsComp=wb.create_sheet("Compliance Checklist"); style_title(wsComp,"A1","Compliance Checklist")
wsComp["A2"]="Required documents per subcontractor/payment request. 'Received in Register?' is automated; final acceptance manual."; wsComp["A2"].font=Font(italic=True,size=9,color="595959")
COMP_H=3
header_row(wsComp,COMP_H,["Compliance ID","Payment Request ID","Subcontractor ID","Required Document Type","Required","Received in Register?","Received Date","Expiration Date","Missing Indicator","Expiration Warning","Manual Review Status","Reviewer Notes"])
COMP_S=4
comp_rows=[]; cid=1
for p in prs:
    for dt in ["Invoice","Lien Waiver"]:
        comp_rows.append((f"CP-{cid:03d}",p[0],p[1],dt)); cid+=1
for s in subs:
    for dt in ["W-9","Certificate of Insurance"]:
        comp_rows.append((f"CP-{cid:03d}","",s[0],dt)); cid+=1
# lookup received/expiry from document register
doc_lookup={}
for d in docs:
    key=(d[1], d[3], d[2] if d[2] else "")
    doc_lookup[key]=(d[5], d[6])
r=COMP_S
for cr in comp_rows:
    fill(wsComp,r,1,cr[0]); fill(wsComp,r,2,cr[1]); fill(wsComp,r,3,cr[2]); fill(wsComp,r,4,cr[3]); fill(wsComp,r,5,"Yes")
    f=f'=IF(COUNTIFS(\'Document Register\'!$B$4:$B$200,$C{r},\'Document Register\'!$D$4:$D$200,$D{r},\'Document Register\'!$C$4:$C$200,$B{r})>0,"Yes","No")'
    wsComp.cell(row=r,column=6,value=f).border=BORDER; wsComp.cell(row=r,column=6).alignment=Alignment(horizontal="center")
    rd,ed=doc_lookup.get((cr[2],cr[3],cr[1] if cr[1] else ""), (None,None))
    fill(wsComp,r,7,rd,fmt=DATEF); fill(wsComp,r,8,ed,fmt=DATEF)
    wsComp.cell(row=r,column=9,value=f'=IF($F{r}="Yes","","MISSING")').border=BORDER
    wsComp.cell(row=r,column=9).alignment=Alignment(horizontal="center")
    ew=f'=IF($H{r}="","No Expiration",IF($H{r}<TODAY(),"EXPIRED",IF($H{r}<=TODAY()+{THR_DOC},"EXPIRING SOON","OK")))'
    wsComp.cell(row=r,column=10,value=ew).border=BORDER; wsComp.cell(row=r,column=10).alignment=Alignment(horizontal="center")
    fill(wsComp,r,11,"Pending"); fill(wsComp,r,12,"",wrap=True)
    r+=1
COMP_L=r-1
for col,rg in (("E",DV_REQUIRED),("K",DV_COMPLIANCE)):
    dv=DataValidation(type="list",formula1=rg,allow_blank=True); wsComp.add_data_validation(dv); dv.add(f"{col}{COMP_S}:{col}{COMP_L+50}")
wsComp.conditional_formatting.add(f"F{COMP_S}:F{COMP_L+50}",CellIsRule(operator="equal",formula=['"No"'],fill=PatternFill("solid",bgColor=RED),font=Font(color="9C0006",bold=True)))
wsComp.conditional_formatting.add(f"I{COMP_S}:I{COMP_L+50}",CellIsRule(operator="equal",formula=['"MISSING"'],fill=PatternFill("solid",bgColor=RED),font=Font(color="9C0006",bold=True)))
wsComp.conditional_formatting.add(f"J{COMP_S}:J{COMP_L+50}",CellIsRule(operator="equal",formula=['"EXPIRED"'],fill=PatternFill("solid",bgColor=RED)))
wsComp.conditional_formatting.add(f"J{COMP_S}:J{COMP_L+50}",CellIsRule(operator="equal",formula=['"EXPIRING SOON"'],fill=PatternFill("solid",bgColor=AMBER)))
tab=Table(displayName="tblCompliance",ref=f"A{COMP_H}:L{COMP_L}"); tab.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True); wsComp.add_table(tab)
for col,w in zip("ABCDEFGHIJKL",[12,16,16,24,10,14,14,14,14,16,18,28]): wsComp.column_dimensions[col].width=w
wsComp.freeze_panes="D4"

# ---- Approval Tracker ----
wsApp=wb.create_sheet("Approval Tracker"); style_title(wsApp,"A1","Approval Tracker")
wsApp["A2"]="Approval decisions for payment requests. Log status changes in Audit Log."; wsApp["A2"].font=Font(italic=True,size=9,color="595959")
APP_H=3
header_row(wsApp,APP_H,["Approval ID","Payment Request ID","Subcontractor ID","Assigned Reviewer","Approval Status","Decision Date","Comments","Outstanding Requirements"])
APP_S=4
apps=[("AP-001","PR-001","SC-001","J. Miller","Approved",datetime.date(2026,10,12),"All docs received",""),
("AP-002","PR-002","SC-001","S. Patel","Under Review",None,"Lien waiver pending legal review","Lien waiver approval"),
("AP-003","PR-003","SC-002","J. Miller","Approved",datetime.date(2026,9,18),"","",""),
("AP-004","PR-004","SC-002","R. Chen","Pending",None,"Awaiting submission review","Invoice review"),
("AP-005","PR-005","SC-003","A. Gomez","Approved",datetime.date(2026,10,28),"Partial payment released",""),
("AP-006","PR-006","SC-003","S. Patel","Approved",datetime.date(2026,11,20),"Ready for payment",""),
("AP-007","PR-007","SC-004","J. Miller","Approved",datetime.date(2026,9,12),"Paid in full",""),
("AP-008","PR-008","SC-004","R. Chen","Pending",None,"W-9 missing","W-9 and COI"),
("AP-009","PR-009","SC-005","A. Gomez","Approved",datetime.date(2026,10,15),"","",""),
("AP-010","PR-010","SC-006","S. Patel","Approved",datetime.date(2026,11,28),"W-9 outstanding","W-9"),
("AP-011","PR-011","SC-007","R. Chen","Pending",None,"No COI on file","COI and W-9"),
("AP-012","PR-012","SC-008","J. Miller","Under Review",None,"Initial review","Invoice review")]
r=APP_S
for a in apps:
    fill(wsApp,r,1,a[0]); fill(wsApp,r,2,a[1]); fill(wsApp,r,3,a[2]); fill(wsApp,r,4,a[3]); fill(wsApp,r,5,a[4])
    fill(wsApp,r,6,a[5],fmt=DATEF); fill(wsApp,r,7,a[6],wrap=True); fill(wsApp,r,8,a[7],wrap=True)
    r+=1
APP_L=r-1
for col,rg in (("D",DV_REVIEWER),("E",DV_REVIEW)):
    dv=DataValidation(type="list",formula1=rg,allow_blank=True); wsApp.add_data_validation(dv); dv.add(f"{col}{APP_S}:{col}{APP_L+50}")
wsApp.conditional_formatting.add(f"E{APP_S}:E{APP_L+50}",CellIsRule(operator="equal",formula=['"Approved"'],fill=PatternFill("solid",bgColor=GREEN)))
wsApp.conditional_formatting.add(f"E{APP_S}:E{APP_L+50}",CellIsRule(operator="equal",formula=['"Rejected"'],fill=PatternFill("solid",bgColor=RED)))
tab=Table(displayName="tblApprovals",ref=f"A{APP_H}:H{APP_L}"); tab.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True); wsApp.add_table(tab)
for col,w in zip("ABCDEFGH",[12,16,16,14,16,14,34,24]): wsApp.column_dimensions[col].width=w
wsApp.freeze_panes="C4"

# ---- Follow-ups ----
wsFu=wb.create_sheet("Follow-ups"); style_title(wsFu,"A1","Follow-ups")
wsFu["A2"]="Follow-up actions for missing/expired items. Overdue flag is automated."; wsFu["A2"].font=Font(italic=True,size=9,color="595959")
FU_H=3
header_row(wsFu,FU_H,["Follow-up ID","Subcontractor ID","Related Payment Request","Missing Item","Follow-up Date","Due Date","Follow-up Status","Overdue?","Notes"])
FU_S=4
fus=[("FU-001","SC-002","","Expired COI",datetime.date(2026,12,1),datetime.date(2026,12,15),"Open","COI renewal"),
("FU-002","SC-004","","Missing W-9",datetime.date(2026,12,2),datetime.date(2026,12,12),"Open","W-9 submission"),
("FU-003","SC-004","","Expired COI",datetime.date(2026,12,2),datetime.date(2026,12,12),"Open","COI renewal"),
("FU-004","SC-006","","Missing W-9",datetime.date(2026,11,25),datetime.date(2026,12,5),"Overdue","W-9 submission"),
("FU-005","SC-006","PR-010","Missing lien waiver",datetime.date(2026,11,25),datetime.date(2026,12,5),"Overdue","Lien waiver"),
("FU-006","SC-007","","Missing W-9",datetime.date(2026,12,3),datetime.date(2026,12,17),"Open","W-9 submission"),
("FU-007","SC-007","","Missing COI",datetime.date(2026,12,3),datetime.date(2026,12,17),"Open","COI submission"),
("FU-008","SC-007","PR-011","Missing lien waiver",datetime.date(2026,12,3),datetime.date(2026,12,17),"Open","Lien waiver"),
("FU-009","SC-002","PR-004","Pending review",datetime.date(2026,12,5),datetime.date(2026,12,20),"In Progress","Invoice review"),
("FU-010","SC-003","PR-006","Payment pending",datetime.date(2026,12,5),datetime.date(2026,12,20),"In Progress","Payment scheduling")]
r=FU_S
for f in fus:
    fill(wsFu,r,1,f[0]); fill(wsFu,r,2,f[1]); fill(wsFu,r,3,f[2] if f[2] else "")
    fill(wsFu,r,4,f[3]); fill(wsFu,r,5,f[4],fmt=DATEF); fill(wsFu,r,6,f[5],fmt=DATEF)
    fill(wsFu,r,7,f[6]); 
    wsFu.cell(row=r,column=8,value=f'=IF(AND($G{r}<>"Closed",$F{r}<TODAY()),"Yes","No")').border=BORDER
    wsFu.cell(row=r,column=8).alignment=Alignment(horizontal="center")
    fill(wsFu,r,9,f[7],wrap=True)
    r+=1
FU_L=r-1
dv=DataValidation(type="list",formula1=DV_FOLLOWUP,allow_blank=True); wsFu.add_data_validation(dv); dv.add(f"G{FU_S}:G{FU_L+50}")
wsFu.conditional_formatting.add(f"H{FU_S}:H{FU_L+50}",CellIsRule(operator="equal",formula=['"Yes"'],fill=PatternFill("solid",bgColor=RED),font=Font(color="9C0006",bold=True)))
tab=Table(displayName="tblFollowups",ref=f"A{FU_H}:I{FU_L}"); tab.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True); wsFu.add_table(tab)
for col,w in zip("ABCDEFGHI",[14,16,18,22,14,12,16,10,24]): wsFu.column_dimensions[col].width=w
wsFu.freeze_panes="C4"

# ---- Audit Log ----
wsAu=wb.create_sheet("Audit Log"); style_title(wsAu,"A1","Audit Log")
wsAu["A2"]="Record of status changes. Manual entries."; wsAu["A2"].font=Font(italic=True,size=9,color="595959")
AU_H=3
header_row(wsAu,AU_H,["Audit ID","Date","Related Record","Previous Status","New Status","User/Reviewer","Explanation"])
AU_S=4
aus=[("AU-001",datetime.date(2026,10,12),"PR-001","Submitted","Approved","J. Miller","All documents received"),
("AU-002",datetime.date(2026,9,18),"PR-003","Submitted","Approved","J. Miller","Invoice and lien waiver received"),
("AU-003",datetime.date(2026,10,28),"PR-005","Submitted","Approved","A. Gomez","Partial payment released"),
("AU-004",datetime.date(2026,11,20),"PR-006","Under Review","Approved","S. Patel","Ready for payment"),
("AU-005",datetime.date(2026,11,28),"PR-010","Under Review","Approved","S. Patel","W-9 outstanding noted"),
("AU-006",datetime.date(2026,12,1),"DOC-008","Approved","Under Review","S. Patel","COI expired"),
("AU-007",datetime.date(2026,12,2),"SC-004","Received","Missing","R. Chen","W-9 not received"),
("AU-008",datetime.date(2026,12,3),"SC-007","Active","Missing","R. Chen","No COI on file")]
r=AU_S
for a in aus:
    fill(wsAu,r,1,a[0]); fill(wsAu,r,2,a[1],fmt=DATEF); fill(wsAu,r,3,a[2]); fill(wsAu,r,4,a[3]); fill(wsAu,r,5,a[4]); fill(wsAu,r,6,a[5]); fill(wsAu,r,7,a[6],wrap=True)
    r+=1
AU_L=r-1
tab=Table(displayName="tblAudit",ref=f"A{AU_H}:G{AU_L}"); tab.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True); wsAu.add_table(tab)
for col,w in zip("ABCDEFG",[10,12,16,16,16,14,40]): wsAu.column_dimensions[col].width=w
wsAu.freeze_panes="B4"
print("part2 done")

# ---- Dashboard ----
wsD=wb.create_sheet("Dashboard"); style_title(wsD,"A1","Dashboard - Subcontractor Payment Compliance & Document Control")
wsD["A2"]="Automated summary of all records. Updates when source data changes."; wsD["A2"].font=Font(italic=True,size=9,color="595959")
wsD["A4"]="Key Metrics"; wsD["A4"].font=Font(bold=True,size=12,color=NAVY)
header_row(wsD,5,["Metric","Value"])
metrics=[("Total Subcontractors",'=COUNTA(\'Subcontractors\'!$A$4:$A$200)'),
("Total Payment Requests",'=COUNTA(\'Payment Requests\'!$A$4:$A$200)'),
("Total Requested Amount",'=SUM(\'Payment Requests\'!$F$4:$F$200)'),
("Total Approved Amount",'=SUM(\'Payment Requests\'!$G$4:$G$200)'),
("Total Paid Amount",'=SUM(\'Payment Requests\'!$H$4:$H$200)'),
("Pending Approvals",'=COUNTIF(\'Payment Requests\'!$K$4:$K$200,"Submitted")+COUNTIF(\'Payment Requests\'!$K$4:$K$200,"Under Review")'),
("Incomplete Documentation",'=COUNTIF(\'Compliance Checklist\'!$F$4:$F$200,"No")'),
("Expired/Expiring Insurance",'=COUNTIF(\'Subcontractors\'!$I$4:$I$200,"Expired")+COUNTIF(\'Subcontractors\'!$I$4:$I$200,"Expiring Soon")'),
("Overdue Follow-ups",'=COUNTIF(\'Follow-ups\'!$H$4:$H$200,"Yes")'),
("Outstanding Balance (Approved-Paid)",'=SUM(\'Payment Requests\'!$L$4:$L$200)')]
r=6
for name,frm in metrics:
    wsD.cell(row=r,column=1,value=name).border=BORDER
    c=wsD.cell(row=r,column=2,value=frm); c.border=BORDER
    if "Amount" in name or "Balance" in name: c.number_format=CUR
    r+=1
METRIC_END=r-1

# Payment status summary
r+=1; wsD.cell(row=r,column=1,value="Payment Status Summary").font=Font(bold=True,size=12,color=NAVY); r+=1
header_row(wsD,r,["Status","Count","Amount"]); r+=1
PSS_START=r
statuses=["Submitted","Under Review","Approved","Partially Paid","Paid","Rejected","On Hold"]
for st in statuses:
    wsD.cell(row=r,column=1,value=st).border=BORDER
    wsD.cell(row=r,column=2,value=f'=COUNTIF(\'Payment Requests\'!$K$4:$K$200,"{st}")').border=BORDER
    wsD.cell(row=r,column=3,value=f'=SUMIF(\'Payment Requests\'!$K$4:$K$200,"{st}",\'Payment Requests\'!$F$4:$F$200)').number_format=CUR
    wsD.cell(row=r,column=3).border=BORDER
    r+=1
PSS_END=r-1
wsD.cell(row=r,column=1,value="Total").font=Font(bold=True)
wsD.cell(row=r,column=2,value=f"=SUM(B{PSS_START}:B{PSS_END})").font=Font(bold=True)
wsD.cell(row=r,column=3,value=f"=SUM(C{PSS_START}:C{PSS_END})").number_format=CUR
for cc in (1,2,3):
    wsD.cell(row=r,column=cc).border=BORDER; wsD.cell(row=r,column=cc).font=Font(bold=True)
r+=2

# Insurance summary
wsD.cell(row=r,column=1,value="Insurance Status Summary").font=Font(bold=True,size=12,color=NAVY); r+=1
header_row(wsD,r,["Insurance Status","Count"]); r+=1
INS_START=r
for st in ["Active","Expiring Soon","Expired","Missing"]:
    wsD.cell(row=r,column=1,value=st).border=BORDER
    wsD.cell(row=r,column=2,value=f'=COUNTIF(\'Subcontractors\'!$I$4:$I$200,"{st}")').border=BORDER
    r+=1
INS_END=r-1
wsD.cell(row=r,column=1,value="Total").font=Font(bold=True)
wsD.cell(row=r,column=2,value=f"=SUM(B{INS_START}:B{INS_END})").font=Font(bold=True)
for cc in (1,2):
    wsD.cell(row=r,column=cc).border=BORDER

# charts
pie=PieChart(); pie.title="Payment Status"
data=Reference(wsD,min_col=2,min_row=PSS_START-1,max_row=PSS_END)  # include header? Reference with titles=True
cats=Reference(wsD,min_col=1,min_row=PSS_START,max_row=PSS_END)
pie.add_data(data,titles_from_data=True); pie.set_categories(cats); pie.height=8; pie.width=18
wsD.add_chart(pie,f"E5")

bar=BarChart(); bar.type="col"; bar.title="Requested Amount by Status"
bar.add_data(Reference(wsD,min_col=3,min_row=PSS_START-1,max_row=PSS_END),titles_from_data=True)
bar.set_categories(Reference(wsD,min_col=1,min_row=PSS_START,max_row=PSS_END))
bar.height=8; bar.width=18
wsD.add_chart(bar,f"E20")

for col,w in zip("ABCDE",[42,16,18,4,4]): 
    if col in "ABC": wsD.column_dimensions[col].width=w
wsD.freeze_panes="A6"

# ---- User Guide ----
wsU=wb.create_sheet("User Guide"); style_title(wsU,"A1","User Guide")
guide=[
 "Setup instructions:",
 "1. Review Settings sheet lists and thresholds. Adjust dropdown values if needed.",
 "2. Add subcontractors on Subcontractors sheet with unique Subcontractor IDs.",
 "3. Create payment requests on Payment Requests sheet, linking Subcontractor ID.",
 "4. Register documents on Document Register sheet.",
 "5. Compliance Checklist auto-checks received documents and expiration.",
 "6. Record approvals on Approval Tracker.",
 "7. Track follow-ups on Follow-ups sheet.",
 "8. Log status changes on Audit Log.",
 "9. Dashboard updates automatically.",
 "",
 "Step-by-step operating instructions:",
 "- Enter data only in table data rows. Do not overwrite header rows.",
 "- Use dropdowns for status fields.",
 "- Conditional formatting highlights overdue, missing, expired, approved, paid.",
 "- 'Received in Register?' is automated; final acceptance is manual review.",
 "",
 "Explanation of each worksheet:",
 "Dashboard - summary metrics and charts.",
 "Subcontractors - subcontractor master data and insurance/W-9 status.",
 "Payment Requests - billing and payment tracking.",
 "Document Register - all received documents.",
 "Compliance Checklist - required vs received documents and expiration warnings.",
 "Approval Tracker - reviewer decisions.",
 "Follow-ups - action items and overdue flags.",
 "Audit Log - status change history.",
 "Settings - dropdown lists, definitions, thresholds.",
 "",
 "Example workflow:",
 "1. Add subcontractor SC-009.",
 "2. Create payment request PR-013 linked to SC-009.",
 "3. Register invoice and lien waiver in Document Register.",
 "4. Compliance Checklist shows received status.",
 "5. Reviewer approves on Approval Tracker.",
 "6. Update payment status to Paid when paid.",
 "7. Log changes in Audit Log.",
 "",
 "Troubleshooting guidance:",
 "- If dropdowns are empty, check Settings lists.",
 "- If formulas show 0, verify IDs match exactly.",
 "- If charts are blank, ensure data rows are within table ranges.",
 "- Do not delete header rows or table headers.",
 "",
 "Compliance safeguards:",
 "- Automated checks do not certify legal validity of lien waivers.",
 "- All documents require human review.",
 "- Sample data is fictional. No credentials stored.",
]
r=2
for line in guide:
    wsU.cell(row=r,column=1,value=line).alignment=Alignment(wrap_text=True,vertical="top")
    if line.endswith(":") and not line.startswith(" "): 
        wsU.cell(row=r,column=1).font=Font(bold=True,color=NAVY)
    r+=1
wsU.column_dimensions["A"].width=110

# reorder sheets: Dashboard first
wb.move_sheet("Dashboard",-(wb.sheetnames.index("Dashboard")))
# User Guide maybe last; keep
wb.calculation.fullCalcOnLoad=True
out="/workspace/chats/493f7c427183061c685e5355/Subcontractor Payment Compliance & Document Control System.xlsx"
wb.save(out)
print("SAVED", out)
