import sys, json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.formatting.rule import CellIsRule

OUT = sys.argv[1]
wb = Workbook()
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = Font(bold=True, color="FFFFFF")
HFILL = PatternFill("solid", fgColor="1F3864"); INFILL = PatternFill("solid", fgColor="FFF2CC")
SUBFILL = PatternFill("solid", fgColor="D9E1F2")
USD = '#,##0;[Red](#,##0);"-"'; PCT = '0.0%'
thin = Side(style="thin", color="BFBFBF")

def hdr(ws, row, vals, col=1):
    for i, v in enumerate(vals):
        c = ws.cell(row=row, column=col+i, value=v); c.font = HDR; c.fill = HFILL
        c.alignment = Alignment(wrap_text=True, vertical="center")

# ---------------- Inputs ----------------
wi = wb.active; wi.title = "Inputs"
wi["A1"] = "ADL Landside & Access Platform - financial model inputs"; wi["A1"].font = Font(bold=True, size=14)
wi["A2"] = "Yellow cells with blue text are inputs. All money in USD (2027 prices). Replace planning assumptions with ADL actuals before investment decision."
hdr(wi, 4, ["Input", "Value", "Unit", "Basis / note"])
N = {}
r = 5
def inp(key, label, val, unit, note="", fmt=None):
    global r
    wi.cell(row=r, column=1, value=label)
    c = wi.cell(row=r, column=2, value=val); c.font = BLUE; c.fill = INFILL
    if fmt: c.number_format = fmt
    wi.cell(row=r, column=3, value=unit); wi.cell(row=r, column=4, value=note)
    N[key] = f"Inputs!$B${r}"; r += 1
def sec(t):
    global r
    r += 1; c = wi.cell(row=r, column=1, value=t); c.font = BOLD; c.fill = SUBFILL
    for k in range(2,5): wi.cell(row=r, column=k).fill = SUBFILL
    r += 1

sec("Scenario")
inp("scen", "Active scenario (1 = Conservative, 2 = Base, 3 = Upside)", 2, "index", "Drives the scenario table below")
inp("fee_on", "Include passenger security facilitation charge? (1 = yes, 0 = no)", 0, "switch", "Needs Government / DCA approval; off in base")
inp("mobipeya_on", "Include Mobipeya scan-to-pay option? (1 = yes, 0 = no)", 0, "switch", "QR scan-to-pay via Mobipeya app; confirm API, fees and licensing with Mobipeya")
inp("precinct_on", "Include precinct (forecourt) ANPR access charge? (1 = yes, 0 = no)", 0, "switch", "Needs board and stakeholder approval; off in base")
sec("General")
inp("disc", "Discount rate (USD, nominal)", 0.12, "%", "Planning rate; align with ADL / Treasury hurdle rate", PCT)
inp("infl", "Opex cost inflation", 0.03, "% / yr", "USD terms", PCT)
inp("wage", "Wage inflation (savings)", 0.05, "% / yr", "", PCT)
inp("fx", "Exchange rate (MWK per USD)", 1750, "MWK", "Reference only; model is in USD")
inp("first_year", "Build year (year 0)", 2027, "year", "")
inp("alloc", "Share of shared platform costs allocated to parking", 0.5, "%", "Rest allocated to access control", PCT)
sec("Capex loadings")
inp("install", "Installation and commissioning (hardware only)", 0.12, "% of hardware", "", PCT)
inp("pm", "Design, project management and systems integration", 0.08, "% of cost", "", PCT)
inp("cont", "Contingency", 0.15, "% of cost", "Concept-stage estimate (class 4)", PCT)
inp("refresh_yr", "Hardware refresh year", 7, "year", "Cameras, servers, kiosks")
inp("refresh_pct", "Hardware refresh share", 0.35, "% of hardware", "", PCT)
sec("Parking demand and revenue")
inp("base_rev", "Current recorded parking revenue, all airports (year 0)", 875000, "USD / yr", "ASSUMPTION: KIA 650k, Chileka 200k, Mzuzu 25k. Replace with ADL actuals", USD)
inp("e_share1", "Electronic payment share, year 1", 0.40, "%", "Mobile money, card, pre-book", PCT)
inp("e_share2", "Electronic payment share, year 2", 0.60, "%", "", PCT)
inp("e_share3", "Electronic payment share, year 3 onward", 0.75, "%", "", PCT)
inp("pay_fee", "Payment processing cost", 0.015, "% of e-revenue", "Blended mobile money / card MDR", PCT)
inp("ramp1", "Leakage recovery achieved in year 1", 0.6, "% of full", "Phase 1 goes live during year 1", PCT)
inp("newprod1", "New parking products, year 1", 30000, "USD", "Premium bays, account parking, valet partner", USD)
inp("newprod2", "New parking products, year 2", 70000, "USD", "", USD)
inp("newprod3", "New parking products, year 3 (then grows with traffic)", 110000, "USD", "", USD)
inp("precinct_veh", "Vehicles entering KIA and Chileka precincts per year (year 0)", 450000, "vehicles", "ASSUMPTION; confirm with traffic survey")
inp("precinct_fee", "Precinct access charge per vehicle", 0.50, "USD", "Charged by ANPR; first 10 min free for drop-off may apply", '0.00')
sec("Access control revenue and savings")
inp("dep_pax", "Departing passengers, KIA + Chileka (year 0)", 330000, "pax / yr", "ASSUMPTION; replace with ADL traffic statistics")
inp("egate_fee", "Common-use biometric boarding fee charged to airlines", 0.30, "USD / departing pax", "Similar to common-use (CUPPS) charges; consult airlines", '0.00')
inp("egate_start", "Airline e-gate fee starts in year", 2, "year", "After 6-12 months of proven operation")
inp("sec_fee", "Passenger security facilitation charge", 1.00, "USD / departing pax", "Only if fee switch = 1", '0.00')
inp("permit_rev", "Incremental airside vehicle permit and ID card fees", 45000, "USD / yr", "Time-bound permits, replacement cards, contractor passes", USD)
inp("cashiers", "Cashier / lane attendant posts avoided", 14, "posts", "Redeployed, not necessarily retrenched")
inp("cashier_cost", "Cost per cashier post", 5500, "USD / yr", "Fully loaded", USD)
inp("officers", "Manual pass-check posts redeployed by e-gates and card readers", 8, "posts", "")
inp("officer_cost", "Cost per officer post", 6000, "USD / yr", "Fully loaded", USD)
sec("Operating costs")
inp("lic_sup", "Licence support and updates", 0.18, "% of licence cost / yr", "", PCT)
inp("build_maint", "Maintenance of ADL-built software", 0.15, "% of build cost / yr", "", PCT)
inp("hw_maint", "Hardware maintenance and spares", 0.06, "% of hardware / yr", "", PCT)
inp("conn", "Connectivity, hosting backup, SMS / USSD", 60000, "USD / yr", "", USD)
inp("fte", "Platform operations team (incremental)", 6, "FTE", "Product owner, 2 developers, 2 technicians, 1 revenue analyst; control-room operators come from redeployed staff")
inp("fte_cost", "Cost per FTE", 13000, "USD / yr", "Fully loaded, local market", USD)
inp("consum", "Consumables (cards, tags, paper)", 25000, "USD / yr", "", USD)
inp("insure", "Insurance", 0.01, "% of hardware / yr", "", PCT)
inp("audit", "Annual security audit and penetration test", 20000, "USD / yr", "", USD)

sec("Scenario table")
hdr(wi, r, ["Driver", "Conservative", "Base", "Upside", "Active"]); r += 1
def scen(key, label, c, b, u, fmt=PCT):
    global r
    wi.cell(row=r, column=1, value=label)
    for j, v in enumerate([c, b, u]):
        cc = wi.cell(row=r, column=2+j, value=v); cc.font = BLUE; cc.fill = INFILL; cc.number_format = fmt
    a = wi.cell(row=r, column=5, value=f"=INDEX(B{r}:D{r},{N['scen']})"); a.number_format = fmt; a.font = BOLD
    N[key] = f"Inputs!$E${r}"; r += 1
scen("growth", "Traffic growth per year", 0.03, 0.06, 0.08)
scen("leak", "Revenue leakage recovered (uplift on recorded revenue)", 0.10, 0.18, 0.25)
scen("yield2", "Yield uplift from dynamic pricing and pre-booking, year 2", 0.02, 0.05, 0.07)
scen("yield3", "Yield uplift, year 3 onward", 0.04, 0.08, 0.12)
scen("capex_var", "Capex variance against estimate", 0.20, 0.0, -0.10)
wi.column_dimensions["A"].width = 62; wi.column_dimensions["B"].width = 14
wi.column_dimensions["C"].width = 22; wi.column_dimensions["D"].width = 60; wi.column_dimensions["E"].width = 12
wi.freeze_panes = "A5"

# ---------------- Capex BoQ ----------------
wc = wb.create_sheet("Capex_BoQ")
wc["A1"] = "Bill of quantities and capital cost (USD)"; wc["A1"].font = Font(bold=True, size=14)
wc["A2"] = "Segment: P = parking, A = access control, S = shared platform. Phase 1 (KIA, Chileka) spent in year 0; phase 2 (Mzuzu, Karonga, Likoma) in year 1. Unit costs are concept-stage estimates; confirm by tender."
cols = ["ID","Segment","Type","Item","Unit","Unit cost","Qty P1","Qty P2","Base P1","Base P2","Install","PM / SI","Contingency","Loaded total","Loaded P1","Loaded P2"]
hdr(wc, 4, cols)
boq = [
 ("H01","P","Hardware","ANPR lane kit: heavy-duty barrier, 2 ANPR cameras, loops, lane controller, intercom, QR fallback printer","lane",16500,12,2),
 ("H02","P","Hardware","Pay-at-exit terminal (card, QR mobile money)","exit lane",9000,6,1),
 ("H03","P","Hardware","Pay-on-foot kiosk (cash, card, mobile money)","kiosk",22000,5,1),
 ("H04","P","Hardware","Occupancy overview cameras","camera",1200,30,4),
 ("H05","P","Hardware","Variable message signs on approach roads","sign",9000,4,1),
 ("H06","P","Hardware","Lane civil works, ducting and power","lane",6000,12,2),
 ("H07","A","Hardware","Biometric e-gate (boarding pass reader, face camera, swing doors)","gate",65000,6,0),
 ("H08","A","Hardware","Face enrolment kiosk / check-in capture unit","unit",12000,6,0),
 ("H09","A","Hardware","Door access set: RFID reader, controller, lock, exit button, cabling","door",2400,90,30),
 ("H10","A","Hardware","Biometric second-factor reader at critical doors","reader",3500,16,4),
 ("H11","A","Hardware","Airside vehicle gate: UHF reader, ANPR, barrier, booth terminal","gate",38000,3,3),
 ("H12","A","Hardware","ID bureau: enrolment station and card printer","station",15000,2,1),
 ("H13","A","Hardware","Smart ID cards, initial stock","card",7,5000,0),
 ("H14","A","Hardware","UHF windscreen tags, initial stock","tag",12,800,0),
 ("H15","A","Hardware","Handheld verifiers for guards","unit",1800,10,4),
 ("H16","S","Hardware","Servers and storage: virtualised cluster at KIA, disaster recovery at Chileka","lot",140000,1,0),
 ("H17","S","Hardware","Network: fibre, switches, firewalls, phase 1 sites","site",70000,2,0),
 ("H18","S","Hardware","Network: phase 2 sites","site",25000,0,3),
 ("H19","S","Hardware","Power resilience: UPS plus solar and battery, phase 1 sites","site",40000,2,0),
 ("H20","S","Hardware","Power resilience: phase 2 sites","site",15000,0,3),
 ("H21","S","Hardware","Operations console added to existing security control room","lot",60000,1,0),
 ("H22","S","Hardware","Cybersecurity tooling: SIEM, privileged access, endpoint","lot",60000,1,0),
 ("S01","P","Licence","PARCS / ANPR management platform licence","lot",160000,1,0),
 ("S02","A","Licence","Access control (PACS), identity and permit management licence","lot",110000,1,0),
 ("S03","A","Licence","E-gate and biometric matching software, airline DCS / CUPPS integration","lot",180000,1,0),
 ("S04","S","Licence","Database, operating system and video management licences","lot",70000,1,0),
 ("B01","S","Build","ADL build: booking portal, app, USSD, pricing engine, payments hub, integration layer, BI","lot",300000,1,0),
 ("B02","S","Build","ADL build: phase 2 extensions and regional rollout","lot",60000,0,1),
 ("V01","P","Services","Payment gateway and mobile money integration and certification","lot",60000,1,0),
 ("V02","S","Services","Training and change management","lot",60000,1,0),
 ("V03","S","Services","Training, phase 2","lot",15000,0,1),
 ("V05","P","Services","Option: Mobipeya scan-to-pay integration and certification (qty follows Inputs switch)","lot",25000,"MOBI",0),
 ("H23","P","Hardware","Option: Mobipeya QR signage on bays, kiosks and forecourt (qty follows Inputs switch)","lot",6000,"MOBI",0),
 ("V04","S","Services","Data protection impact assessment, security accreditation, penetration test","lot",45000,1,0),
]
r0 = 5
for i, row in enumerate(boq):
    rr = r0 + i
    for j, v in enumerate(row):
        if v == "MOBI": v = f"={N['mobipeya_on']}"
        c = wc.cell(row=rr, column=1+j, value=v)
        if j >= 5: c.font = BLUE; c.fill = INFILL
    wc.cell(row=rr, column=6).number_format = USD
    wc.cell(row=rr, column=9, value=f"=F{rr}*G{rr}")
    wc.cell(row=rr, column=10, value=f"=F{rr}*H{rr}")
    wc.cell(row=rr, column=11, value=f'=IF(C{rr}="Hardware",(I{rr}+J{rr})*{N["install"]},0)')
    wc.cell(row=rr, column=12, value=f"=(I{rr}+J{rr}+K{rr})*{N['pm']}")
    wc.cell(row=rr, column=13, value=f"=(I{rr}+J{rr}+K{rr}+L{rr})*{N['cont']}")
    wc.cell(row=rr, column=14, value=f"=SUM(I{rr}:M{rr})")
    wc.cell(row=rr, column=15, value=f"=IF(I{rr}+J{rr}=0,0,N{rr}*I{rr}/(I{rr}+J{rr}))")
    wc.cell(row=rr, column=16, value=f"=N{rr}-O{rr}")
    for k in range(9, 17): wc.cell(row=rr, column=k).number_format = USD
rl = r0 + len(boq) - 1
tr = rl + 1
wc.cell(row=tr, column=4, value="Total").font = BOLD
for k in range(9, 17):
    c = wc.cell(row=tr, column=k, value=f"=SUM({CL(k)}{r0}:{CL(k)}{rl})"); c.font = BOLD; c.number_format = USD
RNG = lambda col: f"Capex_BoQ!${col}${r0}:${col}${rl}"
# summary
sr = tr + 3
wc.cell(row=sr, column=4, value="Summary by segment and type (loaded, before scenario variance)").font = BOLD
hdr(wc, sr+1, ["Segment","Hardware","Licence","Build","Services","Total","Phase 1","Phase 2"], col=4)
S = {}
for i, (seg, name) in enumerate([("P","Parking"),("A","Access control"),("S","Shared platform")]):
    rr = sr + 2 + i
    wc.cell(row=rr, column=4, value=name)
    for j, t in enumerate(["Hardware","Licence","Build","Services"]):
        c = wc.cell(row=rr, column=5+j, value=f'=SUMIFS({RNG("N")},{RNG("B")},"{seg}",{RNG("C")},"{t}")'); c.number_format = USD
    wc.cell(row=rr, column=9, value=f"=SUM(E{rr}:H{rr})").number_format = USD
    wc.cell(row=rr, column=10, value=f'=SUMIFS({RNG("O")},{RNG("B")},"{seg}")').number_format = USD
    wc.cell(row=rr, column=11, value=f'=SUMIFS({RNG("P")},{RNG("B")},"{seg}")').number_format = USD
    S[seg] = rr
rr = sr + 5
wc.cell(row=rr, column=4, value="Total").font = BOLD
for k in range(5, 12):
    c = wc.cell(row=rr, column=k, value=f"=SUM({CL(k)}{sr+2}:{CL(k)}{sr+4})"); c.number_format = USD; c.font = BOLD
S["T"] = rr
widths = [6,8,10,70,10,11,8,8,12,12,11,11,12,13,13,12]
for i, w in enumerate(widths): wc.column_dimensions[CL(i+1)].width = w
wc.freeze_panes = "E5"

def base_sum(seg, typ, phase):  # unloaded base cost by segment/type/phase
    col = "I" if phase == 1 else "J"
    return f'SUMIFS({RNG(col)},{RNG("B")},"{seg}",{RNG("C")},"{typ}")'
def loaded_seg(seg, phase):
    col = "O" if phase == 1 else "P"
    return f'SUMIFS({RNG(col)},{RNG("B")},"{seg}")'

# ---------------- Operations (revenue, savings, opex) ----------------
YEARS = list(range(0, 11)); C0 = 3  # column C = year 0
def ycol(y): return CL(C0 + y)
wo = wb.create_sheet("Operations")
wo["A1"] = "Incremental revenue, savings and operating costs by year (USD)"; wo["A1"].font = Font(bold=True, size=14)
wo["A2"] = "Incremental to today's operation. Year 0 = build year."
hdr(wo, 4, ["Line", "Seg"] + [f"Y{y}" for y in YEARS])
wo.cell(row=5, column=1, value="Calendar year")
for y in YEARS: wo.cell(row=5, column=C0+y, value=f"={N['first_year']}+{y}")
wo.cell(row=6, column=1, value="Year index")
for y in YEARS: wo.cell(row=6, column=C0+y, value=y)
row = 8
L = {}
def line(key, label, seg, fy, fmt=USD, bold=False):
    """fy(y, col) -> formula string (without =) for year y >= 1; year 0 is 0 unless fy handles it"""
    global row
    wo.cell(row=row, column=1, value=label).font = Font(bold=bold)
    wo.cell(row=row, column=2, value=seg)
    for y in YEARS:
        v = fy(y, ycol(y))
        c = wo.cell(row=row, column=C0+y, value=(f"={v}" if isinstance(v, str) else v)); c.number_format = fmt
        if bold: c.font = BOLD
    L[key] = row; row += 1
def title(t):
    global row
    row += 1; c = wo.cell(row=row, column=1, value=t); c.font = BOLD; c.fill = SUBFILL
    for k in range(2, C0+len(YEARS)): wo.cell(row=row, column=k).fill = SUBFILL
    row += 1
I6 = lambda col: f"{col}$6"
title("Drivers")
line("gf", "Traffic index (year 0 = 1.00)", "", lambda y, c: f"(1+{N['growth']})^{c}$6", fmt='0.000')
line("base", "Counterfactual parking revenue without project", "", lambda y, c: f"{N['base_rev']}*{c}{L['gf']}")
line("ramp", "Leakage recovery ramp", "", lambda y, c: 0 if y == 0 else (N['ramp1'] if y == 1 else 1), fmt=PCT)
line("yld", "Yield uplift", "", lambda y, c: 0 if y <= 1 else (N['yield2'] if y == 2 else N['yield3']), fmt=PCT)
line("esh", "Electronic payment share", "", lambda y, c: 0 if y == 0 else (N['e_share1'] if y == 1 else (N['e_share2'] if y == 2 else N['e_share3'])), fmt=PCT)
line("ci", "Cost inflation index", "", lambda y, c: f"(1+{N['infl']})^{c}$6", fmt='0.000')
line("wi", "Wage inflation index", "", lambda y, c: f"(1+{N['wage']})^{c}$6", fmt='0.000')
title("Incremental revenue")
line("r_leak", "Parking: leakage recovered", "P", lambda y, c: f"{c}{L['base']}*{N['leak']}*{c}{L['ramp']}")
line("r_yield", "Parking: dynamic pricing and pre-booking yield", "P", lambda y, c: f"({c}{L['base']}+{c}{L['r_leak']})*{c}{L['yld']}")
line("r_new", "Parking: new products", "P", lambda y, c: 0 if y == 0 else (N['newprod1'] if y == 1 else (N['newprod2'] if y == 2 else (N['newprod3'] if y == 3 else f"{ycol(y-1)}{row}*(1+{N['growth']})"))))
line("r_prec", "Parking: precinct ANPR access charge (switch)", "P", lambda y, c: 0 if y == 0 else f"{N['precinct_on']}*{N['precinct_veh']}*{c}{L['gf']}*{N['precinct_fee']}*IF({c}$6=1,0.5,1)")
line("r_egate", "Access: airline biometric boarding fee", "A", lambda y, c: 0 if y == 0 else f"IF({c}$6>={N['egate_start']},{N['dep_pax']}*{c}{L['gf']}*{N['egate_fee']},0)")
line("r_permit", "Access: permit and ID card fees", "A", lambda y, c: 0 if y == 0 else f"{N['permit_rev']}*{c}{L['ci']}")
line("r_secfee", "Access: passenger security facilitation charge (switch)", "A", lambda y, c: 0 if y == 0 else f"{N['fee_on']}*{N['dep_pax']}*{c}{L['gf']}*{N['sec_fee']}*IF({c}$6=1,0.5,1)")
title("Cost savings")
line("s_cash", "Parking: cashier posts avoided", "P", lambda y, c: 0 if y == 0 else f"{N['cashiers']}*{N['cashier_cost']}*{c}{L['wi']}*IF({c}$6=1,0.5,1)")
line("s_off", "Access: manual check posts redeployed", "A", lambda y, c: 0 if y == 0 else f"{N['officers']}*{N['officer_cost']}*{c}{L['wi']}*IF({c}$6=1,0.5,1)")
title("Operating costs")
def ph(seg, typ):  # base in service: P1 from y1, P2 from y2
    return lambda y, c: 0 if y == 0 else f"({base_sum(seg,typ,1)}+IF({c}$6>=2,{base_sum(seg,typ,2)},0))"
for seg, nm in [("P","Parking"),("A","Access"),("S","Shared")]:
    line(f"o_lic{seg}", f"{nm}: licence support", seg, lambda y, c, seg=seg: 0 if y == 0 else f"{ph(seg,'Licence')(y,c)}*{N['lic_sup']}*{c}{L['ci']}")
line("o_build", "Shared: ADL-built software maintenance", "S", lambda y, c: 0 if y == 0 else f"{ph('S','Build')(y,c)}*{N['build_maint']}*{c}{L['ci']}")
for seg, nm in [("P","Parking"),("A","Access"),("S","Shared")]:
    line(f"o_hw{seg}", f"{nm}: hardware maintenance and insurance", seg, lambda y, c, seg=seg: 0 if y == 0 else f"{ph(seg,'Hardware')(y,c)}*({N['hw_maint']}+{N['insure']})*{c}{L['ci']}")
line("o_conn", "Shared: connectivity, backup hosting, SMS / USSD", "S", lambda y, c: 0 if y == 0 else f"{N['conn']}*{c}{L['ci']}")
line("o_team", "Shared: platform operations team", "S", lambda y, c: 0 if y == 0 else f"{N['fte']}*{N['fte_cost']}*{c}{L['wi']}")
line("o_audit", "Shared: security audit and penetration test", "S", lambda y, c: 0 if y == 0 else f"{N['audit']}*{c}{L['ci']}")
line("o_pay", "Parking: payment processing", "P", lambda y, c: 0 if y == 0 else f"({c}{L['base']}+{c}{L['r_leak']}+{c}{L['r_yield']}+{c}{L['r_new']}+{c}{L['r_prec']})*{c}{L['esh']}*{N['pay_fee']}")
line("o_cons", "Access: consumables", "A", lambda y, c: 0 if y == 0 else f"{N['consum']}*{c}{L['ci']}")
wo.column_dimensions["A"].width = 58; wo.column_dimensions["B"].width = 5
for y in YEARS: wo.column_dimensions[ycol(y)].width = 12
wo.freeze_panes = "C7"
REV = ["r_leak","r_yield","r_new","r_prec","r_egate","r_permit","r_secfee"]
SAV = ["s_cash","s_off"]
OPX = ["o_licP","o_licA","o_licS","o_build","o_hwP","o_hwA","o_hwS","o_conn","o_team","o_audit","o_pay","o_cons"]

# ---------------- Cashflow ----------------
wf = wb.create_sheet("Cashflow")
wf["A1"] = "Cash flow and returns (USD, active scenario)"; wf["A1"].font = Font(bold=True, size=14)
wf["A2"] = '="Scenario: "&INDEX({"Conservative","Base","Upside"},' + N['scen'] + ')&"   |   Security charge: "&IF(' + N['fee_on'] + '=1,"on","off")&"   |   Precinct charge: "&IF(' + N['precinct_on'] + '=1,"on","off")'
hdr(wf, 4, ["Line", ""] + [f"Y{y}" for y in YEARS])
wf.cell(row=5, column=1, value="Calendar year")
for y in YEARS: wf.cell(row=5, column=C0+y, value=f"=Operations!{ycol(y)}5")
wf.cell(row=6, column=1, value="Year index")
for y in YEARS: wf.cell(row=6, column=C0+y, value=y)
frow = 8
F = {}
def fline(key, label, fy, bold=False, fmt=USD):
    global frow
    wf.cell(row=frow, column=1, value=label).font = Font(bold=bold)
    for y in YEARS:
        v = fy(y, ycol(y)); c = wf.cell(row=frow, column=C0+y, value=(f"={v}" if isinstance(v, str) else v)); c.number_format = fmt
        if bold: c.font = BOLD
    F[key] = frow; frow += 1
def fsec(t):
    global frow
    frow += 1; c = wf.cell(row=frow, column=1, value=t); c.font = BOLD; c.fill = SUBFILL
    for k in range(2, C0+len(YEARS)): wf.cell(row=frow, column=k).fill = SUBFILL
    frow += 1
def segsum(keys, seg, c):
    return "+".join(f'SUMIFS(Operations!{c}$8:{c}$200,Operations!$A$8:$A$200,Operations!$A${L[k]})' for k in keys if wo.cell(row=L[k], column=2).value == seg) or "0"
def opsum(keys, seg, c):
    ks = [k for k in keys if wo.cell(row=L[k], column=2).value == seg]
    return "+".join(f"Operations!{c}{L[k]}" for k in ks) if ks else "0"
def hwseg(seg):
    return f"({base_sum(seg,'Hardware',1)}+{base_sum(seg,'Hardware',2)})"
for seg, nm in [("P","Parking"),("A","Access control"),("S","Shared platform")]:
    fsec(nm)
    fline(f"cap{seg}", "Capex", lambda y, c, seg=seg: (f"-{loaded_seg(seg,1)}*(1+{N['capex_var']})" if y == 0 else (f"-{loaded_seg(seg,2)}*(1+{N['capex_var']})" if y == 1 else f"-IF({c}$6={N['refresh_yr']},{hwseg(seg)}*{N['refresh_pct']}*(1+{N['install']})*(1+{N['capex_var']}),0)")))
    fline(f"rev{seg}", "Incremental revenue", lambda y, c, seg=seg: opsum(REV, seg, c))
    fline(f"sav{seg}", "Cost savings", lambda y, c, seg=seg: opsum(SAV, seg, c))
    fline(f"opx{seg}", "Operating costs", lambda y, c, seg=seg: "-(" + opsum(OPX, seg, c) + ")")
    fline(f"net{seg}", "Net cash flow", lambda y, c, seg=seg: f"SUM({c}{F[f'cap{seg}']}:{c}{F[f'opx{seg}']})", bold=True)
fsec("Programme total")
for k, lab in [("cap","Capex"),("rev","Incremental revenue"),("sav","Cost savings"),("opx","Operating costs")]:
    fline(f"{k}T", lab, lambda y, c, k=k: f"{c}{F[k+'P']}+{c}{F[k+'A']}+{c}{F[k+'S']}")
fline("netT", "Net cash flow", lambda y, c: f"SUM({c}{F['capT']}:{c}{F['opxT']})", bold=True)
fline("cumT", "Cumulative net cash flow", lambda y, c: (f"{c}{F['netT']}" if y == 0 else f"{ycol(y-1)}{frow}+{c}{F['netT']}"), bold=True)
fsec("Business cases (shared platform allocated)")
fline("netPB", "Parking business case: net cash flow", lambda y, c: f"{c}{F['netP']}+{N['alloc']}*{c}{F['netS']}", bold=True)
fline("cumPB", "Parking business case: cumulative", lambda y, c: (f"{c}{F['netPB']}" if y == 0 else f"{ycol(y-1)}{frow}+{c}{F['netPB']}"))
fline("netAB", "Access control business case: net cash flow", lambda y, c: f"{c}{F['netA']}+(1-{N['alloc']})*{c}{F['netS']}", bold=True)
fline("cumAB", "Access control business case: cumulative", lambda y, c: (f"{c}{F['netAB']}" if y == 0 else f"{ycol(y-1)}{frow}+{c}{F['netAB']}"))
# returns
frow += 1
c = wf.cell(row=frow, column=1, value="Returns (10 operating years, no residual value)"); c.font = BOLD; c.fill = SUBFILL
frow += 1
hdr(wf, frow, ["Measure", "", "Programme", "Parking case", "Access case"]); frow += 1
first, last = ycol(0), ycol(10)
RET = {}
def ret(label, f, fmt):
    global frow
    wf.cell(row=frow, column=1, value=label)
    for j, k in enumerate(["netT","netPB","netAB"]):
        cc = wf.cell(row=frow, column=3+j, value="=" + f(F[k], F[{"netT":"cumT","netPB":"cumPB","netAB":"cumAB"}[k]])); cc.number_format = fmt; cc.font = BOLD
    RET[label] = frow; frow += 1
def capf(n, cu):
    m = {F['netT']:"T", F['netPB']:"PB", F['netAB']:"AB"}[n]
    if m == "T": return f"-SUM({first}{F['capT']}:{last}{F['capT']})"
    if m == "PB": return f"-SUM({first}{F['capP']}:{last}{F['capP']})-{N['alloc']}*SUM({first}{F['capS']}:{last}{F['capS']})"
    return f"-SUM({first}{F['capA']}:{last}{F['capA']})-(1-{N['alloc']})*SUM({first}{F['capS']}:{last}{F['capS']})"
ret("Total capex incl. year-7 refresh", capf, USD)
ret("NPV", lambda n, cu: f"{first}{n}+NPV({N['disc']},{ycol(1)}{n}:{last}{n})", USD)
ret("IRR", lambda n, cu: f'IFERROR(IRR({first}{n}:{last}{n}),"below 0% / n.a.")', PCT)
ret("Payback year (first year cumulative >= 0)", lambda n, cu: f'IFERROR(INDEX({first}$6:{last}$6,MATCH(TRUE,INDEX({first}{cu}:{last}{cu}>=0,0),0)),"beyond year 10")', '0')
wf.column_dimensions["A"].width = 52; wf.column_dimensions["B"].width = 3
for y in YEARS: wf.column_dimensions[ycol(y)].width = 13
wf.freeze_panes = "C7"

# ---------------- Risk register ----------------
risks = json.load(open(sys.argv[2]))
wr = wb.create_sheet("Risk_Register")
wr["A1"] = "Risk register (likelihood and impact on a 1-5 scale; score = L x I)"; wr["A1"].font = Font(bold=True, size=14)
rh = ["ID","Category","Risk","Cause","Effect","L","I","Score","Rating","Mitigation","Owner","Residual L","Residual I","Residual score"]
hdr(wr, 3, rh)
for i, rk in enumerate(risks):
    rr = 4 + i
    vals = [rk["id"], rk["cat"], rk["risk"], rk["cause"], rk["effect"], rk["L"], rk["I"], f"=F{rr}*G{rr}",
            f'=IF(H{rr}>=15,"High",IF(H{rr}>=8,"Medium","Low"))', rk["mit"], rk["owner"], rk["rL"], rk["rI"], f"=L{rr}*M{rr}"]
    for j, v in enumerate(vals):
        c = wr.cell(row=rr, column=1+j, value=v); c.alignment = Alignment(wrap_text=True, vertical="top")
end = 3 + len(risks)
red = PatternFill("solid", fgColor="F8CBAD"); amb = PatternFill("solid", fgColor="FFE699"); grn = PatternFill("solid", fgColor="C6E0B4")
for col in ["H","N"]:
    rng = f"{col}4:{col}{end}"
    wr.conditional_formatting.add(rng, CellIsRule(operator="greaterThanOrEqual", formula=["15"], fill=red))
    wr.conditional_formatting.add(rng, CellIsRule(operator="between", formula=["8","14"], fill=amb))
    wr.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["8"], fill=grn))
for col, w in zip("ABCDEFGHIJKLMN", [5,14,36,30,30,4,4,6,8,60,14,6,6,8]): wr.column_dimensions[col].width = w
wr.freeze_panes = "D4"
wb.move_sheet("Cashflow", offset=-2)
wb.save(OUT)
print("saved", OUT)
