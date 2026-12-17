import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
SITES=["KIA","CHK","MZU","KGA","LKA","Central"]
INSTALL,PM,CONT=0.12,0.08,0.15
# bill, item, description, spec, unit, rate, qty per site (KIA,CHK,MZU,KGA,LKA,Central), type, phase note
B=[
("1","Parking and ANPR",[
 ("1.01","ANPR entry/exit lane kit","Heavy-duty barrier (1,500+ cycles/day, 3-6 m boom, anti-crash), 2 ANPR cameras (front and rear, IR, ONVIF, 97% read rate on Malawi plates), inductive loops (2 per lane), lane controller with offline whitelist cache, intercom to control room, QR fallback ticket printer","lane",16500,[8,4,2,0,0,0],"H"),
 ("1.02","Pay-at-exit terminal","Unattended terminal at exit lane: EMV card reader with P2PE, dynamic QR display for mobile money, receipt printer, vandal-rated housing","terminal",9000,[4,2,1,0,0,0],"H"),
 ("1.03","Pay-on-foot kiosk","Indoor/outdoor kiosk: cash notes and coins with sealed cassettes, EMV card, mobile money QR, plate search touch screen, receipt printer","kiosk",22000,[3,2,1,0,0,0],"H"),
 ("1.04","Occupancy overview camera","Multi-bay overview camera for zone occupancy counting, PoE, IP66","camera",1200,[20,10,4,0,0,0],"H"),
 ("1.05","Variable message sign","Full-colour LED sign on approach road showing spaces free per zone and tariffs, pole mounted","sign",9000,[3,1,1,0,0,0],"H"),
 ("1.06","Lane civil works and power","Islands, barrier plinths, loop cutting, ducting, power and data cabling to each lane","lane",6000,[8,4,2,0,0,0],"H"),
]),
("2","Passenger and staff access control",[
 ("2.01","Biometric boarding e-gate","Swing-door e-gate with IATA BCBP reader (1D/2D, mobile), face camera with ISO/IEC 30107 presentation-attack detection, staffed-lane fail-open, airline DCS/CUPPS interface","gate",65000,[4,2,0,0,0,0],"H"),
 ("2.02","Face enrolment kiosk","Self-service kiosk for passport and boarding pass scan and live face capture, opt-in consent screen","kiosk",12000,[4,2,0,0,0,0],"H"),
 ("2.03","Door access set","OSDP v2 smart-card reader (DESFire EV3), IP door controller, electric lock, door contact, request-to-exit button, cabling","door",2400,[60,30,12,9,9,0],"H"),
 ("2.04","Biometric second-factor reader","Face or fingerprint reader paired with card at critical doors (screening staff entrance, baggage hall, apron, tower)","reader",3500,[10,6,2,1,1,0],"H"),
 ("2.05","Airside vehicle gate","Long-range UHF reader, ANPR camera, barrier or rising bollard, intercom and guard booth terminal","gate",38000,[2,1,1,1,1,0],"H"),
 ("2.06","ID bureau station","Enrolment workstation, camera, fingerprint scanner and dual-sided card printer with encoder","station",15000,[1,1,1,0,0,0],"H"),
 ("2.07","Smart ID cards","DESFire EV3 cards, pre-printed security background, initial stock","card",7,[0,0,0,0,0,5000],"H"),
 ("2.08","UHF windscreen tags","Tamper-evident UHF tags for airside vehicles, initial stock","tag",12,[0,0,0,0,0,800],"H"),
 ("2.09","Handheld verifier","Rugged handheld for guards: card, permit and plate checks, offline mode","unit",1800,[6,4,2,1,1,0],"H"),
]),
("3","Shared infrastructure",[
 ("3.01","Servers and storage","Virtualised server cluster at KIA with replicated disaster-recovery node at Chileka, storage for 90 days of event data","lot",140000,[0,0,0,0,0,1],"H"),
 ("3.02","Network, phase 1 sites","Fibre backbone, PoE switches, firewalls, dual-carrier WAN at KIA and Chileka","site",70000,[1,1,0,0,0,0],"H"),
 ("3.03","Network, phase 2 sites","Switches, firewall, dual-carrier WAN at regional airports","site",25000,[0,0,1,1,1,0],"H"),
 ("3.04","Power resilience, phase 1 sites","Online UPS for lanes, gates and server rooms plus solar PV and battery for at least 4 hours","site",40000,[1,1,0,0,0,0],"H"),
 ("3.05","Power resilience, phase 2 sites","UPS plus solar PV and battery, regional airports","site",15000,[0,0,1,1,1,0],"H"),
 ("3.06","Operations console","Workstations and display wall added to the existing security control room at KIA","lot",60000,[1,0,0,0,0,0],"H"),
 ("3.07","Cybersecurity tooling","SIEM, privileged access management, endpoint protection","lot",60000,[0,0,0,0,0,1],"H"),
]),
("4","Software",[
 ("4.01","PARCS and ANPR management platform","Licence for sessions, tariffs, lanes, kiosks, accounts and reporting; all sites","lot",160000,[0,0,0,0,0,1],"L"),
 ("4.02","Access control (PACS), identity and permit management","Licence for zones, cards, permits, vetting workflow, anti-passback, alarm handling","lot",110000,[0,0,0,0,0,1],"L"),
 ("4.03","E-gate biometric matching and airline integration","Biometric matching engine, gate management, BCBP validation, DCS/CUPPS interfaces","lot",180000,[0,0,0,0,0,1],"L"),
 ("4.04","Database, operating system and video management licences","Server OS, database and VMS licences","lot",70000,[0,0,0,0,0,1],"L"),
 ("4.05","ADL platform build, phase 1","Booking portal, mobile app, USSD, pricing engine, payments hub and reconciliation, integration layer and APIs, BI","lot",300000,[0,0,0,0,0,1],"B"),
 ("4.06","ADL platform build, phase 2","Regional rollout, dynamic pricing rules, precinct charging","lot",60000,[0,0,0,0,0,1],"B"),
]),
("5","Services",[
 ("5.01","Payment integration","Airtel Money, TNM Mpamba and card acquirer integration and certification","lot",60000,[0,0,0,0,0,1],"S"),
 ("5.02","Training and change management, phase 1","Operator, technician, cashier redeployment and control-room training; user guides","lot",60000,[0,0,0,0,0,1],"S"),
 ("5.03","Training, phase 2","Regional airport staff training","lot",15000,[0,0,0,0,0,1],"S"),
 ("5.04","Assurance","Data protection impact assessment, security accreditation, penetration test","lot",45000,[0,0,0,0,0,1],"S"),
]),
]
OPT=[("6","Options (not in base total)",[
 ("6.01","Mobipeya scan-to-pay integration","Mobipeya merchant API integration, webhook signature checks, refunds, certification; confirm API, fees and licensing with Mobipeya","lot",25000,[0,0,0,0,0,1],"S"),
 ("6.02","Mobipeya QR signage","Static QR codes on bay signs, kiosks and forecourt","lot",6000,[1,0,0,0,0,0],"H"),
])]
B=[(b,n,[(i[0],i[1],i[2],None,i[3],i[4],i[5],i[6]) for i in its]) for b,n,its in B]
OPT=[(b,n,[(i[0],i[1],i[2],None,i[3],i[4],i[5],i[6]) for i in its]) for b,n,its in OPT]
def load(rate,qty,typ):
    base=rate*qty; inst=base*INSTALL if typ=="H" else 0; pm=(base+inst)*PM; cont=(base+inst+pm)*CONT
    return base,inst,pm,cont,base+inst+pm+cont
tot={"base":0,"inst":0,"pm":0,"cont":0,"loaded":0}; billtot={}
for b,name,items in B:
    s=[0]*5
    for it in items:
        q=sum(it[6]); v=load(it[5],q,it[7])
        for i in range(5): s[i]+=v[i]
    billtot[b]=(name,*s)
    for i,k in enumerate(["base","inst","pm","cont","loaded"]): tot[k]+=s[i]
print({k:round(v) for k,v in tot.items()})
opt=[0]*5
for it in OPT[0][2]:
    v=load(it[5],sum(it[6]),it[7]); opt=[opt[i]+v[i] for i in range(5)]
print("opt",[round(x) for x in opt])
assert abs(tot["loaded"]-4597427)<2, tot["loaded"]

# ---------------- Word ----------------
d=Document(); sec=d.sections[0]; sec.orientation=WD_ORIENT.LANDSCAPE
sec.page_width,sec.page_height=Cm(29.7),Cm(21.0)
for m in ("left_margin","right_margin","top_margin","bottom_margin"): setattr(sec,m,Cm(1.5))
d.styles['Normal'].font.name='Calibri'; d.styles['Normal'].font.size=Pt(9.5)
def shade(cell,h):
    p=cell._tc.get_or_add_tcPr(); s=OxmlElement('w:shd'); s.set(qn('w:val'),'clear'); s.set(qn('w:color'),'auto'); s.set(qn('w:fill'),h); p.append(s)
def hdrrow(t):
    tr=t.rows[0]._tr.get_or_add_trPr(); h=OxmlElement('w:tblHeader'); h.set(qn('w:val'),'true'); tr.append(h)
    for c in t.rows[0].cells:
        shade(c,"1F3864")
        for r in c.paragraphs[0].runs: r.bold=True; r.font.color.rgb=RGBColor(255,255,255)
def fmt(v): return f"{v:,.0f}"
def right(c):
    c.paragraphs[0].alignment=WD_ALIGN_PARAGRAPH.RIGHT
def small(t,size=8.5):
    for row in t.rows:
        for c in row.cells:
            for p in c.paragraphs:
                for r in p.runs: r.font.size=Pt(size)
def widths(t,w):
    t.autofit=False
    for i,x in enumerate(w): t.columns[i].width=Cm(x)
    for row in t.rows:
        for i,x in enumerate(w): row.cells[i].width=Cm(x)
d.add_heading("ADL Landside & Access Platform: Bill of Quantities",0)
d.add_paragraph("By Emmanuel Ndilowe KB, Dividend Group, Lilongwe").runs[0].bold=True
d.add_paragraph("Airports Developments Limited · Smart parking (ANPR) and perimeter / terminal access control · Concept-stage estimate · December 2026")
d.add_heading("1. Basis of the bill",1)
for s in [
 "Sites: Kamuzu International, Lilongwe (KIA) and Chileka International, Blantyre (CHK) in phase 1; Mzuzu (MZU), Karonga (KGA) and Likoma (LKA) in phase 2. 'Central' items serve all sites.",
 "Quantities follow the concept design and must be confirmed by a site survey of each car park, terminal and perimeter before tender.",
 "Rates are concept-stage estimates in US dollars (2027 prices), excluding VAT and import duty. They are planning figures, not quotations; bidders price their own rates.",
 f"Loadings applied in the summary: installation and commissioning {INSTALL:.0%} of hardware; design, project management and systems integration {PM:.0%}; contingency {CONT:.0%}.",
 "Hardware must follow open standards: ONVIF (cameras), OSDP v2 (readers), IATA BCBP (boarding passes), ISO/IEC 30107 (presentation-attack detection), PCI DSS / P2PE (payments).",
 "Excluded: immigration border-control e-gates, perimeter intrusion detection along the fence line, CCTV renewal beyond platform cameras, building works beyond lane islands and ducting, VAT and duties.",
 "Annual running costs (support, maintenance, team) are in the financial model, not in this bill."]:
    d.add_paragraph(s,style="List Bullet")
d.add_heading("2. Summary",1)
t=d.add_table(rows=1,cols=7); t.style="Table Grid"
for i,h in enumerate(["Bill","Description","Base amount","Installation","Design, PM, SI","Contingency","Total (USD)"]): t.rows[0].cells[i].text=h
for b,(name,base,inst,pm,cont,ld) in billtot.items():
    c=t.add_row().cells; vals=[b,name,fmt(base),fmt(inst),fmt(pm),fmt(cont),fmt(ld)]
    for i,v in enumerate(vals): c[i].text=v; (right(c[i]) if i>=2 else None)
c=t.add_row().cells
for i,v in enumerate(["","Total, phases 1 and 2",fmt(tot['base']),fmt(tot['inst']),fmt(tot['pm']),fmt(tot['cont']),fmt(tot['loaded'])]):
    c[i].text=v; c[i].paragraphs[0].runs[0].bold=True if v else False; (right(c[i]) if i>=2 else None); shade(c[i],"D9E1F2")
c=t.add_row().cells
for i,v in enumerate(["6","Options: Mobipeya scan-to-pay (not in total)",fmt(opt[0]),fmt(opt[1]),fmt(opt[2]),fmt(opt[3]),fmt(opt[4])]):
    c[i].text=v; (right(c[i]) if i>=2 else None)
hdrrow(t); widths(t,[1.2,9.5,3.2,3.0,3.0,3.0,3.3]); small(t,9)
d.add_paragraph(f"Phase 1 (KIA, Chileka and central items) is about USD 3.90 million and phase 2 about USD 0.69 million of the total. A hardware refresh of about USD 0.93 million is planned in year 7 (2034) and is not in this bill.")
for b,name,items in B+OPT:
    d.add_heading(f"Bill {b}: {name}",1)
    t=d.add_table(rows=1,cols=13); t.style="Table Grid"
    for i,h in enumerate(["Item","Description","Specification","Unit"]+SITES+["Qty","Rate","Amount"]): t.rows[0].cells[i].text=h
    st=0
    for it in items:
        q=sum(it[6]); amt=q*it[5]; st+=amt
        c=t.add_row().cells
        vals=[it[0],it[1],it[2],it[4]]+[(f"{x:,}" if x else "") for x in it[6]]+[f"{q:,}",fmt(it[5]),fmt(amt)]
        for i,v in enumerate(vals): c[i].text=v; (right(c[i]) if i>=4 else None)
    c=t.add_row().cells; c[1].text=f"Bill {b} base amount carried to summary"; c[12].text=fmt(st); right(c[12])
    for x in c: shade(x,"D9E1F2")
    hdrrow(t); widths(t,[1.1,3.6,8.4,1.4,1.1,1.1,1.1,1.1,1.1,1.5,1.3,1.6,2.0]); small(t,8)
d.add_heading("Notes for bidders",1)
for s in ["Bidders confirm quantities on site and price all items; any item not priced is deemed included elsewhere.",
          "Rates include delivery to site, mounting, configuration, testing and 12 months' defects liability.",
          "Software licences are perpetual or 5-year subscriptions, with annual support priced separately in the schedule of running costs.",
          "Acceptance: ANPR read rate of at least 97% and at least 95% of exits matched to a paid session during a 30-day pilot at KIA.",
          "Mobipeya option (Bill 6) is priced separately; award depends on confirmation of Mobipeya's merchant API, fees and Reserve Bank of Malawi authorisation."]:
    d.add_paragraph(s,style="List Bullet")
d.save(sys.argv[1])

# ---------------- Excel ----------------
wb=Workbook(); ws=wb.active; ws.title="BoQ"
HF=PatternFill("solid",fgColor="1F3864"); SF=PatternFill("solid",fgColor="D9E1F2"); IF=PatternFill("solid",fgColor="FFF2CC")
ws["A1"]="ADL Landside & Access Platform: Bill of Quantities (USD, excl. VAT and duty)"; ws["A1"].font=Font(bold=True,size=14)
ws["A3"]="By Emmanuel Ndilowe KB, Dividend Group, Lilongwe"
ws["A2"]="Blue cells are quantities and estimated rates; bidders overwrite the Rate column. Amount = total quantity x rate."
hd=["Item","Description","Specification","Unit"]+SITES+["Total qty","Rate (USD)","Amount (USD)","Type"]
r=4
for i,h in enumerate(hd):
    c=ws.cell(row=r,column=1+i,value=h); c.font=Font(bold=True,color="FFFFFF"); c.fill=HF; c.alignment=Alignment(wrap_text=True)
r+=1; subs={}
for b,name,items in B+OPT:
    c=ws.cell(row=r,column=1,value=f"Bill {b}"); c.font=Font(bold=True); ws.cell(row=r,column=2,value=name).font=Font(bold=True)
    for k in range(1,15): ws.cell(row=r,column=k).fill=SF
    r+=1; first=r
    for it in items:
        vals=[it[0],it[1],it[2],it[4]]+it[6]
        for i,v in enumerate(vals):
            c=ws.cell(row=r,column=1+i,value=(v if v!=0 else None)); c.alignment=Alignment(wrap_text=True,vertical="top")
            if i>=4: c.font=Font(color="0000FF"); c.fill=IF
        ws.cell(row=r,column=11,value=f"=SUM(E{r}:J{r})")
        c=ws.cell(row=r,column=12,value=it[5]); c.font=Font(color="0000FF"); c.fill=IF; c.number_format='#,##0'
        ws.cell(row=r,column=13,value=f"=K{r}*L{r}").number_format='#,##0'
        ws.cell(row=r,column=14,value={"H":"Hardware","L":"Licence","B":"Build","S":"Services"}[it[7]])
        r+=1
    ws.cell(row=r,column=2,value=f"Bill {b} subtotal").font=Font(bold=True)
    c=ws.cell(row=r,column=13,value=f"=SUM(M{first}:M{r-1})"); c.font=Font(bold=True); c.number_format='#,##0'
    subs[b]=(r,first); r+=2
sr=r; ws.cell(row=sr,column=2,value="Summary (bills 1-5; bill 6 options excluded)").font=Font(bold=True,size=12); sr+=1
ws.cell(row=sr,column=2,value="Loading"); ws.cell(row=sr,column=12,value="Rate"); ws.cell(row=sr,column=13,value="Amount"); sr+=1
main=[b for b in subs if b!="6"]
ws.cell(row=sr,column=2,value="Base amount, bills 1-5"); ws.cell(row=sr,column=13,value="="+"+".join(f"M{subs[b][0]}" for b in main)).number_format='#,##0'; base=sr; sr+=1
hwsum="+".join(f'SUMIFS(M{subs[b][1]}:M{subs[b][0]-1},N{subs[b][1]}:N{subs[b][0]-1},"Hardware")' for b in main)
ws.cell(row=sr,column=2,value="Installation and commissioning (% of hardware)"); c=ws.cell(row=sr,column=12,value=INSTALL); c.number_format='0%'; c.font=Font(color="0000FF"); c.fill=IF
ws.cell(row=sr,column=13,value=f"=({hwsum})*L{sr}").number_format='#,##0'; inst=sr; sr+=1
ws.cell(row=sr,column=2,value="Design, project management and systems integration"); c=ws.cell(row=sr,column=12,value=PM); c.number_format='0%'; c.font=Font(color="0000FF"); c.fill=IF
ws.cell(row=sr,column=13,value=f"=(M{base}+M{inst})*L{sr}").number_format='#,##0'; pm=sr; sr+=1
ws.cell(row=sr,column=2,value="Contingency"); c=ws.cell(row=sr,column=12,value=CONT); c.number_format='0%'; c.font=Font(color="0000FF"); c.fill=IF
ws.cell(row=sr,column=13,value=f"=(M{base}+M{inst}+M{pm})*L{sr}").number_format='#,##0'; cn=sr; sr+=1
ws.cell(row=sr,column=2,value="Total estimate, phases 1 and 2").font=Font(bold=True)
c=ws.cell(row=sr,column=13,value=f"=M{base}+M{inst}+M{pm}+M{cn}"); c.font=Font(bold=True); c.number_format='#,##0'
for col,w in zip("ABCDEFGHIJKLMN",[7,30,60,8,7,7,7,7,7,8,9,11,13,10]): ws.column_dimensions[col].width=w
ws.freeze_panes="E5"
wb.save(sys.argv[2]); print("saved")
