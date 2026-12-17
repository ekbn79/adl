import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
ROLES=[("ED","Engagement Director",650),("PM","Programme Manager",500),("CF","Commercial and Finance Specialist",500),
       ("TA","Technical Architect (ANPR, access control, e-gates)",550),("PR","Procurement Specialist",450),
       ("CY","Cyber Security and Data Protection Specialist",550),("CM","Change and Training Lead",350),("AN","Analyst",250)]
RATE={k:r for k,_,r in ROLES}
PH=[
("A","Strategy and investment decision","Jan to Mar 2027","Gate 1: invest",
 ["Validate the business case with ADL's actual parking revenue, passenger and vehicle data; re-run the financial model and scenarios",
  "Specify, procure and supervise the 4-week ANPR traffic survey at KIA and Chileka",
  "Lead the data protection impact assessment for biometrics and ANPR",
  "Prepare the case and stakeholder consultation for the security facilitation charge, precinct charge and airline e-gate fee (DCA, Ministry of Transport, airlines)",
  "Funding strategy: ADL capex, vendor finance, revenue-share concession for parking, grant or development-finance options for security assets",
  "Market sounding with PARCS, access control, e-gate and payment providers, including Mobipeya (API, fees, Reserve Bank of Malawi authorisation)",
  "Board paper and Gate 1 recommendation"],
 ["Validated business case and updated model","Traffic survey report","DPIA report","Charges consultation pack","Funding options paper","Market sounding report","Gate 1 board paper"],
 {"ED":8,"PM":20,"CF":25,"TA":12,"PR":5,"CY":10,"CM":3,"AN":30}),
("B","Procurement","Apr to Jul 2027","Contract award",
 ["Final functional and technical specifications on open standards (ONVIF, OSDP, IATA BCBP, ISO/IEC 30107, PCI DSS)",
  "Tender documents, priced bill of quantities and evaluation criteria in line with public procurement rules",
  "Separate lots for hardware, engines and the ADL platform build to avoid lock-in",
  "Bid clarifications, technical and financial evaluation, due diligence",
  "Contract negotiation: price fixing in USD, milestone payments, SLAs, liquidated damages, data ownership, source code escrow"],
 ["Specifications","Tender documents and BoQ","Evaluation report","Negotiated contracts"],
 {"ED":6,"PM":20,"CF":8,"TA":30,"PR":35,"CY":8,"CM":0,"AN":20}),
("C","Implementation oversight and pilot","Aug 2027 to Sep 2028","Gate 2: pilot accepted; phase 1 live",
 ["Programme management office: plan, risks, issues, budget and contingency control, monthly reports to the project board",
  "Owner's engineer: design reviews, factory and site acceptance tests, ANPR read-rate and revenue-match acceptance (97% and 95%)",
  "Oversight of payment integrations: Airtel Money, TNM Mpamba, card acquirer and, if taken, Mobipeya scan-to-pay",
  "Cyber security and data protection assurance before go-live, penetration test oversight",
  "Change management: cashier redeployment plan, taxi and tenant account scheme, staff ID re-carding, passenger communications",
  "Training of ADL operators, technicians and control-room staff; benefits baseline set"],
 ["PMO reports and risk register","Acceptance test reports","Gate 2 recommendation","Go-live readiness certificate","Training records","Benefits baseline"],
 {"ED":15,"PM":110,"CF":15,"TA":70,"PR":10,"CY":20,"CM":45,"AN":60}),
("D","Scale-up and benefits realisation","Oct 2028 to Dec 2029","Gate 3: go regional; handover",
 ["Oversight of phase 2 rollout at Mzuzu, Karonga and Likoma",
  "Revenue optimisation: dynamic pricing rules within board bands, pre-booking products, precinct charge launch",
  "Benefits realisation reporting against the business case: leakage recovered, yield, payment mix, exit times",
  "Contract and SLA management of the operations and maintenance provider",
  "Handover to ADL: operating model, procedures, knowledge transfer, close-out report"],
 ["Gate 3 recommendation","Quarterly benefits reports","Pricing playbook","Handover and close-out report"],
 {"ED":8,"PM":45,"CF":25,"TA":25,"PR":3,"CY":8,"CM":15,"AN":40}),
]
fees={}
for ph in PH: fees[ph[0]]=sum(RATE[k]*d for k,d in ph[6].items())
total=sum(fees.values()); exp=0.08
print(fees,total, total*(1+exp))
d=Document(); sec=d.sections[0]; sec.page_width,sec.page_height=Cm(21),Cm(29.7)
for m in ("left_margin","right_margin"): setattr(sec,m,Cm(2.2))
d.styles['Normal'].font.name='Calibri'; d.styles['Normal'].font.size=Pt(10.5)
def shade(c,h):
    p=c._tc.get_or_add_tcPr(); s=OxmlElement('w:shd'); s.set(qn('w:val'),'clear'); s.set(qn('w:color'),'auto'); s.set(qn('w:fill'),h); p.append(s)
def table(hdr,rows,w=None,boldlast=False):
    t=d.add_table(rows=1,cols=len(hdr)); t.style="Table Grid"
    for i,h in enumerate(hdr):
        c=t.rows[0].cells[i]; c.text=h; shade(c,"1F3864"); r=c.paragraphs[0].runs[0]; r.bold=True; r.font.color.rgb=RGBColor(255,255,255)
    for ri,row in enumerate(rows):
        c=t.add_row().cells
        for i,v in enumerate(row):
            c[i].text=str(v)
            if boldlast and ri==len(rows)-1: c[i].paragraphs[0].runs[0].bold=True; shade(c[i],"D9E1F2")
    if w:
        t.autofit=False
        for i,x in enumerate(w): t.columns[i].width=Cm(x)
        for row in t.rows:
            for i,x in enumerate(w): row.cells[i].width=Cm(x)
    for row in t.rows:
        for c in row.cells:
            for p in c.paragraphs:
                for r in p.runs: r.font.size=Pt(9.5)
    return t
f=lambda v:f"{v:,.0f}"
d.add_heading("Consulting Services Proposal: Strategic Implementation of the ADL Landside & Access Platform",0)
p=d.add_paragraph(); r=p.add_run("By Emmanuel Ndilowe KB, Dividend Group, Lilongwe"); r.bold=True
d.add_paragraph("Prepared for Airports Developments Limited (ADL) · December 2026")
d.add_heading("1. Purpose",1)
d.add_paragraph("Dividend Group offers to act as ADL's strategic implementation partner for the Landside & Access Platform: smart parking with ANPR, biometric e-gates and staff and vehicle access control at Kamuzu, Chileka, Mzuzu, Karonga and Likoma, including the Mobipeya scan-to-pay option. "
 "Our role is to protect ADL's interests from investment decision to handover: make sure the business case is true, the money is released only when each gate is passed, vendors deliver what was bought, and the benefits reach ADL's revenue line.")
d.add_heading("2. Why a strategic partner",1)
for x in ["The programme is worth about USD 4.6 million and only pays back if new charges are approved; the investment needs a stage-gated, evidence-led path, not a single procurement.",
          "ADL keeps ownership of customers, tariffs and data; an independent adviser on ADL's side keeps vendors to open standards and avoids lock-in.",
          "Revenue leakage, payment integration and data protection are where such projects fail; they need dedicated commercial, cyber and change expertise.",
          "Independent acceptance testing gives the Board and auditors assurance that targets (97% plate reads, 95% exits matched) were met before payment."]:
    d.add_paragraph(x,style="List Bullet")
d.add_heading("3. Our role",1)
table(["Role","What it means for ADL"],[
 ("Programme strategist","Shapes the business case, funding and charges strategy and takes each gate decision to the Board"),
 ("Procurement adviser","Writes specifications, tender documents and BoQ; runs fair, compliant evaluation"),
 ("Owner's engineer and PMO","Controls plan, budget and risks; reviews designs; witnesses and signs acceptance tests"),
 ("Commercial and revenue adviser","Payment integrations, tariffs, dynamic pricing and revenue assurance"),
 ("Change partner","Prepares staff, taxi operators, tenants and passengers for the new way of working")],[4.5,12])
d.add_heading("4. Services by phase",1)
for code,name,when,gate,acts,dels,days in PH:
    d.add_heading(f"Phase {code}: {name} ({when})",2)
    d.add_paragraph(f"Ends at: {gate}").runs[0].italic=True
    d.add_paragraph("Activities").runs[0].bold=True
    for a in acts: d.add_paragraph(a,style="List Bullet")
    d.add_paragraph("Deliverables").runs[0].bold=True
    for a in dels: d.add_paragraph(a,style="List Number")
d.add_heading("Our partner: Nyezitech Solutions",2)
d.add_paragraph("Nyezitech Solutions is Dividend Group's local partner for parking management systems. It designs, installs and maintains parking and vehicle access systems: ticket dispensers and pay stations, boom barriers and automatic gates, ANPR, cashless payment including mobile money and QR scan-to-pay, tariff, season pass and validation management, RFID vehicle access control, live monitoring, and local installation, maintenance and support.")
d.add_paragraph("Within this engagement Nyezitech supports Dividend Group with site surveys, local technical knowledge and practical input on maintainability, within the fees below. The conflict-of-interest arrangements in section 7 apply.")
d.add_heading("5. Team",1)
table(["Role","Responsibility","Day rate (USD)"],[
 (n,{"ED":"Overall accountability, Board and stakeholder engagement","PM":"PMO, plans, reporting, vendor coordination","CF":"Business case, funding, charges, revenue assurance",
     "TA":"Design reviews, specifications, acceptance testing","PR":"Tender process and evaluation","CY":"DPIA, cyber assurance, PCI DSS scope","CM":"Change, communications, training","AN":"Data, modelling, survey analysis"}[k],f(r)) for k,n,r in ROLES],[5.5,8.5,2.5])
d.add_heading("6. Effort and indicative fees",1)
rows=[]
for k,n,r in ROLES:
    ds=[ph[6].get(k,0) for ph in PH]
    rows.append((n,*ds,sum(ds),f(sum(ds)*r)))
tdays=[sum(ph[6].values()) for ph in PH]
rows.append(("Total days",*tdays,sum(tdays),f(total)))
table(["Role","A","B","C","D","Days","Fees (USD)"],rows,[6,1.4,1.4,1.4,1.4,1.6,2.8],boldlast=True)
d.add_paragraph()
table(["Phase","Period","Professional fees (USD)","Fee basis"],[
 ("A. Strategy and investment decision","Jan to Mar 2027",f(fees["A"]),"Fixed fee"),
 ("B. Procurement","Apr to Jul 2027",f(fees["B"]),"Fixed fee"),
 ("C. Implementation oversight and pilot","Aug 2027 to Sep 2028",f(fees["C"]),"Time-based, capped"),
 ("D. Scale-up and benefits realisation","Oct 2028 to Dec 2029",f(fees["D"]),"Time-based, capped"),
 ("Reimbursable expenses (travel to Blantyre, Mzuzu, Karonga, Likoma), 8%","",f(total*exp),"At cost, capped"),
 ("Total","",f(total*(1+exp)),"")],[6.5,3.5,3.2,3.3],boldlast=True)
d.add_paragraph(f"Fees are indicative, exclude VAT, and equal about {total*(1+exp)/4597427:.0%} of the programme's capital cost. The financial model already carries USD 296,000 for design, project management and systems integration; part of that allowance can fund phases B and C, with the balance from ADL's operating budget for phase A.")
d.add_heading("7. Commercial terms",1)
for x in ["10% of each phase fee is held back and paid only when the phase's gate is passed (Gate 1, contract award, Gate 2 and go-live, Gate 3 and handover).",
          "Phase A can be bought on its own; ADL decides on phases B to D after Gate 1.",
          "Optional after handover: a revenue assurance retainer of 4 days a month (about USD 2,000 a month) to review exceptions, pricing and SLA performance.",
          "Dividend Group works in partnership with Nyezitech Solutions and declares this to ADL. If Nyezitech takes part in any bid, Dividend Group will not write the evaluation criteria for that lot, evaluate those bids or sign their acceptance tests; ADL appoints an independent evaluator for that work, and Dividend Group's fee falls by the days it does not deliver.",
          "All data, models and documents produced belong to ADL."]:
    d.add_paragraph(x,style="List Bullet")
d.add_heading("8. How we will measure success",1)
table(["Measure","Target"],[
 ("Gate 1 decision taken on verified ADL data","By end of March 2027"),
 ("Phase 1 live at KIA and Chileka","January 2028, within the approved budget and 15% contingency"),
 ("Exits matched to a paid session","At least 95%"),("Parking payments made digitally (mobile money, card, Mobipeya, pre-book)","At least 60% by year 3"),
 ("Restricted-zone entries traceable to a person and valid permit","100%"),("Benefits reported to the Board","Quarterly from go-live")],[10,6.5])
d.add_heading("9. Next steps",1)
for x in ["ADL confirms interest and shares current parking revenue, passenger and vehicle data.","Kick-off workshop with ADL management to confirm scope, governance and the Phase A plan.","Phase A contract signed; work starts January 2027."]:
    d.add_paragraph(x,style="List Number")
d.add_paragraph()
d.add_paragraph("Emmanuel Ndilowe KB\nDividend Group, Lilongwe")
d.save(sys.argv[1])
