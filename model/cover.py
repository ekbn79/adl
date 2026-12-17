from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
d=Document(); s=d.sections[0]; s.page_width,s.page_height=Cm(21),Cm(29.7)
for m in ("left_margin","right_margin"): setattr(s,m,Cm(2.5))
d.styles['Normal'].font.name='Calibri'
for _ in range(6): d.add_paragraph()
def p(t,size,bold=False,color=(31,56,100)):
    para=d.add_paragraph(); r=para.add_run(t); r.font.size=Pt(size); r.bold=bold; r.font.color.rgb=RGBColor(*color); return para
p("Airports Developments Limited",14)
p("ADL Landside & Access Platform",30,True)
p("Smart parking (ANPR), perimeter and terminal access control",16)
d.add_paragraph()
p("Concept, financial model, risk register and bill of quantities",13,color=(80,80,80))
p("Including the Mobipeya mobile scan-to-pay option and a consulting services proposal",13,color=(80,80,80))
for _ in range(6): d.add_paragraph()
p("By Emmanuel Ndilowe KB, Dividend Group, Lilongwe",13,True)
p("In partnership with Nyezitech Solutions",12)
p("Concept stage · December 2026",11,color=(80,80,80))
p("All costs in US dollars (2027 prices). Revenue baselines, traffic figures and quantities are planning assumptions to be confirmed by ADL.",9,color=(110,110,110))
d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
d.add_heading("Contents",1)
rows=[("1","Concept: scope, design, architecture, requirements, financial results, risk management, roadmap","3"),
      ("2","Financial model: inputs, cash flow and returns, operations by year","17"),
      ("3","Risk management register (19 risks)","21"),
      ("4","Bill of quantities (5 bills by airport, plus Mobipeya option)","24"),
      ("5","Consulting services proposal: strategic implementation by Dividend Group","28")]
t=d.add_table(rows=1,cols=3); t.style="Light List Accent 1"
for i,h in enumerate(["Part","Document","Page"]): t.rows[0].cells[i].text=h
for r in rows:
    c=t.add_row().cells
    for i,v in enumerate(r): c[i].text=v
d.add_paragraph()
d.add_heading("Headline results",2)
for x in ["Programme capital cost about USD 4.6 million (MWK 8 billion at MWK 1,750 per USD): phase 1 USD 3.9 million, phase 2 USD 0.7 million, plus a USD 0.9 million hardware refresh in 2034.",
          "Parking and ANPR pays for itself; access control (e-gates, doors, vehicle gates) is a security cost needing about USD 1.55 per departing passenger, or grant funding, to break even.",
          "The programme pays back in 2035 (IRR 10.2%) with a USD 1 security facilitation charge and a USD 0.50 precinct access charge; without new charges it does not pay back within 10 years.",
          "Mobipeya scan-to-pay is an option at about USD 39,000; its API, fees and Reserve Bank of Malawi authorisation must be confirmed with the provider.",
          "Five risks rate high before mitigation: kwacha depreciation, power outages, approval of new charges, biometric data protection and cyber attack."]:
    d.add_paragraph(x,style="List Bullet")
d.save("/tmp/pkg/0_cover.docx")
