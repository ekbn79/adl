import json, sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
rs=json.load(open('risks.json'))
for r in rs: r['s']=r['L']*r['I']; r['rs']=r['rL']*r['rI']
rs.sort(key=lambda r:(-r['s'],r['id']))
rate=lambda s:"High" if s>=15 else ("Medium" if s>=8 else "Low")
col={"High":"F8CBAD","Medium":"FFE699","Low":"C6E0B4"}
d=Document()
sec=d.sections[0]; sec.orientation=WD_ORIENT.LANDSCAPE
sec.page_width, sec.page_height = Cm(29.7), Cm(21.0)
for m in ("left_margin","right_margin","top_margin","bottom_margin"): setattr(sec,m,Cm(1.5))
st=d.styles['Normal']; st.font.name='Calibri'; st.font.size=Pt(9.5)
d.add_heading('ADL Landside & Access Platform: Risk Management Register',0)
d.add_paragraph('By Emmanuel Ndilowe KB, Dividend Group, Lilongwe').runs[0].bold=True
d.add_paragraph('Airports Developments Limited · Concept stage · December 2026')
d.add_heading('Method',1)
d.add_paragraph('Likelihood (L) and impact (I) are scored 1 to 5; score = L × I. High is 15 or more, medium 8 to 14, low under 8. '
 'Residual is the score after the listed mitigations. The project board reviews the register monthly and the ADL Board audit and risk committee quarterly. '
 'Risks are re-scored at each stage gate: investment decision, pilot acceptance and phase 2 go.')
d.add_heading('Summary',1)
hi=[r for r in rs if r['s']>=15]
d.add_paragraph(f"{len(rs)} risks are recorded. {len(hi)} rate high before treatment: " + "; ".join(f"{r['id']} {r['risk'].lower()}" for r in hi) + ". All fall to medium or low after mitigation.")
cnt={k:sum(1 for r in rs if rate(r['s'])==k) for k in col}; rc={k:sum(1 for r in rs if rate(r['rs'])==k) for k in col}
t=d.add_table(rows=1,cols=3); t.style='Light Grid Accent 1'
for i,h in enumerate(["Rating","Before mitigation","After mitigation"]): t.rows[0].cells[i].text=h
for k in col:
    c=t.add_row().cells; c[0].text=k; c[1].text=str(cnt[k]); c[2].text=str(rc[k])
def shade(cell,hexc):
    tcPr=cell._tc.get_or_add_tcPr(); s=OxmlElement('w:shd'); s.set(qn('w:val'),'clear'); s.set(qn('w:color'),'auto'); s.set(qn('w:fill'),hexc); tcPr.append(s)
d.add_heading('Register',1)
hd=["ID","Category","Risk","Cause","Effect","L×I","Rating","Mitigation","Owner","Residual"]
t=d.add_table(rows=1,cols=len(hd)); t.style='Table Grid'
for i,h in enumerate(hd):
    c=t.rows[0].cells[i]; c.text=h; c.paragraphs[0].runs[0].bold=True; shade(c,"D9E1F2")
for r in rs:
    c=t.add_row().cells
    vals=[r['id'],r['cat'],r['risk'],r['cause'],r['effect'],f"{r['L']}×{r['I']} = {r['s']}",rate(r['s']),r['mit'],r['owner'],f"{r['rL']}×{r['rI']} = {r['rs']} ({rate(r['rs'])})"]
    for i,v in enumerate(vals): c[i].text=v
    shade(c[6],col[rate(r['s'])]); shade(c[9],col[rate(r['rs'])])
widths=[1.1,2.0,3.6,3.2,3.2,1.5,1.5,6.8,2.2,1.9]
t.autofit=False
for i,w in enumerate(widths): t.columns[i].width=Cm(w)
for row in t.rows:
    for i,w in enumerate(widths): row.cells[i].width=Cm(w)
    for cell in row.cells:
        for p in cell.paragraphs:
            for run in p.runs: run.font.size=Pt(8.5)
# repeat header
trPr=t.rows[0]._tr.get_or_add_trPr(); h=OxmlElement('w:tblHeader'); h.set(qn('w:val'),'true'); trPr.append(h)
d.add_heading('Programme controls',1)
for s in ["Stage gates with a go or no-go decision after the traffic survey, after the KIA pilot and before phase 2.",
          "15% contingency held by the project board, released only against a logged risk.",
          "Independent assurance of security, data protection and payment-card compliance before go-live.",
          "Risk owners report status and trend on each high and medium risk at every project board."]:
    d.add_paragraph(s, style='List Bullet')
d.save(sys.argv[1]); print("ok")
