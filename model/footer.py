import sys
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
TEXT="Dividend Group, Lilongwe  ·  In partnership with Nyezitech Solutions  ·  Page "
def field(run,instr):
    for t,v in (("begin",None),(None,instr),("end",None)):
        if t:
            e=OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'),t); run._r.append(e)
        else:
            e=OxmlElement('w:instrText'); e.set(qn('xml:space'),'preserve'); e.text=v; run._r.append(e)
for path in sys.argv[1:]:
    d=Document(path)
    for sec in d.sections:
        ft=sec.footer; ft.is_linked_to_previous=False
        for p in ft.paragraphs: p._p.getparent().remove(p._p)
        p=ft.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        r=p.add_run(TEXT); r.font.size=Pt(8); r.font.color.rgb=RGBColor(90,90,90)
        r2=p.add_run(); r2.font.size=Pt(8); field(r2,"PAGE")
    d.save(path); print("footer",path)
