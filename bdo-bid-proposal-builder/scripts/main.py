#!/usr/bin/env python3
import json, re, sys
from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
src, out = Path(sys.argv[1]), Path(sys.argv[2] if len(sys.argv)>2 else "proposal.docx")
base = Path(__file__).resolve().parents[1]
cfg = json.loads((base/"references/bdo-style.json").read_text())
doc = Document(); sec = doc.sections[0]
sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = Cm(cfg["page_margin_cm"])
styles = doc.styles
for key,size,col in [("Normal",cfg["body_size"],cfg["charcoal"]),("Title",cfg["title_size"],cfg["white"]),("Heading 1",cfg["h1_size"],cfg["bdo_red"]),("Heading 2",cfg["h2_size"],cfg["charcoal"]),("Heading 3",cfg["h3_size"],cfg["charcoal"])]:
    styles[key].font.name=cfg["heading_font"] if key!="Normal" else cfg["body_font"]; styles[key].font.size=Pt(size); styles[key].font.color.rgb=RGBColor.from_string(col)
footer=sec.footer.paragraphs[0]; footer.text=cfg["footer_text"]; footer.alignment=WD_ALIGN_PARAGRAPH.RIGHT
lines=src.read_text(encoding="utf-8").splitlines(); i=0; first=True
while i < len(lines):
    s=lines[i].rstrip()
    if not s: i+=1; continue
    if s.startswith("|") and i+1<len(lines) and re.match(r"^\|?\s*:?-+", lines[i+1]):
        rows=[]
        while i<len(lines) and lines[i].lstrip().startswith("|"):
            cells=[c.strip() for c in lines[i].strip().strip("|").split("|")]
            if not all(re.fullmatch(r":?-+:?",c.replace(" ","")) for c in cells): rows.append(cells)
            i+=1
        table=doc.add_table(rows=len(rows), cols=max(map(len,rows))); table.alignment=WD_TABLE_ALIGNMENT.CENTER; table.style="Table Grid"
        for r,row in enumerate(rows):
            for c,val in enumerate(row):
                cell=table.cell(r,c); cell.text=re.sub(r"[*_`]", "", val); cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
                if r==0:
                    shd=OxmlElement("w:shd"); shd.set(qn("w:fill"),cfg["charcoal"]); cell._tc.get_or_add_tcPr().append(shd)
                    for run in cell.paragraphs[0].runs: run.font.bold=True; run.font.color.rgb=RGBColor.from_string(cfg["white"])
        continue
    m=re.match(r"^(#{1,3})\s+(.*)",s)
    if m:
        level=len(m.group(1)); text=m.group(2)
        if first:
            p=doc.add_paragraph(text,"Title"); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; first=False
        else: doc.add_heading(text,level=level)
    elif re.match(r"^[-*]\s+",s): doc.add_paragraph(re.sub(r"^[-*]\s+","",s),style="List Bullet")
    elif re.match(r"^\d+\.\s+",s): doc.add_paragraph(re.sub(r"^\d+\.\s+","",s),style="List Number")
    else: doc.add_paragraph(re.sub(r"\*\*(.*?)\*\*",r"\1",s))
    i+=1
doc.save(out); print(out)
