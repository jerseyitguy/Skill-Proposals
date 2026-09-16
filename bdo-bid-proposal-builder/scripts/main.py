#!/usr/bin/env python3
import sys, re
from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# 1. Embedded Configuration
cfg = {
  "body_font": "Trebuchet MS",
  "heading_font": "Trebuchet MS",
  "body_size": 10.5,
  "title_size": 28,
  "h1_size": 20,
  "h2_size": 15,
  "h3_size": 12,
  "bdo_red": "E81A3B",
  "charcoal": "20242A",
  "light_grey": "F2F2F2",
  "white": "FFFFFF",
  "page_margin_cm": 2.0,
  "footer_text": "BDO | Proposal",
  "table_header_fill": "20242A"
}

# --- HELPER FUNCTIONS ---

def set_cell_bg(cell, color_hex):
    """Fills a table cell with a solid hex color."""
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color_hex)
    cell._tc.get_or_add_tcPr().append(shd)

def remove_table_borders(table):
    """Strips all borders from a table to make it act like a layout container."""
    for border in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        tag = OxmlElement(f'w:{border}')
        tag.set(qn('w:val'), 'none')
        table._tbl.tblPr.get_or_add_tblBorders().append(tag)

def add_callout_box(doc, title, body):
    """Creates the grey callout box with the thick red left border."""
    table = doc.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    table.columns[0].width = Cm(0.8)  # Thin red border cell
    table.columns[1].width = Cm(15.0) # Grey content cell
    
    remove_table_borders(table)
    
    left_cell, right_cell = table.cell(0, 0), table.cell(0, 1)
    set_cell_bg(left_cell, cfg["bdo_red"])
    set_cell_bg(right_cell, cfg["light_grey"])
    
    # Format Title
    p = right_cell.paragraphs[0]
    p.space_after = Pt(3)
    run_title = p.add_run(title)
    run_title.font.name = cfg["body_font"]
    run_title.font.size = Pt(10.5)
    run_title.font.bold = True
    run_title.font.color.rgb = RGBColor.from_string(cfg["charcoal"])
    
    # Format Body
    p2 = right_cell.add_paragraph(body)
    run_body = p2.runs[0]
    run_body.font.name = cfg["body_font"]
    run_body.font.size = Pt(9.5)
    run_body.font.color.rgb = RGBColor.from_string(cfg["charcoal"])

# --- MAIN EXECUTION ---

if len(sys.argv) < 2:
    print("Usage: python script.py input.md [output.docx]")
    sys.exit(1)

src = Path(sys.argv[1])
out = Path(sys.argv[2] if len(sys.argv) > 2 else "proposal.docx")

doc = Document()
sec = doc.sections[0]
sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = Cm(cfg["page_margin_cm"])

# 2. Map Styles
styles = doc.styles
for key, size, col in [
    ("Normal", cfg["body_size"], cfg["charcoal"]), 
    ("Heading 1", cfg["h1_size"], cfg["bdo_red"]), # H1 maps to BDO Red for "Contents"
    ("Heading 2", cfg["h2_size"], cfg["charcoal"]), 
    ("Heading 3", cfg["h3_size"], cfg["charcoal"])
]:
    if key in styles:
        styles[key].font.name = cfg["heading_font"] if key != "Normal" else cfg["body_font"]
        styles[key].font.size = Pt(size)
        styles[key].font.color.rgb = RGBColor.from_string(col)

# 3. Setup Footer
footer = sec.footer.paragraphs[0]
footer.text = cfg["footer_text"]
footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
for run in footer.runs:
    run.font.name = cfg["body_font"]

# 4. Parse Markdown Document
lines = src.read_text(encoding="utf-8").splitlines() if src.exists() else []
i = 0

while i < len(lines):
    s = lines[i].rstrip()
    if not s: 
        i += 1
        continue
        
    # --- TABLE PARSING ---
    if s.startswith("|") and i + 1 < len(lines) and re.match(r"^\|?\s*:?-+", lines[i+1]):
        rows = []
        while i < len(lines) and lines[i].lstrip().startswith("|"):
            cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
            if not all(re.fullmatch(r":?-+:?", c.replace(" ", "")) for c in cells): 
                rows.append(cells)
            i += 1
        table = doc.add_table(rows=len(rows), cols=max(map(len, rows)))
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.style = "Table Grid"
        for r, row in enumerate(rows):
            for c, val in enumerate(row):
                cell = table.cell(r, c)
                cell.text = re.sub(r"[*_`]", "", val)
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs: run.font.name = cfg["body_font"]
                if r == 0:
                    set_cell_bg(cell, cfg["table_header_fill"])
                    for run in cell.paragraphs[0].runs: 
                        run.font.bold = True
                        run.font.color.rgb = RGBColor.from_string(cfg["white"])
        continue
        
    # --- CALLOUT BOX PARSING ---
    # Triggered by blockquotes starting with "> About this demo"
    if s.startswith("> About this demo") or s.startswith("> Callout:"):
        title = s.replace("> About this demo:", "").replace("> Callout:", "").replace(">", "").strip()
        if not title: title = "About this demo"
        body = []
        i += 1
        while i < len(lines) and lines[i].startswith(">"):
            body.append(lines[i].replace(">", "").strip())
            i += 1
        add_callout_box(doc, title, " ".join(body))
        continue
        
    # --- PROPOSAL OVERVIEW EYEBROW ---
    if s.upper() == "PROPOSAL OVERVIEW":
        p = doc.add_paragraph(s)
        run = p.runs[0]
        run.font.name = cfg["heading_font"]
        run.font.size = Pt(9)
        run.font.bold = True
        run.font.color.rgb = RGBColor.from_string(cfg["bdo_red"])
        i += 1
        continue

    # --- CUSTOM TOC LIST (01, 02, etc.) ---
    m_toc = re.match(r"^(0\d|\d\d)\s+(.*)", s)
    if m_toc:
        num, text = m_toc.group(1), m_toc.group(2)
        p = doc.add_paragraph()
        run_num = p.add_run(num + "   ")
        run_num.font.color.rgb = RGBColor.from_string(cfg["bdo_red"])
        run_num.font.bold = True
        run_num.font.name = cfg["body_font"]
        run_text = p.add_run(text)
        run_text.font.color.rgb = RGBColor.from_string(cfg["charcoal"])
        run_text.font.name = cfg["body_font"]
        i += 1
        continue

    # --- HEADINGS ---
    m = re.match(r"^(#{1,3})\s+(.*)", s)
    if m:
        level = len(m.group(1))
        text = m.group(2)
        h = doc.add_heading(text, level=level)
        for run in h.runs: run.font.name = cfg["heading_font"]
            
    # --- STANDARD BULLETS / NUMBERS ---
    elif re.match(r"^[-*]\s+", s): 
        p = doc.add_paragraph(re.sub(r"^[-*]\s+", "", s), style="List Bullet")
        for run in p.runs: run.font.name = cfg["body_font"]
    elif re.match(r"^\d+\.\s+", s): 
        p = doc.add_paragraph(re.sub(r"^\d+\.\s+", "", s), style="List Number")
        for run in p.runs: run.font.name = cfg["body_font"]
        
    # --- NORMAL TEXT ---
    else: 
        p = doc.add_paragraph(re.sub(r"\*\*(.*?)\*\*", r"\1", s))
        for run in p.runs: run.font.name = cfg["body_font"]
        
    i += 1

doc.save(out)
print(f"Document saved successfully to {out}")