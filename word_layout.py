"""Word objects positioned in PDF page coordinates (points)."""
from io import BytesIO
import re
from collections import defaultdict
from statistics import median

from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt


def cell_alignments(bounds, left, right, size):
    """Infer paragraph alignment from visible line extents in the actual (possibly merged) cell."""
    choices = []
    for start, end in bounds:
        a, b = max(0, start-left), max(0, right-end)
        # A line filling the available width is compatible with all three
        # alignments. A shorter line in the same paragraph is stronger evidence.
        if a+b < max(size, min(2*size, (right-left)*.18)):
            choices.append(None)
        elif abs(a-b) <= max(size*.35, min(a,b)*.45):
            choices.append(Align.CENTER)
        else:
            choices.append(Align.LEFT if a<b else Align.RIGHT)
    clear = [i for i, val in enumerate(choices) if val is not None]
    if clear:
        return [val if val is not None else choices[min(clear, key=lambda j: abs(j-i))]
                for i,val in enumerate(choices)]
    delta = median((a-left)-(right-b) for a,b in bounds) if bounds else 0
    fallback = Align.CENTER if abs(delta)<=size*.25 else Align.LEFT if delta<0 else Align.RIGHT
    return [fallback]*len(bounds)


def page_section(doc, first, width, height, margin=0):
    sec = doc.sections[0] if first else doc.add_section(WD_SECTION.NEW_PAGE)
    sec.page_width, sec.page_height = Pt(width), Pt(height)
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Pt(margin)
    cols = sec._sectPr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        sec._sectPr.insert_element_before(cols, "w:docGrid")
    cols.clear()
    cols.set(qn("w:num"), "1")
    return sec


def anchor_paragraph(doc):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = Pt(1)
    p.paragraph_format.space_after = Pt(0)
    return p


def picture(anchor, data, x, y, width, height):
    drawing = anchor.add_run().add_picture(BytesIO(data), Pt(width), Pt(height))._inline
    drawing.tag = qn("wp:anchor")
    for key, value in dict(distT=0, distB=0, distL=0, distR=0, simplePos=0, relativeHeight=0,
                           behindDoc=1, locked=0, layoutInCell=1, allowOverlap=1).items():
        drawing.set(key, str(value))
    position = OxmlElement("wp:simplePos")
    position.set("x", "0")
    position.set("y", "0")
    drawing.insert(0, position)
    for index, (axis, points) in enumerate((("H", x), ("V", y)), 1):
        position = OxmlElement("wp:position" + axis)
        position.set("relativeFrom", "page")
        offset = OxmlElement("wp:posOffset")
        offset.text = str(int(Pt(points)))
        position.append(offset)
        drawing.insert(index, position)
    drawing.find(qn("wp:docPr")).addprevious(OxmlElement("wp:wrapNone"))


def text_frame(doc, x, y, width, line_height):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = Pt(max(1, line_height))
    frame = OxmlElement("w:framePr")
    for key, value in dict(x=round(x*20), y=round(y*20), w=max(20, round(width*20)),
                           hAnchor="page", vAnchor="page", hSpace=0, vSpace=0, wrap="none").items():
        frame.set(qn("w:"+key), str(value))
    p._p.get_or_add_pPr().insert(0, frame)
    return p


def position_table(table, xs, ys):
    pr = table._tbl.tblPr
    pos = OxmlElement("w:tblpPr")
    for key, value in dict(horzAnchor="page", vertAnchor="page", tblpX=round(xs[0]*20),
                           tblpY=round(ys[0]*20), leftFromText=0, rightFromText=0,
                           topFromText=0, bottomFromText=0).items():
        pos.set(qn("w:"+key), str(value))
    pr.insert_element_before(pos, "w:tblW", "w:tblLayout")
    indent = pr.find(qn("w:tblInd"))
    if indent is not None:
        pr.remove(indent)
    pref = pr.find(qn("w:tblW"))
    pref.set(qn("w:type"), "dxa")
    pref.set(qn("w:w"), str(round((xs[-1]-xs[0])*20)))
    table.autofit = False
    for col, left, right in zip(table.columns, xs, xs[1:]):
        col.width = Pt(right-left)
    for row, top, bottom in zip(table.rows, ys, ys[1:]):
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        row.height = Pt(bottom-top)


def native_table_edges(block):
    xs = [None] * (block.num_cols + 1)
    ys = [None] * (block.num_rows + 1)
    for r, row in enumerate(block):
        for c, cell in enumerate(row):
            if cell:
                rows, cols = cell.merged_cells
                if rows < 1 or cols < 1 or c + cols >= len(xs) or r + rows >= len(ys):
                    return None
                xs[c], xs[c+cols] = cell.bbox.x0, cell.bbox.x1
                ys[r], ys[r+rows] = cell.bbox.y0, cell.bbox.y1
    if any(a is None or b is None or b <= a for edges in (xs, ys) for a,b in zip(edges, edges[1:])):
        return None
    return xs, ys


def align_native_cells(block, table):
    for i, row in enumerate(block):
        for j, cell in enumerate(row):
            if not cell:
                continue
            dest = table.cell(i,j)
            text_blocks = [b for b in cell.blocks if b.is_text_block and b.text.strip()]
            paragraphs = [p for p in dest.paragraphs if p.text.strip()]
            if len(text_blocks)!=len(paragraphs):
                continue
            for text,p in zip(text_blocks,paragraphs):
                bounds, sizes = [], []
                for line in text.lines:
                    chars = [ch for s in line.spans for ch in getattr(s,"chars",()) if ch.c.strip()]
                    if chars and line.is_horizontal_text:
                        bounds.append((min(ch.bbox.x0 for ch in chars),max(ch.bbox.x1 for ch in chars)))
                        sizes.extend(s.size for s in line.spans if hasattr(s,"size"))
                if bounds and sizes:
                    align = cell_alignments(bounds,cell.bbox.x0,cell.bbox.x1,median(sizes))
                    # Preserve distinct paragraphs. A wrapped paragraph is best
                    # classified by its short line, where the margins are visible.
                    p.alignment = align[min(range(len(bounds)),key=lambda k:bounds[k][1]-bounds[k][0])]


def near_margin(y, bottom, height):
    depth = min(80, height * .12)
    if bottom <= depth:
        return "header"
    if y >= height - depth:
        return "footer"


def remember_margin(candidates, p, doc_section, page, x, top, bottom, width, height):
    kind = near_margin(top, bottom, height)
    if kind and p.text.strip():
        candidates.append((kind, doc_section, page, x / width, (top+bottom)/(2*height), p))


def running_margins(candidates):
    groups = defaultdict(list)
    selected = []
    for item in candidates:
        kind, _, _, _, _, p = item
        text = re.sub(r"\s+", "", p.text).casefold()
        if re.fullmatch(r"[-–—·]*(?:第\d+页(?:[/／,，]?共\d+页)?|page\d+(?:of\d+)?|\d+[/／]\d+|\d+)[-–—·]*", text):
            selected.append(item)
        else:
            groups[kind, re.sub(r"\d+", "#", text)].append(item)
    for group in groups.values():
        for item in group:
            if any(other[2] != item[2] and abs(other[4]-item[4]) < .035 for other in group):
                selected.append(item)
    return selected


def positioned_native_page(doc, parsed, page_number, candidates):
    blocks = [b for section in parsed.sections for col in section for b in col.blocks]
    tables = [b for b in blocks if b.is_table_block]
    lines = [line for b in blocks if not b.is_table_block for line in b.lines]
    if max(parsed.width, parsed.height) > 1584:
        return False
    edges = {id(b): native_table_edges(b) for b in tables}
    if not all(edges.values()) or any(not line.is_horizontal_text for b in blocks
                                      if not b.is_table_block for line in b.lines):
        return False
    page_section(doc, page_number == 1, parsed.width, parsed.height)
    sec_index = len(doc.sections)-1
    anchor = anchor_paragraph(doc)
    for image in parsed.float_images:
        r = image.bbox
        picture(anchor, image.image, r.x0, r.y0, r.width, r.height)
    for b in blocks:
        if b.is_table_block:
            table = doc.add_table(rows=b.num_rows, cols=b.num_cols)
            b.make_docx(table)
            align_native_cells(b,table)
            position_table(table, *edges[id(b)])
            continue
        for line in b.lines:
            p = None
            for span in line.spans:
                r = span.bbox
                if hasattr(span, "image"):
                    picture(anchor, span.image, r.x0, r.y0, r.width, r.height)
                else:
                    if p is None:
                        # The frame starts on the PDF baseline, adjusted for Word's ascent.
                        baseline = span.chars[0].origin[1] if span.chars else r.y1 - .2*span.size
                        top = max(0, baseline - span.size)
                        height = max(s.size for s in line.spans if hasattr(s, "size")) * 1.18
                        width = min(parsed.width-r.x0, max(1, line.bbox.x1-r.x0))
                        p = text_frame(doc, r.x0, top, width, height)
                    span.make_docx(p)
            if p is not None:
                remember_margin(candidates, p, sec_index, page_number, line.bbox.x0, line.bbox.y0,
                                line.bbox.y1, parsed.width, parsed.height)
    return True
