"""Reconstruct horizontal printer output directly from glyphs and ruled cells."""
from collections import defaultdict
from itertools import groupby
from statistics import median
import unicodedata

import pymupdf as fitz
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align, WD_LINE_SPACING
from docx.shared import Pt, RGBColor

from font_match import glyph_advance, resolve
from word_layout import (anchor_paragraph, cell_alignments, page_section, picture, position_table,
                         remember_margin, text_frame)


def setting(parent, name, **values):
    child = OxmlElement("w:" + name)
    for key, value in values.items():
        child.set(qn("w:" + key), str(value))
    parent.append(child)
    return child


def is_rule(path):
    box = path["rect"]
    return (len(path["items"]) <= 4 and all(i[0] in ("l", "re", "qu") for i in path["items"])
            and (box.height < 2 or box.width < 2 or path["items"][0][0] == "re"))


def source_flags(span):
    flags = span["flags"]
    ink = span.get("char_flags", 0)
    both = fitz.mupdf.FZ_STEXT_FILLED | fitz.mupdf.FZ_STEXT_STROKED
    if ink & fitz.mupdf.FZ_STEXT_BOLD or ink & both == both:
        flags |= fitz.TEXT_FONT_BOLD
    return flags


def ruled_tables(page, rules):
    # Some PDF writers paint very thin rectangles instead of stroking lines.
    # Their long axes are boundaries. A wide filled cell is just shading.
    lines = []
    for path in rules:
        r = path["rect"]
        if path["type"]!="f" or len(path["items"])!=1 or path["items"][0][0]!="re":
            continue
        if r.width>6 and 0<r.height<=2 and r.width>5*r.height:
            y=(r.y0+r.y1)/2
            lines.append(((r.x0,y),(r.x1,y)))
        elif r.height>6 and 0<r.width<=2 and r.height>5*r.width:
            x=(r.x0+r.x1)/2
            lines.append(((x,r.y0),(x,r.y1)))
    return page.find_tables(paths=rules,strategy="lines_strict",add_lines=lines).tables if rules else []


def glyph_styles(line, outlines, fonts, squeeze=0):
    chars = [(s, c) for s in line["spans"] for c in s["chars"]]
    families = {id(s):resolve(fonts.get(s["font"]) or s["font"], "".join(c["c"] for c in s["chars"]), s["flags"])
                for s in line["spans"]}
    for i, (span, char) in enumerate(chars):
        size, font = span["size"], families[id(span)]
        box, (x, base) = fitz.Rect(char["bbox"]), char["origin"]
        bold = bool(source_flags(span) & 16) or (span["font"],char["origin"]) in outlines
        size = max(1, round(size * 2) / 2)
        # The PDF may justify an entire line by adjusting individual advances.
        # Express this in Word as character spacing, including compressed punctuation.
        advance = chars[i+1][1]["origin"][0]-x if i+1 < len(chars) else box.width
        c = char["c"]
        design = size if unicodedata.east_asian_width(c) in "WFA" else size * .5
        measured = glyph_advance(font,c)
        if measured is not None:
            design = size * measured
        tracking = round((advance-design-squeeze)*20)
        style = (font, size, bold, bool(span["flags"] & 2), span["color"], tracking)
        yield style, c


def write_line(p, line, outlines, fonts, squeeze=0):
    pr = p._p.get_or_add_pPr()
    for name in ("autoSpaceDE","autoSpaceDN","snapToGrid"):
        if pr.find(qn("w:"+name)) is None:
            setting(pr,name,val=0)
    for style, group in groupby(glyph_styles(line, outlines, fonts, squeeze), key=lambda g: g[0]):
        font, size, bold, italic, color, tracking = style
        content = "".join(c for _, c in group)
        run = p.add_run(content)
        run.font.name, run.font.size = font, Pt(size)
        run.bold, run.italic = bold, italic
        run.font.cs_bold = bold
        run.font.color.rgb = RGBColor.from_string(f"{color:06X}")
        rpr = run._r.get_or_add_rPr()
        rpr.rFonts.set(qn("w:eastAsia"), font)
        if tracking:
            setting(rpr, "spacing", val=tracking)


def coordinates(line):
    spans = line["spans"]
    x, baseline = spans[0]["origin"]
    size = max(s["size"] for s in spans)
    return x, baseline, size


def cell_fragments(line, cells):
    # A PDF text line can run across multiple table columns.
    relevant = [c for c in cells if fitz.Rect(c).intersects(fitz.Rect(line["bbox"]))]
    if not relevant:
        yield None, line
        return
    chars = []
    for span in line["spans"]:
        for char in span["chars"]:
            x, baseline = char["origin"]
            key = next((c for c in relevant if c[0] <= x+1 < c[2] and c[1] < baseline <= c[3]), None)
            chars.append((key, span, char))
    for key, group in groupby(chars, key=lambda item: item[0]):
        spans = []
        bounds = fitz.Rect()
        for _, chunk in groupby(group, key=lambda item: id(item[1])):
            items = list(chunk)
            glyphs = [item[2] for item in items]
            box = fitz.Rect()
            for ch in glyphs:
                box |= fitz.Rect(ch["bbox"])
            spans.append(dict(items[0][1], chars=glyphs, origin=glyphs[0]["origin"], bbox=tuple(box)))
            bounds |= box
        yield key, dict(line, spans=spans, bbox=tuple(bounds))


def cell_lines(fragments):
    rows = []
    for line in sorted(fragments,key=lambda l:(coordinates(l)[1],coordinates(l)[0])):
        _,y,size = coordinates(line)
        if rows and abs(coordinates(rows[-1][0])[1]-y)<size*.2:
            rows[-1].append(line)
        else:
            rows.append([line])
    lines = []
    for row in rows:
        row.sort(key=lambda line:line["bbox"][0])
        box = fitz.Rect()
        for line in row:
            box |= fitz.Rect(line["bbox"])
        lines.append(dict(row[0],bbox=tuple(box),spans=[s for line in row for s in line["spans"]]))
    return lines


def draw_table(doc, source, contents, outlines, fonts, rules):
    cells = source.cells
    xs = sorted({c[i] for c in cells for i in (0, 2)})
    ys = sorted({c[i] for c in cells for i in (1, 3)})
    table = doc.add_table(rows=len(ys)-1, cols=len(xs)-1)
    table.style = "Table Grid"
    position_table(table, xs, ys)
    margins = setting(table._tbl.tblPr, "tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        setting(margins, side, w=0, type="dxa")
    widths = [path["width"] for path in rules if path.get("width") and
              (fitz.Rect(source.bbox)+(-1,-1,1,1)).contains(path["rect"])]
    if widths:
        borders = setting(table._tbl.tblPr,"tblBorders")
        for side in ("top","bottom","left","right","insideH","insideV"):
            setting(borders,side,val="single",sz=max(2,min(96,round(median(widths)*8))))
    content = {box:cell_lines(contents[box]) for box in cells}
    pitches = [(coordinates(b)[1]-coordinates(a)[1])/coordinates(a)[2]
               for lines in content.values() for a,b in zip(lines,lines[1:])]
    typical = median(p for p in pitches if .7<p<3) if any(.7<p<3 for p in pitches) else 1.18
    for row in table.rows:
        for cell, left, right in zip(row.cells, xs, xs[1:]):
            cell.width = Pt(right-left)
    for box in cells:
        x0, y0, x1, y1 = box
        r, c = ys.index(y0), xs.index(x0)
        cell = table.cell(r, c)
        end = ys.index(y1)-1, xs.index(x1)-1
        if end != (r, c):
            cell = cell.merge(table.cell(*end))
        lines = content[box]
        if not lines:
            continue
        bounds = []
        for line in lines:
            ink = [ch["bbox"] for span in line["spans"] for ch in span["chars"] if ch["c"].strip()]
            bounds.append((min(b[0] for b in ink), max(b[2] for b in ink)) if ink
                          else (line["bbox"][0], line["bbox"][2]))
        baselines = [coordinates(l)[1] for l in lines]
        size = max(coordinates(l)[2] for l in lines)
        gaps = [b-a for a,b in zip(baselines,baselines[1:])]
        pitch = median(gaps) if gaps else size*typical
        aligns = cell_alignments(bounds, x0, x1, size)
        mar = setting(cell._tc.get_or_add_tcPr(),"tcMar")
        for side,inset in (("left",min(a for a,b in bounds)-x0 if all(v==Align.LEFT for v in aligns) else 0),
                           ("right",x1-max(b for a,b in bounds) if all(v==Align.RIGHT for v in aligns) else 0)):
            setting(mar,side,w=max(0,round(inset*20)),type="dxa")
        top_gap = baselines[0]-size-y0
        bottom_gap = y1-baselines[-1]-size*.2
        cell.vertical_alignment = (WD_CELL_VERTICAL_ALIGNMENT.CENTER if abs(top_gap-bottom_gap)<size
                                   else WD_CELL_VERTICAL_ALIGNMENT.TOP if top_gap<bottom_gap
                                   else WD_CELL_VERTICAL_ALIGNMENT.BOTTOM)
        for i,(line,align) in enumerate(zip(lines,aligns)):
            if i and align==aligns[i-1]:
                p.runs[-1].add_break()
            else:
                p = cell.add_paragraph() if i else cell.paragraphs[0]
                pf = p.paragraph_format
                pf.space_before = pf.space_after = Pt(0)
                pf.line_spacing = Pt(max(1,pitch))
                pf.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
                pf.alignment = align
                pf.widow_control = False
            write_line(p,line,outlines,fonts)


def residual_art(page, rectangles, anchor):
    # Render only leftover vector artwork, with the text and bitmaps removed.
    # Disjoint regions stay separate so they cannot cover intervening text.
    if not rectangles:
        return
    with fitz.open() as copy:
        copy.insert_pdf(page.parent, from_page=page.number, to_page=page.number)
        clean = copy[0]
        clean.add_redact_annot(clean.rect, fill=False)
        clean.apply_redactions(images=1, graphics=0, text=0)
        for rect in rectangles:
            rect = (rect + (-1, -1, 1, 1)) & clean.rect
            if not rect.is_empty:
                pix = clean.get_pixmap(matrix=fitz.Matrix(2, 2), clip=rect, alpha=True)
                picture(anchor, pix.tobytes("png"), rect.x0, rect.y0, rect.width, rect.height)


def print_page(doc, page, number, candidates, fonts, native=None):
    if page.rotation or max(page.rect.width, page.rect.height) > 1584:
        return False
    paths = page.get_drawings()
    rules = [p for p in paths if is_rule(p)]
    tables = ruled_tables(page,rules)
    if native is not None:
        # Use the physical ruling only when it accounts for the parsed tables.
        # Retain the layout parser for multi-column text and borderless tables.
        ruled = [fitz.Rect(t.bbox) for t in tables if t.row_count>1 and t.col_count>1]
        if not ruled or any(len(section)>1 for section in native.sections):
            return False
        for section in native.sections:
            for column in section:
                for block in column.blocks:
                    if block.is_table_block and not any(box.intersects(block.bbox) for box in ruled):
                        return False
    blocks = page.get_text("rawdict",flags=fitz.TEXTFLAGS_RAWDICT | fitz.TEXT_COLLECT_STYLES)["blocks"]
    lines = [l for b in blocks for l in b.get("lines", ()) if l["spans"]]
    if not lines or any(l["dir"][0] < .9999 for l in lines):
        return False
    cells = {cell: [] for t in tables for cell in t.cells}
    body = []
    glyph_boxes = defaultdict(list)
    for line in lines:
        for cell, fragment in cell_fragments(line, cells):
            (cells[cell] if cell else body).append(fragment)
        for s in line["spans"]:
            for ch in s["chars"]:
                bounds = fitz.Rect(ch["bbox"])
                for band in range(int(bounds.y0//24), int(bounds.y1//24)+1):
                    glyph_boxes[band].append((bounds,s,ch))
    outlines = set()
    # Cairo strokes immediately after filling the corresponding glyph. Use
    # this sequence to disambiguate punctuation and overlapping character boxes.
    painted = {s["seqno"]:(s["font"],s["chars"][-1][0],s["chars"][-1][2])
               for s in page.get_texttrace() if s["type"]==0 and s["chars"]}
    artwork = []
    for path in paths:
        r = path["rect"]
        if is_rule(path) and any((fitz.Rect(t.bbox) + (-1,-1,1,1)).contains(r)
                                 for t in tables):
            continue
        center = (r.tl + r.br) * .5
        hits = [(s,c) for b,s,c in glyph_boxes[int(center.y//24)]
                if b.contains(center) and max(r.width,r.height)<=s["size"]*1.15]
        if hits and path["type"] == "s" and len(path["items"]) > 4:
            prior = painted.get(path["seqno"]-1)
            exact = next(((s,c) for s,c in hits if prior and s["font"]==prior[0] and
                          c["c"]==chr(prior[1]) and abs(fitz.Point(c["origin"])-prior[2])<.15),None)
            if exact:
                s,c = exact
                outlines.add((s["font"],c["origin"]))
                continue
        artwork.append(r)
    page_section(doc, number == 1, page.rect.width, page.rect.height)
    section_index = len(doc.sections)-1
    anchor = anchor_paragraph(doc)
    for b in blocks:
        if b["type"] == 1:
            r = fitz.Rect(b["bbox"])
            a, bxy, byx, d, _, _ = b["transform"]
            if (b.get("mask") or b["ext"] not in ("png", "jpeg", "jpg")
                    or bxy or byx or a <= 0 or d <= 0):
                data = page.get_pixmap(matrix=fitz.Matrix(2, 2), clip=r).tobytes("png")
            else:
                data = b["image"]
            picture(anchor, data, r.x0, r.y0, r.width, r.height)
    residual_art(page, artwork, anchor)
    # Keep the actual XML reading order consistent with its on-page order.
    objects = [(l["bbox"][1], False, l) for l in body] + [(t.bbox[1], True, t) for t in tables]
    for _, is_table, item in sorted(objects, key=lambda obj: obj[0]):
        if is_table:
            draw_table(doc, item, cells, outlines, fonts, rules)
        else:
            x, base, size = coordinates(item)
            r = fitz.Rect(item["bbox"])
            width = min(page.rect.width-x, r.x1-x)
            p = text_frame(doc, x, max(0, base-size*.95), width, size*1.18)
            write_line(p, item, outlines, fonts)
            remember_margin(candidates, p, section_index, number, x, r.y0, r.y1,
                            page.rect.width, page.rect.height)
    return True
