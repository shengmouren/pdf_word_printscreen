"""Turn extracted PDF objects into the main, reflowable Word text story."""
from collections import Counter, defaultdict
from copy import deepcopy
from dataclasses import dataclass
import re
import math
from statistics import median
import unicodedata

from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align, WD_TAB_ALIGNMENT, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph

from word_layout import page_section, running_margins
from font_match import cjk_text, installed_body_face, measuring_face, set_east_asian_runs


NUMBER = re.compile(r"^\s*[-–—·]*\s*(?:第\s*|page\s*)?(\d+)(?:\s*页)?(?:\s*[,，]?\s*(?:[/／]|of|共)\s*(\d+)\s*页?)?\s*[-–—·]*\s*$", re.I)
MARKER = re.compile(r"^(?:[一二三四五六七八九十]+、|[（(][一二三四五六七八九十\d]+[)）]|\d{1,3}[.、](?!\d)|[•●▪])")
CAPTION = re.compile(r"^(?:[图表]\s*\d+|(?:table|figure|fig\.)\s*\d+)", re.I)
TABLE_TITLE = re.compile(r"^(?:表|table)\s*\d+", re.I)
UNIT = re.compile(r"^[（(]?\s*(?:(?:金额|计量|货币)?单位|units?)\s*[:：]", re.I)


def remove(node, query):
    for child in node.xpath(query):
        child.getparent().remove(child)


def twips(node, key):
    return float(node.get(qn("w:"+key), 0))/20


def font_size(p):
    sizes = [r.font.size.pt for r in p.runs if r.font.size and r.text.strip()]
    return median(sizes) if sizes else 11


@dataclass
class Item:
    kind: str
    node: object
    x: float = 0
    y: float = 0
    width: float = 0
    height: float = 0
    size: float = 11
    text: str = ""


def page_items(doc, nodes, skip):
    items, images = [], []
    for node in nodes:
        if node in skip:
            continue
        if node.tag == qn("w:tbl"):
            pos = node.xpath("./w:tblPr/w:tblpPr")
            table = Table(node,doc)
            items.append(Item("table", node, twips(pos[0], "tblpX") if pos else 0,
                              twips(pos[0], "tblpY") if pos else 0,
                              sum(c.width.pt for c in table.columns if c.width),
                              sum(r.height.pt for r in table.rows if r.height)))
            continue
        if node.tag != qn("w:p"):
            continue
        for a in node.xpath(".//wp:anchor"):
            def offset(axis):
                pos = a.find(qn("wp:position"+axis)+"/"+qn("wp:posOffset"))
                return float(pos.text)/12700 if pos is not None else 0
            ext = a.find(qn("wp:extent"))
            images.append(Item("image", a, offset("H"), offset("V"),
                               int(ext.get("cx"))/12700, int(ext.get("cy"))/12700))
        p = Paragraph(node, doc)
        frame = node.xpath("./w:pPr/w:framePr")
        if p.text.strip() and frame:
            f = frame[0]
            items.append(Item("line", node, twips(f,"x"), twips(f,"y"), twips(f,"w"),
                              size=font_size(p), text=p.text.strip()))
        elif p.text.strip() or node.xpath(".//wp:inline|.//m:oMath|.//w:fldChar"):
            items.append(Item("paragraph", node))
    # Keep the parser's column reading order. Insert each illustration near
    # the next item in its column, without sorting all body lines by height.
    rows = []
    for image in sorted(images,key=lambda v:(v.y,v.x)):
        row = next((row for row in reversed(rows) if adjacent_images(row,image)), None)
        if row is None:
            rows.append([image])
        else:
            row.append(image)
    for row in reversed(rows):
        left = min(i.x for i in row)
        right = max(i.x+i.width for i in row)
        after = [i for i, v in enumerate(items) if v.y >= row[0].y-1]
        same_column = [i for i in after if items[i].kind == "table" or
                       items[i].x < right and left < items[i].x+max(items[i].width, 1)]
        i = next(iter(same_column or after), len(items))
        items[i:i] = row
    return items


def adjacent_images(row, image):
    first = row[0]
    overlap = min(image.y+image.height,first.y+first.height)-max(image.y,first.y)
    return (overlap >= .5*min(image.height,first.height) and
            all(image.x >= a.x+a.width-2 or a.x >= image.x+image.width-2 for a in row))


def separator(a, b):
    if not a or not b or a[-1].isspace() or b[0].isspace() or a.endswith(("-", "‐", "/")):
        return ""
    if a[-1].isascii() and b[0].isascii() and (a[-1].isalnum() or a[-1] in ",.:;!?)") and b[0].isalnum():
        return " "
    return ""


def append_contents(target, source):
    gap = separator(target.text, source.text)
    if gap:
        target.add_run(gap)
    for child in list(source._p):
        if child.tag != qn("w:pPr"):
            target._p.append(child)


def normal_text(p):
    # Preserve ordinary glyph advances, including punctuation compression.
    # Large PDF positioning jumps cannot be represented by tracking in prose.
    remove(p._p, ".//w:rPr/w:fitText|.//w:rPr/w:w")
    for run in p.runs:
        props = run._r.xpath("./w:rPr/w:spacing")
        if props:
            spacing = twips(props[0],"val")
            size = run.font.size.pt if run.font.size else 11
            if not -size*.55 <= spacing <= size*.18:
                props[0].getparent().remove(props[0])
    prev, previous_style = None, None
    for r in list(p._p):
        if r.tag != qn("w:r") or len(r.findall(qn("w:t"))) != 1 or len(r) != (2 if r.rPr is not None else 1):
            prev = None
            continue
        style = r.rPr.xml if r.rPr is not None else ""
        if prev is not None and style == previous_style:
            t, other = prev.find(qn("w:t")), r.find(qn("w:t"))
            t.text = (t.text or "") + (other.text or "")
            t.set(qn("xml:space"), "preserve")
            p._p.remove(r)
        else:
            prev, previous_style = r, style


def reset_paragraph(p):
    remove(p._p, "./w:pPr")
    pf = p.paragraph_format
    # The extracted text already carries its visible spaces between scripts.
    # Word's additional East Asian/Latin spacing can push a short label over the edge.
    for name in ("autoSpaceDE","autoSpaceDN","snapToGrid"):
        flag = OxmlElement("w:"+name)
        flag.set(qn("w:val"),"0")
        p._p.get_or_add_pPr().append(flag)
    pf.space_before = pf.space_after = Pt(0)
    pf.widow_control = True
    normal_text(p)
    return pf


def inline_images(p, row, width, height):
    pf = p.paragraph_format
    pf.alignment, pf.space_after = Align.CENTER, Pt(2)
    pf.line_spacing = 1.0
    scale = min(1, (width-1)/max(1,sum(i.width for i in row)), (height-8)/max(1,max(i.height for i in row)))
    for img in sorted(row, key=lambda i:i.x):
        a = img.node
        for child in list(a):
            if child.tag not in {qn("wp:"+k) for k in ("extent","effectExtent","docPr","cNvGraphicFramePr")} and child.tag != qn("a:graphic"):
                a.remove(child)
        a.tag = qn("wp:inline")
        a.attrib.clear()
        for e in [a.find(qn("wp:extent")), *a.findall(".//"+qn("pic:spPr")+"/"+qn("a:xfrm")+"/"+qn("a:ext"))]:
            for axis in ("cx","cy"):
                e.set(axis, str(max(1, round(int(e.get(axis))*scale))))
        drawing = OxmlElement("w:drawing")
        drawing.append(a)
        p.add_run()._r.append(drawing)
    return p


def horizontal_alignment(x, width, left, right, tolerance):
    offsets = ((abs(x-left), Align.LEFT), (abs(x+width-right), Align.RIGHT),
               (abs(x+width/2-(left+right)/2), Align.CENTER))
    distance, alignment = min(offsets,key=lambda pair:pair[0])
    return alignment if distance <= tolerance else Align.LEFT


def place_table(table, x, width, left, area):
    align = horizontal_alignment(x,width,left,left+area,3)
    table.alignment = {Align.CENTER:WD_TABLE_ALIGNMENT.CENTER, Align.RIGHT:WD_TABLE_ALIGNMENT.RIGHT,
                       Align.LEFT:WD_TABLE_ALIGNMENT.LEFT}[align]
    if align==Align.LEFT and abs(x-left)>1:
        ind = OxmlElement("w:tblInd")
        ind.set(qn("w:type"),"dxa")
        ind.set(qn("w:w"),str(round((x-left)*20)))
        table._tbl.tblPr.insert_element_before(ind,"w:tblBorders","w:tblLayout","w:tblLook")


def figure_pair(doc, row, captions, left, area, height):
    """Keep each caption with the picture it labels, using their source coordinates."""
    pictures = sorted(row,key=lambda i:i.x)
    labels = sorted(captions,key=lambda i:i.x)
    if len(labels)!=len(row) or any(c.kind!="line" or not CAPTION.match(c.text) or
            not (img.x <= c.x+c.width/2 <= img.x+img.width) or
            abs(c.y-labels[0].y)>max(c.size,labels[0].size)*.65 or
            not -c.size<=c.y-(img.y+img.height)<=3*c.size for c,img in zip(labels,pictures)):
        return False
    start,end = pictures[0].x,pictures[-1].x+pictures[-1].width
    scale = min(1,area/max(1,end-start))
    width = (end-start)*scale
    edges = [start,*[(a.x+a.width+b.x)/2 for a,b in zip(pictures,pictures[1:])],end]
    if len(row)==1:
        img,c = pictures[0],labels[0]
        p = inline_images(doc.add_paragraph(),row,max(1,width+1),height)
        pf = p.paragraph_format
        pf.alignment = Align.LEFT
        pf.left_indent = Pt(start-left)
        pf.keep_with_next = True
        label = Paragraph(c.node,doc)
        fmt = reset_paragraph(label)
        label.alignment = horizontal_alignment(c.x,c.width,start,end,c.size*.65)
        fmt.left_indent = Pt((c.x if label.alignment==Align.LEFT else start)-left)
        fmt.right_indent = Pt(left+area-(c.x+c.width if label.alignment==Align.RIGHT else end))
        doc.element.body.sectPr.addprevious(c.node)
        return True
    table = doc.add_table(rows=1, cols=len(row))
    table.autofit = False
    place_table(table,start,width,left,area)
    pr = table._tbl.tblPr
    pref = pr.find(qn("w:tblW"))
    pref.set(qn("w:type"), "dxa")
    pref.set(qn("w:w"), str(round(width*20)))
    mar = OxmlElement("w:tblCellMar")
    borders = OxmlElement("w:tblBorders")
    for side in ("top","left","bottom","right","insideH","insideV"):
        edge = OxmlElement("w:"+side)
        edge.set(qn("w:val"),"nil")
        borders.append(edge)
        if not side.startswith("inside"):
            pad = OxmlElement("w:"+side)
            pad.set(qn("w:w"),"0")
            pad.set(qn("w:type"),"dxa")
            mar.append(pad)
    pr.insert_element_before(borders,"w:tblLayout","w:tblLook")
    pr.insert_element_before(mar,"w:tblLook")
    tr = table.rows[0]
    tr._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    for cell,col,img,caption,x0,x1 in zip(tr.cells,table.columns,pictures,labels,edges,edges[1:]):
        usable = (x1-x0)*scale
        cell.width = col.width = Pt(usable)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.BOTTOM
        image = inline_images(cell.paragraphs[0],[img],img.width*scale+1,height)
        image.paragraph_format.left_indent = Pt((img.x-x0)*scale)
        image.paragraph_format.right_indent = Pt((x1-img.x-img.width)*scale)
        p = Paragraph(caption.node,doc)
        pf = reset_paragraph(p)
        p.alignment = horizontal_alignment(caption.x,caption.width,img.x,img.x+img.width,caption.size*.7)
        pf.left_indent = Pt(((caption.x if p.alignment==Align.LEFT else img.x)-x0)*scale)
        pf.right_indent = Pt((x1-(caption.x+caption.width if p.alignment==Align.RIGHT else img.x+img.width))*scale)
        cell._tc.append(p._p)
    return True


def join_title_unit(doc, title, unit, area, left):
    p, q = Paragraph(title.node,doc), Paragraph(unit.node,doc)
    reset_paragraph(q)
    pf = p.paragraph_format
    pf.alignment = Align.LEFT
    pf.first_line_indent = Pt(0)
    title_width, unit_width = text_width(p), text_width(q)
    right, center = unit.x+unit.width-left,title.x+title.width/2-left
    right = min(area-.5,max(right,title_width+unit_width+title.size))
    center = min(center, right-unit_width-title.size-title_width/2)
    if center-title_width/2 > 1:
        pf.tab_stops.add_tab_stop(Pt(center),WD_TAB_ALIGNMENT.CENTER)
        p._p.insert(1,p.add_run("\t")._r)
    if title_width+unit_width+title.size < area:
        pf.tab_stops.add_tab_stop(Pt(right),WD_TAB_ALIGNMENT.RIGHT)
        p.add_run("\t")
    else:
        p.add_run(" ")
    append_contents(p,q)
    pf.keep_with_next = True


def text_width(p):
    total = 0
    for r in p.runs:
        size = r.font.size.pt if r.font.size else 11
        face = measuring_face(r.font.name)
        if face:
            total += size * face.getlength(r.text) / 64
        else:
            total += size * sum(1 if unicodedata.east_asian_width(c) in "WFA" else .5 for c in r.text)
    return total


def avoid_short_final_line(p, width):
    text = p.text
    if not text or "\t" in text or not re.search(r"[\u3400-\u9fff]",text):
        return
    indent = p.paragraph_format.first_line_indent
    total = text_width(p) + (indent.pt if indent else 0)
    remainder = total % width
    size = font_size(p)
    if total > width and 0 < remainder < size*1.25:
        tighten = math.ceil((remainder+size*.25)*20/len(text))
        if tighten <= size*.025*20:
            for r in p.runs:
                props = r._r.xpath("./w:rPr/w:spacing")
                if not props:
                    prop = OxmlElement("w:spacing")
                    prop.set(qn("w:val"),str(-tighten))
                    r._r.get_or_add_rPr().append(prop)


def flow_table(doc, item, content_width, left, page_width):
    table = Table(item.node, doc)
    remove(item.node, "./w:tblPr/w:tblpPr|./w:tblPr/w:tblInd")
    original = sum(col.width.pt for col in table.columns if col.width)
    available = page_width-item.x if item.width and 0<=item.x<page_width else content_width
    scale = min(1,available/max(1,original))
    for c in table.columns:
        if c.width:
            c.width = Pt(c.width.pt * scale)
    place_table(table,item.x,original*scale,left,content_width)
    table.autofit = False
    pref = item.node.tblPr.find(qn("w:tblW"))
    if pref is not None:
        pref.set(qn("w:w"), str(round(original*scale*20)))
        pref.set(qn("w:type"), "dxa")
    border = item.node.xpath("./w:tblPr/w:tblBorders/w:insideH/@w:sz")
    stroke = int(border[0])/8 if border else 0
    for row in table.rows:
        if row.height:
            if stroke:
                row.height = Pt(max(1,row.height.pt-stroke))
            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
    # Iterate physical cells once, including vertical-merge continuations.
    for tc in item.node.xpath("./w:tr/w:tc"):
        cell = _Cell(tc, table)
        if cell.width:
            cell.width = Pt(cell.width.pt * scale)
        remove(tc, "./w:tcPr/w:noWrap|./w:tcPr/w:tcFitText")
        ps = cell.paragraphs
        if not ps:
            continue
        if (tc.xpath("./w:tcPr/w:tcMar") and all(p.paragraph_format.line_spacing_rule==WD_LINE_SPACING.AT_LEAST for p in ps)):
            for p in ps:
                normal_text(p)
            continue
        if cell.vertical_alignment is None:
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        dest = None
        for p in ps:
            text = p.text.strip()
            alignment = p.alignment
            reset_paragraph(p)
            p.alignment = alignment
            if dest is not None and dest.alignment==alignment and text and not MARKER.match(text) and not p._p.xpath(".//w:drawing"):
                append_contents(dest, p)
                tc.remove(p._p)
            else:
                dest = p
        for p in cell.paragraphs:
            if not p.text.strip():
                continue
            pf = p.paragraph_format
            short = len(p.text.strip()) <= 14
            pf.line_spacing = 1.0
            # Fit a nearly full short label or amount using Word's cell option.
            # Descriptive cells keep ordinary wrapping and can grow vertically.
            available = max(1, (cell.width.pt if cell.width else 72)-2)
            if short and len(cell.paragraphs)==1 and .93*available < text_width(p) <= available*1.15:
                tc.tcPr.insert_element_before(OxmlElement("w:tcFitText"), "w:vAlign")
    if table.rows:
        first = table.rows[0]
        labels = [c.text.strip() for c in first.cells]
        if all(labels) and all(len(t)<25 and not re.search(r"\d",t) for t in labels):
            first._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
            for cell in first.cells:
                for p in cell.paragraphs:
                    p.paragraph_format.keep_with_next = True
    return table


@dataclass(frozen=True)
class MarginMark:
    text: str
    styles: tuple
    x: float
    top: float | None
    number: int | None

    def matches(self, other, width, mirrored):
        if (self.text,self.styles)!=(other.text,other.styles):
            return False
        if self.number is None or other.number is None:
            return self==other
        # x and top come from extracted text boxes. Digit widths and baseline
        # estimates can change slightly even for one printed footer template.
        if self.top is None or other.top is None:
            if self.top!=other.top:
                return False
        elif abs(self.top-other.top)>8:
            return False
        if abs(self.x-other.x)*width<=14:
            return True
        return mirrored and min(self.x,other.x)<.35 and max(self.x,other.x)>.65


def margin_pattern(items):
    result = []
    for x,p in items:
        text = re.sub(r"\s+", "", p.text)
        match = NUMBER.fullmatch(text)
        number = int(match[1]) if match else None
        if match:
            text = text[:match.start(1)]+"#"+text[match.end(1):]
        styles = tuple(dict.fromkeys((r.font.name,r.font.size,r.bold,r.italic) for r in p.runs if r.text.strip()))
        frame = p._p.xpath("./w:pPr/w:framePr")
        top = twips(frame[0],"y") if frame else None
        if number is None:
            x = round(x*20)/20
            top = round(top/3)*3 if top is not None else None
        result.append(MarginMark(text,styles,x,top,number))
    return tuple(result)


def page_field(p, source, match, source_count=None):
    """Replace just the numerals, keeping the source run properties on the field result."""
    fields = [(match.start(i), match.end(i), name) for i,name in ((1,"PAGE"),(2,"NUMPAGES"))
              if match[i] is not None and (i==1 or source_count is None or int(match[i])==source_count)]
    cursor = 0
    for run in source.runs:
        end = cursor+len(run.text)
        points = sorted({cursor,end,*(v for a,b,_ in fields for v in (a,b) if cursor<v<end)})
        for a,b in zip(points,points[1:]):
            field = next((f for f in fields if f[0]<=a<f[1]), None)
            if field and a!=field[0]:
                continue
            if field:
                # Word rebuilds PAGE when opening/printing. CHARFORMAT uses
                # the font on the instruction itself for the recalculated value.
                pieces = []
                for kind in ("begin","instruction","separate","result","end"):
                    out = p.add_run()
                    pieces.append(out)
                    if kind=="instruction":
                        instr = OxmlElement("w:instrText")
                        instr.set(qn("xml:space"),"preserve")
                        instr.text = " "+field[2]+" \\* CHARFORMAT "
                        out._r.append(instr)
                    elif kind=="result":
                        out.text = source.text[a:field[1]]
                    else:
                        mark = OxmlElement("w:fldChar")
                        mark.set(qn("w:fldCharType"),kind)
                        out._r.append(mark)
            else:
                pieces = [p.add_run(source.text[a:b])]
            if run._r.rPr is not None:
                for piece in pieces:
                    piece._r.insert(0,deepcopy(run._r.rPr))
        cursor=end


def running_parts(doc, sec, pages, margins, first):
    samples = [margins[n] for n, _ in pages]
    first_number = None
    for offset,margin in enumerate(samples):
        for _, p in margin["footer"] + margin["header"]:
            match = NUMBER.fullmatch(p.text.strip())
            if match:
                first_number = int(match[1])-offset
                break
        if first_number is not None:
            break
    start = first_number if first_number is not None else pages[0][0]
    if first_number is not None:
        num = OxmlElement("w:pgNumType")
        num.set(qn("w:start"), str(start))
        sec._sectPr.insert_element_before(num, "w:cols")
    for kind in ("header", "footer"):
        even = samples[(1 if start%2 else 0) % len(samples)][kind]
        odd = samples[(0 if start%2 else 1) % len(samples)][kind]
        for name, values in ((kind, odd), ("even_page_"+kind, even)):
            part = getattr(sec, name)
            if not values and not part.is_linked_to_previous:
                continue
            if not values and not any(m[kind] for m in margins.values()):
                continue
            part.is_linked_to_previous = False
            distances = []
            for i, (x, source) in enumerate(values):
                p = part.add_paragraph() if i else part.paragraphs[0]
                p.style = "Normal"
                pf = p.paragraph_format
                pf.space_before = pf.space_after = Pt(0)
                pf.line_spacing = 1.0
                frame = source._p.xpath("./w:pPr/w:framePr")
                left = sec.page_width.pt*x
                w = twips(frame[0],"w") if frame else text_width(source)
                center = (left+w/2)/sec.page_width.pt
                if center > .65:
                    p.alignment = Align.RIGHT
                    pf.right_indent = Pt(sec.page_width.pt-sec.right_margin.pt-left-w)
                elif center < .35:
                    p.alignment = Align.LEFT
                    pf.left_indent = Pt(left-sec.left_margin.pt)
                else:
                    p.alignment = Align.CENTER
                    pf.left_indent = Pt(2*left+w-sec.left_margin.pt-sec.page_width.pt+sec.right_margin.pt)
                if frame:
                    top = twips(frame[0],"y")
                    line_height = source.paragraph_format.line_spacing
                    h = line_height.pt if hasattr(line_height,"pt") else font_size(source)*1.18
                    distances.append(top if kind=="header" else sec.page_height.pt-top-h)
                match = NUMBER.fullmatch(source.text)
                if match:
                    page_field(p,source,match,len(margins))
                else:
                    for child in source._p:
                        if child.tag == qn("w:pPr"):
                            continue
                        copy = deepcopy(child)
                        for link in copy.iter(qn("w:hyperlink")):
                            rid = link.get(qn("r:id"))
                            if rid:
                                rel = doc.part.rels[rid]
                                link.set(qn("r:id"), part.part.relate_to(rel.target_ref, rel.reltype, is_external=True))
                        p._p.append(copy)
            if values:
                setattr(sec, kind+"_distance", Pt(max(0,min(distances)) if distances else 28))


def page_groups(pages, margins):
    signatures = [tuple(margin_pattern(margins[n][k]) for k in ("header","footer"))
                  for n in range(1,len(pages)+1)]
    def same_margins(a,b,mirrored=False):
        return all(len(left)==len(right) and
                   all(x.matches(y,pages[a][0],mirrored) for x,y in zip(left,right))
                   for left,right in zip(signatures[a],signatures[b]))

    numbers = [next((m.number for part in reversed(sig) for m in part if m.number is not None),None)
               for sig in signatures]
    i = 0
    while i < len(pages):
        width,height,_ = pages[i]
        end = i+1
        def same_paper(n):
            return n<len(pages) and abs(pages[n][0]-width)<.25 and abs(pages[n][1]-height)<.25
        while same_paper(end):
            if numbers[end] is not None and numbers[end-1] is not None and numbers[end]!=numbers[end-1]+1:
                break
            if end==i+1:
                if not (same_margins(i,end,mirrored=True) or
                        (same_paper(end+1) and same_margins(i,end+1))):
                    break
            elif not same_margins(i+(end-i)%2,end):
                break
            end += 1
        yield (width,height),[(n+1,pages[n][2]) for n in range(i,end)]
        i = end


def quantile(values, fraction, default):
    return sorted(values)[round((len(values)-1)*fraction)] if values else default


def continues(prev, item, left, right, same_page):
    if prev is None or item.x > left+item.size*.85 or MARKER.match(item.text) or CAPTION.match(item.text):
        return False
    if abs(item.size-prev.size) > max(1.5, item.size*.18):
        return False
    if same_page and not (item.size*.35 < item.y-prev.y < max(item.size,prev.size)*2.35):
        return False
    return prev.x+prev.width >= right-max(prev.size*1.6, (right-left)*.09)


def table_continues(doc, current, following, section, line_height):
    if current.kind!="table" or following.kind!="table" or abs(current.x-following.x)>=2:
        return False
    previous, upcoming = Table(current.node,doc),Table(following.node,doc)
    if not previous.rows or not upcoming.rows or len(previous.columns)!=len(upcoming.columns) or any(
            not a.width or not b.width or abs(a.width.pt-b.width.pt)>=2
            for a,b in zip(previous.columns,upcoming.columns)):
        return False
    first = upcoming.rows[0]
    labels = [c.text.strip() for c in first.cells]
    repeated = labels==[c.text.strip() for c in previous.rows[0].cells]
    if all(labels) and all(len(t)<25 and not re.search(r"\d",t) for t in labels) and not repeated:
        return False
    first_rows = list(upcoming.rows)[:2 if repeated else 1]
    needed = sum(r.height.pt for r in first_rows if r.height)
    remaining = section.page_height.pt-section.bottom_margin.pt-current.y-current.height
    return following.y<=section.top_margin.pt+line_height and remaining<=needed+line_height


def sparse_page(doc, items, sec, area, new_page):
    """Keep widely separated text bands and horizontal rules on their source page."""
    height = sec.page_height.pt
    if not items or not all(v.kind=="line" or (v.kind=="image" and v.height<3 and v.width>area*.4) for v in items):
        return False
    ordered = sorted(items,key=lambda v:v.y)
    if not any(b.y-a.y-max(a.size,a.height)>height*.35 for a,b in zip(ordered,ordered[1:])):
        return False
    rows = []
    for v in ordered:
        if (rows and v.kind=="line" and rows[-1][0].kind=="line"
                and abs(v.y-rows[-1][0].y)<v.size*.3):
            rows[-1].append(v)
        else:
            rows.append([v])
    cursor = sec.top_margin.pt
    for i,row in enumerate(rows):
        row.sort(key=lambda v:v.x)
        first=row[0]
        if first.kind=="image":
            p=inline_images(doc.add_paragraph(),row,area,height)
            pitch=max(2,first.height+1)
        else:
            p=Paragraph(first.node,doc)
            reset_paragraph(p)
            doc.element.body.sectPr.addprevious(first.node)
            for v in row[1:]:
                p.paragraph_format.tab_stops.add_tab_stop(Pt(max(1,v.x-sec.left_margin.pt)))
                p.add_run("\t")
                append_contents(p,Paragraph(v.node,doc))
            pitch=max(v.size for v in row)*1.15
        pf=p.paragraph_format
        pf.alignment=Align.LEFT
        pf.left_indent=Pt(first.x-sec.left_margin.pt)
        pf.space_before=Pt(max(0,first.y-cursor))
        pf.space_after=Pt(0)
        pf.line_spacing=Pt(pitch)
        pf.page_break_before=bool(new_page and i==0)
        cursor=max(cursor,first.y)+pitch
    return True


def format_body_font(paragraphs, preferred, body_size):
    """Correct ordinary prose, leaving separate titles and inline heading prefixes intact."""
    prose = [p for p in paragraphs if p.text.strip() and not CAPTION.match(p.text)
             and not UNIT.match(p.text) and p.alignment not in (Align.CENTER,Align.RIGHT)
             and not p._p.xpath("./w:pPr/w:outlineLvl")
             and not p.style.name.startswith(("Heading","Title"))]
    families = Counter()
    for p in prose:
        for r in p.runs:
            if not r.bold and cjk_text(r.text):
                families[r.font.name] += sum(cjk_text(c) for c in r.text)
    body_family = families.most_common(1)[0][0] if families else None
    for p in prose:
        runs = p.runs
        chinese = [r for r in runs if cjk_text(r.text)]
        if not chinese:
            continue
        first = chinese[0]
        numbered = MARKER.match(p.text.lstrip())
        size = first.font.size.pt if first.font.size else body_size
        if ((size>body_size*1.12 or first.bold or first.font.name!=body_family)
                and all((r.font.name,r.bold,r.font.size)==(first.font.name,first.bold,first.font.size) for r in chinese)
                and (numbered or not re.search(r"[。！？；]",p.text))):
            continue
        if numbered and (first.bold or first.font.name!=body_family or size>body_size*1.12):
            # Only the initial, differently styled phrase is the heading.
            # A PDF may split it into dozens of runs for character spacing.
            for i,r in enumerate(runs):
                if not cjk_text(r.text):
                    continue
                if (r.font.name,r.bold,r.font.size)!=(first.font.name,first.bold,first.font.size):
                    runs = runs[i:]
                    break
                if re.search(r"[。！？]\s*$",r.text):
                    runs = runs[i+1:]
                    break
            else:
                continue
        set_east_asian_runs((r._r for r in runs),lambda fonts,chars: installed_body_face(preferred,chars))


def flow_group(doc, pages, dimensions, margins, first, body_font=None):
    width, height = dimensions
    rows = [item for _, items in pages for item in items if item.kind=="line"]
    left = quantile([v.x for v in rows], .15, width*.1)
    right = quantile([v.x+v.width for v in rows], .90, width*.9)
    pitches = [(b.y-a.y)/b.size for _,items in pages for a,b in zip(items,items[1:])
               if a.kind==b.kind=="line" and abs(a.size-b.size)<1 and 1.15*b.size<b.y-a.y<2*b.size]
    pitch = median(pitches) if pitches else 1.35
    body_size = median(v.size for v in rows) if rows else 11
    sec = page_section(doc, first, width, height)
    remove(sec._sectPr, "./w:pgNumType")
    sec.left_margin = Pt(max(5,min(width*.14,left)))
    sec.right_margin = Pt(max(5,min(width*.14,width-right)))
    bounds = [(min(v.y for v in positioned),
               max(v.y+(v.size*1.18 if v.kind=="line" else v.height) for v in positioned))
              for _,items in pages if (positioned:=[v for v in items if v.kind in ("line","table","image")])]
    top = quantile([y for y,_ in bounds],.25,height*.09)
    bottom = quantile([height-y for _,y in bounds],.2,height*.09)
    # Word adds half-leading before the first baseline. At the bottom let live
    # text use the space above an identified footer, including on edited pages.
    sec.top_margin = Pt(max(0,min(top-(pitch-1)*body_size/2,height*.35)))
    footer_tops = [twips(f,"y") for n,_ in pages for _,p in margins[n]["footer"]
                   for f in p._p.xpath("./w:pPr/w:framePr")]
    if footer_tops:
        bottom = min(bottom,height-min(footer_tops)+body_size*.5)
    # A short last page does not establish a large document-wide bottom margin.
    sec.bottom_margin = Pt(max(0,bottom if bottom<height*.3 else height*.09))
    area = width-sec.left_margin.pt-sec.right_margin.pt
    sizes = [v.size for v in rows if re.search(r"[\u3400-\u9fff]",v.text)]
    if sizes:
        em = median(sizes)
        # A margin rounded just inside a full CJK cell loses a character on
        # every line. Allow the last complete character plus Word's rounding.
        extra = math.ceil(area/em)*em + .6 - area
        if 0 < extra < em*.22 and sec.right_margin.pt-extra >= 5:
            sec.right_margin = Pt(sec.right_margin.pt-extra)
            area = width-sec.left_margin.pt-sec.right_margin.pt
    running_parts(doc, sec, pages, margins, first)
    continuations = {next_n for (_,items),(next_n,after) in zip(pages,pages[1:])
                     if items and after and table_continues(doc,items[-1],after[0],sec,body_size*pitch)}
    paragraphs = []
    prev, paragraph, last_table, last_page = None, None, None, 0
    repeated_header = False
    for n, items in pages:
        if sparse_page(doc,items,sec,area,n!=pages[0][0]):
            prev=last_table=None
            last_page=n
            continue
        index = 0
        while index < len(items):
            item = items[index]
            index += 1
            if item.kind == "line":
                p = Paragraph(item.node, doc)
                pf = reset_paragraph(p)
                if continues(prev, item, left, right, n==last_page):
                    append_contents(paragraph, p)
                else:
                    paragraph = p
                    doc.element.body.sectPr.addprevious(item.node)
                    indent = item.x-left
                    pf.line_spacing = Pt(item.size*pitch)
                    pf.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
                    paragraphs.append(p)
                    if prev is not None and n==last_page:
                        gap = item.y-prev.y-prev.size*pitch
                        if 0<gap<prev.size*3:
                            pf.space_before = Pt(gap)
                    pf.alignment = Align.JUSTIFY
                    if item.x > left+(right-left)*.22 or CAPTION.match(item.text) or UNIT.match(item.text):
                        pf.alignment = horizontal_alignment(item.x,item.width,sec.left_margin.pt,
                                                             width-sec.right_margin.pt,item.size)
                        if pf.alignment==Align.LEFT:
                            pf.left_indent = Pt(item.x-sec.left_margin.pt)
                    elif indent > item.size*.55:
                        pf.first_line_indent = Pt(min(indent, item.size*2.5))
                    if MARKER.match(item.text) and item.x+item.width < right-item.size*2:
                        pf.keep_with_next = True
                    if TABLE_TITLE.match(item.text):
                        while index<len(items):
                            tail=items[index]
                            gap=tail.x-(item.x+item.width)
                            if (tail.kind!="line" or abs(tail.y-item.y)>item.size*.35 or
                                    not -.5<=gap<item.size*2.6 or UNIT.match(tail.text) or CAPTION.match(tail.text)):
                                break
                            append_contents(p,Paragraph(tail.node,doc))
                            item.width=tail.x+tail.width-item.x
                            index+=1
                    if (index<len(items) and TABLE_TITLE.match(item.text) and items[index].kind=="line"
                            and UNIT.match(items[index].text) and abs(items[index].y-item.y)<item.size*.65
                            and items[index].x>item.x):
                        pf.left_indent = Pt(0)
                        join_title_unit(doc,item,items[index],area,sec.left_margin.pt)
                        index += 1
                    elif (index<len(items) and items[index].kind=="line" and CAPTION.match(item.text)
                            and CAPTION.match(items[index].text) and abs(items[index].y-item.y)<item.size*.6):
                        second = items[index]
                        q = Paragraph(second.node,doc)
                        reset_paragraph(q)
                        pf.alignment = Align.LEFT
                        for center in ((item.x+item.width/2)-sec.left_margin.pt,
                                       (second.x+second.width/2)-sec.left_margin.pt):
                            pf.tab_stops.add_tab_stop(Pt(max(1,center)),WD_TAB_ALIGNMENT.CENTER)
                        paragraph._p.insert(1,paragraph.add_run("\t")._r)
                        paragraph.add_run("\t")
                        append_contents(paragraph,q)
                        index += 1
                    if index<len(items) and (items[index].kind=="table" or
                            CAPTION.match(item.text) and items[index].text.startswith("单位")):
                        pf.keep_with_next = True
                prev, last_table = item, None
            elif item.kind == "image":
                row = [item]
                while index < len(items):
                    v = items[index]
                    if v.kind != "image" or not adjacent_images(row,v):
                        break
                    row.append(v)
                    index += 1
                usable_height = height-sec.top_margin.pt-sec.bottom_margin.pt
                if figure_pair(doc,row,items[index:index+len(row)],sec.left_margin.pt,area,usable_height):
                    index += len(row)
                else:
                    p = inline_images(doc.add_paragraph(),row,area,usable_height)
                    if len(row)==1:
                        p.alignment = Align.LEFT
                        p.paragraph_format.left_indent = Pt(item.x-sec.left_margin.pt)
                    if index < len(items) and CAPTION.match(items[index].text):
                        p.paragraph_format.keep_with_next = True
                prev = last_table = None
            elif item.kind == "table":
                table = flow_table(doc,item,area,sec.left_margin.pt,width)
                if last_table and n in continuations and index==1 and n==last_page+1:
                    # The PDF boundary identifies a continuation, not a Word page break.
                    # Let the editor choose its position after edits or font substitution.
                    rows = list(table.rows)
                    header = last_table.rows[0]
                    if (rows[0]._tr.xpath("./w:trPr/w:tblHeader")
                            and [c.text for c in rows[0].cells]==[c.text for c in header.cells]
                            and not rows[0]._tr.xpath(".//w:vMerge|.//w:drawing")):
                        if not header._tr.xpath("./w:trPr/w:tblHeader"):
                            header._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
                        repeated_header = True
                        rows = rows[1:]
                    elif not repeated_header:
                        remove(header._tr,"./w:trPr/w:tblHeader")
                    for row in rows:
                        remove(row._tr,"./w:trPr/w:tblHeader|./w:trPr/w:cantSplit|./w:tc/w:p/w:pPr/w:pageBreakBefore")
                        last_table._tbl.append(row._tr)
                else:
                    doc.element.body.sectPr.addprevious(item.node)
                    last_table = table
                    repeated_header = False
                prev = None
            else:
                remove(item.node,"./w:pPr/w:sectPr|./w:pPr/w:pageBreakBefore")
                doc.element.body.sectPr.addprevious(item.node)
                if body_font is not None and item.kind=="paragraph":
                    paragraphs.append(Paragraph(item.node,doc))
                prev = last_table = None
            last_page = n
    if body_font is not None:
        format_body_font(paragraphs,body_font,body_size)
    for p in paragraphs:
        avoid_short_final_line(p, area)


def reflow(doc, source_pages, candidates, body_font=None):
    margins = defaultdict(lambda: {"header":[], "footer":[]})
    skip = set()
    for kind, _, number, x, _, p in running_margins(candidates):
        margins[number][kind].append((x,p))
        skip.add(p._p)
    pages = [(w,h,page_items(doc,nodes,skip)) for w,h,nodes in source_pages]
    body = doc.element.body
    body.clear_content()
    doc.settings.odd_and_even_pages_header_footer = True
    for i,(size, group) in enumerate(page_groups(pages,margins)):
        flow_group(doc,group,size,margins,i==0,body_font)
