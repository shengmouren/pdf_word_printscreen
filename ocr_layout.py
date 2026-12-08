"""Local OCR and reconstruction of closed, ruled table cells."""
from dataclasses import dataclass, field
from statistics import median

import cv2
import numpy as np
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from font_match import resolve
from word_layout import (anchor_paragraph, cell_alignments, page_section, picture, position_table,
                         remember_margin, text_frame)


@dataclass
class Cell:
    row: int
    col: int
    last_row: int
    last_col: int
    bounds: tuple
    lines: list = field(default_factory=list)


@dataclass
class Grid:
    xs: list
    ys: list
    cells: list


@dataclass
class TextLine:
    text: str
    x: float
    y: float
    right: float
    bottom: float

    @classmethod
    def from_box(cls, text, points, dx=0, dy=0):
        xs, ys = zip(*points)
        return cls(text, min(xs)+dx, min(ys)+dy, max(xs)+dx, max(ys)+dy)


def cluster(values, tolerance):
    groups = []
    for value in sorted(values):
        if not groups or value - groups[-1][0] > tolerance:
            groups.append([])
        groups[-1].append(value)
    return [int(median(group)) for group in groups]


def make_grid(boxes, tolerance):
    xs = cluster([x for x, y, r, b in boxes] + [r for x, y, r, b in boxes], tolerance)
    ys = cluster([y for x, y, r, b in boxes] + [b for x, y, r, b in boxes], tolerance)
    rows, cols = len(ys) - 1, len(xs) - 1
    if cols < 2 or rows < 1 or cols > 63 or rows * cols > 4096:
        return None
    covered = set()
    cells = []
    for box in boxes:
        x, y, right, bottom = box
        c, end_c = [min(range(len(xs)), key=lambda i: abs(xs[i] - edge)) for edge in (x, right)]
        r, end_r = [min(range(len(ys)), key=lambda i: abs(ys[i] - edge)) for edge in (y, bottom)]
        slots = {(i, j) for i in range(r, end_r) for j in range(c, end_c)}
        if not slots or slots & covered:
            return None
        covered.update(slots)
        cells.append(Cell(r, c, end_r - 1, end_c - 1, box))
    if len(covered) == rows * cols:
        return Grid(xs, ys, cells)


def detect_grids(image):
    gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
    ink = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                                cv2.THRESH_BINARY_INV, 31, 12)
    h, w = gray.shape
    horizontal = cv2.morphologyEx(ink, cv2.MORPH_OPEN, np.ones((1, max(25, w // 45)), np.uint8))
    vertical = cv2.morphologyEx(ink, cv2.MORPH_OPEN, np.ones((max(20, h // 90), 1), np.uint8))
    rules = cv2.bitwise_or(horizontal, vertical)
    contours, hierarchy = cv2.findContours(rules, cv2.RETR_CCOMP, cv2.CHAIN_APPROX_SIMPLE)
    grids = []
    cleaned = image.copy()
    if hierarchy is None:
        return grids, cleaned
    for idx, (_, _, child, parent) in enumerate(hierarchy[0]):
        if parent >= 0 or child < 0:
            continue
        boxes = []
        while child >= 0:
            contour = contours[child]
            x, y, width, height = cv2.boundingRect(contour)
            if width >= 12 and height >= 10 and cv2.contourArea(contour) > 0.80 * width * height:
                boxes.append((x, y, x + width, y + height))
            child = hierarchy[0][child][0]
        if len(boxes) < 2:
            continue
        grid = make_grid(boxes, max(6, round(w * 0.004)))
        if grid:
            grids.append(grid)
            x, y, width, height = cv2.boundingRect(contours[idx])
            # Only erase this connected ruling. Other long strokes within a cell
            # may belong to characters such as 4 or the stems of capital letters.
            mask = np.zeros((height, width), np.uint8)
            cv2.drawContours(mask, contours, idx, 255, cv2.FILLED,
                             hierarchy=hierarchy, maxLevel=1, offset=(-x, -y))
            area = np.s_[y:y+height, x:x+width]
            cleaned[area][(rules[area] != 0) & (mask != 0)] = 255
    return grids, cleaned


def read_scan(pixmap, engine):
    rgb = np.frombuffer(pixmap.samples, dtype=np.uint8).reshape(pixmap.height, pixmap.width, 3)
    grids, image = detect_grids(cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR))
    items = []
    result, _ = engine(image)
    cells = [cell for grid in grids for cell in grid.cells]
    split_cells = set()
    boxes = []
    for points, text, _score in result or []:
        xs, ys = zip(*points)
        line = TextLine.from_box(text, points)
        boxes.append(line)
        x, y = float(np.mean(xs)), float(np.mean(ys))
        # OCR sometimes combines adjacent cells into one line. Re-read those crops.
        hits = []
        for i, cell in enumerate(cells):
            left, top, right, bottom = cell.bounds
            if top <= y <= bottom and min(max(xs), right) - max(min(xs), left) > 5:
                hits.append(i)
        if len(hits) > 1:
            split_cells.update(hits)
        elif hits:
            cells[hits[0]].lines.append(line)
        else:
            items.append((y, x, line))
    for i in split_cells:
        cell = cells[i]
        x, y, r, b = cell.bounds
        result, _ = engine(cv2.copyMakeBorder(image[y:b, x:r], 8, 8, 8, 8, cv2.BORDER_CONSTANT,
                                              value=(255, 255, 255)))
        cell.lines = [TextLine.from_box(t, p, x-8, y-8) for p, t, _ in result or []]
    items.extend((grid.ys[0], grid.xs[0], grid) for grid in grids)
    return sorted(items, key=lambda item: item[:2]), image, boxes


def illustrations(image, boxes, grids):
    # Remove recognized glyphs and ruling before grouping the remaining picture regions.
    rest = image.copy()
    for line in boxes:
        cv2.rectangle(rest, (int(line.x)-2, int(line.y)-2),
                      (int(line.right)+2, int(line.bottom)+2), (255,255,255), -1)
    for grid in grids:
        for cell in grid.cells:
            x, y, r, b = cell.bounds
            cv2.rectangle(rest, (x,y), (r,b), (255,255,255), 6)
    scale = min(1., 1000 / max(rest.shape[:2]))
    small = cv2.resize(rest, None, fx=scale, fy=scale, interpolation=cv2.INTER_AREA)
    gray = cv2.cvtColor(small, cv2.COLOR_BGR2GRAY)
    threshold = min(225, float(np.percentile(gray, 90))-22)
    ink = np.uint8(gray < threshold)*255
    groups = cv2.dilate(ink, np.ones((7,7),np.uint8))
    contours, _ = cv2.findContours(groups, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    for contour in contours:
        x,y,w,h = cv2.boundingRect(contour)
        if min(w,h) < 10 or cv2.countNonZero(ink[y:y+h,x:x+w]) < 40:
            continue
        left, top = int(x/scale), int(y/scale)
        crop = rest[top:int(np.ceil((y+h)/scale)),left:int(np.ceil((x+w)/scale))]
        yield left, top, crop


def ocr_run(p, line, scale):
    size = max(3, min(160, round((line.bottom-line.y) * scale * .86 * 2)/2))
    run = p.add_run(line.text)
    run.font.size = Pt(size)
    run.font.name = resolve("", line.text)
    run._r.rPr.rFonts.set(qn("w:eastAsia"), run.font.name)
    return size


def merged_cells(grid, table):
    rows = [row.cells for row in table.rows]
    for cell in grid.cells:
        dest = rows[cell.row][cell.col]
        if (cell.row, cell.col) != (cell.last_row, cell.last_col):
            dest = dest.merge(rows[cell.last_row][cell.last_col])
        yield cell, dest


def write_transcript(doc, items, width):
    for _, _, value in items:
        if isinstance(value, TextLine):
            doc.add_paragraph(value.text)
            continue
        table = doc.add_table(rows=len(value.ys)-1, cols=len(value.xs)-1)
        table.style = "Table Grid"
        table.autofit = False
        for i, column in enumerate(table.columns):
            column.width = int(width*(value.xs[i+1]-value.xs[i])/(value.xs[-1]-value.xs[0]))
            for tc in column.cells:
                tc.width = column.width
        for cell, dest in merged_cells(value, table):
            dest.text = "\n".join(ln.text for ln in sorted(cell.lines, key=lambda ln:(ln.y,ln.x)))


def write_scan(doc, items, image, boxes, page, number, candidates):
    factor = min(1., 1584 / max(page.rect.width, page.rect.height))
    width, height = page.rect.width*factor, page.rect.height*factor
    scale = width/image.shape[1]
    page_section(doc, number == 1, width, height)
    section_index = len(doc.sections)-1
    anchor = anchor_paragraph(doc)
    grids = [v for _,_,v in items if isinstance(v, Grid)]
    for x,y,crop in illustrations(image, boxes, grids):
        encoded = cv2.imencode(".png", crop)[1]
        picture(anchor, encoded.tobytes(), x*scale, y*scale, crop.shape[1]*scale, crop.shape[0]*scale)
    for _, _, value in items:
        if isinstance(value, TextLine):
            x, y = value.x*scale, value.y*scale
            h = (value.bottom-value.y)*scale
            w = min(width-x, (value.right-value.x)*scale)
            p = text_frame(doc, x, y, w, h*1.05)
            ocr_run(p, value, scale)
            remember_margin(candidates,p,section_index,number,x,y,value.bottom*scale,width,height)
            continue
        grid = value
        table = doc.add_table(rows=len(grid.ys)-1, cols=len(grid.xs)-1)
        table.style = "Table Grid"
        position_table(table, [x*scale for x in grid.xs], [y*scale for y in grid.ys])
        margins = OxmlElement("w:tblCellMar")
        for side in ("top", "left", "bottom", "right"):
            edge = OxmlElement("w:"+side)
            edge.set(qn("w:w"), "0")
            edge.set(qn("w:type"), "dxa")
            margins.append(edge)
        table._tbl.tblPr.append(margins)
        for column in table.columns:
            for cell in column.cells:
                cell.width = column.width
        for cell, dest in merged_cells(grid, table):
            end_y = grid.ys[cell.row]
            lines = sorted(cell.lines, key=lambda ln:(ln.y,ln.x))
            left, right = grid.xs[cell.col], grid.xs[cell.last_col+1]
            aligns = cell_alignments([(ln.x,ln.right) for ln in lines],left,right,
                                     median([ln.bottom-ln.y for ln in lines] or [1]))
            for idx,(line,align) in enumerate(zip(lines,aligns)):
                p = dest.add_paragraph() if idx else dest.paragraphs[0]
                fmt = p.paragraph_format
                fmt.space_before = Pt(max(0,(line.y-end_y)*scale))
                fmt.space_after = Pt(0)
                if align==Align.LEFT:
                    fmt.left_indent = Pt(max(0,(line.x-left)*scale))
                elif align==Align.RIGHT:
                    fmt.right_indent = Pt(max(0,(right-line.right)*scale))
                size = ocr_run(p, line, scale)
                fmt.alignment = align
                fmt.line_spacing = Pt(size*1.18)
                end_y = line.y+size*1.18/scale
