"""Offline PDF to Word conversion, shared by the desktop and command-line interfaces."""
import os
import tempfile
from copy import copy
from dataclasses import dataclass, field
from itertools import groupby
from pathlib import Path

import pymupdf as fitz
from docx import Document
from pdf2docx import Converter
from article import reflow
from font_match import MissingFontError, PrinterFonts, apply_kai, choose_kai, embed_used_fonts, installed_body_face, refresh_fonts, resolve
from print_layout import print_page, source_flags
from word_layout import (anchor_paragraph, page_section, picture,
                         positioned_native_page)


@dataclass
class Result:
    pages: int
    scans: int = 0
    unreadable: list = field(default_factory=list)
    unmatched_fonts: int = 0


def requires_ocr(page):
    text = page.get_text().strip()
    images = page.get_image_info()
    if not text or not text.replace("\ufffd", "").strip():
        return bool(images or page.get_drawings())
    # A page number or invisible pre-existing OCR layer can cover a full-page scan.
    area = page.rect.get_area()
    if any(fitz.Rect(i["bbox"]).get_area() >= area * .60 for i in images):
        visible = sum(len(span["chars"]) for span in page.get_texttrace()
                      if span["type"] != 3 and span["opacity"] > 0)
        return visible < 60
    return False


def render(page):
    # Bound peak memory for posters while retaining about 216 dpi on A4.
    scale = min(3.0, 3800 / max(page.rect.width, page.rect.height))
    return page.get_pixmap(matrix=fitz.Matrix(scale, scale), colorspace=fitz.csRGB, alpha=False)


def original_page(doc, first, page, pixels):
    ratio = min(1, 1584 / max(page.rect.width, page.rect.height))
    width, height = page.rect.width * ratio, page.rect.height * ratio
    page_section(doc, first, width, height)
    picture(anchor_paragraph(doc), pixels.tobytes("png"), 0, 0, width, height)


def restore_native_fonts(parsed, page, matched):
    fonts = {}
    flags = (fitz.TEXTFLAGS_RAWDICT & ~fitz.TEXT_PRESERVE_IMAGES) | fitz.TEXT_COLLECT_STYLES
    blocks = [] if page.rotation else page.get_text("rawdict",flags=flags)["blocks"]
    for block in blocks:
        for line in block.get("lines", []):
            for span in line["spans"]:
                style = span["font"], span["size"], source_flags(span)
                for char in span["chars"]:
                    x,y = char["origin"]
                    fonts[round(x,1),round(y,1),char["c"]] = style
    def apply(blocks):
        for block in blocks:
            if block.is_table_block:
                for row in block:
                    for cell in row:
                        if cell:
                            apply(cell.blocks)
            else:
                for line in block.lines:
                    restored = []
                    for span in line.spans:
                        if not getattr(span,"chars",None):
                            restored.append(span)
                            continue
                        default = span.font,span.size,span.flags
                        def glyph_style(char):
                            x,y = char.origin
                            # The layout parser may append a word separator to
                            # the final glyph. Its position and style stay the same.
                            return fonts.get((round(x,1),round(y,1),char.c.strip() or char.c),default)
                        for (name,size,flags),group in groupby(span.chars,key=glyph_style):
                            part = copy(span)
                            part.chars = list(group)
                            box = fitz.Rect()
                            for char in part.chars:
                                box |= char.bbox
                            part.update_bbox(box)
                            part.size = size
                            part.flags = flags | (span.flags & 1)
                            part.font = resolve(matched.get(name) or name,part.text,part.flags)
                            restored.append(part)
                    line.spans.reset(restored)
    for section in parsed.sections:
        for column in section:
            apply(column.blocks)


def editable_page(doc, pdf, index, candidates, printer_fonts):
    page = pdf[index]
    names = [f[3].split("+")[-1] for f in page.get_fonts()]
    fonts = printer_fonts.for_page(page)
    if any(f.startswith("CairoFont-") for f in names):
        if print_page(doc, page, index+1, candidates, fonts):
            return
    # Parse one page at a time, so scanned pages never enter the layout parser.
    with fitz.open() as one_page:
        one_page.insert_pdf(pdf, from_page=index, to_page=index)
        parser = Converter(stream=one_page.tobytes())
    try:
        settings = parser.default_settings
        settings.update(ignore_page_error=False, raw_exceptions=True)
        try:
            parser.parse(**settings)
        except IndexError:
            # Some isolated rules have no cells. Retry before writing to the document.
            if print_page(doc, page, index+1, candidates, fonts):
                return
            raise
        parsed = parser.pages[0]
        if page.get_drawings() and print_page(doc,page,index+1,candidates,fonts,native=parsed):
            return
        restore_native_fonts(parsed, pdf[index],fonts)
        if not positioned_native_page(doc, parsed, index+1, candidates):
            parsed.make_docx(doc)
    finally:
        parser.close()


def save_docx(doc, dest, overwrite):
    # Keep previously saved output intact even if Word locks it or the disk fills up.
    fd, tmp = tempfile.mkstemp(dir=dest.parent, prefix=".pdfword-", suffix=".tmp")
    os.close(fd)
    reserved = False
    try:
        doc.save(tmp)
        if not overwrite:
            dest.touch(exist_ok=False)
            reserved = True
        os.replace(tmp, dest)
    except BaseException:
        if reserved:
            dest.unlink(missing_ok=True)
        raise
    finally:
        Path(tmp).unlink(missing_ok=True)


def convert(source, target, *, mode="editable", force_ocr=False, overwrite=False, kai=False, kai_font=None, body_font=None,
            progress=lambda current, total, label: None):
    source, target = Path(source).resolve(), Path(target).resolve()
    if mode not in ("editable", "visual"):
        raise ValueError("未知的转换模式。")
    if target.suffix.lower() != ".docx" or source == target:
        raise ValueError("请选择独立的 .docx 输出文件。")
    if target.exists() and not overwrite:
        raise FileExistsError(f"文件已存在：{target}")
    if mode=="editable":
        refresh_fonts()
        if body_font is not None:
            if kai or kai_font:
                raise ValueError("请在正文字体和全篇楷体之间选择一种。")
            installed_body_face(body_font,"")
        elif kai or kai_font:
            choose_kai(kai_font or "楷体", "", exact=bool(kai_font))
    doc = Document()
    doc.core_properties.title = source.stem
    engine = None
    transcripts = []
    candidates = []
    printer_fonts = PrinterFonts()
    source_pages = []
    with fitz.open(source) as pdf:
        if not pdf.is_pdf or not len(pdf):
            raise ValueError("请选择有效的 PDF 文件。")
        if pdf.needs_pass:
            raise ValueError("PDF 已加密，请先用密码解锁并保存副本。")
        result = Result(len(pdf))
        for index, page in enumerate(pdf):
            body = doc.element.body
            before = body.sectPr.getprevious()
            number = index + 1
            scan = force_ocr or requires_ocr(page)
            label = "正在识别扫描页" if scan else "正在转换"
            progress(index, result.pages, f"{label} · 第 {number} / {result.pages} 页")
            try:
                if scan:
                    from ocr_layout import read_scan, write_scan
                    if engine is None:
                        from rapidocr_onnxruntime import RapidOCR
                        engine = RapidOCR(intra_op_num_threads=2, inter_op_num_threads=1)
                    pixels = render(page)
                    items, cleaned, boxes = read_scan(pixels, engine)
                    result.scans += 1
                    if not boxes:
                        result.unreadable.append(number)
                    if mode == "editable" and boxes:
                        write_scan(doc, items, cleaned, boxes, page, number, candidates)
                    else:
                        original_page(doc, index == 0, page, pixels)
                        if mode == "visual" and boxes:
                            transcripts.append((number, items))
                elif mode == "visual" or not page.get_text().strip():
                    original_page(doc, index == 0, page, render(page))
                else:
                    editable_page(doc, pdf, index, candidates, printer_fonts)
                if mode == "editable":
                    node = before.getnext() if before is not None else body[0]
                    nodes = []
                    while node is not None and node.tag != body.sectPr.tag:
                        nodes.append(node)
                        node = node.getnext()
                    scale = min(1, 1584 / max(page.rect.width, page.rect.height))
                    source_pages.append((page.rect.width*scale, page.rect.height*scale, nodes))
            except MissingFontError as exc:
                raise RuntimeError(f"第 {number} 页：{exc}") from exc
            except Exception as exc:
                hint = " 可尝试原貌模式。" if not scan and mode == "editable" else ""
                raise RuntimeError(f"第 {number} 页处理失败：{str(exc).rstrip('。')}。{hint}") from exc
    progress(result.pages, result.pages, "正在写入 Word 文档…")
    if mode == "editable":
        if kai or kai_font:
            apply_kai(doc, kai_font)
        else:
            result.unmatched_fonts = len(printer_fonts.unmatched)
        reflow(doc, source_pages, candidates, body_font)
        embed_used_fonts(doc)
    if transcripts:
        from ocr_layout import write_transcript
        sec = page_section(doc, False, 595, 842, 48)
        width = sec.page_width - sec.left_margin - sec.right_margin
        for number, items in transcripts:
            doc.add_heading(f"第 {number} 页 · OCR 识别结果", level=1)
            write_transcript(doc, items, width)
    save_docx(doc, target, overwrite)
    return result
