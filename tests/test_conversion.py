"""End-to-end checks including real OCR, real DOCX parts and an offline run."""
import socket
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import patch

import pymupdf as fitz
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from PIL import Image, ImageDraw

from converter import convert
from print_layout import print_page


def sample(path):
    with fitz.open() as pdf:
        page = pdf.new_page(width=420, height=540)
        page.insert_text((40, 60), "Stock report", fontsize=21)
        picture = Image.new("RGB", (160, 80), "#174843")
        draw = ImageDraw.Draw(picture)
        draw.ellipse((56, 16, 104, 64), fill="#ffcf82")
        data = BytesIO()
        picture.save(data, format="PNG")
        page.insert_image(fitz.Rect(40, 84, 160, 144), stream=data.getvalue())
        for x in (40, 170, 300):
            page.draw_line((x, 170), (x, 240))
        for y in (170, 205, 240):
            page.draw_line((40, y), (300, y))
        for x, y, text in [(50, 191, "Item"), (184, 191, "Count"),
                           (50, 226, "Notebook"), (184, 226, "120")]:
            page.insert_text((x, y), text, fontsize=13)
        # A landscape scan with a merged header and both Chinese and Latin text.
        with fitz.open() as artwork:
            scan = artwork.new_page(width=480, height=320)
            scan.insert_text((40, 52), "库存清单", fontname="china-s", fontsize=22)
            scan.insert_image(fitz.Rect(364, 78, 456, 124), stream=data.getvalue())
            for y in (78, 113, 148, 183):
                scan.draw_line((40, y), (355, y))
            for x, start in [(40, 78), (210, 113), (355, 78)]:
                scan.draw_line((x, start), (x, 183))
            for x, y, text in [(52, 102, "Office stock"), (52, 137, "Item"),
                               (223, 137, "Count"), (52, 172, "Pencil"), (223, 172, "240")]:
                scan.insert_text((x, y), text, fontsize=15)
            bitmap = scan.get_pixmap(matrix=fitz.Matrix(2, 2)).tobytes("png")
        page = pdf.new_page(width=480, height=320)
        page.insert_image(page.rect, stream=bitmap)
        pdf.save(path)


class ConversionTest(unittest.TestCase):
    def test_real_cell_boundaries_and_mixed_alignment(self):
        with tempfile.TemporaryDirectory() as folder:
            src=Path(folder)/"cell-layout.pdf"
            with fitz.open() as pdf:
                p=pdf.new_page(width=430,height=500)
                p.insert_text((70,74),"Table 9   Quarterly totals")
                p.insert_text((325,74),"Units: USD")
                xs=(30,145,260,400)
                for x in xs:
                    p.draw_line((x,85),(x,189))
                for y in (85,117,189):
                    p.draw_line((30,y),(400,y))
                for left,right,style,t in zip(xs,xs[1:],("left","center","right"),("Item","Count","Value")):
                    w=fitz.get_text_length(t,fontsize=12)
                    x={"left":left+6,"center":(left+right-w)/2,"right":right-6-w}[style]
                    p.insert_text((x,108),t,fontsize=12)
                for x,y,t in ((36,139,"Left note"),(145-6-fitz.get_text_length("right",fontsize=12),166,"right"),
                              (183,144,"Middle"),(348,144,"123.20")):
                    p.insert_text((x,y),t,fontsize=12)
                pdf.save(src)
            dst=src.with_suffix(".docx")
            convert(src,dst)
            table,=Document(dst).tables
            self.assertEqual((len(table.columns),len(table.rows)),(3,2))
            self.assertEqual([c.paragraphs[0].alignment for c in table.rows[0].cells],
                             [Align.LEFT,Align.CENTER,Align.RIGHT])
            self.assertEqual([p.alignment for p in table.cell(1,0).paragraphs],[Align.LEFT,Align.RIGHT])

    def test_stroked_bold_keeps_adjacent_regular_text(self):
        with tempfile.TemporaryDirectory() as folder:
            src=Path(folder)/"weights.pdf"
            with fitz.open() as pdf:
                p=pdf.new_page()
                p.insert_text((50,100),"Normal ",fontsize=16)
                x=50+fitz.get_text_length("Normal ",fontsize=16)
                p.insert_text((x,100),"Strong",fontsize=16,render_mode=2,border_width=.4)
                p.insert_text((50,140),"Outline",fontsize=16,render_mode=1,border_width=.3)
                pdf.save(src)
            convert(src,src.with_suffix(".docx"))
            d=Document(src.with_suffix(".docx"))
            runs=[r for p in d.paragraphs for r in p.runs]
            self.assertEqual("".join(r.text for r in runs if r.bold).strip(),"Strong")
            plain="".join(r.text for r in runs if not r.bold)
            self.assertIn("Normal",plain)
            self.assertIn("Outline",plain)

    def test_paragraph_continues_across_pages_and_stops_at_indented_item(self):
        with tempfile.TemporaryDirectory() as folder:
            source, target = Path(folder)/"article.pdf", Path(folder)/"article.docx"
            with fitz.open() as pdf:
                p = pdf.new_page(width=320,height=400)
                p.insert_text((38,100),"A delivery will continue into the next",fontsize=14)
                p = pdf.new_page(width=320,height=400)
                p.insert_text((38,95),"page without a new paragraph.",fontsize=14)
                p.insert_text((59,126),"1. A separate item.",fontsize=14)
                pdf.save(source)
            convert(source,target)
            doc = Document(target)
            self.assertEqual([p.text.strip() for p in doc.paragraphs if p.text.strip()],
                             ["A delivery will continue into the next page without a new paragraph.",
                              "1. A separate item."])
            self.assertFalse(doc.element.xpath("//w:framePr|//w:br|//w:txbxContent"))

    def test_positioned_then_flow_page_with_a_decorative_rule(self):
        with tempfile.TemporaryDirectory() as folder:
            source, target = Path(folder)/"section.pdf", Path(folder)/"section.docx"
            with fitz.open() as pdf:
                page = pdf.new_page()
                page.insert_text((55, 25), "Report")
                page.insert_text((55, 115), "First page")
                page = pdf.new_page()
                page.insert_text((55, 115), "Editable second page")
                page.draw_line((60, 165), (60, 240))
                page.draw_line((60, 165), (61, 165))
                page = pdf.new_page()
                page.insert_text((55, 115), "Final page")
                pdf.save(source)
            convert(source, target)
            doc = Document(target)
            text = " ".join(p.text for p in doc.paragraphs)
            self.assertEqual(len(doc.sections), 1)
            self.assertFalse(doc.element.xpath("//w:framePr|//wp:anchor"))
            for phrase in ("First page", "Editable second page", "Final page"):
                self.assertIn(phrase, text)

    def test_printed_grid_and_merged_cells(self):
        with fitz.open() as pdf:
            page = pdf.new_page()
            for y in (100, 130, 160):
                page.draw_line((50, y), (250, y))
            for x, top in ((50, 100), (150, 130), (250, 100)):
                page.draw_line((x, top), (x, 160))
            for x, y, text in ((62, 120, "Total"), (62, 150, "Item"), (162, 150, "125")):
                page.insert_text((x, y), text)
            doc = Document()
            self.assertTrue(print_page(doc, page, 1, [], {}))
            table, = doc.tables
            self.assertEqual(table.cell(0, 0)._tc.grid_span, 2)
            self.assertEqual(table.cell(0, 0).text, "Total")
            self.assertEqual(table.cell(1, 1).text, "125")
            self.assertAlmostEqual(table.rows[1].height.pt, 30, places=1)

    def test_mixed_document_without_network(self):
        with tempfile.TemporaryDirectory() as folder:
            source, output = [Path(folder) / name for name in ("库存.pdf", "库存.docx")]
            sample(source)
            with patch.object(socket.socket, "connect", side_effect=AssertionError("network")):
                result = convert(source, output)
            self.assertEqual((result.pages, result.scans, result.unreadable), (2, 1, []))
            doc = Document(output)
            text = "\n".join(p.text for p in doc.paragraphs)
            self.assertIn("Stock report", text)
            self.assertIn("库存清单", text.replace(" ", ""))
            self.assertEqual(len(doc.tables), 2)
            self.assertEqual(doc.tables[0].cell(1, 0).text, "Notebook")
            self.assertEqual(doc.tables[1].cell(2, 1).text.strip(), "240")
            self.assertEqual(doc.tables[1].cell(0, 0)._tc.grid_span, 2)
            self.assertGreaterEqual(len(doc.element.xpath("//a:blip")), 2)
            self.assertEqual(len(doc.sections), 2)
            self.assertNotIn("OCR 识别结果", text)
            self.assertFalse(doc.element.xpath("//wp:anchor|//w:framePr|//w:tblpPr"))
            self.assertTrue(all(p.width.pt < 210 for p in doc.inline_shapes))
            original = output.read_bytes()
            with self.assertRaises(FileExistsError):
                convert(source, output)
            self.assertEqual(output.read_bytes(), original)
            convert(source, output, mode="visual", overwrite=True)
            doc = Document(output)
            self.assertEqual(len(doc.element.xpath("//wp:anchor")), 2)
            self.assertEqual(len(doc.tables), 1)

    def test_running_margins_on_native_and_scanned_pages(self):
        with tempfile.TemporaryDirectory() as folder:
            source, output = Path(folder)/"pages.pdf", Path(folder)/"pages.docx"
            margin_sample(source)
            convert(source, output)
            doc = Document(output)
            self.assertEqual(len(doc.sections), 1)
            section = doc.sections[0]
            for head,foot in ((section.header,section.footer),(section.even_page_header,section.even_page_footer)):
                header = "".join(p.text for p in head.paragraphs).replace(" ", "")
                self.assertEqual(header, "Stockreview")
                self.assertTrue(any("PAGE" in t for t in foot._element.xpath(".//w:instrText/text()")))
            self.assertFalse(any("Stock review" in p.text for p in doc.paragraphs))


def margin_sample(path):
    with fitz.open() as pdf:
        for index in range(1,4):
            with fitz.open() as single:
                page = single.new_page(width=420, height=540)
                page.insert_text((36,26), "Stock review", fontsize=12)
                page.insert_text((36,112), f"Inventory sheet {index}", fontsize=24)
                page.insert_text((36,480), "End of inventory", fontsize=12)
                page.insert_text((180,530), f"Page {index}", fontsize=13)
                if index == 2:
                    pixels = page.get_pixmap(matrix=fitz.Matrix(2,2))
                    sheet = pdf.new_page(width=420, height=540)
                    sheet.insert_image(sheet.rect, stream=pixels.tobytes("png"))
                else:
                    pdf.insert_pdf(single)
        pdf.save(path)


if __name__ == "__main__":
    unittest.main()
