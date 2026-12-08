from collections import defaultdict
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from PIL import Image
import pymupdf as fitz

from article import Item, flow_group, format_body_font, page_groups, page_items, NUMBER, page_field, reflow
from print_layout import print_page
from font_match import Face, apply_kai, catalog, choose_face, choose_kai, embed_used_fonts, resolve, source_kai_family
from docx.oxml.ns import qn
from converter import convert
from word_layout import position_table, text_frame


class AnnotationTest(TestCase):
    def test_mirrored_page_numbers_do_not_split_a_continuing_table(self):
        doc = Document()
        pages, candidates = [], []
        for i, (y, values) in enumerate(((180,["Column","1"]), (30,["2","3"]))):
            table = doc.add_table(rows=len(values), cols=2)
            for row,value in zip(table.rows,values):
                row.cells[0].text = value
                row.cells[1].text = "Description"
            position_table(table,[30,110,275],[y+40*j for j in range(len(values)+1)])
            x = (245,30)[i]
            footer = text_frame(doc,x,278+i*4.5,30,13)
            footer.add_run(f"— {7+i} —").font.size = Pt(10)
            candidates.append(("footer",i,i+1,x/310,.96,footer))
            pages.append((310+i*.02,300,[table._tbl,footer._p]))
        reflow(doc,pages,candidates)
        sec, = doc.sections
        table, = doc.tables
        self.assertEqual([r.cells[0].text for r in table.rows],["Column","1","2","3"])
        self.assertEqual(sec.footer.paragraphs[0].alignment,WD_ALIGN_PARAGRAPH.RIGHT)
        self.assertEqual(sec.even_page_footer.paragraphs[0].alignment,WD_ALIGN_PARAGRAPH.LEFT)

    def test_small_footer_variation_preserves_a_section_but_real_changes_start_one(self):
        doc = Document()
        pages, margins = [], {}
        for i,(number,x,y,height) in enumerate(((5,480,780,842),(6,80,780,842),
                (7,481,775.5,842),(8,80,775.5,842),(1,480,780,842),
                (2,80,780,842),(3,480,748,842),(4,480,748,900))):
            p = text_frame(doc,x,y,38,15)
            p.add_run(f"— {number} —").font.size = Pt(14)
            pages.append((595,height,[]))
            margins[i+1] = {"header":[],"footer":[(x/595,p)]}
        self.assertEqual([len(group) for _,group in page_groups(pages,margins)],[4,2,1,1])

    def test_body_font_preserves_heading_caption_table_and_western_text(self):
        doc=Document()
        text=doc.add_paragraph()
        for value,name,bold in [("（一）标题。","原小标题",True),("正文内容与数字 123。","原正文",False)]:
            r=text.add_run(value)
            r.font.name,r.bold,r.font.size=name,bold,Pt(15)
        heading=doc.add_paragraph("一、独立标题")
        heading.runs[0].font.name="原大标题"
        cap=doc.add_paragraph("表1 金额")
        cap.runs[0].font.name="原表题"
        table=doc.add_table(rows=1,cols=1)
        table.cell(0,0).text="金额"
        face=Face("FangSong","file",0,frozenset(),frozenset(),True,True,False,400,False)
        with patch("article.installed_body_face",return_value=face):
            format_body_font(doc.paragraphs,"仿宋",15)
        self.assertEqual(text.runs[1]._r.rPr.rFonts.get(qn("w:eastAsia")),"FangSong")
        self.assertEqual(text.runs[1].font.name,"原正文")
        self.assertEqual(text.runs[0].font.name,"原小标题")
        self.assertEqual(heading.runs[0].font.name,"原大标题")
        self.assertEqual(cap.runs[0].font.name,"原表题")
        self.assertFalse(table._tbl.xpath(".//w:rFonts"))

    def test_locally_preferred_family_preserves_explicit_font_and_checks_coverage(self):
        from font_match import installed_body_face, local_standard, normalized, refresh_fonts
        def example(name, alternate):
            names = frozenset(map(normalized,(name,alternate)))
            return Face(name,str(Path(name+".ttf").resolve()),0,names,names,True,True,False,400,False,alternate)
        cesi = example("CESI仿宋-GB13000","CESI_FS_GB13000")
        gb = example("国标仿宋","GB_FS_GB18030")
        sans = example("思源黑体","Noto Sans CJK SC")
        self.addCleanup(refresh_fonts)
        refresh_fonts()
        with patch("font_match.catalog",return_value=(cesi,gb,sans)), \
                patch("font_match.system_font_file",return_value=(gb.path,gb.index)), \
                patch("font_match.supports",side_effect=lambda f,s:f!=gb or "缺" not in s):
            self.assertEqual(local_standard("仿宋","正文",0,cesi.name),gb)
            self.assertEqual(resolve("FangSong","正文"),gb.name)
            self.assertEqual(installed_body_face("仿宋","正文"),gb)
            self.assertEqual(resolve("CESI_FS_GB13000","正文"),cesi.name)
            self.assertEqual(installed_body_face(cesi.name,"正文"),cesi)
            self.assertEqual(resolve("FangSong","缺"),cesi.name)
        with patch("font_match.catalog",return_value=(cesi,gb,sans)), \
                patch("font_match.system_font_file",return_value=(sans.path,sans.index)), \
                patch("font_match.supports",return_value=True):
            self.assertEqual(local_standard("仿宋","文章",0,cesi.name),cesi)

    def test_full_pdf_resource_name_is_matched_to_the_actual_glyph_spans(self):
        from unittest.mock import Mock
        from font_match import PrinterFonts
        page = Mock()
        page.get_fonts.return_value = [(9,"ttf","Type0","ABCDEF+AnonymousFace Regular")]
        page.get_texttrace.return_value = [{"font":"AnonymousFace","flags":0,"chars":[(ord("文"),3)]}]
        page.parent.extract_font.return_value = ("","","",b"fixture")
        with patch("font_match.named_family",return_value=False), \
                patch("font_match.closest_face",return_value="国标黑体") as match:
            self.assertEqual(PrinterFonts().for_page(page),{"AnonymousFace":"国标黑体"})
            match.assert_called_once_with(b"fixture",{ord("文"):3},0)

    def test_regular_embedded_font_includes_simulated_bold_glyphs(self):
        from fontTools.ttLib import TTFont
        from docx.opc.constants import RELATIONSHIP_TYPE as RT
        from docx.oxml import parse_xml
        from uuid import UUID
        face = next(f for f in catalog() if f.name in ("Arial","Liberation Sans","DejaVu Sans") and f.weight==400 and not f.italic)
        doc=Document()
        p=doc.add_paragraph()
        for text,bold in [("A",False),("Z",True)]:
            run=p.add_run(text)
            run.font.name,run.bold=face.name,bold
        with patch("font_match.catalog",return_value=(face,)):
            embed_used_fonts(doc)
        part=doc.part.part_related_by(RT.FONT_TABLE)
        root=parse_xml(part.blob)
        entry=next(node for node in root if node.get(qn("w:name"))==face.name)
        regular=entry.find(qn("w:embedRegular"))
        self.assertIsNotNone(regular)
        self.assertIsNone(entry.find(qn("w:embedBold")))
        blob=bytearray(part.related_parts[regular.get(qn("r:id"))].blob)
        key=UUID(regular.get(qn("w:fontKey"))).bytes[::-1]
        for i in range(32):
            blob[i]^=key[i%16]
        with TTFont(BytesIO(blob)) as font:
            self.assertTrue({ord("A"),ord("Z")}<=font.getBestCmap().keys())

    def test_document_font_correction_keeps_styles_and_latin_numbers(self):
        doc=Document()
        run=doc.add_paragraph().add_run("采购金额")
        run.font.name="Example Original"
        run.font.size=Pt(16)
        run.bold=True
        number=doc.sections[0].footer.paragraphs[0].add_run("12")
        number.font.name="Example Latin"
        table_run=doc.add_table(rows=1,cols=1).cell(0,0).paragraphs[0].add_run("序号")
        kai=Face("KaiTi","unused",0,frozenset({"kaiti"}),frozenset({"kaiti"}),True,False,False,400,False)
        with patch("font_match.choose_kai",return_value=kai):
            apply_kai(doc)
        for changed in (run,table_run):
            self.assertEqual(changed._r.rPr.rFonts.get(qn("w:eastAsia")),"KaiTi")
        self.assertEqual(run.font.size,Pt(16))
        self.assertTrue(run.bold)
        self.assertEqual(number.font.name,"Example Latin")

    def test_continuation_flows_without_forcing_the_next_row_onto_a_new_page(self):
        for repeats in (False,True):
            with self.subTest(repeated_header=repeats):
                doc=Document()
                before = doc.add_paragraph("Introductory text")
                pages=[(1,[Item("line",before._p,30,220,245,16,12,before.text)])]
                labels=["Number","Description"]
                for n,(y,values) in enumerate(((180,[labels,["1","Office"]]),
                                                (30,([labels] if repeats else [])+[["2","Paper"]]))):
                    table=doc.add_table(rows=len(values),cols=2)
                    for row,contents in zip(table.rows,values):
                        for cell,value in zip(row.cells,contents):
                            cell.text=value
                    position_table(table,[30,110,275],[y+40*i for i in range(len(values)+1)])
                    items=page_items(doc,[table._tbl],set())
                    if n==0:
                        lead = doc.add_paragraph("continues above the table.")
                        items.insert(0,Item("line",lead._p,30,30,245,16,12,lead.text))
                    pages.append((n+2,items))
                doc.element.body.clear_content()
                flow_group(doc,pages,(310,300),defaultdict(lambda:{"header":[],"footer":[]}),True)
                table,=doc.tables
                self.assertEqual([r.cells[0].text for r in table.rows], ["Number","1","2"])
                self.assertFalse(doc.element.body.xpath('.//w:pageBreakBefore|.//w:br[@w:type="page"]'))
                self.assertIn("Introductory text continues above the table.",[p.text for p in doc.paragraphs])
                self.assertEqual(bool(table.rows[0]._tr.xpath("./w:trPr/w:tblHeader")),repeats)

    def test_chart_captions_and_table_unit_stay_with_their_objects(self):
        data = BytesIO()
        Image.new("RGB",(60,40),"blue").save(data, format="PNG")
        with fitz.open() as pdf:
            page = pdf.new_page(width=500,height=600)
            for x,w,label in [(50,115,"Figure 1 Orders"),(168,225,"Figure 2 Totals")]:
                page.insert_image(fitz.Rect(x,60,x+w,140),stream=data.getvalue(),keep_proportion=False)
                page.insert_text((x+w/2-30,158),label,fontsize=9)
            page.insert_text((125,222),"Table 1",fontsize=12)
            page.insert_text((177,222),"Order total",fontsize=12)
            page.insert_text((337,222),"Unit: USD",fontsize=12)
            for x in (55,200,390):
                page.draw_line((x,230),(x,290))
            for y in (230,260,290):
                page.draw_line((55,y),(390,y))
            page.insert_text((63,246),"Order")
            page.insert_text((212,246),"Amount")
            doc = Document()
            self.assertTrue(print_page(doc,page,1,[],{}))
            body = doc.element.body
            items = page_items(doc,list(body),set())
            body.clear_content()
            margins = defaultdict(lambda: {"header":[],"footer":[]})
            flow_group(doc,[(1,items)],(500,600),margins,True)
        layout, data_table = doc.tables
        self.assertEqual(len(data_table.columns),2)
        for n,c in enumerate(layout.rows[0].cells,1):
            image, caption = c.paragraphs
            self.assertTrue(image._p.xpath(".//wp:inline"))
            self.assertEqual(image.alignment,WD_ALIGN_PARAGRAPH.CENTER)
            self.assertEqual(caption.alignment,WD_ALIGN_PARAGRAPH.CENTER)
            self.assertIn(f"Figure {n}",caption.text)
        title, = [p for p in doc.paragraphs if "Table 1" in p.text]
        self.assertIn("Unit: USD",title.text)
        self.assertIn("Order total",title.text)
        self.assertFalse(title._p.xpath(".//w:br"))

    def test_page_field_keeps_number_format_when_recalculated(self):
        doc = Document()
        source = doc.add_paragraph()
        for text,face,size in (("— ","SimSun",9),("10","Times New Roman",14),(" —","SimSun",9)):
            r = source.add_run(text)
            r.font.name,r.font.size = face,Pt(size)
        out = doc.sections[0].footer.paragraphs[0]
        page_field(out,source,NUMBER.fullmatch(source.text))
        code, = out._p.xpath(".//w:instrText")
        self.assertIn("CHARFORMAT",code.text)
        self.assertEqual(code.getparent().rPr.sz_val,Pt(14))
        self.assertEqual(out.runs[-1].font.size,Pt(9))

    def test_distinct_documents_keep_their_own_page_numbers_and_type_sizes(self):
        with TemporaryDirectory() as folder:
            for start,size,x,body_size in ((7,8,28,13),(41,19,260,21)):
                src=Path(folder)/f"layout-{start}.pdf"
                with fitz.open() as pdf:
                    for n in (start,start+1):
                        page=pdf.new_page(width=490,height=620)
                        page.insert_text((32,110),"Plain introduction",fontsize=body_size)
                        page.insert_text((32,150),"Important passage",fontsize=body_size,fontname="hebo")
                        page.insert_text((x,597),f"Page {n}",fontsize=size,fontname="cour")
                    pdf.save(src)
                dest=src.with_suffix(".docx")
                convert(src,dest)
                doc=Document(dest)
                sec,=doc.sections
                self.assertEqual(sec._sectPr.xpath("./w:pgNumType/@w:start"),[str(start)])
                out=sec.footer.paragraphs[0]
                instr,=out._p.xpath(".//w:instrText")
                self.assertEqual(instr.getparent().rPr.sz_val,Pt(size))
                self.assertNotIn("—",out.text)
                line=next(p for p in doc.paragraphs if "Important" in p.text)
                r=next(r for r in line.runs if "Important" in r.text)
                self.assertTrue(r.bold)
                self.assertEqual(r.font.size,Pt(body_size))
                self.assertTrue(all(not r.bold for p in doc.paragraphs for r in p.runs if "Plain" in r.text))

    def test_left_and_right_captions_and_separate_units(self):
        data=BytesIO()
        Image.new("RGB",(60,40),"navy").save(data,format="PNG")
        with fitz.open() as pdf:
            page=pdf.new_page(width=510,height=620)
            labels=["Figure 4 West","Figure 9 East"]
            for x,label,side in [(40,labels[0],"left"),(280,labels[1],"right")]:
                page.insert_image(fitz.Rect(x,86,x+150,170),stream=data.getvalue(),keep_proportion=False)
                label_x=x if side=="left" else x+150-fitz.get_text_length(label,fontsize=10)
                page.insert_text((label_x,183),label,fontsize=10)
            page.insert_text((40,245),"Table 8 Inventory",fontsize=15)
            page.insert_text((40,273),"Units: kg",fontsize=10)
            doc=Document()
            self.assertTrue(print_page(doc,page,1,[],{}))
            items=page_items(doc,list(doc.element.body),set())
            doc.element.body.clear_content()
            margins=defaultdict(lambda:{"header":[],"footer":[]})
            flow_group(doc,[(1,items)],(510,620),margins,True)
        cells=doc.tables[0].rows[0].cells
        self.assertEqual([c.paragraphs[1].alignment for c in cells],
                         [WD_ALIGN_PARAGRAPH.LEFT,WD_ALIGN_PARAGRAPH.RIGHT])
        self.assertEqual([p.text for p in doc.paragraphs if p.text],["Table 8 Inventory","Units: kg"])

    def test_installed_kai_families_and_founder_pdf_names(self):
        def example(name,aliases):
            return Face(name,name,0,frozenset(aliases),frozenset(aliases),True,True,False,400,False)
        kai=example("KaiTi",["kaiti","楷体"])
        gb=example("楷体_GB2312",["kaitigb2312","楷体gb2312"])
        other=example("STKaiti",["stkaiti","华文楷体"])
        founder=example("FZKai-Z03S",["fzkaiz03s","方正楷体简体"])
        founder_gbk=example("FZKai-Z03",["fzkaiz03","方正楷体gbk","privatefzkaips"])
        self.addCleanup(source_kai_family.cache_clear)
        self.addCleanup(choose_face.cache_clear)
        self.addCleanup(choose_kai.cache_clear)
        with patch("font_match.supports",return_value=True):
            for installed,requested,expected in [
                ([other,kai,gb],"ABCDEF+KaiTi_GB2312","楷体_GB2312"),
                ([other,kai],"楷体_GB2312","KaiTi"),([gb],"STKaiti","楷体_GB2312"),
                ([kai,founder,founder_gbk],"ABCDEF+FZKTK--GBK1-0","FZKai-Z03"),
                ([kai,founder,founder_gbk],"ABCDEF+FZKTJW--GB1-0","FZKai-Z03S"),
                ([kai,founder,founder_gbk],"方正楷体_GBK","FZKai-Z03"),
                ([kai,founder,founder_gbk],"PrivateFZKaiPS","FZKai-Z03"),
                ([kai,founder_gbk],"方正楷体","FZKai-Z03"),
                ([founder],"KaiTi","FZKai-Z03S"),
                ([other],"楷体",None),([],"KaiTi",None)]:
                with self.subTest(installed=installed,requested=requested), patch("font_match.catalog",return_value=installed):
                    choose_face.cache_clear()
                    choose_kai.cache_clear()
                    source_kai_family.cache_clear()
                    if expected:
                        self.assertEqual(resolve(requested,"标题"),expected)
                    else:
                        with self.assertRaisesRegex(ValueError,"安装.*楷体"):
                            resolve(requested,"标题")
        with patch("font_match.catalog",return_value=[founder,founder_gbk,kai]), \
                patch("font_match.supports",side_effect=lambda f,chars: f!=founder_gbk or "缺" not in chars):
            choose_kai.cache_clear()
            self.assertEqual(choose_kai("方正楷体_GBK","缺").name,founder.name)
            with self.assertRaisesRegex(ValueError,"方正楷体_GBK"):
                choose_kai("方正楷体_GBK","缺",exact=True)
            doc=Document()
            run=doc.add_paragraph().add_run("正文")
            run.font.name=founder_gbk.name
            apply_kai(doc)
            self.assertEqual(run._r.rPr.rFonts.get(qn("w:eastAsia")),founder_gbk.name)
            apply_kai(doc,"方正楷体")
            self.assertEqual(run._r.rPr.rFonts.get(qn("w:eastAsia")),founder.name)
