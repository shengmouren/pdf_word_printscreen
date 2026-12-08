"""Resolve editable Word runs against fonts installed for the current desktop user."""
from collections import defaultdict
from dataclasses import dataclass
from functools import lru_cache
from hashlib import sha256
from io import BytesIO
import logging
import os
from pathlib import Path
import re
import subprocess
import unicodedata
from uuid import uuid4

import numpy as np
from PIL import Image, ImageFont
from fontTools.ttLib import TTFont, TTCollection, TTLibError, newTable
from fontTools.ttLib.tables._c_m_a_p import CmapSubtable
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.text.run import Run
from lxml import etree

logging.getLogger("fontTools.subset").setLevel(logging.WARNING)


def normalized(name):
    return re.sub(r"[\s_,.\-]", "", unicodedata.normalize("NFKC", name.split("+")[-1]).casefold())


KAI_NAMES = {
    "楷体": ("楷体", "KaiTi", "SimKai"),
    "楷体_GB2312": ("楷体_GB2312", "KaiTi_GB2312"),
    "方正楷体": ("方正楷体", "方正楷体简体", "FZKai", "FZKaiTi", "FZKai-Z03S", "FZKTJW", "FZKTJW--GB1-0"),
    "方正楷体_GBK": ("方正楷体_GBK", "FZKai_GBK", "FZKaiTi_GBK", "FZKai-Z03", "FZKTK", "FZKTK--GBK1-0"),
}
KAI_ALIASES = {normalized(alias): family for family, aliases in KAI_NAMES.items() for alias in aliases}
STANDARD_NAMES = {"黑体": "黑体", "simhei": "黑体", "宋体": "宋体", "simsun": "宋体",
                  "仿宋": "仿宋", "fangsong": "仿宋"}


@lru_cache(maxsize=1024)
def standard_family(name):
    key = normalized(name)
    if key in STANDARD_NAMES:
        return STANDARD_NAMES[key]
    if match := re.fullmatch(r"(?:国标|cesi)?(黑体|宋体|仿宋)(?:gb\d+)?", key):
        return match[1]
    if match := re.fullmatch(r"(?:gb|cesi)(ht|ss|fs)gb\d+", key):
        return {"ht": "黑体", "ss": "宋体", "fs": "仿宋"}[match[1]]
    if key in ("fangsonggb2312", "fangsonggbk"):
        return "仿宋"


@lru_cache(maxsize=512)
def kai_family(name):
    key = normalized(name)
    # Some PDF producers append the encoding or style to the PostScript name.
    key = re.sub(r"(?:identity[hv]|bolditalic|bold|italic|regular)+$", "", key)
    return KAI_ALIASES.get(key)


class MissingFontError(ValueError):
    """The local machine lacks a font required by the document."""


def kai_style(name):
    key = normalized(name)
    return kai_family(key) is not None or "楷" in key or any(s in key for s in ("kaiti","simkai","stkai","dfkai","ukai","fzkai","kaishu","biaukai"))


@dataclass(frozen=True)
class Face:
    name: str
    path: str
    index: int
    aliases: frozenset
    family_names: frozenset
    cjk: bool
    serif: bool
    mono: bool
    weight: int
    italic: bool
    alternate: str = ""

    @property
    def kai(self):
        if family := kai_family(self.name):
            return family
        for names in (self.family_names, self.aliases):
            matches = {kai_family(n) for n in names}
            for family in KAI_NAMES:
                if family in matches:
                    return family
        return None


def installed_files():
    if os.name=="nt":
        roots = [Path(os.environ["WINDIR"])/"Fonts",
                 Path(os.environ.get("LOCALAPPDATA",""))/"Microsoft/Windows/Fonts"]
        import winreg
        for hive,root in zip((winreg.HKEY_LOCAL_MACHINE,winreg.HKEY_CURRENT_USER),roots):
            try:
                with winreg.OpenKey(hive,r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
                    for i in range(winreg.QueryInfoKey(key)[1]):
                        _,value,_ = winreg.EnumValue(key,i)
                        if isinstance(value,str):
                            registered = root / os.path.expandvars(value)
                            if registered.suffix.lower() in (".ttf",".ttc",".otf",".otc") and registered.is_file():
                                yield registered
            except OSError:
                continue
        return
    else:
        # fontconfig includes desktop-specific, per-user and Office font directories.
        try:
            data = subprocess.check_output(["fc-list","-f","%{file}\n"],timeout=6,stderr=subprocess.DEVNULL)
            yield from (Path(line) for line in os.fsdecode(data).splitlines())
        except (OSError,subprocess.SubprocessError):
            pass
        roots = [Path.home()/".fonts",Path(os.environ.get("XDG_DATA_HOME",Path.home()/".local/share"))/"fonts"]
        roots += [Path(d)/"fonts" for d in os.environ.get("XDG_DATA_DIRS","/usr/local/share:/usr/share").split(":") if d]
        roots.extend((Path("/opt/kingsoft/wps-office/office6/fonts"),
                      Path.home()/".local/share/Kingsoft/office6/fonts"))
    for root in roots:
        if root.is_dir():
            yield from (p for p in root.rglob("*") if p.suffix.lower() in (".ttf",".ttc",".otf",".otc"))


@lru_cache(maxsize=1)
def catalog():
    found = []
    for path in sorted(set(installed_files())):
        try:
            if path.suffix.lower() in (".ttc",".otc"):
                with TTCollection(path,lazy=True) as collection:
                    count = len(collection.fonts)
            else:
                count = 1
            for i in range(count):
                with TTFont(path,fontNumber=i,lazy=True) as font:
                    names, metrics = font["name"], font["OS/2"]
                    family = names.getBestFamilyName()
                    if not family or family.startswith("@"):
                        continue
                    aliases, families = set(),set()
                    localized = []
                    for record in names.names:
                        if record.nameID in (1,4,6,16,21):
                            value = record.toUnicode(errors="replace")
                            key = normalized(value)
                            aliases.add(key)
                            if record.nameID in (1,16,21):
                                families.add(key)
                                if not value.startswith("@"):
                                    locale = (record.platformID,record.langID)
                                    if locale in ((3,0x804),(3,0x1004),(3,4),(1,33)):
                                        localized.append((record.nameID,"zh",value))
                                    elif locale in ((3,0x409),(1,0)):
                                        localized.append((record.nameID,"en",value))
                    # Pair translations of the same registered family record.
                    # A legacy family (ID 1) may denote a different width or weight.
                    alternate = ""
                    for id_ in (16,21,1):
                        if not any(i==id_ and v==family for i,_,v in localized):
                            continue
                        chinese = [v for i,lang,v in localized if i==id_ and lang=="zh" and cjk_text(v)]
                        english = [v for i,lang,v in localized if i==id_ and lang=="en" and v!=family]
                        if chinese and chinese[0]!=family:
                            family,alternate = chinese[0],family
                            break
                        if chinese and english:
                            alternate = english[0]
                            break
                    latin_serif = 2<=metrics.panose.bSerifStyle<=10
                    found.append(Face(family,str(path),i,frozenset(aliases),frozenset(families),
                                      bool(metrics.ulUnicodeRange2 & (1<<27)),latin_serif,
                                      bool(font["post"].isFixedPitch) if "post" in font else False,
                                      metrics.usWeightClass,bool(metrics.fsSelection&1),
                                      alternate))
        except (OSError,TypeError,ValueError,KeyError,TTLibError):
            continue
    return tuple(found)


@lru_cache(maxsize=192)
def coverage(path,index):
    with TTFont(path,fontNumber=index,lazy=True) as font:
        points = font.getBestCmap() or {}
        bits = bytearray(1+max(points,default=0)//8)
        for u in points:
            bits[u//8] |= 1<<(u%8)
        return bytes(bits)


def supports(face, chars):
    bits = coverage(face.path,face.index)
    return all(ord(c)//8<len(bits) and bits[ord(c)//8] & (1<<(ord(c)%8)) for c in chars)


def cjk_text(text):
    return any(0x2e80<=ord(c)<=0x9fff or 0x20000<=ord(c)<=0x323af for c in text)


@lru_cache(maxsize=160)
def pil_face(path,index):
    return ImageFont.truetype(path,64,index=index)


@lru_cache(maxsize=256)
def measuring_face(family):
    choices = [f for f in catalog() if f.name==family]
    if choices:
        face = min(choices,key=lambda f:(f.italic,abs(f.weight-400)))
        return pil_face(face.path,face.index)


@lru_cache(maxsize=16384)
def glyph_advance(family,char):
    face = measuring_face(family)
    return face.getlength(char)/64 if face else None


def ordinary(face):
    return face.kai is not None or not any(kai_style(n) for n in face.family_names)


@lru_cache(maxsize=8)
def system_font_file(family):
    if os.name!="nt":
        try:
            data = subprocess.check_output(["fc-match","-f","%{file}\n%{index}",family],
                                          timeout=3,stderr=subprocess.DEVNULL)
            path,index = os.fsdecode(data).splitlines()
            return os.path.realpath(path),int(index)
        except (OSError,ValueError,subprocess.SubprocessError):
            pass
    return None


@lru_cache(maxsize=8)
def standard_faces(family):
    return tuple(f for f in catalog() if any(standard_family(n)==family for n in f.family_names))


@lru_cache(maxsize=2048)
def local_standard(family, chars, flags, recognized=""):
    faces = standard_faces(family)
    if not faces:
        return None
    system = system_font_file(family)
    preferred = {f.name for f in faces if system and (os.path.realpath(f.path),f.index)==system}
    def rank(f):
        exact = any(STANDARD_NAMES.get(n)==family for n in f.family_names)
        return (not exact, f.name not in preferred, f.name!=recognized,
                f.italic!=bool(flags&2), abs(f.weight-(700 if flags&16 else 400)), f.name)
    return next((f for f in sorted(faces,key=rank) if supports(f,chars)),None)


@lru_cache(maxsize=512)
def named_family(name):
    return kai_style(name) or bool(standard_family(name)) or any(normalized(name) in f.aliases for f in catalog())


@lru_cache(maxsize=512)
def source_kai_family(name):
    if not name:
        return None
    if family := kai_family(name):
        return family
    key = normalized(name)
    return next((f.kai for f in catalog() if key in f.aliases and f.kai), None)


def resolve(name,text,flags=0):
    chars = "".join(sorted({c for c in text if c.isprintable() and not c.isspace()}))
    return choose_face(name,chars,flags).name


@lru_cache(maxsize=2048)
def choose_kai(name, chars, exact=False):
    family = source_kai_family(name)
    if exact and family is None:
        raise MissingFontError(f"无法识别指定的楷体字体：{name}。")
    family = family or "楷体"
    ordered = sorted(KAI_NAMES, key=lambda f: (f!=family, f.startswith("方正")!=family.startswith("方正")))
    if exact:
        ordered = [family]
    installed = [(f,f.kai) for f in catalog()]
    for candidate in ordered:
        faces = sorted((f for f,k in installed if k==candidate),
                       key=lambda f: (normalized(name) not in f.aliases, f.italic, abs(f.weight-400), f.name))
        for face in faces:
            if supports(face, chars):
                return face
    choices = "、".join(ordered)
    raise MissingFontError(f"请在本机安装能显示这段文字的字体（{choices}）后重试。")


@lru_cache(maxsize=4096)
def choose_face(name,chars,flags):
    key = normalized(name)
    if kai_style(key) or source_kai_family(name):
        return choose_kai(name,chars)
    faces = catalog()
    equivalents = {"helvetica":"arial","timesroman":"timesnewroman","courier":"couriernew",
                   "helveticabold":"arial","helveticaoblique":"arial","timesbold":"timesnewroman"}
    exact = [f for f in faces if key in f.aliases or equivalents.get(key) in f.aliases]
    weight = 700 if flags&16 else 400
    def style(f):
        return (f.italic!=bool(flags&2),abs(f.weight-weight))
    for f in sorted(exact,key=style):
        if ordinary(f) and supports(f,chars):
            return f
    if family := standard_family(name):
        if local := local_standard(family,chars,flags):
            return local
    east = cjk_text(chars)
    # Prefer a common body-text family ONLY when present and able to display the run.
    prefs = ("simsun","notoserifcjksc","songtisc") if east and flags&4 else (
            ("microsoftyahei","notosanscjksc","simsun") if east else
            ("couriernew","dejavusansmono") if flags&8 else
            ("timesnewroman","liberationserif","dejavuserif") if flags&4 else
            ("arial","liberationsans","dejavusans"))
    def rank(f):
        priority = next((i for i,n in enumerate(prefs) if n in f.aliases),len(prefs))
        return (east and not f.cjk,priority,f.mono!=bool(flags&8),f.serif!=bool(flags&4),
                style(f),f.name)
    for f in sorted((f for f in faces if ordinary(f) and f.kai is None), key=rank):
        if supports(f,chars):
            return f
    raise MissingFontError("本机没有可用于这些文字的字体，请安装支持相应字符的字体后重试。")


def refresh_fonts():
    for cached in (catalog,coverage,pil_face,measuring_face,glyph_advance,named_family,source_kai_family,
                   standard_faces,system_font_file,local_standard,choose_kai,choose_face,installed_body_face):
        cached.cache_clear()


def stamp(font,char):
    mask,offset = font.getmask2(char,mode="L",anchor="ls")
    if mask.getbbox():
        tile = Image.new("L",(128,112))
        tile.paste(Image.frombytes("L",mask.size,bytes(mask)),(24+offset[0],80+offset[1]))
        return np.asarray(tile.resize((64,56),Image.Resampling.LANCZOS),dtype=np.float32)/255


def closest_face(data,glyphs,flags):
    import cv2
    with TTFont(BytesIO(data)) as tt:
        name = tt["name"].getBestFamilyName() if "name" in tt else None
        if name and named_family(name):
            return resolve(name,"".join(chr(u) for u in glyphs),flags)
        if "glyf" not in tt:
            return None
        cjk = {u:g for u,g in glyphs.items() if 0x3400<=u<=0x9fff}
        if len(cjk)>=3:
            sample = cjk
        else:
            known = (tt.getBestCmap() or {}) if "cmap" in tt else {}
            sample = {**{u:tt.getGlyphID(g) for u,g in known.items()},**glyphs}
            sample = {u:g for u,g in sample.items() if 32<u<127}
        order = tt.getGlyphOrder()
        sub = CmapSubtable.newSubtable(4)
        sub.platformID,sub.platEncID,sub.language = 3,1,0
        sub.cmap = {u:order[g] for u,g in list(sample.items())[:12] if 0<g<len(order)}
        if len(sub.cmap)<3:
            return None
        table = newTable("cmap")
        table.tables,table.tableVersion = [sub],0
        tt["cmap"] = table
        buf=BytesIO()
        tt.save(buf)
    buf.seek(0)
    source = ImageFont.truetype(buf,64)
    chars = "".join(chr(u) for u in sub.cmap)
    def distance(mask):
        return cv2.distanceTransform((mask<.25).astype("uint8"),cv2.DIST_L2,3)
    expected = [(c,mask,distance(mask),source.getlength(c)) for c in chars
                if (mask:=stamp(source,c)) is not None and mask.sum()>0]
    scores = []
    stroke_scores = []
    for f in catalog():
        if ((len(cjk)>=3 and not f.cjk) or f.italic!=bool(flags&2)
                or abs(f.weight-(700 if flags&16 else 400))>130):
            continue
        try:
            if not supports(f,chars):
                continue
            font = pil_face(f.path,f.index)
            errors, strokes = [], []
            for ch,mask,dist,width in expected:
                other=stamp(font,ch)
                if other is not None and other.sum()>0:
                    ink = np.maximum(other,mask).sum()
                    errors.append(np.square(other-mask).sum()/max(1,ink)+abs(font.getlength(ch)-width)/128)
                    if len(cjk)>=3:
                        # Stroke distance tolerates small hinting and font-version
                        # differences without erasing the structure of the glyph.
                        strokes.append(((dist*other).sum()/other.sum()+(distance(other)*mask).sum()/mask.sum())*.5
                                       + .16*abs(np.log(mask.sum()/other.sum())))
            if len(errors)>=3:
                scores.append((float(np.mean(errors)),f.name))
                if strokes:
                    stroke_scores.append((float(np.mean(strokes)),f.name))
        except (OSError,ValueError):
            continue
    if scores:
        error,name = min(scores)
        accepted = error<.23
        if not accepted and stroke_scores:
            nearest, candidate = min(stroke_scores)
            alternatives = [v for v,n in stroke_scores if v>nearest+.025]
            if (nearest<.33 and min((v for v,n in scores if n==candidate),default=1)<.30
                    and (not alternatives or min(alternatives)>nearest+.09)):
                scores,error,name,accepted = stroke_scores,nearest,candidate,True
        if accepted:
            # For visually indistinguishable Chinese outlines, prefer the family
            # carrying a localized Chinese name over an internal printer alias.
            nearby = {n for e,n in scores if e<=error+.002}
            localized = {f.name for f in catalog() if f.name in nearby and
                         f.mono==bool(flags&8) and any(cjk_text(n) for n in f.family_names)}
            if localized:
                _,name = min((e,n) for e,n in scores if n in localized)
            if len(cjk)>=3 and (family := standard_family(name)):
                if local := local_standard(family,chars,flags,name):
                    return local.name
            return resolve(name,chars,flags)


class PrinterFonts:
    def __init__(self):
        self.resources = {}
        self.designs = {}
        self.unmatched = set()

    def for_page(self,page):
        samples, flags = defaultdict(dict),{}
        for span in page.get_texttrace():
            flags[span["font"]]=span["flags"]
            for u,g,*_ in span["chars"]:
                if g>0 and 0<=u<=0x10ffff and chr(u).isprintable():
                    samples[span["font"]][u]=g
        # The PDF resource may give a full name ("Family Regular"), while
        # MuPDF labels the glyph spans with the PostScript name ("Family").
        def trace_key(name):
            return normalized(name).removesuffix("regular")
        trace_names = defaultdict(list)
        for name in samples:
            trace_names[trace_key(name)].append(name)
        resources = []
        for x,_,_,raw,*_ in page.get_fonts():
            name = raw.split("+")[-1]
            if name not in samples:
                candidates = trace_names.get(trace_key(name),())
                if len(candidates)!=1:
                    continue
                name = candidates[0]
            resources.append((x,name))
        names,groups={},defaultdict(list)
        for x,name in resources:
            if named_family(name) or not samples[name]:
                continue
            if x not in self.resources:
                try:
                    data=page.parent.extract_font(x)[3]
                    value=closest_face(data,samples[name],flags[name])
                    if re.fullmatch(r"CairoFont-\d+-\d+",name):
                        with TTFont(BytesIO(data),lazy=True) as tt:
                            head,hhea = tt["head"],tt["hhea"]
                            self.designs[x] = (head.unitsPerEm,hhea.ascent,hhea.descent,
                                               tuple(sha256(tt.getTableData(t)).digest() for t in ("prep","cvt ") if t in tt))
                except (OSError,TTLibError,KeyError,IndexError):
                    value=None
                self.resources[x]=value
            names[name]=self.resources.get(x,"")
            if x in self.designs:
                groups[name.rsplit("-",1)[0],self.designs[x]].append(name)
        # Cairo can encode Latin and CJK characters in separate subsets of one
        # typeface. The CJK subset generally has more distinctive glyphs.
        for subsets in groups.values():
            families = {names[n] for n in subsets if names[n] and
                        sum(0x3400<=u<=0x9fff for u in samples[n])>=3}
            if len(families)==1:
                for n in subsets:
                    names[n]=next(iter(families))
        for x,name in resources:
            if name.startswith("CairoFont-") and name in names:
                if names[name]:
                    self.unmatched.discard(x)
                else:
                    self.unmatched.add(x)
        return names


@lru_cache(maxsize=2048)
def installed_body_face(name, chars):
    if not name:
        return choose_kai("楷体",chars)
    if kai_style(name) or source_kai_family(name):
        return choose_kai(name,chars,exact=True)
    key = normalized(name)
    faces = sorted((f for f in catalog() if key in f.aliases and ordinary(f)),
                   key=lambda f:(f.italic,abs(f.weight-400),f.name))
    for face in faces:
        if supports(face,chars):
            return face
    if family := STANDARD_NAMES.get(key):
        if local := local_standard(family,chars,0):
            return local
    raise MissingFontError(f"请在本机安装能显示这些文字的「{name}」，或选择另一款已安装的正文字体。")


def set_east_asian_runs(runs, select):
    for run in runs:
        chars = {c for c in run.text if cjk_text(c) or c in "“”‘’…" or
                 (unicodedata.category(c).startswith("P") and unicodedata.east_asian_width(c) in "WF")}
        if not chars:
            continue
        fonts=run.get_or_add_rPr().get_or_add_rFonts()
        selected = select(fonts,"".join(sorted(chars)))
        fonts.set(qn("w:eastAsia"),selected.name)
        fonts.set(qn("w:hint"),"eastAsia")
        if all(c in chars or c.isspace() for c in run.text):
            fonts.set(qn("w:ascii"),selected.name)
            fonts.set(qn("w:hAnsi"),selected.name)


def apply_kai(doc, preferred=None):
    """Apply the whole-document override before headers and footers are extracted."""
    face = choose_kai(preferred or "楷体","",exact=bool(preferred))
    style = doc.styles["Normal"].element.get_or_add_rPr().get_or_add_rFonts()
    style.set(qn("w:eastAsia"),face.name)
    def select(fonts,chars):
        current = source_kai_family(fonts.get(qn("w:eastAsia"), "")) or source_kai_family(fonts.get(qn("w:ascii"), ""))
        return choose_kai(preferred or current or face.name,chars,exact=bool(preferred))
    set_east_asian_runs(doc.element.xpath(".//w:r[w:t]"),select)


def embed_used_fonts(doc):
    from fontTools import subset
    chars = defaultdict(set)
    parts = [doc.part]+[r.target_part for r in doc.part.rels.values() if r.reltype in (RT.HEADER,RT.FOOTER)]
    for part in parts:
        for run in part.element.xpath(".//w:r[w:rPr/w:rFonts]"):
            formatted = Run(run,None)
            if cjk_text(run.text) and run.rPr.rFonts.get(qn("w:eastAsia")):
                run.rPr.rFonts.set(qn("w:hint"),"eastAsia")
                if formatted.bold is not None and formatted.font.cs_bold is None:
                    formatted.font.cs_bold = formatted.bold
            for name in {run.rPr.rFonts.get(qn("w:"+slot)) for slot in ("eastAsia","ascii","hAnsi")} - {None}:
                chars[name,bool(formatted.bold),bool(formatted.italic)].update(run.text)
    by_face = defaultdict(set)
    for (name,bold,italic),used in chars.items():
        choices=[f for f in catalog() if f.name==name]
        if not choices or not used:
            continue
        # WPS can synthesize bold or italic from the regular font. Include
        # glyphs used only by those runs in the actual face we embed.
        face=min(choices,key=lambda f:(f.italic!=italic,abs(f.weight-(700 if bold else 400))))
        by_face[face].update(used)
    font_table = doc.part.part_related_by(RT.FONT_TABLE)
    root = parse_xml(font_table.blob)
    for face in by_face:
        if face.alternate:
            node = next((v for v in root if v.get(qn("w:name"))==face.name), None)
            if node is None:
                node = OxmlElement("w:font")
                node.set(qn("w:name"),face.name)
                root.append(node)
            if node.find(qn("w:altName")) is None:
                alternate = OxmlElement("w:altName")
                alternate.set(qn("w:val"),face.alternate)
                node.insert(0,alternate)
    font_table._blob = etree.tostring(root,encoding="UTF-8",xml_declaration=True,standalone=True)
    for face,used in by_face.items():
        try:
            with TTFont(face.path,fontNumber=face.index) as tt:
                rights = tt["OS/2"].fsType
                if rights not in (0,8,0x100,0x108) or not ("glyf" in tt or "CFF " in tt) or "fvar" in tt:
                    continue
                subsetted = not (rights & 0x100)
                if subsetted:
                    sub=subset.Subsetter()
                    sub.populate(text="".join(used)+"0123456789")
                    sub.subset(tt)
                out=BytesIO()
                tt.save(out)
        except (OSError,TTLibError,KeyError,ValueError,NotImplementedError):
            continue
        bold = face.weight>=600
        tag = ("embedBoldItalic" if bold else "embedItalic") if face.italic else ("embedBold" if bold else "embedRegular")
        add_font_face(doc,face.name,out.getvalue(),tag=tag,subsetted=subsetted)

def add_font_face(doc, family, font_bytes, *, tag="embedRegular", subsetted=True):
    settings = doc.settings.element
    for name in ("embedTrueTypeFonts","saveSubsetFonts"):
        if settings.find(qn("w:"+name)) is None:
            settings.insert_element_before(OxmlElement("w:"+name),"w:defaultTabStop","w:compat")
    part = doc.part.part_related_by(RT.FONT_TABLE)
    root = parse_xml(part.blob)
    key = uuid4()
    data = bytearray(font_bytes)
    for i in range(32):
        data[i] ^= key.bytes[15-i%16]
    package = part.package
    font_part = Part(package.next_partname("/word/fonts/font%d.odttf"),
                     "application/vnd.openxmlformats-officedocument.obfuscatedFont",
                     bytes(data), package)
    node = next((v for v in root if v.get(qn("w:name"))==family), None)
    if node is None:
        node = OxmlElement("w:font")
        node.set(qn("w:name"), family)
        root.append(node)
    if node.find(qn("w:sig")) is None:
        # Word needs a Chinese charset and repertoire signature to select
        # an embedded CJK face instead of applying the machine's substitute.
        with TTFont(BytesIO(font_bytes),lazy=True) as font:
            os2 = font["OS/2"]
            signature = {f"usb{i}":f"{getattr(os2,'ulUnicodeRange'+str(i+1)):08X}" for i in range(4)}
            signature.update({f"csb{i}":f"{getattr(os2,'ulCodePageRange'+str(i+1),0):08X}" for i in range(2)})
            has_cjk = any(0x3400 <= u <= 0x9fff for u in font.getBestCmap() or {})
        for prop, attrs in (("charset",{"val":"86" if has_cjk else "00"}),("family",{"val":"auto"}),
                           ("pitch",{"val":"variable"}),("sig",signature)):
            entry = OxmlElement("w:"+prop)
            for k,v in attrs.items():
                entry.set(qn("w:"+k),v)
            if node.find(qn("w:"+prop)) is None:
                node.append(entry)
    embed = OxmlElement("w:"+tag)
    embed.set(qn("r:id"), part.relate_to(font_part,RT.FONT))
    embed.set(qn("w:fontKey"), "{"+str(key).upper()+"}")
    embed.set(qn("w:subsetted"), "true" if subsetted else "false")
    tags = ("embedRegular","embedBold","embedItalic","embedBoldItalic")
    later = {qn("w:"+t) for t in tags[tags.index(tag)+1:]}
    insertion = next((i for i,child in enumerate(node) if child.tag in later),len(node))
    node.insert(insertion,embed)
    part._blob = etree.tostring(root,encoding="UTF-8",xml_declaration=True,standalone=True)
