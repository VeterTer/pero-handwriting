#!/usr/bin/env python3
"""Перо — text and DOCX to print-ready handwritten PDFs, offline."""
from __future__ import annotations
from dataclasses import dataclass
from datetime import datetime
import argparse, json, os, random, re, secrets, shutil, subprocess, sys
from pathlib import Path, PurePosixPath
from tempfile import TemporaryDirectory
from xml.sax.saxutils import escape
from html import escape as html_escape
from copy import deepcopy
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

import fitz
from lxml import etree as X
from graphs import vectorize

ROOT = Path(__file__).resolve().parent
FONT = ROOT / "fonts" / "BadScript-Regular.ttf"
STYLES = {
    "cursive": ("Pecita", "Pecita.otf"),
    "notes": ("Neucha", "Neucha.ttf"),
    "classic": ("Bad Script", "BadScript-Regular.ttf"),
}

def typeface(opt):
    family, file = STYLES[opt.style]
    return family, ROOT / "fonts" / file

def pressure(opt, amount):
    color = PALETTES[opt.ink]
    rgb = [int(color[i:i+2],16) for i in [0,2,4]]
    return "".join(f"{max(0,min(255,round(v+(255-v)*amount))):02X}" for v in rgb)
MM = 72 / 25.4
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = {"w": W, "m": M, "wp": WP, "a": A}
SIZES = {"A4": (595.276, 841.89), "A5": (419.528, 595.276)}
PALETTES = {"blue": "194D96", "black": "262626", "purple": "643A83"}

class PeroError(Exception):
    pass

@dataclass(frozen=True)
class Options:
    paper: str = "original"
    background: str = "grid"
    ink: str = "blue"
    size: float = 17.0
    graph_mm: float = 120.0
    heading: str = ""
    variation: float = 0.75
    seed: int = 13
    office: str | None = None
    style: str = "cursive"
    graphs: str = "vector"

    def __post_init__(self):
        if self.graphs not in {"vector","keep"} or self.style not in STYLES or self.paper not in {"original", "A4", "A5"} or self.background not in {"grid", "lines", "plain"} or self.ink not in PALETTES:
            raise PeroError("Неподдерживаемый формат бумаги, фон или цвет.")
        if not 10 <= self.size <= 26 or not 45 <= self.graph_mm <= 175 or not 0 <= self.variation <= 1:
            raise PeroError("Допустимо: шрифт 10–26 пт, ширина графика 45–175 мм, вариативность 0–1.")
        if len(self.heading) > 240 or any(c in self.heading for c in "\n\r\0"):
            raise PeroError("Шапка должна быть одной строкой до 240 символов.")

def q(space, name):
    return f"{{{space}}}{name}"

def elem(parent, name, first=False):
    found = parent.find(q(W, name))
    if found is not None:
        return found
    found = X.Element(q(W, name))
    if first:
        parent.insert(0, found)
    else:
        parent.append(found)
    return found

def setval(parent, name, val):
    elem(parent, name).set(q(W, "val"), str(val))

def parse_xml(data):
    if re.search(br"<!\s*(?:DOCTYPE|ENTITY)", data, re.I):
        raise PeroError("DOCX с внешними XML-сущностями не поддерживается.")
    return X.fromstring(data, parser=X.XMLParser(resolve_entities=False, no_network=True))

def xml_bytes(tree):
    return X.tostring(tree, encoding="UTF-8", xml_declaration=True, standalone=True)

def find_office(explicit=None):
    if explicit:
        loc = shutil.which(explicit) or (str(Path(explicit).resolve()) if Path(explicit).is_file() else None)
        if not loc:
            raise PeroError("Не найден указанный soffice.")
        return loc
    for cmd in ("soffice", "libreoffice"):
        if loc := shutil.which(cmd):
            return loc
    guesses = [Path(os.environ.get(k, "")) / "LibreOffice/program/soffice.com" for k in ("ProgramFiles", "ProgramFiles(x86)") if os.environ.get(k)]
    guesses += [Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")]
    for loc in guesses:
        if loc.is_file():
            return str(loc)
    raise PeroError("Для DOCX нужен LibreOffice. Установите его или укажите --office. TXT работает без него.")

def original_text(par):
    return "".join(par.xpath(".//w:t/text()", namespaces=NS))

def apply_doc(tree, options, report):
    nn = tree.xpath("//w:tbl|//m:oMath|//w:drawing", namespaces=NS)
    for k, label in ((q(W,"tbl"),"tables"),(q(M,"oMath"),"equations"),(q(W,"drawing"),"images")):
        report[label] += sum(x.tag == k for x in nn)
    # A standalone ASCII backslash between a blackboard set and a braced
    # delimiter means set difference in Word. In Writer it may be mistaken
    # for a markup escape. Normalize only this unambiguous layout to U+2216.
    for token in tree.xpath("//m:oMath//m:r/m:t",namespaces=NS):
        if token.text != chr(92):
            continue
        run=token.getparent()
        former, latter=run.getprevious(),run.getnext()
        if former is not None and latter is not None and latter.tag==q(M,"d"):
            scr=former.xpath('m:rPr/m:scr/@m:val',namespaces=NS)
            beginnings=latter.xpath('m:dPr/m:begChr/@m:val',namespaces=NS)
            if scr==["double-struck"] and beginnings==["{"]:
                token.text="∖"
    for sect in tree.xpath("//w:sectPr", namespaces=NS):
        if options.paper != "original":
            p = elem(sect, "pgSz", True)
            oldW, oldH = int(p.get(q(W,"w"),"11906")), int(p.get(q(W,"h"),"16838"))
            dw,dh = SIZES[options.paper]
            if oldW > oldH:
                dw,dh = dh,dw
            p.set(q(W,"w"),str(round(dw*20)))
            p.set(q(W,"h"),str(round(dh*20)))
    if options.heading:
        body = tree.find(q(W,"body"))
        if body is not None:
            marker = next((p for p in list(body)[:5] if p.tag==q(W,"p") and re.match(r"^\s*(?:Ф\.?\s*И\.?\s*О\.?|Имя)\b.*(?:_{2,}|Группа)",original_text(p),re.I) and not p.xpath(".//m:oMath|.//w:drawing",namespaces=NS)),None)
            p = X.Element(q(W,"p"))
            r = X.SubElement(p, q(W,"r"))
            X.SubElement(r, q(W,"t")).text = options.heading.strip()
            if marker is not None:
                if marker.find(q(W,"pPr")) is not None:
                    p.insert(0,deepcopy(marker.find(q(W,"pPr"))))
                body.replace(marker,p)
            else:
                body.insert(0,p)
    family,_=typeface(options)
    rng=random.Random(options.seed)
    for run in tree.xpath("//w:r[w:t and not(ancestor::m:oMath)]",namespaces=NS):
        style=elem(run,"rPr",True)
        fonts=elem(style,"rFonts",True)
        for k in tuple(fonts.attrib):
            if k.lower().endswith("theme"):
                del fonts.attrib[k]
        for k in ("ascii","hAnsi","cs","eastAsia"):
            fonts.set(q(W,k),family)
        bold=style.find(q(W,"b"))
        full=float(options.size)
        if run.xpath("ancestor::w:tc",namespaces=NS):
            full *= .86
        raw=style.find(q(W,"sz"))
        if raw is not None:
            s=float(raw.get(q(W,"val"),"24"))
            full *= max(.80,min(1.32,s/24))
        if bold is not None and bold.get(q(W,"val"),"true") not in {"false","0","off"}:
            full *= 1.05
        # The handwriting typeface has one physical pen weight. Do not let
        # Writer simulate bold/outline strokes for headings or list labels.
        for tag in ("b","bCs","outline","shadow","emboss","imprint"):
            setval(style,tag,0)
        for tag in ("sz","szCs"):
            setval(style,tag,round(full*2))
        color=elem(style,"color")
        color.attrib.clear()
        color.set(q(W,"val"),PALETTES[options.ink])
        # Preserve words as whole shaping runs: cursive joins are inside
        # each word. Never touch complex inline runs or superscripts.
        texts=run.findall(q(W,"t"))
        simple=len(texts)==1 and len(run)==2 and len(run.text or "")==0 and style.find(q(W,"vertAlign")) is None
        if simple and options.style!="classic" and options.variation and not run.xpath("ancestor::w:tc|ancestor::w:hyperlink",namespaces=NS):
            content=texts[0].text or ""
            chunks=re.findall(r"^\s+|\S+\s*",content)
            if "".join(chunks)==content and len(chunks)>1:
                parent=run.getparent()
                pos=parent.index(run)
                for k,part in enumerate(chunks):
                    copy=deepcopy(run)
                    newr=copy.find(q(W,"rPr"))
                    txt=copy.find(q(W,"t"))
                    txt.text=part;txt.set("{http://www.w3.org/XML/1998/namespace}space","preserve")
                    shift=round(rng.uniform(-2.2,2.2)*options.variation)
                    if newr.find(q(W,"position")) is None and shift:
                        node=X.Element(q(W,"position"));node.set(q(W,"val"),str(shift))
                        newr.insert(newr.index(newr.find(q(W,"sz"))),node)
                    elem(newr,"color").set(q(W,"val"),PALETTES[options.ink])
                    copy.tail=run.tail if k==len(chunks)-1 else None
                    parent.insert(pos+k,copy)
                parent.remove(run)
    for im in tree.xpath("//w:p[not(ancestor::w:tc)]/w:r/w:drawing/wp:inline",namespaces=NS):
        par=im.getparent().getparent().getparent()
        if original_text(par).strip() or len(par.xpath(".//w:drawing",namespaces=NS)) != 1:
            continue
        if not im.xpath(".//a:blip",namespaces=NS):
            continue
        ext=im.find(q(WP,"extent"))
        if ext is None:
            continue
        cx,cy=int(ext.get("cx","0")),int(ext.get("cy","0"))
        if min(cx,cy)<=0:
            continue
        settings=par.xpath("following::w:sectPr[1]",namespaces=NS)
        maxw,maxh=174,230
        if settings:
            pg=settings[0].find(q(W,"pgSz")); mar=settings[0].find(q(W,"pgMar"))
            ww=int(pg.get(q(W,"w"),"11906")) if pg is not None else 11906
            hh=int(pg.get(q(W,"h"),"16838")) if pg is not None else 16838
            sides=[int(mar.get(q(W,k),"1000")) if mar is not None else 1000 for k in ("left","right","top","bottom")]
            maxw=max(20,(ww-sum(sides[:2])-120)/56.693)
            maxh=max(25,(hh-sum(sides[2:])-500)/56.693)
        width = min(options.graph_mm,maxw,maxh*cx/cy)
        x=int(width*36000); y=round(x*cy/cx)
        ext.set("cx",str(x));ext.set("cy",str(y))
        for tr in im.xpath(".//a:xfrm/a:ext",namespaces=NS):
            tr.set("cx",str(x));tr.set("cy",str(y))
        setval(elem(par,"pPr",True),"jc","center")
        report["centered_images"]+=1

def rewrite_docx(src, dst, options):
    report=dict(equations=0,tables=0,images=0,centered_images=0)
    try:
        with ZipFile(src) as z, ZipFile(dst,"w",ZIP_DEFLATED) as out:
            infos=z.infolist()
            if len(infos)>3500 or sum(f.file_size for f in infos)>160*1024*1024:
                raise PeroError("DOCX слишком большой после распаковки.")
            if len({f.filename for f in infos})!=len(infos):
                raise PeroError("В DOCX есть дубликаты записей.")
            if "word/document.xml" not in z.namelist():
                raise PeroError("Не найдено содержимое Word.")
            for f in infos:
                n=f.filename
                p=PurePosixPath(n)
                if ".." in p.parts or p.is_absolute() or "\\" in n or f.flag_bits&1:
                    raise PeroError("Нестандартный или защищённый архив DOCX.")
                lower=n.lower()
                if "vbaproject" in lower or "/activex/" in lower or "/embeddings/" in lower:
                    raise PeroError("DOCX с макросами или вложенными активными объектами не поддерживается.")
                data=z.read(f)
                if lower.endswith((".xml",".rels")) and re.search(br"<!\s*(?:DOCTYPE|ENTITY)",data,re.I):
                    raise PeroError("Внешние XML-сущности не поддерживаются.")
                if lower.endswith(".rels"):
                    t=parse_xml(data)
                    for e in t:
                        if e.get("TargetMode","").lower()=="external" and not e.get("Type","").endswith("/hyperlink"):
                            raise PeroError("Документ с внешними картинками, шаблонами или связями: сначала встройте их в DOCX.")
                if n=="word/document.xml" or re.fullmatch(r"word/(?:header\d+|footer\d+|footnotes|endnotes)\.xml",n):
                    t=parse_xml(data)
                    fields=" ".join(t.xpath("//w:instrText/text()|//w:fldSimple/@w:instr",namespaces=NS))
                    if re.search(r"\b(INCLUDEPICTURE|INCLUDETEXT|DDE|DDEAUTO|LINK|DATABASE)\b",fields,re.I):
                        raise PeroError("Сначала замените внешние поля Word обычным текстом.")
                    subopts=options if n=="word/document.xml" else Options(**{**vars(options),"heading":""})
                    apply_doc(t,subopts,report)
                    data=xml_bytes(t)
                out.writestr(n,data)
    except BadZipFile as ex:
        raise PeroError("Не удалось открыть DOCX. Проверьте формат исходного файла.") from ex
    return report

def office_pdf(input_file, temp, options):
    cache=temp/"font-cache";cache.mkdir()
    cfg=temp/"fonts.conf"
    runenv=os.environ.copy()
    if sys.platform.startswith("linux") and Path("/etc/fonts/fonts.conf").exists():
        cfg.write_text(f'<?xml version="1.0"?><!DOCTYPE fontconfig SYSTEM "urn:fontconfig:fonts.dtd"><fontconfig><include>/etc/fonts/fonts.conf</include><dir>{escape(str(FONT.parent))}</dir><cachedir>{escape(str(cache))}</cachedir></fontconfig>',encoding="utf-8")
        runenv["FONTCONFIG_FILE"]=str(cfg)
        runenv["XDG_CACHE_HOME"]=str(cache)
    profile=temp/"lo-profile"
    (profile/"user").mkdir(parents=True)
    (profile/"user"/"registrymodifications.xcu").write_text('''<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry"><item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item><item oor:path="/org.openoffice.Office.Writer/Content/Update"><prop oor:name="Link" oor:op="fuse"><value>0</value></prop></item></oor:items>''',encoding="utf-8")
    cmd=[find_office(options.office),f"-env:UserInstallation={profile.as_uri()}","--headless","--nologo","--nodefault","--norestore","--convert-to","pdf:writer_pdf_Export","--outdir",str(temp),str(input_file)]
    try:
        res=subprocess.run(cmd,cwd=temp,stdout=subprocess.PIPE,stderr=subprocess.PIPE,timeout=140,env=runenv)
    except subprocess.TimeoutExpired as ex:
        raise PeroError("LibreOffice не успел обработать документ за 140 секунд.") from ex
    pdf=temp/(input_file.stem+".pdf")
    if res.returncode or not pdf.is_file():
        raise PeroError("LibreOffice не смог экспортировать этот DOCX. Проверьте, открывается ли он в Writer.")
    return pdf

def ink(opt):
    s=PALETTES[opt.ink]
    return tuple(int(s[i:i+2],16)/255 for i in (0,2,4))

def paper(page, style):
    if style=="plain":
        return
    step=5*MM
    shape=page.new_shape()
    w,h=page.rect.width,page.rect.height
    y=20.0
    while y<h-15:
        shape.draw_line((15,y),(w-15,y)); y+=step
    if style=="grid":
        x=15.0
        while x<w-14:
            shape.draw_line((x,15),(x,h-15));x+=step
    shape.finish(width=.34,color=(.79,.86,.95))
    shape.draw_line((36,15),(36,h-15))
    shape.finish(width=.50,color=(.95,.77,.81))
    shape.commit(overlay=False)

def wrapped(p, measure, maxw):
    if not p.strip():
        yield ""
        return
    line=""
    for word in p.expandtabs(4).split():
        if line and measure(line+" "+word)<=maxw:
            line+=" "+word;continue
        if line:
            yield line
        line=""
        while measure(word)>maxw:
            n=1
            while n<len(word) and measure(word[:n+1])<=maxw:
                n+=1
            yield word[:n];word=word[n:]
        line=word
    if line:yield line

def text_pdf(text, options):
    if len(text)>350000:
        raise PeroError("TXT больше 350 000 символов. Разделите его на части.")
    txt=([options.heading] if options.heading.strip() else [])+text.splitlines()
    if not any(t.strip() for t in txt):
        raise PeroError("Нет текста для преобразования.")
    family,fontpath=typeface(options)
    if options.style!="classic":
        return shaped_text_pdf(txt,options,fontpath)
    reg=fitz.Font(fontfile=str(fontpath))
    fback=fitz.Font("cjk")
    cache={}
    def get(c):
        if c not in cache:
            cache[c]=(reg, "NoteScript") if reg.has_glyph(ord(c),fallback=False) else (fback,"FallbackSymbols")
        return cache[c]
    def runs(s):
        for c in s:
            yield c,*get(c)
    z=options.size
    def measure(s):
        return sum(f.char_lengths(c,fontsize=z)[0] for c,f,_ in runs(s))
    w,h=SIZES.get(options.paper,SIZES["A4"])
    pdf=fitz.open(); page=None; base=0; height=max(16,z*1.52)
    rand=random.Random(options.seed)
    for par in txt:
        for line in wrapped(par,measure,w-97):
            if page is None or base>h-50:
                page=pdf.new_page(width=w,height=h)
                page.insert_font(fontname="NoteScript",fontfile=str(FONT))
                base=46.0
            x=52.0
            for word in line.split(" "):
                dy=rand.uniform(-1.6,1.6)*options.variation
                ox=x; piece=""; prev=None
                def flush(s,name,pos):
                    if name=="FallbackSymbols":
                        page.insert_font(fontname=name,fontbuffer=fback.buffer)
                    page.insert_text((pos,base+dy),s,fontsize=z,fontname=name,color=ink(options))
                for c,f,name in runs(word):
                    if prev is not None and name!=prev:
                        flush(piece,prev,ox);ox=x;piece=""
                    prev=name;piece+=c
                    x+=f.char_lengths(c,fontsize=z)[0]
                if piece:flush(piece,prev,ox)
                x+=measure(" ")
            base+=height
    return pdf

def shaped_text_pdf(paragraphs, options, fontpath):
    shaping=fitz.Font(fontfile=str(fontpath))
    w,h=SIZES.get(options.paper,SIZES["A4"])
    pdf=fitz.open(); page=None; base=0; height=max(20,options.size*1.56)
    rng=random.Random(options.seed)
    archive=fitz.Archive(str(fontpath.parent))
    css=(f'@font-face{{font-family:note;src:url("{fontpath.name}");}} '
         f'body,p{{font-family:note,sans-serif;font-size:{options.size}pt;margin:0;padding:0;line-height:1.04;}}')
    def length(line):
        return shaping.text_length(line,fontsize=options.size)
    for text in paragraphs:
        for line in wrapped(text,length,w-108):
            if page is None or base+height>h-33:
                page=pdf.new_page(width=w,height=h)
                base=30
            if line:
                dy=rng.uniform(-1.7,1.7)*options.variation
                color=PALETTES[options.ink]
                html='<p style="color:#'+color+'">'+html_escape(line)+'</p>'
                r=fitz.Rect(53,base+dy,w-40,base+height+6+dy)
                old=set(page.get_contents())
                spare,scale=page.insert_htmlbox(r,html,css=css,archive=archive,scale_low=.85)
                # Pecita's contextual forms map to private-use glyphs. Preserve
                # original Unicode for copy/paste and assistive text extraction.
                actual=b"FEFF"+line.encode("utf-16-be").hex().upper().encode("ascii")
                for xref in set(page.get_contents())-old:
                    stream=pdf.xref_stream(xref)
                    if b" Do" in stream or b" BT" in stream:
                        pdf.update_stream(xref,b"/Span <</ActualText <"+actual+b">>> BDC\n"+stream+b"\nEMC\n")
                if spare<0:
                    pdf.close()
                    raise PeroError("Строка не помещается. Уменьшите размер почерка или выберите A4.")
            base+=height
    return pdf

def convert(source: Path, destination: Path, options: Options=Options()):
    source=source.expanduser().resolve();destination=destination.expanduser().resolve()
    if not source.is_file() or source.stat().st_size>48*1024*1024:
        raise PeroError("Нужен существующий файл не больше 48 МБ.")
    if source.suffix.lower() not in {".docx",".txt"} or destination.suffix.lower()!=".pdf":
        raise PeroError("Вход: DOCX или TXT. Выход: PDF.")
    family,fontpath=typeface(options)
    if not fontpath.is_file():
        raise PeroError(f"Отсутствует файл шрифта {family}.")
    destination.parent.mkdir(parents=True,exist_ok=True)
    with TemporaryDirectory(prefix="pero-") as work:
        temp=Path(work)
        if source.suffix.lower()==".docx":
            report=rewrite_docx(source,temp/"styled.docx",options)
            pdf=fitz.open(office_pdf(temp/"styled.docx",temp,options))
            fonts={f[3].lower().replace(" ","") for pg in pdf for f in pg.get_fonts()}
            family_id=family.lower().replace(" ","")
            if not any(family_id in f for f in fonts) and any(pg.get_text().strip() for pg in pdf):
                # If content is only equations the handwriting font need not be embedded.
                with ZipFile(source) as zz:
                    meaningful=parse_xml(zz.read("word/document.xml")).xpath("//w:r/w:t/text()",namespaces=NS)
                if any(s.strip() for s in meaningful):
                    pdf.close()
                    raise PeroError(f"LibreOffice не видит {family}. Установите fonts/{fontpath.name} и повторите.")
        else:
            report=dict(tables=0,equations=0,images=0,centered_images=0)
            try:
                pdf=text_pdf(source.read_text(encoding="utf-8-sig"),options)
            except UnicodeDecodeError as ex:
                raise PeroError("Сохраните TXT в кодировке UTF-8.") from ex
        with pdf:
            if not 0<len(pdf)<=250:
                raise PeroError("Документ пуст или превышает 250 страниц.")
            report["vector_graphs"] = vectorize(pdf, ink(options), options.variation) if source.suffix.lower()==".docx" and options.graphs=="vector" else 0
            report["raster_images"] = sum(len(pg.get_image_info()) for pg in pdf)
            for page in pdf:
                if source.suffix.lower()==".docx" and options.style!="classic" and options.ink!="black":
                    tint=b" ".join(f"{channel:.6f}".encode("ascii") for channel in ink(options))+b" rg"
                    for ref in page.get_contents():
                        old=pdf.xref_stream(ref)
                        new=re.sub(rb"(?<!\S)0\s+0\s+0\s+rg(?!\S)",tint,old)
                        if new!=old:pdf.update_stream(ref,new)
                paper(page,options.background)
            pdf.set_metadata(dict(title=source.stem,subject="Рукописная версия · Перо"))
            report["pages"]=len(pdf)
            if source.suffix.lower()==".txt":
                pdf.subset_fonts()
            stage=destination.parent/f".pero-{secrets.token_hex(7)}.pdf"
            try:
                pdf.save(stage,garbage=4,deflate=True)
                os.replace(stage,destination)
            finally:stage.unlink(missing_ok=True)
    return report

def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input",type=Path)
    parser.add_argument("-o","--output",type=Path,required=True)
    parser.add_argument("--paper",choices=["original","A4","A5"],default="original")
    parser.add_argument("--background",choices=["grid","lines","plain"],default="grid")
    parser.add_argument("--ink",choices=PALETTES,default="blue")
    parser.add_argument("--size",type=float,default=17)
    parser.add_argument("--graph-mm",type=float,default=120)
    parser.add_argument("--heading",default="")
    parser.add_argument("--style",choices=STYLES,default="cursive")
    parser.add_argument("--graphs",choices=["vector","keep"],default="vector",help="Trace axis-bearing line art or leave original images")
    parser.add_argument("--variation",type=float,default=.75,help="Variation: 0–1")
    parser.add_argument("--seed",type=int,default=13)
    parser.add_argument("--office")
    a=vars(parser.parse_args());src=a.pop("input");out=a.pop("output")
    try:
        report=convert(src,out,Options(**a))
    except (PeroError,OSError,ValueError,X.XMLSyntaxError) as ex:
        parser.exit(2,f"Ошибка: {ex}\n")
    print(json.dumps({"pdf":str(out.resolve()),**report},ensure_ascii=False))

if __name__=="__main__":
    main()
