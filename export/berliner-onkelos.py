"""Export Berliner's Targum Onkelos II, with checked apparatus and seven plates."""
from collections import Counter
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import os
import re
import subprocess
import sys
import unicodedata

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from lxml import etree as ET

from steinschneider import (ROOT, DEFINITION, CALL, compare, dense_notes_layout,
                           isolate_refs, continuous_notes)

BASE = ROOT / "berliner-onkelos"
HE = BASE / "he"
FILES = [HE/"front.md", *sorted(HE.glob("p[0-9][0-9][0-9].md"))]
TITLE = "תרגום אונקלוס"
PART = "חלק שני. הערות, מבוא ומפתחות"
AUTHOR = "אברהם ברלינר"
SOURCE = "A. Berliner, Targum Onkelos, II. Theil, Berlin 1884"
REVIEW = "הערות לקריאה שנייה"
PAGES = ["I","III","V","VI","VII","IX","X"]+[str(n) for n in range(1,269) if n!=72]
PG = re.compile(r"<!-- p\. ([IVX]+|\d+) -->")
MARK = re.compile(r"\[עמ׳\s([IVX]+|\d+)\]")
IMG = re.compile(r"^!\[([^\n]+?)\]\((specimens/[\w.-]+\.png)\)$",re.M)
NOTE = ("תרגום מכונה ראשון מגרמנית. "+SOURCE+". התרגום טרם נבדק בקריאה שנייה. "
        "מספרי העמודים שבסוגריים מרובעים מתייחסים לדפוס המקורי. עמ׳ 72 ריק. "
        "הערות השוליים ממוספרות ברצף ולצד כל הערה צוינו העמוד והמספר בדפוס. "
        "תיקוני המחבר שולבו בגוף התרגום ולוח התיקונים הובא בשלמותו. "
        "בשבע הדוגמאות המצולמות בעמ׳ 160–163 יש לעיין בתמונה לשם בדיקת הניקוד. "
        "אחרי כל תמונה בא תעתיק עיצורי לחיפוש. בסוף הקובץ רוכזו הערות לקריאה שנייה.")


def reader_notes():
    out=["# "+REVIEW, "רשימות אלה מרכזות את המקומות שהצריכו בירור בשעת התרגום. "
         "ההפניות הן לעמודי ברלינר ולמספרי ההערות אצלו. יש לאמת מול הדפוס קריאות "
         "מסופקות, בייחוד הבדלי ניקוד וכתיב בין כתבי יד."]
    for f in FILES:
        n=int(f.stem[1:]) if f.stem!="front" else 0
        if n==73:
            out.append((BASE/"review/intro.md").read_text().strip())
        if 73<=n<245: continue
        if n==0: out.append("## שער והקדמה")
        if n==1: out.append("## הערות לתרגום · עמ׳ 1–60")
        if n==61: out.append("## חילופי נהרדעא וסורא · עמ׳ 61–70")
        if n==245: out.append("## כתבי יד, מהדורות והשלמות · עמ׳ 245–256")
        if n==257: out.append("## מפתחות ותיקונים · עמ׳ 257–268")
        for row in f.with_suffix(".doubts.md").read_text().splitlines():
            item=re.sub(r"^[-*] +","",row.strip())
            if not item or item.startswith(("#","נקודת ההמשך","המשך מדויק","עמ׳ 60 מסיים")):continue
            if "לא נותר ספק מיוחד" in item:continue
            item=re.sub(r" \(PDF 283\)","",item)
            item=re.sub(r"^עמ׳ ([IVX]+|\d+(?:–\d+)?)\.?",r"**עמ׳ \1**",item)
            item=item.replace("\x60","").replace(";",".")
            out.append(item)
    return "\n\n".join(out)


def prepare():
    raw="\n\n".join(p.read_text().strip() for p in FILES)
    assert len(FILES)==40 and all(f.with_suffix(".doubts.md").exists() for f in FILES)
    # A continuation at a chapter boundary and a continuation inside a
    # footnote re-use a print page already identified by its own marker.
    raw=re.sub(r"<!-- p\. \d+, (?:note )?continued -->", "",raw)
    assert PG.findall(raw)==PAGES
    assert len(re.findall(r"^- ",(HE/"p264.md").read_text(),re.M))==127
    assert raw.count("→")>=991 and (HE/"p257.md").read_text().count("→")==991
    assert (HE/"p267.md").read_text().count("\n|")==25
    assert "[…]" not in raw
    # All indented lines in this edition continue a note, including
    # the ones carried into the following print page.
    raw=re.sub(r"(?m)^(\[\^[\w-]+\]:[^\n]*(?:\n    [^\n]*)+)",
               lambda m:re.sub(r"\n    +"," ",m[0]),raw)
    if re.search("^    ",raw,re.M):raise ValueError("Unaccounted indentation")
    defs=DEFINITION.findall(raw)
    main=DEFINITION.sub("",raw)
    ids=CALL.findall(main)
    assert len(ids)==336 and len(defs)==335
    assert Counter(ids)==Counter(k for k,_ in defs)+Counter({"p163-1":1})
    assert ids.count("p163-1")==2
    before,between,after=main.split("[^p163-1]")
    main=before+"[^p163-1]"+between+"BERLINERNOTEREF"+after
    ids=CALL.findall(main)
    notes={}
    for k,t in defs:
        p,num=k[1:].split("-")
        if num=="star": num="∗"
        notes[k]=f"**[עמ׳ {p.upper()}, הערה {num}]** "+t
    assert sorted(notes)==sorted(ids)
    plates=IMG.findall(main)
    assert len(plates)==7
    # A placeholder keeps the facsimile and caption together and prevents
    # Pandoc's figure counter from adding numbers absent in the print.
    for i,(alt,img) in enumerate(plates):
        main=main.replace(f"![{alt}]({img})", f"BERLINERPLATE{i}\n\n{alt}")
    main=main.replace("<!-- p. III -->\n\nלזכר", "### <!-- p. III -->לזכר")
    main=re.sub(r"^(<!-- p\. (?:\d+|[IVX]+) -->)\s*\n(#+) ",r"\2 \1",main,flags=re.M)
    main=re.sub(r"(?<=\d) \| (?=\d+→)", " \u200f|\u200f ",main)
    main=re.sub(r"^([0-9]+|[a-zA-Z]|[IVXLC]+)([.)])(?= )",r"\1\\\2",main,flags=re.M)
    content=re.sub(r"BERLINER(?:PLATE\d+|NOTEREF)","",PG.sub("",CALL.sub("",main)))
    doc=main+"\n\n"+reader_notes()+"\n\n"+"\n".join(f"[^{k}]: {notes[k]}" for k in ids)
    return doc,content,[(k,notes[k]) for k in ids],plates


def repeated_call(doc,notes):
    # Both printed markers refer to the same note under two Aramaic
    # pronouns. Bookmark the real call and use a cached Word NOTEREF.
    idx=[n for n,_ in notes].index("p163-1")
    ref=list(doc.element.body.iter(qn("w:footnoteReference")))[idx]
    anchor=ref.getparent()
    bid=str(max((int(e.get(qn("w:id"))) for e in doc.element.body.iter(qn("w:bookmarkStart"))),default=0)+1)
    b=OxmlElement("w:bookmarkStart")
    b.set(qn("w:id"),bid)
    b.set(qn("w:name"),"Berliner163")
    anchor.addprevious(b)
    e=OxmlElement("w:bookmarkEnd")
    e.set(qn("w:id"),bid)
    anchor.addnext(e)
    key="BERLINERNOTEREF"
    run=next(r for p in doc.paragraphs if key in p.text for r in p.runs if key in r.text)
    if run.text!=key: raise ValueError("Reference marker joined to another run")
    run.text=str(idx+1)
    run.style="Footnote Reference"
    run.font.superscript=True
    field=OxmlElement("w:fldSimple")
    field.set(qn("w:instr"),r" NOTEREF Berliner163 \h \f ")
    run._r.addprevious(field)
    field.append(run._r)


def format_book(path,notes,plates):
    doc=Document(path)
    opening,title,author,part=doc.paragraphs[:4]
    assert opening.text.startswith("תרגום מכונה") and TITLE in title.text and PART in part.text
    year=next(p for p in doc.paragraphs if p.text.strip()=="1884")
    year._p.addnext(opening._p)
    continuous_notes(doc)
    title.style="Title"
    for p in doc.paragraphs[:6]:
        p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.keep_with_next=True
    for p in doc.paragraphs:
        line=p.text.replace("\u00a0"," ").strip()
        if line==REVIEW or line.startswith(("[עמ׳ 1] בראשית","[עמ׳ 61] רשימת",
                             "[עמ׳ 71]","[עמ׳ 257]","[עמ׳ 264]","[עמ׳ 267]")):
            p.paragraph_format.page_break_before=True
        if MARK.fullmatch(line):p.paragraph_format.keep_with_next=True
        for r in p.runs:
            if MARK.fullmatch(r.text):
                r.text=r.text.replace(" ","\u00a0")
        if "BERLINERPLATE" in line:
            if not re.fullmatch(r"(?:\[עמ׳ \d+\] )?BERLINERPLATE\d+",line):
                raise ValueError(line[-90:])
            alt,name=plates[int(line.split("BERLINERPLATE")[1])]
            if line.startswith("[עמ׳"):
                mark=p.insert_paragraph_before(line.split(" BERLINERPLATE")[0])
                mark._p.get_or_add_pPr().append(OxmlElement("w:bidi"))
                mark.runs[0].font.rtl=True
                mark.runs[0].font.size=Pt(8)
                mark.paragraph_format.keep_with_next=True
            p.clear()
            inline=p.add_run().add_picture(str(HE/name),width=Cm(15.25))._inline
            inline.docPr.set("descr",alt)
            p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing=1
            p.paragraph_format.space_after=Pt(2)
            p.paragraph_format.keep_with_next=True
        if line in [t for t,_ in plates]:
            p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            for r in p.runs:r.bold=True
    repeated_call(doc,notes)
    for table in doc.tables:
        header=" ".join(c.text for c in table.rows[0].cells)
        widths=([1.4,1.6,4.2,8.7] if "יש לקרוא" in header else
                [1.7,12.5,1.7] if "עניין" in header else
                [3.5,6.2,6.2] if "לנהרדעאי" in header else None)
        if widths:
            assert len(widths)==len(table.columns)
            table.autofit=False
            for col,width in zip(table.columns,widths): col.width=Cm(width)
        for j,row in enumerate(table.rows):
            pr=row._tr.get_or_add_trPr()
            if pr.find(qn("w:cantSplit")) is None: pr.append(OxmlElement("w:cantSplit"))
            if not j and pr.find(qn("w:tblHeader")) is None:pr.append(OxmlElement("w:tblHeader"))
            if widths:
                for cell,w in zip(row.cells,widths): cell.width=Cm(w)
    for rel in doc.part.rels.values():
        if not rel.reltype.endswith("/footnotes"): continue
        fp=rel.target_part
        foot=ET.fromstring(fp.blob)
        isolate_refs(foot)
        dense_notes_layout(foot)
        fp._blob=ET.tostring(foot,xml_declaration=True,encoding="UTF-8",standalone=True)
    isolate_refs(doc.element.body)
    dense_notes_layout(doc.element.body,doc.styles.element)
    doc.save(path)


def check(path,content,notes,plates):
    def txt(root): return "".join(t.text or "" for t in root.iter(qn("w:t")))
    def compare_pointed(a,b,field):
        compare(a,b,field)
        def marks(s):return "".join(t for t in unicodedata.normalize("NFD",s)
                         if "\u0591"<=t<="\u05c7" or "\u05d0"<=t<="\u05ea" or "\u0700"<=t<="\u074f")
        if marks(a)!=marks(b): raise ValueError("Hebrew, pointing or Syriac altered in "+field)
    with ZipFile(path) as z:
        body=ET.fromstring(z.read("word/document.xml")).find(qn("w:body"))
        f=ET.fromstring(z.read("word/footnotes.xml"))
        calls=[e.get(qn("w:id")) for e in body.iter(qn("w:footnoteReference"))]
        data={e.get(qn("w:id")):txt(e) for e in f if e.get(qn("w:type")) in (None,"normal")}
        assert len(calls)==len(data)==len(notes) and set(data)==set(calls)
        for (k,n),i in zip(notes,calls): compare_pointed(n,data[i],"note "+k)
        field,=[e for e in body.iter(qn("w:fldSimple")) if "NOTEREF" in e.get(qn("w:instr"),"")]
        assert txt(field)==str([k for k,_ in notes].index("p163-1")+1)
        field.getparent().remove(field)
        assert len(list(body.iter(qn("w:drawing"))))==len(plates)
        assert {sha256((HE/n).read_bytes()).digest() for a,n in plates}=={
            sha256(z.read(n)).digest() for n in z.namelist() if n.startswith("word/media/")}
        blocks=[e for e in body if e.tag in (qn("w:p"),qn("w:tbl"))]
        assert txt(blocks[6]).startswith("תרגום מכונה")
        cut=next(i for i,e in enumerate(blocks) if txt(e)==REVIEW)
        parts="".join(txt(e) for i,e in enumerate(blocks[:cut]) if i!=6)
        assert MARK.findall(parts)==PAGES, [n for n in PAGES if n not in MARK.findall(parts)]
        compare_pointed(content,MARK.sub("",parts),"book")
        assert parts.count("→")==content.count("→")
        assert not any(k in txt(body) for k in ("BERLINER", "<!--","[^","⟦","⟧","[…]"))
        print(f"Verified {len(PAGES)} page markers, {len(notes)} footnotes + one NOTEREF, "
              f"{len(plates)} matching image hashes, {len(list(body.iter(qn('w:tbl'))))} tables, "
              "991 biblical references, 127 author entries, 23 errata, all Hebrew points and Syriac.")


def run():
    with TemporaryDirectory() as t:
        book,content,notes,plates=prepare()
        md=Path(t)/"book.md"
        md.write_text(book)
        out=Path(t)/"book.docx"
        env={k:v for k,v in os.environ.items() if k not in ("PRINTED_NOTES","STAR_PAGE_NOTES")}
        subprocess.run([sys.executable, "export/build_docx.py", str(out),TITLE+" · "+PART,AUTHOR,
                        SOURCE,str(md)],env={**env,"NOTE":NOTE},check=True,cwd=ROOT)
        format_book(out,notes,plates)
        check(out,content,notes,plates)
        (ROOT/"export/berliner-onkelos.docx").write_bytes(out.read_bytes())


if __name__=="__main__": run()
