"""Assemble a section of Steinschneider, checking printed pages, text and notes in Word."""
from collections import Counter
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import argparse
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

ROOT = Path(__file__).resolve().parents[1]
HE = ROOT / "steinschneider" / "he"
BOOK = "התרגומים העבריים בימי הביניים והיהודים כמתורגמנים"
AUTHOR = "משה שטיינשניידר"
SOURCE = "M. Steinschneider, Die hebraeischen Uebersetzungen des Mittelalters und die Juden als Dolmetscher, Berlin 1893"
PARTS = {
    "1": (1, 63, 1, 500, "כללי ופילוסופיה", "הקדמה לחטיבות הספר וחלק ראשון"),
    "2": (64, 82, 501, 649, "מתמטיקה", "חלק שני"),
    "3": (82, 106, 650, 843, "רפואה", "חלק שלישי"),
    "4-5": (107, 124, 844, 988, "עניינים שונים, מתרגמים ומתורגמנים", "חלקים רביעי וחמישי"),
    "notes": (125, 129, 989, 1024, "הערות הסיום", "נספח"),
    "index": (129, 136, 1024, 1077, "מפתחות", "נספח"),
}
PAGE = re.compile(r"<!-- p\. (\d+)\b[^>]*-->")
DEFINITION = re.compile(r"^\[\^([\w-]+)\]:[ \t]*(.*)$", re.M)
CALL = re.compile(r"\[\^([\w-]+)\]")
APPARATUS = "הערות לקריאה שנייה"
MARK = re.compile(r"\[עמ׳\s(\d+)\]")
FIRST_SERIES={"":1,"I":2,"I-B":3,"I-2":4,"I-3":5,"I-4":6}


def label(key):
    if key=="II-204-208": return "204–208"
    if key=="II-2-390-391": return "390–391"
    return key.rsplit("-", 1)[-1]


def stripped(s):
    # Compare the entire letter and digit stream. Font changes and embedded RTL
    # controls may vary without changing a word, a page number or a note label.
    return re.sub(r"[\W_]", "", unicodedata.normalize("NFC", s))


def compare(a, b, field):
    a, b = stripped(a), stripped(b)
    if a != b:
        j = next((i for i,(x,y) in enumerate(zip(a,b)) if x!=y), min(len(a),len(b)))
        raise ValueError(f"Text differs in {field} at {j} ({len(a)}, {len(b)}). "
                         f"Expected {a[max(j-20,0):j+36]!r}. Got {b[max(j-20,0):j+36]!r}")


def reader_notes(sources, first, last):
    result = ["# "+APPARATUS,
              "הרשימות שלהלן נכתבו בעת התרגום וההשוואה לסריקות. מספרי העמודים וההערות מתייחסים למהדורת ברלין. סימן שאלה בסוגריים מרובעים מציין קריאה מסופקת."]
    records = 0
    for source in sources:
        items = []
        readings=source.with_suffix(".doubts.md").read_text()
        readings=readings.split("## רשימות הקריאה הראשונה לפני ההשלמות",1)[0]
        for line in readings.splitlines():
            line = re.sub(r"^\s*[-*]\s+", "", line).replace("**", "").strip()
            line = re.sub(r"^עמ׳\s*", "", line)
            m = re.match(r"^(\d{1,4})(?:[–-](\d{1,4}))?([.,: ]|$)", line)
            if first==1024:
                if source.stem=="s129" and not line.startswith("במפתח שבמחצית השנייה"):
                    continue
                if not m and line and not line.startswith(("#","במפתח שבמחצית השנייה")):
                    items.append(line.replace("\x60",""))
                    continue
            if line.startswith("במפתח שבמחצית השנייה"):
                if first!=1024: continue
            elif not m:
                if not line.startswith("דף הדפוס"): continue
            elif not (int(m[2] or m[1])>=first and int(m[1])<=last): continue
            if re.match(r"^\d+ \(תמונה \d+\) (מתחיל|פותח|ממשיך)", line): continue
            if re.match(r"^(?:859–860. הערה 83|8(?:75|83|91|99) מסתיים|876 פותח באמצע|"
                        r"884 פותח בהמשך|900. גוף העמוד מתחיל|907. הערה 18, אחרונת|"
                        r"9(?:56|64|80). שור(?:ת|ות) הפתיחה)",line): continue
            line=re.sub(r"^892 פותח בהמשך.*?בהערה 254", "892. בהערה 254",line)
            line=re.sub(r"^924 מתחיל בהמשך.*?בהערה 133", "924. בהערה 133",line)
            line=re.sub(r" עמ׳ 932 \(תמונה 972\).*", "",line)
            line=re.sub(r"^932\. הפתיחה משלימה.*?בעמ׳ 932 הערות", "932. הערות",line)
            line=re.sub(r"^916\. תחילתו.*?בין כתבי", "916. בין כתבי",line)
            line = re.sub(r"(?:^|(?<=\. ))(?:גוף התרגום נעצר|התרגום נעצר|המשך העבודה|להמשיך ב|נקודת המשך|להתחיל ב|הקובץ הבא|הקובץ מסתיים).*", "", line)
            line = re.sub(r"(?:^|(?<=\. ))[^.]{0,75}(?:בקובץ הקודם|בקובץ הבא|בקובץ זה|בקובץ הנוכחי|צורף להגדרתה|כלולה בהגדרתה)[^.]*\. ?", "", line)
            line = re.sub(r"(?<=\d)[:.](?= )", ".", line)
            line = re.sub(r"\s*;\s*", ". ", line).strip().replace("֊","־")
            line = line.replace("\x60","")
            if len(line)<16: continue
            if m and line[:1].isdigit():
                loc=m.group(0).rstrip(".,: ")
                line = "**עמ׳ "+loc+"** "+line[len(loc):].lstrip(".,: ")
            items.append(line)
        if items:
            pages = list(map(int,PAGE.findall(source.read_text())))
            result.append(f"## עמ׳ {max(first,pages[0])}–{min(last,pages[-1])}")
            result.extend(sorted(items,key=lambda text:int(m[1]) if
                                 (m:=re.match(r"^\*\*עמ׳ (\d+)", text)) else last+1))
            records += len(items)
    return ("\n\n".join(result) if records else ""),records


def prepare_index(main):
    # Keep catalogue symbols literal. An unescaped line-initial | becomes
    # a Markdown line block. A star after a number can be swallowed by a
    # distant italic delimiter, notably across long collection lists.
    def keep(m):
        if m[0]=="|":return r"\|"
        if m[0]=="*":return r"\*"
        return m[0]
    main=re.sub(r"\*\*|\\\*|(?<![\\\w])\*[^*\n]{1,34}\*|\*|\|",keep,main)
    assert main.count(r"\*")==455 and main.count(r"\|")==1776
    # Start complete name entries on separate lines. A dash belongs to
    # the preceding headword, so its subordinate readings stay together.
    head,remainder=main.split("## ה. שמות ועניינים",1)
    names,tail=remainder.split("## ו. מתרגמים",1)
    names=re.sub(r"(?<=\.) (?=\*\*[^*]{1,68}\*\*)","\n\n",names)
    main=head+"## ה. שמות ועניינים"+names+"## ו. מתרגמים"+tail
    head,catalogue=main.split("## ח. כתבי יד",1)
    catalogue=re.sub(r" (?=— (?:\\\* )?\*\*)","\n\n",catalogue)
    return head+"## ח. כתבי יד"+catalogue


def prepare(key):
    begin, end, first, last, subtitle, part = PARTS[key]
    files = [HE/f"s{i:03d}.md" for i in range(begin,end+1)]
    src = "\n\n".join(p.read_text().strip() for p in files)
    pivot = "<!-- p. 650 -->"
    if key=="2": src = src[:src.index(pivot)]
    if key=="3": src = src[src.index(pivot):]
    pivot="\n## מפתח\n"
    if key=="notes":
        src=src[:src.index(pivot)]
        if list(map(int,re.findall(r"^\*\*(\d+)\.\*\*",src,re.M)))!=list(range(1,65)):
            raise ValueError("Endnotes must run from 1 to 64")
    if key=="index": src="<!-- p. 1024 -->\n"+src[src.index(pivot):]
    pp = list(map(int, PAGE.findall(src)))
    wanted = list(range(first,last+1))
    if key=="1" and pp.count(9)==2:
        p9=list(re.finditer(r"<!-- p\. 9 -->",src))[1]
        src=src[:p9.start()]+src[p9.end():]
        pp = list(map(int, PAGE.findall(src)))
    if pp!=wanted: raise ValueError(f"Printed page sequence changed, {set(pp)^set(wanted)}")
    if "[…]" in src: raise ValueError(f"{src.count('[…]')} marked lacunae still require collation")
    # A number at the start of a manuscript record, a page or a fresh
    # section is a printed label. Avoid conversion to a renumbered Word list.
    src = re.sub(r"^ {1,8}(?=\S)", "", src, flags=re.M)
    # Inline HTML is discarded by the Word writer. Preserve a unique break
    # token until the table cells can be given native Word line breaks.
    if "↵" in src: raise ValueError("Break token in source")
    src = re.sub(r"<br\s*/?>","↵",src)
    src = re.sub(r"^([A-Za-z]|\d+|[IVXLCDM]+)([.)])(?=\s)", r"\1\\\2", src, flags=re.M)
    src = re.sub(r"^([#]+) (חלק חמישי\.|חלק שני\.)", r"# \2", src, flags=re.M)
    # Keep the number with the heading or the first word on a new page.
    src = re.sub(r"^(<!-- p\. \d+ -->)\s*(#+) ", r"\2 \1", src, flags=re.M)
    src = re.sub(r"^(<!-- p\. \d+ -->)\s*\n(?=\[\^[\w-]+\](?!:)|\[)", r"\1", src, flags=re.M)
    # Notes are written beside their printed pages. Move their definitions
    # to the end before joining page continuations and preserve their labels.
    defs = DEFINITION.findall(src)
    main = DEFINITION.sub("",src)
    if key=="index":main=prepare_index(main)
    calls = CALL.findall(main)
    if Counter(calls)!=Counter(k for k,t in defs) or len(calls)!=len(set(calls)):
        raise ValueError("Missing or duplicated references")
    notes = {k:re.sub(r"<!-- fn\. p\. \d+ -->\s*", "", t) for k,t in defs}
    marked = {k:f"**[במקור {label(k)}]** "+t for k,t in notes.items()}
    if key=="1":
        series=[FIRST_SERIES[k.rpartition("-")[0]] for k in calls]
        if series!=sorted(series) or len(set(series))!=6:
            raise ValueError("Expected the first six note series in order")
        marked={k:f"**[במקור {label(k)}, סדרה {s}]** "+notes[k] for k,s in zip(calls,series)}
    review,count = reader_notes(files, first,last)
    title = f"# {BOOK}\n\n## {part} · {subtitle}\n\nמאת {AUTHOR}"
    note = (f"תרגום מכונה ראשון מגרמנית. {SOURCE}, עמ׳ {first}–{last}. "
            "התרגום טרם נבדק בקריאה שנייה. לפני ציטוט יש להשוות למקור. "
            "מספרי העמודים שבסוגריים מרובעים מציינים את עמודי הדפוס. ")
    if notes:
        note += "הערות השוליים ממוספרות ברצף, ובראש כל אחת מהן מובא המספר המקורי שאליו מפנות ההפניות שבספר. "
    if key=="notes":
        note+="כל 64 הערות הסיום נכללות כאן. המפתח מתחיל בהמשך עמ׳ 1024."
    if key=="1":
        note+=("כאן נכללים המבוא הכללי לתחומי הספר וחלקו הראשון, §§1–308. "
               "בדפוס יש כאן שש סדרות הערות, המתחילות בעמ׳ 1, 42, 108, 276, 368 ו־461. "
               "לפי הסבר המחבר בעמ׳ XIV, ספרה עילית אחרי הקיצור A. מציינת את הסדרה. "
               "למשל, ³336 פירושו הערה 336 בסדרה 3. "
               "חוסרים בשולי התצלום הושלמו בעזרת עותק פרינסטון של מהדורת ברלין.")
    if key=="index":
        note+=("כאן מובאים שמונת המפתחות, מכותרי הספרים ועד למפתח כתבי היד. "
               "סימני ההפניה ומספרי העמודים המקוצרים נמסרו לפי הדפוס. "
               "ברשימות כתבי היד קוראים את רצף המספרים משמאל לימין. "
               "המספר שאחרי קו אנכי הוא מספר בקטלוג.")
    if key=="2":
        note+=("החלק כולל את סעיפים 309–413. קטעים שנקטעו בשולי התצלום הושלמו "
               "בעזרת עותק פרינסטון של מהדורת ברלין, לרבות הערה 41b בעמ׳ 506.")
    if key=="4-5":
        note += ("תיקוני המחבר מעמ׳ XXXIII–XXXIV שולבו במקומם. עמ׳ 988 הוא דף הדפוס שאינו ממוספר. "
                 "הערות הסיום של המחבר והמפתחות נדפסו בנפרד, בעמ׳ 989–1077.")
    if review: note += " בסוף הקובץ רוכזו הערות לקריאה שנייה."
    combined = title+"\n\n"+main.strip()+"\n\n"+review+"\n\n"+\
               "\n".join(f"[^{k}]: {marked[k]}" for k in calls)+"\n"
    text = re.sub(r"<!--.*?-->", "", CALL.sub("",main),flags=re.S)
    return combined, note, pp, text, [(k,marked[k]) for k in calls], count


def dense_notes_layout(*roots, body_line=300, note_line=264):
    """Leave room for unusually long notes to split across printed pages.

    Keep the headings with their following paragraphs. A full-document
    LibreOffice proof can loop when widow control pushes an RTL paragraph
    carrying several long notes back onto the previous page.
    """
    for root in roots:
        for sp in root.iter(qn("w:spacing")):
            if sp.get(qn("w:line"))=="312":
                sp.set(qn("w:line"),str(body_line))
            elif sp.get(qn("w:line"))=="264":
                sp.set(qn("w:line"),str(note_line))
        for pr in root.iter(qn("w:pPr")):
            for old in list(pr.findall(qn("w:widowControl"))):
                pr.remove(old)
            widow=OxmlElement("w:widowControl")
            widow.set(qn("w:val"),"0")
            before={qn("w:"+n) for n in ("pStyle","keepNext","keepLines","pageBreakBefore")}
            pr.insert(sum(c.tag in before for c in pr), widow)


# Numbers connected by an en dash and § followed by a number are single
# references. Isolate these from surrounding Hebrew in text and notes.
def isolate_refs(root):
    form=re.compile(r"(\d{1,3}→\d+(?:,\d+)*|§§?\d+(?:[a-z])?(?:–\d+)?|(?<!\d)\d{2,4}–\d{1,4}(?!\d))")
    for r in list(root.iter(qn("w:r"))):
        ts=r.findall(qn("w:t"))
        if len(ts)!=1 or not ts[0].text or not form.search(ts[0].text): continue
        if r.find(qn("w:rPr")) is None: continue
        if any(z.tag not in (qn("w:t"),qn("w:rPr")) for z in r): continue
        for i, t in enumerate(form.split(ts[0].text)):
            if not t: continue
            nr=deepcopy(r)
            if i%2:
                pr=nr.find(qn("w:rPr"))
                for rtl in pr.findall(qn("w:rtl")): pr.remove(rtl)
                ltr=OxmlElement("w:rtl")
                ltr.set(qn("w:val"),"0")
                pr.append(ltr)
                t="\u200e"+t.replace("–","\u2060–\u2060")+"\u200e"
            nr.find(qn("w:t")).text=t
            nr.find(qn("w:t")).set("{http://www.w3.org/XML/1998/namespace}space","preserve")
            r.addprevious(nr)
        r.getparent().remove(r)


def continuous_notes(doc):
    # LibreOffice otherwise restarts the sequence at Heading 1 even in
    # a Word file containing a single physical section.
    for n in doc.element.body.iter(qn("w:numRestart")):
        if n.getparent().tag==qn("w:footnotePr"):
            n.set(qn("w:val"),"continuous")


def index_layout(doc):
    section=None
    for p in doc.paragraphs[4:]:
        line=p.text.strip()
        if line==APPARATUS:break
        m=re.match(r"^(?:\[עמ׳\s*\d+\] )?([א-ח])\. ",line)
        if m and p.style.name.startswith("Heading"):
            section=m[1]
            if section!="א":p.paragraph_format.page_break_before=True
            continue
        if section=="ה" and not p.style.name.startswith("Heading"):
            p.paragraph_format.space_after=Pt(3)
            p.paragraph_format.space_before=Pt(0)
            p.paragraph_format.line_spacing=1.16
            if len(line)<230:p.paragraph_format.keep_together=True
        if section!="ח" or "|" not in line:continue
        p.alignment=WD_ALIGN_PARAGRAPH.LEFT
        for b in p._p.iter(qn("w:bidi")):b.set(qn("w:val"),"0")
        # Preserve the printed left-to-right order of catalogue records
        # and keep the bar attached to the shelfmark following it.
        for r in p.runs:
            if MARK.fullmatch(r.text):continue
            if not re.search(r"[\u0590-\u05ff]",r.text):
                r.font.rtl=False
            if "|" in r.text:r.text=r.text.replace("| ","\u200e|\u00a0")


def format_word(path, dense=None, index=False):
    doc = Document(path)
    continuous_notes(doc)
    note,title,subtitle,author = doc.paragraphs[:4]
    author._p.addnext(note._p)
    title.style = "Title"
    for p in (title,subtitle,author):
        p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.keep_with_next=True
    for p in doc.paragraphs:
        if p.text==APPARATUS or p.text.replace("\u00a0"," ").startswith("[עמ׳ 971] חלק חמישי"):
            p.paragraph_format.page_break_before=True
        if MARK.fullmatch(p.text.strip()):
            p.paragraph_format.keep_with_next=True
        if p.text.strip() in ("סוף הכרך הראשון","(יולי 1889)."):
            p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            if p.text.startswith("סוף"):
                p.paragraph_format.keep_with_next=True
        for run in p.runs:
            if MARK.fullmatch(run.text):
                run.text=run.text.replace(" ", "\u00a0")
    if index:index_layout(doc)
    isolate_refs(doc.element.body)
    for table in doc.tables:
        if len(table.columns)!=10: continue
        # Endnote 61 is a concordance. I at left and X at right are literal
        # column numbers, including when the surrounding prose runs RTL.
        props=table._tbl.tblPr
        for p in list(props.findall(qn("w:bidiVisual"))): props.remove(p)
        table.autofit=False
        widths=[1.15,1.35,1.9,1.7,1.9,1.6,1.3,1.3,1.8,1.9]
        for i,col in enumerate(table.columns):col.width=Cm(widths[i])
        for j,row in enumerate(table.rows):
            tr=row._tr.get_or_add_trPr()
            tr.append(OxmlElement('w:cantSplit'))
            if j==0: tr.append(OxmlElement('w:tblHeader'))
            for i,cell in enumerate(row.cells):
                cell.width=Cm(widths[i])
                for p in cell.paragraphs:
                    p.alignment=WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.space_before=Pt(0)
                    p.paragraph_format.space_after=Pt(1)
                    p.paragraph_format.line_spacing=1
                    for b in p._p.iter(qn("w:bidi")): b.set(qn("w:val"),"0")
                    for run in p.runs:
                        run.font.size=Pt(9)
                        run.font.rtl=False
                        if "↵" in run.text: run.text=run.text.replace("↵","\n")
                        if j==0: run.bold=True
    for rel in doc.part.rels.values():
        if rel.reltype.endswith("/footnotes"):
            part=rel.target_part
            foot=ET.fromstring(part.blob)
            isolate_refs(foot)
            if dense: dense_notes_layout(foot, **dense)
            part._blob=ET.tostring(foot,xml_declaration=True,encoding="UTF-8",standalone=True)
    if dense: dense_notes_layout(doc.element.body, doc.styles.element, **dense)
    doc.save(path)


def validate(path, pp, expected, notes, review):
    with ZipFile(path) as z:
        doc=ET.fromstring(z.read("word/document.xml"))
        body=doc.find(qn("w:body"))
        def txt(node): return "".join(t.text or "" for t in node.iter(qn("w:t")))
        pars = [p for p in body if p.tag in (qn("w:p"),qn("w:tbl"))]
        if not txt(pars[0]).startswith(BOOK) or not txt(pars[3]).startswith("תרגום מכונה"):
            raise ValueError([txt(p)[:34] for p in pars[:6]])
        end = next((i for i,p in enumerate(pars) if txt(p)==APPARATUS),len(pars))
        if review and end>=len(pars): raise ValueError("Missing review")
        content = "".join(txt(p) for p in pars[4:end])
        numbers = list(map(int, MARK.findall(content)))
        if numbers!=pp: raise ValueError(f"Page markers {len(numbers)} vs {len(pp)}. Difference {set(numbers)^set(pp)}")
        compare(expected, MARK.sub("", content), "body")
        if pp[0]==1:
            assert len(notes)==3763
            for k,t in notes:
                assert t.startswith(f"**[במקור {label(k)}, סדרה {FIRST_SERIES[k.rpartition('-')[0]]}]**")
        if pp[0]==1024:
            src=expected.replace(r"\*","SOURCEMARK").replace(r"\|","CATALOGUEMARK")
            dst=MARK.sub("",content).replace("*","SOURCEMARK").replace("|","CATALOGUEMARK")
            compare(src,dst,"positions of all index asterisks and catalogue bars")
        if notes:
            foot=ET.fromstring(z.read("word/footnotes.xml"))
            refids=[f.get(qn("w:id")) for f in doc.iter(qn("w:footnoteReference"))]
            ft={f.get(qn("w:id")):txt(f) for f in foot if f.get(qn("w:type")) in (None,"normal")}
            if len(refids)!=len(notes) or len(ft)!=len(notes) or set(ft)!=set(refids):
                raise ValueError(f"Word note count {len(refids)} vs {len(notes)}")
            for (key,source),fid in zip(notes,refids):
                compare(source,ft[fid],"footnote "+key)
            content+="".join(ft.values())
        if len(list(doc.iter(qn("w:br"))))<expected.count("↵"):
            raise ValueError("Missing in-cell line breaks")
        if any(x in content for x in ("<!--","[^","⟦","⟧","[…]","↵")):
            raise ValueError("Unprocessed markup in Word")
        print(f"Verified {len(pp)} print pages, {len(notes)} footnotes, {review} review items, "
              f"{len(stripped(content)):,} letters and digits in Word.")


def run(key,target):
    book, note, pp, text, notes, count=prepare(key)
    with TemporaryDirectory() as tmp:
        src=Path(tmp)/"assembled.md"
        src.write_text(book)
        out=Path(tmp)/"book.docx"
        env={k:v for k,v in os.environ.items() if k not in {"STAR_PAGE_NOTES","PRINTED_NOTES"}}
        subprocess.run([sys.executable, "export/build_docx.py", str(out),
                        BOOK+" · "+PARTS[key][4],AUTHOR,SOURCE,str(src)],check=True,cwd=ROOT,
                       env={**env,"NOTE":note})
        layout={"4-5":(300,267),"1":(300,261),"2":(300,264),"3":(300,264)}.get(key)
        format_word(out, dense=dict(body_line=layout[0], note_line=layout[1]) if layout else None,
                    index=key=="index")
        validate(out,pp,text,notes,count)
        target.write_bytes(out.read_bytes())
        print(target)


if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("part",choices=PARTS)
    parser.add_argument("--out",type=Path)
    args=parser.parse_args()
    run(args.part,args.out or ROOT/"export"/f"steinschneider-{args.part}.docx")
