"""Assemble completed Theodor articles using the project's RTL Word builder."""
import argparse
import os
import re
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from lxml import etree as ET
from docx.oxml import OxmlElement
from docx.shared import Cm
from steinschneider import compare, continuous_notes, dense_notes_layout, isolate_refs
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


ROOT = Path(__file__).resolve().parent.parent
TH = ROOT / "periodicals/theodor"
ARTICLES = {
    "bacher": (
        "ביקורת על אגדת אמוראי בבל מאת בנימין זאב בכר",
        "MGWJ 28 (1879)",
        "עמ׳ 43–47, 84–87",
        ["v28-p043", "v28-p084"],
        "הביקורת חתומה Th. וקטלוג ספריית אוניברסיטת פרנקפורט מייחס אותה ליהודה תיאודור.",
    ),
    "buber": (
        "התנחומא של בובר",
        "Buber’s Tanchuma, MGWJ 34 (1885)",
        "עמ׳ 35–42, 422–431",
        ["v34-p035", "v34-p422"],
        "ההודעה המקדימה מינואר והסקירה מספטמבר מובאות בשלמותן. בסוף הסקירה הובטח המשך, שטרם אותר.",
    ),
    "wuensche": (
        "על תרגומו של אוגוסט וינשה למדרש קהלת",
        "Bibliotheca Rabbinica, MGWJ 29 (1880)",
        "עמ׳ 181–190",
        ["v29-p181"],
        "ביקורת על החוברת הראשונה בסדרת תרגומי המדרשים של וינשה.",
    ),
    "friedmann": (
        "על מהדורת מאיר פרידמן לסדר אליהו רבה וסדר אליהו זוטא",
        "Seder Eliahu rabba und Seder Eliahu zuta, MGWJ 44 (1900)",
        "עמ׳ 380–384, 550–561",
        ["v44-p380", "v44-p550"],
        "שני חלקי הביקורת על מהדורת פרידמן לתנא דבי אליהו.",
    ),
    "seder": (
        "המהדורה החדשה של סדר אליהו רבה וזוטא",
        "Die neue Ausgabe des Seder Eliahu rabba und suta, MGWJ 47 (1903)",
        "עמ׳ 70–79",
        ["v47-p070"],
        "המאמר נדפס שלוש שנים אחרי ביקורתו של תיאודור על המהדורה.",
    ),
    "kuenstler": (
        "על מחקרו של דוד קינסטלינגר בפירוש המקרא הקדום",
        "David Künstlinger, Altjüdische Bibeldeutung, MGWJ 55 (1911)",
        "עמ׳ 503–509",
        ["v55-p503"],
        "ביקורת על מחקרו של קינסטלינגר בפתיחתאות שבפסיקתא דרב כהנא.",
    ),
    "zunz": (
        "ספרו של צונץ על הדרשות בישראל ומצבו של חקר המדרש בימינו",
        "Das Zunz’sche Buch über die „gottesdienstlichen Vorträge“ und der heutige Stand der Midraschforschung, MGWJ 38 (1894)",
        "עמ׳ 514–523",
        ["v38-p514"],
        "על מפעלו של צונץ ועל חקר המדרש בימי תיאודור.",
    ),
    "bereshit": (
        "מדרש בראשית רבה",
        "Der Midrasch Bereschit rabba, MGWJ 37–39 (1893–1895)",
        "שנים־עשר המשכים",
        ["v37-p169", "v37-p206", "v37-p452", "v38-p009", "v38-p436",
         "v39-p106", "v39-p241", "v39-p289", "v39-p337", "v39-p385",
         "v39-p433", "v39-p481"],
        "במרכז המאמר השוואה בין כתב היד ובין 332 מובאות בערוך.",
    ),
    "cycle": (
        "מדרשי התורה ומחזור הקריאה התלת־שנתי בארץ ישראל",
        "Die Midraschim zum Pentateuch und der dreijährige palästinensische Cyklus, MGWJ 34–36 (1885–1887)",
        "שנים־עשר המשכים",
        ["v34-p351", "v34-p405", "v34-p454", "v35-p212", "v35-p252",
         "v35-p299", "v35-p406", "v35-p443", "v35-p558", "v36-p035",
         "v36-p321", "v36-p357"],
        "בטבלאות מובאים סדרי הקריאה, המקבילות בשני נוסחי התנחומא והערות המחבר.",
    ),
}

PG = re.compile(r"<!-- p\. (\d+) -->")
DEF = re.compile(r"^\[\^(v(\d+)p(\d+)-\d+)\]: (.*?)"
                 r"(?=\n\[\^v\d+p\d+-\d+\]: |\n\n(?!    )|\Z)", re.M | re.S)
CALL = re.compile(r"\[\^([\w-]+)\]")
COMMENT = re.compile(r"<!--.*?-->")
LINK = re.compile(r"\[([^]]+)\]\(https?://[^ ]+?\)(?=[\s.״,]|$)")
ISSUES = "הערות לקריאה שנייה"
ENTRY = re.compile(r"^(?:\*\*(\d+)\.\*\*|\((\d+)\))(?=\s)", re.M)


def section(k, text):
    vol = int(k.split("-")[0][1:])
    nums = list(map(int, PG.findall(text)))
    return f"כרך {vol}, עמ׳ {nums[0]}–{nums[-1]}"


def prepare(key, k):
    text = (TH / "he" / f"{k}.md").read_text().strip()
    label = section(k, text)
    # The source file keeps every printed heading. The collected edition
    # identifies each installment by its precise volume and range instead.
    if key == "buber":
        title = {"v34-p035": "הודעה מקדימה, ינואר 1885",
                 "v34-p422": "סקירת המהדורה השלמה, ספטמבר 1885"}[k]
        text = re.sub(r"^(<!-- p\. \d+ -->)\s*# [^\n]+\n", lambda m: f"## {m[1]}{title}\n", text)
    elif key in {"cycle", "bereshit"}:
        text, count = re.subn(r"^(<!-- p\. \d+ -->)\s*# [^\n]+\s+מאת [^\n]+\n",
                              lambda m: f"## {label}\n\n{m[1]}\n", text)
        if count != 1:
            raise ValueError(f"Check heading in {k}")
        text = re.sub(r"(?m)^(?:#{1,4} )?(פרשה [א-ת״׳]{1,7})[.]?$", r"### \1", text)
        text = re.sub(r"(?m)^\((המשך|סיום)\.\)$", r"(\1)", text)
    else:
        text = re.sub(r"^(<!-- p\. \d+ -->)\s*# (.+?)\n",
                      lambda m: f"## {m[1]}{m[2]}\n", text)
    if key == "bereshit":
        text = ENTRY.sub(lambda m: f"**({m[1] or m[2]})**", text)
    # A continuous sequence in Word avoids repeating a note number on one
    # reflowed page. Display only volume and page as a locator, since a few
    # originals have starred or repeated numbers and out-of-order calls.
    # An unindented continuation with a page comment belongs to its note.
    # Leave four-space Markdown blocks intact for the parallel table at 389–390.
    def decorate(m):
        value = re.sub(r"\n(?!\n|    ) *<!-- fn\. p\. \d+ -->\s*", " ", m[4])
        return f"[^{m[1]}]: **[כרך {m[2]}, עמ׳ {m[3]}]** {value}"
    text = DEF.sub(decorate, text)
    doubts = (TH / "he" / f"{k}.doubts.md").read_text().strip()
    doubts = re.sub(r"^# [^\n]+\n+", "", doubts)
    if not doubts:
        raise ValueError(f"Empty review for {k}")
    return text, f"### {label}\n\n{doubts}"


def table_layout(doc):
    for table in doc.tables:
        # The quotation columns need considerably more space than the incipits.
        if len(table.columns) != 4:
            continue
        table.autofit = False
        for c, width in enumerate([2.6, 5.5, 4.5, 3.4]):
            table.columns[c].width = Cm(width)
            for cell in table.columns[c].cells:
                cell.width = Cm(width)
        for i, row in enumerate(table.rows):
            if i:
                pr = row._tr.get_or_add_trPr()
                for arg in list(pr.findall(qn("w:cantSplit"))):
                    pr.remove(arg)
            for cell in row.cells:
                for p in cell.paragraphs:
                    p.style = "Compact"
                    if not i:
                        p.paragraph_format.keep_with_next = True
                        for run in p.runs:
                            run.bold = True
                            run.font.cs_bold = True


def bookmark(p, name, count):
    tag = OxmlElement("w:bookmarkStart")
    tag.set(qn("w:name"), name)
    tag.set(qn("w:id"), str(count))
    p._p.insert(1, tag)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(count))
    p._p.append(end)


def format_opening(path, key):
    doc = Document(path)
    note, title, author = doc.paragraphs[:3]
    if key=="krauss-mekhilta":
        for run in title.runs:
            run.text=run.text.replace("דרבי שמעון בן יוחאי","דרבי\u00a0שמעון\u00a0בן\u00a0יוחאי")
        if len(doc.tables)!=1 or (len(doc.tables[0].rows),len(doc.tables[0].columns))!=(8,2):
            raise ValueError("Check the two readings on p. 680")
        for row in doc.tables[0].rows[:-1]:
            for cell in row.cells:
                cell.paragraphs[0].paragraph_format.keep_with_next=True
        for cell in doc.tables[0].rows[0].cells:
            for run in cell.paragraphs[0].runs:
                run.bold=run.font.cs_bold=True
    author._p.addnext(note._p)
    title.style = "Title"
    for p in (title, author):
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.keep_with_next = True
    on_review = False
    for i, p in enumerate(doc.paragraphs, 10000):
        if p.text == ISSUES:
            p.paragraph_format.page_break_before = True
            on_review = True
        if re.match(r"^כרך \d+, עמ׳ \d+–\d+$", p.text):
            v, n, _ = re.findall(r"\d+", p.text)
            bookmark(p, ("Review" if on_review else "Article") + v + "_" + n, i)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        if key == "bereshit" and not on_review and (
            hit := re.search(r"(?:^|\[עמ׳\s\d+\]\s*)\((\d+)\)\s", p.text)
        ):
            bookmark(p, "Aruch" + hit[1], i)
        for run in p.runs:
            if re.fullmatch(r"\[עמ׳ \d+\]", run.text):
                run.text = run.text.replace(" ", "\u00a0")
        if re.fullmatch(r"\[עמ׳\s\d+\]", p.text.strip()):
            p.paragraph_format.keep_with_next = True
        if p.text == "Th.":
            p._p.get_or_add_pPr().find(qn("w:bidi")).set(qn("w:val"), "0")
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    continuous_notes(doc)
    table_layout(doc)
    roots = [doc.element.body, doc.styles.element]
    fn = next((r.target_part for r in doc.part.rels.values()
               if r.reltype.endswith("/footnotes")), None)
    if fn:
        roots.append(ET.fromstring(fn.blob))
        isolate_refs(roots[-1])
    isolate_refs(doc.element.body)
    dense_notes_layout(*roots, body_line=300, note_line=264)
    if fn:
        fn._blob = ET.tostring(roots[-1], xml_declaration=True, encoding="UTF-8", standalone=True)
    doc.save(path)


def validate(path, key, main, notes, reviews):
    def visible(node):
        return "".join(n.text or "" for n in node.iter(qn("w:t")))

    with zipfile.ZipFile(path) as zf:
        doc = ET.fromstring(zf.read("word/document.xml"))
        rows = [node for node in doc.find(qn("w:body")) if node.tag in {qn("w:p"), qn("w:tbl")}]
        cut = next(i for i, node in enumerate(rows) if visible(node) == ISSUES)
        body = "".join(map(visible, rows[3:cut]))
        review = "".join(map(visible, rows[cut+1:]))
        marks = re.compile(r"\[עמ׳\s(\d+)\]")
        if marks.findall(body) != PG.findall(main):
            raise ValueError("Missing or misplaced Word page markers")
        compare(COMMENT.sub("", CALL.sub("", DEF.sub("", main))), marks.sub("", body), "main text")
        compare(LINK.sub(r"\1", reviews), review, "review")
        refs = [n.get(qn("w:id")) for n in doc.iter(qn("w:footnoteReference"))]
        if notes:
            fn = ET.fromstring(zf.read("word/footnotes.xml"))
            content = {n.get(qn("w:id")): visible(n) for n in fn
                       if n.get(qn("w:type")) in (None, "normal")}
            if len(refs) != len(notes) or len(content) != len(notes) or set(content) != set(refs):
                raise ValueError("Word footnotes differ from input")
            for ref, (label, _, _, value) in zip(refs, notes):
                compare(COMMENT.sub("", value), content[ref], label)
            body += "".join(content.values())
        elif refs:
            raise ValueError("Unexpected note in Word")
        if any(s in body+review for s in ("<!--", "[^", "⟦", "⟧", "**")):
            raise ValueError("Unprocessed markup")
        if key == "bereshit":
            ids = [n.get(qn("w:name")) for n in doc.iter(qn("w:bookmarkStart"))]
            found = [int(n[5:]) for n in ids if n.startswith("Aruch") and n[5:].isdigit()]
            if found != list(range(1, 333)):
                raise ValueError(f"Check Aruch entries {set(range(1,333)) ^ set(found)}")
        print(f"Text checked. {len(PG.findall(main))} images, {len(notes)} notes, "
              f"{len(re.findall('^- ', reviews, re.M))} review items, {len(doc.findall('.//{*}tbl'))} tables.")


def assemble(key, target):
    title, journal, pages, keys, special = ARTICLES[key]
    for check in ([str(TH / "check.py")], ["tools/check.py", "periodicals/theodor"]):
        subprocess.run([sys.executable, *check, *keys], check=True, cwd=ROOT)
    note = (f"תרגום מכונה ראשון מגרמנית מתוך {journal}, {pages}. {special} "
            "מספרי העמודים של המקור ותוספות המתרגם נתונים בסוגריים מרובעים. "
            "הערות השוליים מוספרו ברצף וצוין בהן מקום המובאה במקור. "
            "התרגום טרם נבדק בקריאה שנייה. בסוף הקובץ רוכזו הערות לבדיקה. "
            "לפני ציטוט יש לעיין במקור.")
    if all(not DEF.search((TH / "he" / f"{k}.md").read_text()) for k in keys):
        note = note.replace("הערות השוליים מוספרו ברצף וצוין בהן מקום המובאה במקור. ", "")
    pieces, reviews = zip(*(prepare(key, k) for k in keys))
    main = "\n\n<!-- new work -->\n\n".join(pieces)
    questions = "\n\n".join(reviews)
    notes = DEF.findall(main)
    note_ids = [r[0] for r in notes]
    if len(note_ids) != len(set(note_ids)) or note_ids != CALL.findall(DEF.sub("", main)):
        raise ValueError("Cross-article note inconsistency")
    with tempfile.TemporaryDirectory() as t:
        src, out = Path(t) / "text.md", Path(t) / "word.docx"
        src.write_text(f"# {title}\n\nמאת יהודה תיאודור\n\n{main}\n\n## {ISSUES}\n\n{questions}\n")
        subprocess.run([sys.executable, "export/build_docx.py", str(out), title,
                        "יהודה תיאודור", journal, str(src)], check=True,
                       cwd=ROOT, env={**os.environ, "NOTE": note})
        format_opening(out, key)
        validate(out, key, main, notes, questions)
        target.write_bytes(out.read_bytes())
        print(f"Saved {target}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("article", choices=ARTICLES)
    parser.add_argument("--out", type=Path)
    args = parser.parse_args()
    assemble(args.article, args.out or ROOT / "export" / f"theodor-{args.article}.docx")
