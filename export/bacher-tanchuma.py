"""Build Bacher's signed 1885 review with the original questions for checking."""
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile

from theodor import ROOT, ISSUES, PG, format_opening, validate


def run():
    directory = ROOT / "bacher-mgwj"
    title = "על מהדורת התנחומא של בובר"
    author = "בנימין זאב בכר"
    ref = "W. Bacher, Zu Buber’s Tanchuma-Ausgabe, MGWJ 34 (1885), עמ׳ 551–554"
    de = (directory / "de/tanchuma.md").read_text()
    he = (directory / "he/tanchuma.md").read_text()
    if PG.findall(de) != PG.findall(he) or PG.findall(he) != list(map(str, range(551, 555))):
        raise ValueError("Review page order")
    for source, text in zip(PG.split(de)[2::2], PG.split(he)[2::2]):
        for phrase in re.findall("[א-ת״׳]+(?: [א-ת״׳]+)*", source):
            if phrase not in text:
                raise ValueError(f"Check Hebrew text {phrase}")
    if len(re.findall(r"^\*\*״", he, re.M)) != 18:
        raise ValueError("Expected eighteen headwords")
    main = he[he.index("<!-- p. 551 -->"):].strip()
    review = (directory / "he/tanchuma.doubts.md").read_text().partition("\n")[2].strip()
    intro = (f"תרגום מכונה ראשון מגרמנית מתוך {ref}. המאמר דן בזיהוי החכמים ברשימתו של בובר. "
             "מספרי העמודים של המקור ותוספות המתרגם נתונים בסוגריים מרובעים. "
             "בסוף הקובץ רוכזו הערות לבדיקה. התרגום טרם נבדק בקריאה שנייה. לפני ציטוט יש לעיין במקור.")
    subprocess.run([sys.executable, "tools/check.py", "bacher-mgwj", "tanchuma"], check=True, cwd=ROOT)
    with tempfile.TemporaryDirectory() as temp:
        infile, export = Path(temp) / "text.md", Path(temp) / "review.docx"
        infile.write_text(f"# {title}\n\nמאת {author}.\n\n{main}\n\n## {ISSUES}\n\n{review}\n")
        subprocess.run([sys.executable, "export/build_docx.py", str(export), title, author, ref,
                        str(infile)], check=True, cwd=ROOT, env={**os.environ, "NOTE": intro})
        format_opening(export, "tanchuma")
        validate(export, "tanchuma", main, [], review)
        (ROOT / "export/bacher-tanchuma.docx").write_bytes(export.read_bytes())


if __name__ == "__main__":
    run()
