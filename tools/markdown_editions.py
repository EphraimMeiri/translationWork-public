"""Run from repository root with Pandoc 3.6 and Python 3. Optional arguments: names of editions to rebuild."""
import re,subprocess,sys,zipfile,concurrent.futures
from pathlib import Path
he=Path('markdown/he')
he.mkdir(parents=True,exist_ok=True)
def convert(p):
    name=p.stem
    if name=="noeldeke":
        import syriac
        return syriac.render()
    cmd=['pandoc','../../'+str(p),'-t','gfm+footnotes','--wrap=none','--lua-filter=../../tools/reuse.lua']
    with zipfile.ZipFile(p) as z:
        if any(x.startswith('word/media/') for x in z.namelist()):cmd+=['--extract-media='+name]
    s=subprocess.check_output(cmd,cwd=he).decode()
    (he/(name+'.md')).write_text(s)
with concurrent.futures.ThreadPoolExecutor(3) as pool:
    list(pool.map(convert,sorted(p for p in Path('export').glob('*.docx') if len(sys.argv)<2 or p.stem in sys.argv[1:])))
