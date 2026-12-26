"""Keep all drawings and adjacent text in mixed Word runs."""
import html,re,subprocess,zipfile,tempfile
from pathlib import Path
from xml.etree import ElementTree as E
from records import asset
def render():
    links={}
    with tempfile.TemporaryDirectory() as tmp:
        doc=Path(tmp)/'grammar.docx'
        with zipfile.ZipFile('export/noeldeke.docx') as src, zipfile.ZipFile(doc,'w') as dst:
            for n in src.namelist():
                b=src.read(n)
                if n.startswith('word/media/'):
                    dest=Path(asset('noeldeke',n[5:]))
                    dest.parent.mkdir(parents=True,exist_ok=True)
                    dest.write_bytes(b)
                    continue
                if n in ('word/document.xml','word/footnotes.xml'):
                    rels=E.fromstring(src.read(n.replace('word/','word/_rels/')+'.rels'))
                    rel={x.get('Id'):x.get('Target') for x in rels}
                    def replace(m):
                        drawing=m.group()
                        i=re.search(r'r:embed="([^"]+)"',drawing)[1]
                        url=asset('noeldeke',rel[i]).split('markdown/he/')[1]
                        width=round(int(re.search(r'wp:extent cx="(\d+)"',drawing)[1])/9525)
                        desc=re.search(r'descr="([^"]*)"',drawing)
                        alt=desc[1] if desc else 'Syriac'
                        token='SYRFIG%05dEND'%len(links)
                        links[token]=f'<img src="{url}" width="{width}" alt="{alt}" />'
                        return '<w:t>'+token+'</w:t>'
                    b=re.sub(r'<w:drawing>.*?</w:drawing>',replace,b.decode(),flags=re.S).encode()
                dst.writestr(n,b)
        text=subprocess.check_output(['pandoc',str(doc),'-t','gfm+footnotes','--wrap=none','--lua-filter=tools/reuse.lua']).decode()
        assert len(links)==text.count('SYRFIG'),(len(links),text.count('SYRFIG'))
        text=re.sub('SYRFIG[0-9]+END',lambda m:links[m.group()],text)
        Path('markdown/he/noeldeke.md').write_text(text)
if __name__=='__main__':render()
