"""Sections -> a temporary folder, ready for build_docx.py: small images at the height of the line, <sup>, <u> and <br> kept.
usage: prep.py OUTDIR FILE.md ...   (image paths are relative to the section's own folder)"""
import os,re,sys
from PIL import Image
out,*files=sys.argv[1:]
def img(m,base):
    p=os.path.abspath(os.path.join(base,m[2])); w,h=Image.open(p).size
    size='width=14cm' if h>300 else f'height={h*.0045:.2f}cm'      # a printed line is about 100 pixels high in the cut-out letters
    return f'![{re.sub(chr(91)+"]["+chr(93),"",m[1])}](<{p}>){{{size}}}'
for f in files:
    s=open(f,encoding='utf8').read()
    s=re.sub(r'!\[(.*?)\]\(([^)]*)\)',lambda m:img(m,os.path.dirname(f)),s)
    s=re.sub(r'<sup>(.*?)</sup>',r'^\1^',s); s=re.sub(r'<u>(.*?)</u>',r'[\1]{.underline}',s)
    s=re.sub(r'<br ?/?>','`<w:r><w:br/></w:r>`{=openxml}',s)
    open(os.path.join(out,os.path.basename(f)),'w',encoding='utf8').write(s)
