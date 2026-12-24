# pages.ps1이 만든 <이름>-w.pdf와 DOCX의 글자 수를 비교해 고정 행 높이로 잘린 글을 찾는다(PyMuPDF 필요)
# python -X utf8 scripts/measure/clip.py <docx>…
import sys,zipfile,re,pymupdf,html
from collections import Counter
for docx in sys.argv[1:]:
    x=zipfile.ZipFile(docx).read('word/document.xml').decode()
    a=Counter(re.sub(r'\s','',html.unescape(''.join(re.findall(r'<w:t(?: [^>]*)?>([^<]*)</w:t>',x)))))
    d=pymupdf.open(docx[:-5]+'-w.pdf'); b=Counter()
    for p in d: b+=Counter(re.sub(r'\s','',p.get_text(clip=pymupdf.INFINITE_RECT())))
    miss={k:v-b[k] for k,v in a.items() if v>b[k] and '가'<=k<='힣'}
    print(docx.split('/')[-1],len(d),'missing Hangul letters',sum(miss.values()),'of',sum(a.values()))
