import pymupdf, re, os
from docx import Document
from docx.shared import Pt, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

import sys
SRC=sys.argv[1]
OUT=sys.argv[2] if len(sys.argv)>2 else 'out.docx'
pdf=pymupdf.open(SRC)
os.makedirs('crops',exist_ok=True)

# page -> regions (y0,y1,kind,name)
# Regions to render as images, per page: (y0, y1, kind, name). kind: 'fig' | 'eq' | 'skip'.
# Find y ranges by rendering pages (pdftoppm) and/or inspect_pdf.py. Example:
# R = {3: [(88, 274, 'fig', 'f1')], 5: [(391, 412, 'eq', 'e1')]}
R={}
SYM={'\uf073':'σ','\uf044':'Δ','\uf03d':'=','\uf0f2':'∫','\uf02d':'−','\uf02b':'+','\uf0d7':'·','\uf061':'α','\uf062':'β','\uf065':'ε','\uf06d':'μ','\uf0b4':'×','\uf0a3':'≤','\uf0b3':'≥','\uf0bb':'≈','\uf0b1':'±'}
def fix(t):
    for k,v in SYM.items(): t=t.replace(k,v)
    return t

doc=Document()
sec=doc.sections[0]
sec.page_width=Mm(155); sec.page_height=Mm(235)
sec.left_margin=sec.right_margin=Mm(16); sec.top_margin=Mm(20); sec.bottom_margin=Mm(18)
st=doc.styles['Normal']; st.font.name='Times New Roman'; st.font.size=Pt(10)
st.element.rPr.rFonts.set(qn('w:eastAsia'),'宋体')
pf=st.paragraph_format; pf.space_before=Pt(0); pf.space_after=Pt(0); pf.line_spacing=Pt(12.5)
TEXTW=Mm(155-32)

def para(kind):
    p=doc.add_paragraph()
    f=p.paragraph_format
    if kind=='body': p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
    elif kind=='bodyi': p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY; f.first_line_indent=Pt(12)
    elif kind=='title': p.alignment=WD_ALIGN_PARAGRAPH.CENTER; f.space_after=Pt(12); f.line_spacing=Pt(18)
    elif kind=='center': p.alignment=WD_ALIGN_PARAGRAPH.CENTER; f.space_after=Pt(4)
    elif kind=='h1': p.alignment=WD_ALIGN_PARAGRAPH.CENTER; f.space_before=Pt(14); f.space_after=Pt(8); f.keep_with_next=True
    elif kind=='h2': f.space_before=Pt(10); f.space_after=Pt(4); f.keep_with_next=True
    elif kind=='cap': p.alignment=WD_ALIGN_PARAGRAPH.CENTER; f.space_before=Pt(3); f.space_after=Pt(8)
    elif kind=='tcap': p.alignment=WD_ALIGN_PARAGRAPH.CENTER; f.space_before=Pt(6); f.space_after=Pt(4); f.keep_with_next=True
    elif kind=='abs': p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY; f.left_indent=Pt(28); f.right_indent=Pt(28); f.space_after=Pt(6); f.line_spacing=Pt(11)
    elif kind=='ref': p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY; f.left_indent=Pt(17); f.first_line_indent=Pt(-17); f.line_spacing=Pt(11)
    elif kind=='small': p.alignment=WD_ALIGN_PARAGRAPH.LEFT; f.line_spacing=Pt(9.5); f.space_before=Pt(10)
    elif kind=='small2': f.line_spacing=Pt(9.5)
    elif kind=='oa': p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY; f.space_before=Pt(14); f.line_spacing=Pt(11)
    return p

def addruns(p,runs):
    for t,b,i,sz,va,col in runs:
        if not t: continue
        r=p.add_run(t); r.font.size=Pt(round(sz*2)/2); r.bold=b or None; r.italic=i or None
        if va=='sub': r.font.subscript=True
        if va=='sup': r.font.superscript=True
        if col: r.font.color.rgb=RGBColor.from_string(col)
        if 'Arial' in str(col or ''): pass

def crop(pg,y0,y1,name,x0=36,x1=404,vert_only=False):
    p=pdf[pg-1]; clip=pymupdf.Rect(x0,y0,x1,y1)
    pix=p.get_pixmap(dpi=300,clip=clip); fn=f'crops/{name}.png'; pix.save(fn)
    # trim whitespace
    from PIL import Image, ImageChops
    im=Image.open(fn).convert('RGB'); bg=Image.new('RGB',im.size,'white')
    bb=ImageChops.difference(im,bg).getbbox()
    if bb:
        pad=12
        if vert_only: bb=(0,bb[1],im.width,bb[3])
        bb=(max(bb[0]-pad,0),max(bb[1]-pad,0),min(bb[2]+pad,im.width),min(bb[3]+pad,im.height)); im=im.crop(bb)
    im.save(fn); return fn, im.width/300*72

def add_img(pg,y0,y1,name,kind):
    lm=40 if pg%2==1 else 54
    fn,wpt=crop(pg,y0,y1,name,*( (lm-1,lm+349) if kind=='eq' else (36,404)),vert_only=(kind=='eq'))
    p=para('center')
    p.paragraph_format.line_spacing=1.0
    if kind=='eq':
        p.paragraph_format.space_before=Pt(4); p.paragraph_format.space_after=Pt(4)
    else: p.paragraph_format.keep_with_next=True; p.paragraph_format.space_before=Pt(6)
    p.add_run().add_picture(fn,width=Pt(min(wpt,TEXTW.pt)))

def cell_set(c,text,bold=False,italic=False,size=9):
    c.text=''; p=c.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing=Pt(11)
    # simple sub-scripts written as X_{..}
    parts=re.split(r'(_\{[^}]*\})',text)
    for s in parts:
        if s.startswith('_{'): r=p.add_run(s[2:-1]); r.font.subscript=True; r.italic=italic
        else: r=p.add_run(s); r.italic=italic
        r.font.size=Pt(size); r.bold=bold or None
    c.vertical_alignment=1

def borders(tbl,rows_bottom):
    # three-line style: top of first, bottom of header, bottom of last
    tblPr=tbl._tbl.tblPr
    b=OxmlElement('w:tblBorders')
    for e in ['top','left','bottom','right','insideH','insideV']:
        x=OxmlElement(f'w:{e}'); x.set(qn('w:val'),'single'); x.set(qn('w:sz'),'4'); x.set(qn('w:color'),'000000'); b.append(x)
    tblPr.append(b)

# ---- text extraction ----
FULL=' '.join(p.get_text() for p in pdf).lower().replace('-\n','#')
cur=None; curkind=None; prev_bottom=None
def flush():
    global cur
    cur=None

def line_runs(l):
    spans=[s for s in l['spans'] if s['text']]
    if not spans: return []
    main=max(s['size'] for s in spans)
    base=max((s['origin'][1] for s in spans if s['size']>=main*0.95),default=spans[0]['origin'][1])
    out=[]
    for s in spans:
        t=fix(s['text']); f=s['font']; fl=s['flags']
        b=bool(fl&16) or 'Bold' in f or 'Bd' in f
        i=bool(fl&2) or 'Italic' in f or 'It' in f[-3:]
        va=None
        if s['size']<main*0.85 and t.strip():
            va='sub' if s['origin'][1]>base+0.5 else 'sup'
        col=None
        if s.get('color',0) not in (0,) and s['color']!=0x231f20:
            c=s['color']; col='%06X'%c
            if col in ('000000','231F20'): col=None
        out.append([t,b,i,main if va else s['size'],va,col])
    return out

def join(runs,new):
    if runs and new:
        last=runs[-1][0]
        m1=re.search(r'([A-Za-z]+)-\s*$',last); m2=re.match(r'\s*([A-Za-z]+)',new[0][0])
        if m1 and m2:
            w=(m1.group(1)+m2.group(1)).lower(); wh=(m1.group(1)+'-'+m2.group(1)).lower()
            keep = m2.group(1)[0].isupper() or (FULL.count(wh)>FULL.count(w))
            runs[-1][0]=re.sub(r'-\s*$','-' if keep else '',last); new[0][0]=new[0][0].lstrip()
        elif not last.endswith(' ') and not new[0][0].startswith(' '):
            runs[-1][0]=last+' '
    runs.extend(new)

paras=[]   # list of [kind, runs]
def start(kind,runs):
    paras.append([kind,runs])

events=[]
for pg in range(1,14):
    page=pdf[pg-1]
    regs=R.get(pg,[])
    items=[]
    for (y0,y1,k,n) in regs: items.append((y0,'reg',(y0,y1,k,n)))
    for b in page.get_text('dict')['blocks']:
        if b['type']!=0: continue
        for l in b['lines']:
            yc=(l['bbox'][1]+l['bbox'][3])/2
            if yc<55: continue
            if any(y0<=yc<=y1 for (y0,y1,k,n) in regs): continue
            txt=''.join(s['text'] for s in l['spans']).strip()
            if not txt: continue
            items.append((l['bbox'][1],'line',(l,b['bbox'])))
    items.sort(key=lambda x:x[0])
    lm=40 if pg%2==1 else 54
    lastline=None
    for y,typ,data in items:
        if typ=='reg':
            events.append(('reg',pg,data)); lastline=None; continue
        l,bb=data
        x0=l['bbox'][0]; runs=line_runs(l)
        txt=''.join(r[0] for r in runs).strip(); size=max(s['size'] for s in l['spans'])
        bold=all(r[1] for r in runs if r[0].strip())
        events.append(('line',pg,(l,x0,lm,runs,txt,size,bold,bb)))

prev=None
for ev in events:
    if ev[0]=='reg':
        _,pg,(y0,y1,k,n)=ev
        paras.append(['REG',(pg,y0,y1,k,n)]); prev=None if k!='eq' else ('eq',0); continue
    _,pg,(l,x0,lm,runs,txt,size,bold,bb)=ev
    y=l['bbox'][1]
    if pg==1 and size>=13.5:
        if prev and prev[0]=='title': join(paras[-1][1],runs)
        else: start('title',runs)
        prev=('title',y); continue
    if pg==1 and txt.startswith(('Qingdong','Lanzhou','E-mail')):
        start('center',runs); prev=('center',y); continue
    if txt.startswith('Abstract') or txt.startswith('Keywords'):
        start('abs',runs); prev=('abs',y); continue
    if prev and prev[0]=='abs' and size<9.5 and pg==1 and y<450:
        join(paras[-1][1],runs); prev=('abs',y); continue
    if prev and prev[0] in ('h1','h2') and abs(y-prev[1])<3:
        paras[-1][1][-1][0]=paras[-1][1][-1][0].rstrip()+'   '; paras[-1][1].extend(runs); continue
    if size>=11.5 and bold:
        start('h1',runs); prev=('h1',y); continue
    if bold and re.match(r'^\d\.\d',txt) and size>=9.5:
        start('h2',runs); prev=('h2',y); continue
    if re.match(r'^(Fig\.|Table) ?\d',txt):
        start('tcap' if txt.startswith('Table') else 'cap',runs); prev=('cap',y,size); continue
    if prev and prev[0]=='cap' and size<9.5 and y-prev[1]<14:
        join(paras[-1][1],runs); prev=('cap',y,size); continue
    if txt.startswith('Open Access') :
        start('oa',runs); prev=('oa',y); continue
    if prev and prev[0]=='oa':
        if x0>lm+8: start('oa',runs)
        else: join(paras[-1][1],runs)
        prev=('oa',y); continue
    if size<8:
        start('small',runs)
        if prev and prev[0]=='small': paras[-1][0]='small2'
        prev=('small',y); continue
    if txt=='References' or re.match(r'^References$',txt):
        start('h1',runs); prev=('h1',y); continue
    if re.match(r'^\d{1,2}\.\s',txt) and size<9.5:
        start('ref',runs); prev=('ref',y); continue
    if prev and prev[0]=='ref':
        join(paras[-1][1],runs); prev=('ref',y); continue
    # body
    indent = x0>lm+6
    if prev and prev[0]=='body' and not indent:
        join(paras[-1][1],runs)
    elif prev is None and paras and paras[-1][0] in ('body','bodyi') and not indent:
        # continuation after region / page break
        join(paras[-1][1],runs)
    else:
        start('bodyi' if indent else 'body',runs)
    paras[-1][0]=paras[-1][0] if paras[-1][0] in ('body','bodyi') else paras[-1][0]
    prev=('body',y)

for kind,content in paras:
    if kind=='REG':
        pg,y0,y1,k,n=content
        if k in('fig','eq'): add_img(pg,y0,y1,n,k)
        continue
    p=para(kind)
    if kind=='h1':
        for r in content: r[3]=12; r[1]=True
    if kind=='title':
        for r in content: r[3]=14; r[1]=True
    addruns(p,content)

doc.save(OUT)
print(len(paras))
