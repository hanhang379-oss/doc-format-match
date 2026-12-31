import docx, re, os
from docx.oxml.ns import qn
import sys
SRC=sys.argv[1]
OUT=sys.argv[2] if len(sys.argv)>2 else 'paper.typ'
d=docx.Document(SRC)
os.makedirs('img',exist_ok=True)

def esc(t):
    return re.sub(r'([\\#*_`$<>@\[\]~"/])',r'\\\1',t)

def runs_to_typ(p, cite=True):
    out=''
    for r in p.runs:
        t=r.text
        if not t: continue
        e=esc(t)
        if r.font.subscript: e=f'#sub[{e}]'
        elif r.font.superscript: e=f'#super[{e}]'
        if r.italic: e=f'#emph[{e}]'
        if r.bold: e=f'#strong[{e}]'
        out+=e
    out=out.replace('#emph[ ]',' ')
    if cite:
        out=re.sub(r'\s?\\\[(\d+(?:[,，\-–]\d+)*)\\\]',lambda m:'#super[\\['+m.group(1)+'\\]]',out)
    return out

EN_ABS=""  # optional: English abstract text, e.g. "Abstract: ..."
EN_KW=""   # optional: "Keywords: ..."

def tbl_to_typ(tbl):
    """Generic docx table -> three-line typst table (handles gridSpan / vMerge)."""
    W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    rows=tbl.findall(W+'tr'); grid=[]
    for tr in rows:
        r=[]
        for tc in tr.findall(W+'tc'):
            pr=tc.find(W+'tcPr'); span=1; vm=None
            if pr is not None:
                g=pr.find(W+'gridSpan'); span=int(g.get(W+'val')) if g is not None else 1
                v=pr.find(W+'vMerge'); vm=(v.get(W+'val') or 'continue') if v is not None else None
            txt=''.join(t.text or '' for t in tc.iter(W+'t'))
            r.append([txt,span,vm,1])
        grid.append(r)
    # compute rowspans
    ncol=max(sum(c[1] for c in r) for r in grid)
    def colpos(r):
        p=0; out=[]
        for c in r: out.append(p); p+=c[1]
        return out
    pos=[colpos(r) for r in grid]
    for i,r in enumerate(grid):
        for j,c in enumerate(r):
            if c[2]=='restart':
                k=i+1
                while k<len(grid):
                    m=[x for x,p in zip(grid[k],pos[k]) if p==pos[i][j]]
                    if m and m[0][2]=='continue': c[3]+=1; k+=1
                    else: break
    cells=[]
    for i,r in enumerate(grid):
        line=[]
        for c in r:
            if c[2]=='continue': continue
            a=[]
            if c[1]>1: a.append(f'colspan: {c[1]}')
            if c[3]>1: a.append(f'rowspan: {c[3]}')
            body='['+esc(c[0])+']'
            line.append(f'table.cell({", ".join(a)}){body}' if a else body)
        cells.append(', '.join(line)+',')
        if i==0: cells.append('table.hline(stroke: 0.5pt),')
    return (f'#figure(kind: table, supplement: none, table(columns: {ncol}, align: center+horizon, stroke: none, inset: (x: 6pt, y: 3.2pt),\n'
            'table.hline(stroke: 1pt),\n'+'\n'.join(cells)+'\ntable.hline(stroke: 1pt),\n))')

body=[]
eqn=[0]
EQS=[]  # optional: typst math for each equation image, in order, e.g. [r'sigma = F \/ d^2']
imgn=0; tabn=0; inrefs=False
for el in d.element.body.iterchildren():
    tag=el.tag.split('}')[1]
    if tag=='tbl':
        tabn+=1; tb=tbl_to_typ(el)
        cap=body.pop() if body and body[-1].startswith('#cap[表') else ''
        body.append('#block(breakable: false, above: 8pt, below: 8pt)['+cap+'\n'+tb+']'); continue
    if tag!='p': continue
    p=docx.text.paragraph.Paragraph(el,d)
    blips=el.findall('.//'+qn('a:blip'))
    if blips:
        for b in blips:
            rid=b.get(qn('r:embed')); part=d.part.related_parts[rid]
            imgn+=1; fn=f'img/i{imgn}.png'; open(fn,'wb').write(part.blob)
            ext=el.find('.//'+qn('wp:extent')); wpt=int(ext.get('cx'))/12700; hpt=int(ext.get('cy'))/12700
            if hpt/wpt<0.16:
                eqn[0]+=1
                if eqn[0]<=len(EQS): body.append(f'#eq({eqn[0]}, $ {EQS[eqn[0]-1]} $)')
                else: body.append(f'#block(width: 100%, above: 6pt, below: 6pt, align(center, image("{fn}", width: 100%)))')
            else:
                w=wpt*(0.72 if hpt>300 else 0.95)
                body.append(f'#block(width: 100%, above: 8pt, below: 2pt, sticky: true, align(center, image("{fn}", width: {w:.1f}pt)))')
        continue
    t=p.text.strip()
    if not t: continue
    if len(body)==0:
        body.append(f'#align(center, text(size: 16pt, weight: "bold")[{esc(t)}])\n#v(10pt)'); continue
    if t.startswith('摘要：'):
        rest=esc(t[3:])
        body.append(f'#par[#strong[摘要：]{rest}]'); continue
    if t.startswith('关键词：'):
        body.append(f'#par[#strong[关键词：]{esc(t[4:])}]')
        body.append('#v(8pt)')
        if EN_ABS: body.append(f'#par[#strong[Abstract:]{esc(EN_ABS.split(":",1)[-1])}]')
        if EN_KW: body.append(f'#par[#strong[Keywords:]{esc(EN_KW.split(":",1)[-1])}]')
        body.append('#v(6pt)'); continue
    if t=='参考文献':
        inrefs=True; body.append('#pagebreak(weak: true)\n#text(size: 14pt)[参考文献]\n#v(4pt)'); continue
    if inrefs:
        m=re.match(r'^(?:\[(\d+)\]|(\d+)\.)\s*(.*)$',t)
        n=m.group(1) or m.group(2); rest=m.group(3)
        rest=re.sub(r'\s+',' ',rest).replace('– ','–')
        doi=None
        mm=re.search(r'\s*DOI:\s*(10\.\S+?)\.?$',rest)
        if mm: doi=mm.group(1); rest=rest[:mm.start()]
        s=f'\\[{n}\\] '+esc(rest)
        if doi: s+=f'#link("https://doi.org/{doi}")[#text(fill: blue)[#underline[{esc("https://doi.org/"+doi)}]]]'
        body.append(f'#refpar[{s}]'); continue
    m=re.match(r'^(\d+)\u3000(.*)$',t)
    if m: body.append(f'#h1[{m.group(1)} {esc(m.group(2))}]'); continue
    m=re.match(r'^(\d+\.\d+)\u3000(.*)$',t)
    if m: body.append(f'#h2[{m.group(1)} {esc(m.group(2))}]'); continue
    m=re.match(r'^(图|表) ?(\d+)\u3000(.*)$',t)
    if m:
        txt=esc(m.group(3))
        body.append(f'#cap[{m.group(1)}{m.group(2)} {txt}]'); continue
    body.append(f'#par[{runs_to_typ(p)}]')

pre=r'''#set page(paper: "a4", margin: (top: 2.5cm, bottom: 2.5cm, left: 2cm, right: 1.9cm), footer: context align(center, text(size: 9pt)[#counter(page).display()]))
#set text(font: ("Liberation Serif", "Noto Serif SC"), size: 10.5pt, lang: "zh", region: "cn")
#set par(justify: true, first-line-indent: (amount: 2em, all: true), leading: 5.2pt, spacing: 5.2pt)
#show strong: set text(weight: "bold")
#set figure(gap: 0pt)
#let h1(body) = block(above: 14pt, below: 8pt, sticky: true, text(size: 14pt, weight: "bold", body))
#let h2(body) = block(above: 10pt, below: 6pt, sticky: true, text(size: 12pt, weight: "bold", body))
#let cap(body) = block(above: 4pt, below: 8pt, width: 100%, align(center, text(size: 9pt, weight: "bold", body)))
#let eq(n, body) = block(above: 6pt, below: 6pt, grid(columns: (1fr, auto, 1fr), [], body, align(right + horizon)[(#n)]))
#let refpar(body) = block(above: 0pt, below: 3pt, inset: (left: 21pt), par(first-line-indent: (amount: 21pt, all: true), justify: true, body))
'''
src=pre+'\n'.join(body)
# table caption should sit above table: already ordered caption then table
open(OUT,'w').write(src)
print(imgn,tabn,len(body))
