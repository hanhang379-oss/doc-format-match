"""Measure a sample PDF's layout: page size, margins, font/size per line, line pitch, indents.
usage: python3 inspect_pdf.py sample.pdf [pages e.g. 1,2,15] ; also renders pages to /tmp/sample-*.png"""
import sys, subprocess, pymupdf, collections
f=sys.argv[1]; pages=[int(x)-1 for x in sys.argv[2].split(',')] if len(sys.argv)>2 else [0,1]
d=pymupdf.open(f); print('pages',len(d),'size(pt)',d[0].rect)
for pn in pages:
    p=d[pn]; xs=[]; ys=[]; fonts=collections.Counter()
    print('== page',pn+1)
    for b in p.get_text('dict')['blocks']:
        if b['type']: continue
        for l in b['lines']:
            t=''.join(s['text'] for s in l['spans']).strip()
            if not t: continue
            s=l['spans'][0]; xs.append(round(l['bbox'][0])); ys.append(round(l['bbox'][1]))
            fonts[(s['font'],round(s['size'],1),'bold' if s['flags']&16 or 'Bold' in s['font'] else '')]+=len(t)
            if len(t)<40 or s['size']>11: print(f"  x={l['bbox'][0]:.0f} y={l['bbox'][1]:.0f} {s['font'][:20]} {s['size']:.1f} | {t[:50]}")
    print('  left x common:',collections.Counter(xs).most_common(3),' right max:',max(round(b[2]) for b in [l for l in []]) if False else '')
    print('  fonts by chars:',fonts.most_common(6))
    ys=sorted(set(ys)); gaps=collections.Counter(b-a for a,b in zip(ys,ys[1:]) if 8<b-a<30); print('  line pitch:',gaps.most_common(3))
subprocess.run(['pdftoppm','-r','70','-png','-f',str(pages[0]+1),'-l',str(pages[-1]+1),f,'/tmp/sample'])
