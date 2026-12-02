#!/usr/bin/env python3
"""auditar_vinculos.py · Lista los vínculos externos de un MdC y las celdas que usan los que apuntan a un patrón.
Uso: python auditar_vinculos.py <archivo.xlsx> [patrón=Independiente]
Sirve para ver cómo está armado "el libro": qué celdas de cada MdC leen del Independiente."""
import zipfile,re,sys,openpyxl,collections,urllib.parse
def extmap(f):
    z=zipfile.ZipFile(f); wb=z.read('xl/workbook.xml').decode(); rels=z.read('xl/_rels/workbook.xml.rels').decode()
    rid2t={m.group(1):m.group(2) for m in re.finditer(r'Id="([^"]+)"[^>]*Target="([^"]+)"',rels)}
    rid2t.update({m.group(2):m.group(1) for m in re.finditer(r'Target="([^"]+)"[^>]*Id="([^"]+)"',rels)})
    out={}
    for i,rid in enumerate(re.findall(r'<externalReference r:id="([^"]+)"',wb),1):
        p='xl/'+rid2t[rid].lstrip('/').replace('xl/','')
        rp=p.replace('externalLinks/','externalLinks/_rels/')+'.rels'
        t=re.findall(r'Target="([^"]+)"',z.read(rp).decode())
        out[i]=urllib.parse.unquote(t[0]) if t else '?'
    return out
import warnings; warnings.filterwarnings('ignore')
f=sys.argv[1]; key=sys.argv[2] if len(sys.argv)>2 else 'Independiente'
em=extmap(f); idx=[i for i,t in em.items() if key in t and 'BBVA' in t]
print('links con',key,':',{i:em[i][-90:] for i in idx})
wb=openpyxl.load_workbook(f,read_only=True)
cnt=collections.Counter(); ex=collections.defaultdict(list)
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            v=c.value
            if isinstance(v,str) and v.startswith('='):
                for i in idx:
                    if f'[{i}]' in v: cnt[ws.title]+=1; ex[ws.title].append((c.coordinate,v[:90]))
print(dict(cnt))
for s,l in ex.items(): print(s,l[:6], '...', l[-2:] if len(l)>6 else '')
