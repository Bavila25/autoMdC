#!/usr/bin/env python3
"""comparar_versiones.py · Diferencias de contenido (fórmulas/constantes) entre dos versiones de un MdC, hoja por hoja.
Ignora el renumerado de vínculos externos [n]. Uso: python comparar_versiones.py <anterior.xlsx> <nuevo.xlsx>"""
import openpyxl,sys,re,warnings
warnings.filterwarnings('ignore')
from openpyxl.utils import get_column_letter as L
def load(f):
    wb=openpyxl.load_workbook(f,read_only=True)
    out={}
    for ws in wb:
        d={}
        for i,row in enumerate(ws.iter_rows(values_only=True),1):
            for j,v in enumerate(row,1):
                if v is not None: d[f'{L(j)}{i}']=getattr(v,'text',v)
        out[ws.title]=d
    return out
A,B=load(sys.argv[1]),load(sys.argv[2])
norm=lambda v: re.sub(r'\[\d+\]','[x]',v) if isinstance(v,str) else v
for s in sorted(set(A)|set(B)):
    if s not in A or s not in B: print('hoja solo en uno:',s,s in A,s in B); continue
    x,y=A[s],B[s]
    d=[(k,x.get(k),y.get(k)) for k in set(x)|set(y) if norm(x.get(k))!=norm(y.get(k)) and not(isinstance(x.get(k),(int,float)) and isinstance(y.get(k),(int,float)) and abs(x.get(k)-y.get(k))<1e-9)]
    if d:
        print(f'-- {s}: {len(d)}')
        for t in sorted(d,key=lambda t:(int(re.sub(r"[A-Z]","",t[0])),t[0]))[:15]: print('   ',t[0],repr(t[1])[:70],'->',repr(t[2])[:70])
