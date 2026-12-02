import re
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl

def map_col(c, row_is_1=False):
    i = ci(c)
    if i <= ci('L'): return c
    if i <= ci('BY'): return gl(i+4)
    return c

REF = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")
def remap_formula(f):
    tok = Tokenizer(f)
    out = []
    for t in tok.items:
        v = t.value
        if t.type == 'OPERAND' and t.subtype == 'RANGE':
            if '!' in v:
                v = re.sub(r"\[\d+\]", "", v)
                sh, rng = v.split('!',1)
                if not sh.startswith("'"): sh = "'" + sh + "'"
                v = sh + '!' + rng
            else:
                v = REF.sub(lambda m: m.group(1)+map_col(m.group(2), m.group(4)=='1')+m.group(3)+m.group(4), v)
        out.append(v)
    return '=' + ''.join(out)

def norm_ext(f):
    """strip external-workbook index so [22]LS1!G246 -> 'LS1'!G246"""
    if not (isinstance(f,str) and f.startswith('=')): return f
    if not re.search(r"\[\d+\]", f): return f
    tok = Tokenizer(f); out=[]
    for t in tok.items:
        v=t.value
        if t.type=='OPERAND' and t.subtype=='RANGE' and '!' in v:
            v=re.sub(r"\[\d+\]","",v); sh,rng=v.split('!',1)
            if not sh.startswith("'"): sh="'"+sh+"'"
            v=sh+'!'+rng
        out.append(v)
    return '='+''.join(out)

def remap_integral(cells):
    """cells: dict addr->value of Integral Dimensionamiento. returns standardized dict for rows 3..79 (other rows copied)."""
    out = {}
    for a, v in cells.items():
        m = re.match(r"([A-Z]+)(\d+)$", a); c, r = m.group(1), int(m.group(2))
        if 3 <= r <= 79:
            i = ci(c)
            if c in ('BZ','CA','CB','CC'):
                continue
            nc = map_col(c)
            if isinstance(v, str) and v.startswith('='): v = remap_formula(v)
            out[f"{nc}{r}"] = v
        else:
            out[a] = norm_ext(v)
    return out
