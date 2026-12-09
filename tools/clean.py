import re
JUNK=r"[*?rXJAÀÁ•■«wi^s1'/\.\->|,]{1,2}"
def clean(s):
    # remove runs of >=3 junk tokens (single/double odd chars separated by spaces)
    s=re.sub(r'(?:(?<=\s)|^)(?:'+JUNK+r'\s+){3,}', '', s)
    s=s.replace('^',' → ').replace('Deíìne','Define').replace('Eormat','Format').replace('=EHYPERLINK','=HYPERLINK')
    s=re.sub(r'\s+',' ',s).strip()
    return s
if __name__=='__main__':
    import json
    qs=json.load(open('bank.json'))
    for q in qs:
        for t in [q['q']]+q['opts']:
            c=clean(t)
            if c!=re.sub(r'\s+',' ',t).strip(): print(repr(t[:90]),'\n  ->',repr(c[:90]))
