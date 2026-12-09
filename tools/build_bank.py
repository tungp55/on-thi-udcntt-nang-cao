import json,re,sys,unicodedata
raw=json.load(open('bank_raw.json'))
def cl(s):
    s=s.replace('\t',' ').replace('\n',' ')
    s=re.sub(r'\s+',' ',s).strip()
    return unicodedata.normalize('NFC',s)
qs=[]
for r in raw:
    c=r['cells']
    if c[0].strip()=='' and qs:
        prev=qs[-1]
        for k,idx in (('q',2),):
            if c[idx].strip(): prev['q']+=' '+cl(c[idx])
        for j in range(4):
            if c[3+j].strip(): prev['opts'][j]+=' '+cl(c[3+j])
        if c[7].strip(): prev['level']+=cl(c[7])
        continue
    mod=re.search(r'IU0\d',r['sec']).group(0)
    qs.append({'n':cl(c[0]),'code':cl(c[1]),'mod':mod,'q':cl(c[2]),'opts':[cl(x) for x in c[3:7]],'level':cl(c[7])})
for q in qs:
    q['level']=q['level'].replace(' ','')
print(len(qs),file=sys.stderr)
import collections
print(collections.Counter(q['mod'] for q in qs),file=sys.stderr)
print(collections.Counter('.'.join(q['code'].split('.')[:2]) for q in qs),file=sys.stderr)
print(collections.Counter(q['level'] for q in qs),file=sys.stderr)
json.dump(qs,open('bank.json','w'),ensure_ascii=False,indent=0)
