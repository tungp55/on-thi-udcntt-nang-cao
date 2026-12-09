import re,json,sys,glob,os,html
from bs4 import BeautifulSoup
d=sys.argv[1]
exams=[];bank={}
for f in sorted(glob.glob(d+'/*.html')):
    s=BeautifulSoup(open(f,encoding='utf8').read(),'html.parser')
    form=s.find('form'); tables=form.find_all('table',recursive=True)
    qs=[]
    i=0
    while i<len(tables):
        t=tables[i]; tds=t.find_all('td')
        if tds and re.match(r'\s*\d+\s*:',tds[0].get_text()):
            qhtml=''.join(str(c) for c in tds[1].contents).strip()
            qid=t.find('input',id=re.compile('^NG'))['id'][2:]
            opts=[];ans=None
            for k,inp in enumerate(tables[i+1].find_all('input',type='radio')):
                lab=tables[i+1].find('label',attrs={'for':inp['id']})
                opts.append(''.join(str(c) for c in lab.contents).strip())
                if re.search(r"abc\('[^']*',\s*1",inp['onclick']): ans=k
            q={'id':qid,'q':qhtml,'opts':opts,'ans':ans}
            qs.append(qid); bank[qid]=q; i+=2
        else: i+=1
    exams.append({'name':os.path.basename(f)[:-5],'qs':qs})
print(len(bank),[len(e['qs']) for e in exams],file=sys.stderr)
json.dump({'exams':exams,'bank':bank},open(sys.argv[2],'w'),ensure_ascii=False)
