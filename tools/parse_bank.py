import docx,sys,json,re
d=docx.Document(sys.argv[1])
body=d.element.body
out=[];heading=None
from docx.table import Table
from docx.text.paragraph import Paragraph
for el in body.iterchildren():
    tag=el.tag.split('}')[1]
    if tag=='p':
        t=Paragraph(el,d).text.strip()
        if t: heading=t; print('H:',t,file=sys.stderr)
    elif tag=='tbl':
        tb=Table(el,d)
        for r in tb.rows[1:]:
            c=[x.text.strip() for x in r.cells]
            out.append({'sec':heading,'cells':c})
json.dump(out,open(sys.argv[2],'w'),ensure_ascii=False)
print(len(out),file=sys.stderr)
