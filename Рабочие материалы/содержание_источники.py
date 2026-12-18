from docx import Document
from pathlib import Path
import re
p=Path(__file__).parent/'Курсовая_исправление.docx'
d=Document(p)
def settext(p,s):
    p.runs[0].text=s
    for r in p.runs[1:]: r.text=''
ps=d.paragraphs
toc=next(p for p in ps if '3.5 Выводы по третьей главе' in p.text and '\t' in p.text)
lines=toc.text.split('\n')
old=next(s for s in lines if s.startswith('3.5 Выводы'))
lines.remove(old)
for i,s in enumerate(lines):
    m=re.match(r'3\.(\d+)',s)
    if m and int(m.group(1))>=6: lines[i]=re.sub(r'^3\.\d+', '3.'+str(int(m.group(1))-1),s)
idx=next(i for i,s in enumerate(lines) if s.startswith('3.10 Анализ'))
lines.insert(idx+1,old.replace('3.5 ','3.11 ',1))
settext(toc,'\n'.join(lines))
# Bibliography: documentation, then textbooks and the methodological guide.
ps=d.paragraphs
head=next(i for i,p in enumerate(ps) if p.text=='СПИСОК ИСПОЛЬЗОВАННОЙ ЛИТЕРАТУРЫ' and p.style.name=='Heading 1')
items=ps[head+1:head+7]
for i in [2,3,4,0,1,5]:
    items[-1]._p.addnext(items[i]._p) if False else None
anchor=ps[head]._p
for i in [2,3,4,0,1,5]:
    anchor.addnext(items[i]._p); anchor=items[i]._p
mapping={'1':'4','2':'5','3':'1','4':'2','5':'3','6':'6'}
for p in d.paragraphs:
    if '[' not in p.text: continue
    s=re.sub(r'\[([^\]]+)\]',lambda m:'['+re.sub(r'(?<!\d)\d+(?=\s*(?:,\s*с\.|;|\]))',lambda n:mapping.get(n.group(),n.group()),m.group(1)+']')[:-1]+']',p.text)
    # Simple citations such as [3] have no internal closing bracket in the match.
    if s!=p.text: settext(p,s)
d.save(p.part.package if False else Path(__file__).parent/'Курсовая_исправление.docx')
