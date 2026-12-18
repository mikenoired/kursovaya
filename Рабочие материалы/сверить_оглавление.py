from docx import Document
from pypdf import PdfReader
from pathlib import Path
import re
b=Path(__file__).parent
d=Document(b/'Курсовая_исправление.docx')
r=PdfReader(b/'Курсовая_проверка_3.pdf')
def norm(s): return re.sub(r'\s+','',s).casefold()
pages=[norm(p.extract_text() or '') for p in r.pages]
toc=next(p for p in d.paragraphs if '3.11 Выводы по третьей главе' in p.text and '\t' in p.text)
lines=toc.text.split('\n'); missing=[]
for i,line in enumerate(lines):
 if '\t' not in line: continue
 title,number=line.rsplit('\t',1)
 if not number.strip().isdigit(): continue
 needle='Приложение А' if title=='Приложения' else title
 hits=[j+1 for j,t in enumerate(pages) if j>=3 and norm(needle) in t]
 if not hits: missing.append(title); continue
 lines[i]=title+'\t'+str(hits[0])
 print(title,'=>',hits[0])
if missing: raise Exception('Не найдены заголовки: '+repr(missing))
toc.runs[0].text='\n'.join(lines)
for run in toc.runs[1:]:run.text=''
d.save(b/'Курсовая_исправление.docx')
