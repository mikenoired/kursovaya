from docx import Document
from pypdf import PdfReader
from pathlib import Path
import re
b=Path(__file__).parent
d=Document(b/'Курсовая_после_перемещений.docx')
r=PdfReader(b/'Курсовая_после_перемещений.pdf')
def norm(s):return re.sub(r'\s+','',s).casefold()
pages=[norm(p.extract_text() or '') for p in r.pages]
toc=next(p.text for p in d.paragraphs if '3.11 Выводы по третьей главе' in p.text and '\t' in p.text)
errors=[];count=0
for line in toc.split('\n'):
 if '\t' not in line:continue
 title,num=line.rsplit('\t',1)
 if not num.isdigit():continue
 count+=1
 needle='Приложение А' if title=='Приложения' else title
 hits=[i+1 for i,s in enumerate(pages) if i>=3 and norm(needle) in s]
 if not hits or hits[0]!=int(num): errors.append((title,num,hits))
print('Pages:',len(r.pages),'TOC entries:',count,'mismatches:',errors)
if errors:raise SystemExit(1)


