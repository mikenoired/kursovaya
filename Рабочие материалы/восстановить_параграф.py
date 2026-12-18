from docx import Document
from pathlib import Path
from copy import deepcopy
b=Path(__file__).parent
orig=Document(b/'Курсовая_до_правок.docx')
d=Document(b/'Курсовая_исправление.docx')
a=orig.paragraphs
i=next(i for i,p in enumerate(a) if p.text.startswith('2.3 Логическая модель'))
anchor=next(p for p in d.paragraphs if p.text.startswith('Рисунок 1 —'))._p
for p in a[i:i+5]:
 node=deepcopy(p._p);anchor.addnext(node);anchor=node
d.save(b/'Курсовая_исправление.docx')
