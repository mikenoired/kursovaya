from docx import Document
from pathlib import Path
from docx.enum.text import WD_BREAK
b=Path(__file__).parent
p=b/'Курсовая_исправление.docx'
d=Document(p)
chapter=next(x for x in d.paragraphs if x.style.name=='Heading 1' and x.text.startswith('3 РЕАЛИЗАЦИЯ'))
chapter.paragraph_format.page_break_before=True
for t in d.tables:
 for row in t.rows:
  if row.cells[0].text.strip() in ('Оборудование.Стоимость','Обслуживание.Стоимость_ремонта'):
   c=row.cells[1]
   for para in c.paragraphs:
    if 'Денежный' in para.text:
     for run in para.runs:run.text=run.text.replace('Денежный','Числовой (Double)')
d.save(p)
