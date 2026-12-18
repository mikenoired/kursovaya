from docx import Document
from docx.shared import Cm, Pt
from PIL import Image, ImageDraw, ImageFont
from pathlib import Path
import re

base=Path(__file__).parent
d=Document(base/'Курсовая_исправление.docx')
def replace(p, old, new):
    text=p.text
    if old not in text: return
    newtext=text.replace(old,new)
    if p.runs:
        p.runs[0].text=newtext
        for r in p.runs[1:]: r.text=''

for p in d.paragraphs:
    replace(p,'Таблица 2 — Описание основных полей модели','Таблица 1 — Описание основных полей модели')
    replace(p,'Таблица 1 — Состав таблиц физической модели','Таблица 2 — Состав таблиц физической модели')
    replace(p,'стоимости — как денежные значения','стоимости — как числовые значения двойной точности')
    replace(p,'Поля стоимости представлены денежным типом, чтобы корректно хранить суммы с фиксированной точностью','Поля стоимости представлены числовым типом двойной точности; для денежных расчётов с фиксированной точностью при развитии базы следует использовать денежный тип')
    replace(p,'Форма истории перемещений фиксирует факт передачи и позволяет просматривать прежние и новые значения ответственного сотрудника и кабинета.','Перемещения регистрируются непосредственно в таблице «Перемещения»; отдельная форма истории пока не создана. Запись события и изменение текущей карточки выполняются оператором отдельно.')
    replace(p,'Результат сортируется сначала по инвентарному номеру, затем по дате ремонта по убыванию, чтобы последнее обращение было видно первым. Пользователь может ограничить выборку конкретным инвентарным номером или интервалом дат.','Результат сортируется сначала по инвентарному номеру, затем по дате ремонта по убыванию, чтобы последнее обращение было видно первым. Ограничение по номеру или датам можно задать средствами фильтрации Access; параметрический запрос не реализован.')
    replace(p,'Для планирования затрат выполняется запрос по ремонтам за период.','Для планирования затрат результаты запроса по ремонтам можно отфильтровать по периоду средствами Access.')
    replace(p,'Ограничения и параметры связей должны быть наглядно отражены на схеме данных Access и в приложении к работе.','Ограничения и параметры связей отражены в концептуальной модели и описании физической схемы; отдельная схема данных Access может быть добавлена при дальнейшем оформлении.')
    if p.text.startswith('В работе применяются анализ предметной области'):
        replace(p,'В работе применяются','Структура и оформление работы определены с учётом методических рекомендаций [6]. В работе применяются')

# Move the premature conclusion to the end of chapter 3, then renumber headings.
ps=d.paragraphs
head=next(p for p in ps if p.style.name=='Heading 2' and p.text.startswith('3.5 Выводы'))
body=head._p.getnext()
conclusion=next(p for p in ps if p.text.strip()=='ЗАКЛЮЧЕНИЕ' and p.style.name=='Heading 1')
conclusion._p.addprevious(head._p); conclusion._p.addprevious(body)
replace(head,'3.5 Выводы','3.11 Выводы')
for p in d.paragraphs:
    if p.style.name=='Heading 2' and re.match(r'^3\.(6|7|8|9|10|11) ',p.text) and 'Выводы' not in p.text:
        m=re.match(r'^3\.(\d+)',p.text); replace(p,m.group(0),'3.'+str(int(m.group(1))-1))

# Diagram is generated from the actual schema, using a local font.
im=Image.new('RGB',(1800,680),'white'); draw=ImageDraw.Draw(im)
font=ImageFont.truetype('C:/Windows/Fonts/times.ttf',35); bold=ImageFont.truetype('C:/Windows/Fonts/timesbd.ttf',36)
boxes=[(30,40,520,185,'ПОДРАЗДЕЛЕНИЯ','PK Код_подразделения'),(650,40,1150,185,'СОТРУДНИКИ','PK Табельный_номер'),(1260,40,1770,185,'КАТЕГОРИИ','PK Код_категории'),(650,270,1150,415,'ОБОРУДОВАНИЕ','PK Инвентарный_номер'),(50,495,560,640,'ОБСЛУЖИВАНИЕ','PK Код_ремонта'),(1240,495,1750,640,'ПЕРЕМЕЩЕНИЯ','PK Код_перемещения')]
for x1,y1,x2,y2,title,key in boxes:
    draw.rectangle((x1,y1,x2,y2),outline='black',width=3); draw.text((x1+15,y1+12),title,font=bold,fill='black'); draw.text((x1+15,y1+75),key,font=font,fill='black')
for a,b in [((520,112),(650,112)),((900,185),(900,270)),((1260,112),(1150,310)),((650,390),(560,530)),((1150,390),(1240,530))]: draw.line([a,b],fill='black',width=4)
draw.text((550,72),'1     N',font=font,fill='black'); draw.text((910,210),'1 : N',font=font,fill='black'); draw.text((1180,200),'1 : N',font=font,fill='black'); draw.text((570,445),'1 : N',font=font,fill='black'); draw.text((1155,445),'1 : N',font=font,fill='black')
img=base/'схема_модели.png'; im.save(img)
caption=next(p for p in d.paragraphs if p.text.startswith('Рисунок 1 —'))
lines=[]; n=caption._p.getnext()
for i in range(6): lines.append(n); n=n.getnext()
caption._p.addprevious(lines[0]); first=lines[0]; first.clear(); from docx.text.paragraph import Paragraph
pp=Paragraph(first,caption._parent); pp.alignment=1; pp.add_run().add_picture(str(img),width=Cm(16))
for x in lines[1:]: x.getparent().remove(x)
p=caption.insert_paragraph_before('Сотрудник связан с перемещениями также в двух ролях: ответственный до передачи и ответственный после передачи (1 : N для каждой роли).')
d.save(base/'Курсовая_исправление.docx')
