from docx import Document
from pathlib import Path

root=Path(__file__).parent.parent
d=Document(root/'Курсовая_работа_Веткаль_ММ.docx')
def replace(p,old,new):
    text=p.text
    if text.count(old)!=1: raise ValueError(f'Фрагмент не найден: {old}')
    p.runs[0].text=text.replace(old,new)
    for r in p.runs[1:]: r.text=''

p=next(p for p in d.paragraphs if p.text.startswith('Контрольный набор содержит 12 карточек общей стоимостью'))
replace(p,'бухгалтерия — 272 000 рублей, отдел кадров — 101 800 рублей, ИТ-отдел — 104 800 рублей, отдел продаж — 27 800 рублей',
          'бухгалтерия — 174 500 рублей, отдел кадров — 120 300 рублей, ИТ-отдел — 104 800 рублей, отдел продаж — 106 800 рублей')
p=next(p for p in d.paragraphs if p.text.startswith('В журнале обслуживания зарегистрированы четыре события'))
replace(p,'Запрос «Контроль перемещений» выявляет два расхождения между последним событием и текущей карточкой: для единицы № 2 различается ответственный, для № 11 — кабинет и ответственный. Данные учебные; правильные значения требуют уточнения.',
          'Карточки единиц № 2 и № 11 приведены в соответствие с последними записями истории. Запрос «Контроль перемещений» после сверки не возвращает расхождений. Данные контрольного набора являются учебными.')
values={'Бухгалтерия':('3','174 500'),'Отдел кадров':('4','120 300'),'Отдел продаж':('2','106 800')}
found=set()
for table in d.tables:
    for row in table.rows:
        name=row.cells[0].text.strip()
        if name in values:
            for cell,val in zip(row.cells[1:3],values[name]):
                ps=cell.paragraphs
                if not ps or not ps[0].runs: raise ValueError(name)
                ps[0].runs[0].text=val
                for r in ps[0].runs[1:]:r.text=''
            found.add(name)
if found!=set(values):raise ValueError(f'Строки приложения: {found}')
d.save(root/'Рабочие материалы'/'Курсовая_после_перемещений.docx')
