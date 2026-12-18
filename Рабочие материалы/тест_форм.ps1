$ErrorActionPreference='Stop'
$path=(Resolve-Path 'Рабочие материалы\База_формы_тест.accdb').Path
$app=New-Object -ComObject Access.Application
try {
 $app.OpenCurrentDatabase($path,$false)
 $db=$app.CurrentDb()
 $app.DoCmd.OpenForm('Оборудование',0)
 $app.DoCmd.GoToRecord(2,'Оборудование',5)
 $f=$app.Forms.Item('Оборудование')
 $f.Controls.Item('Наименование').Value='ТЕСТОВОЕ ОБОРУДОВАНИЕ'
 $f.Controls.Item('Модель').Value='Тест'
 $f.Controls.Item('Стоимость').Value=1234
 $f.Controls.Item('Статус').Value='В работе'
 $f.Controls.Item('Табельный_номер').Value=1
 $f.Controls.Item('КатегорияВыбор').Value=1
 $f.Controls.Item('СерийныйНомерПоле').Value='TEST-123'
 $f.Controls.Item('КабинетПоле').Value='101'
 $f.Dirty=$false
 $id=[int]$f.Controls.Item('Инвентарный_номер').Value
 Write-Output "Создана карточка через форму: $id"
 $sub=$f.Controls.Item('Внедренный18');$sub.SetFocus();$app.DoCmd.GoToRecord(-1,'',5)
 $sf=$sub.Form
 foreach($c in $sf.Controls){Write-Output ('ПОЛЕ РЕМОНТА '+$c.Name)}
 $sf.Controls.Item('Дата_ремонта').Value=[datetime]'2026-12-10'
 $sf.Controls.Item('Описание').Value='ТЕСТ РЕМОНТА'
 $sf.Controls.Item('Стоимость_ремонта').Value=300
 $sf.Dirty=$false
 $r=$db.OpenRecordset('SELECT COUNT(*) FROM Обслуживание WHERE Инвентарный_номер='+$id+" AND Описание='ТЕСТ РЕМОНТА'")
 if($r.Fields.Item(0).Value -ne 1){throw 'Ремонт не связан с карточкой'};$r.Close()
 Write-Output 'Ремонт сохранён и связан с карточкой'
 $app.DoCmd.OpenForm('Учёт_перемещений',0)
 $m=$app.Forms.Item('Учёт_перемещений')
 $rs=$m.RecordsetClone;$rs.FindFirst('Инвентарный_номер='+$id);$m.Bookmark=$rs.Bookmark;$rs.Close()
 $sub=$m.Controls.Item('ЖурналПеремещений');$sub.SetFocus();$app.DoCmd.GoToRecord(-1,'',5)
 $mf=$sub.Form
 $mf.Controls.Item('Дата_перемещения').Value=[datetime]'2026-12-10'
 $mf.Controls.Item('Кабинет_откуда').Value='101'
 $mf.Controls.Item('Кабинет_куда').Value='202'
 $mf.Controls.Item('Ответственный_до').Value=1
 $mf.Controls.Item('Ответственный_после').Value=2
 $mf.Controls.Item('Основание').Value='Тестовая передача'
 $mf.Dirty=$false
 $m.Controls.Item('ТекущийОтветственный').Value=2
 $m.Controls.Item('ТекущийКабинет').Value='202'
 $m.Dirty=$false
 $r=$db.OpenRecordset('SELECT Кабинет, Табельный_номер FROM Оборудование WHERE Инвентарный_номер='+$id)
 if($r.Fields.Item('Кабинет').Value -ne '202' -or $r.Fields.Item('Табельный_номер').Value -ne 2){throw 'Текущая карточка не обновлена'};$r.Close()
 $r=$db.OpenRecordset('SELECT * FROM Перемещения WHERE Инвентарный_номер='+$id)
 if($r.EOF -or $r.Fields.Item('Ответственный_до').Value -ne 1 -or $r.Fields.Item('Ответственный_после').Value -ne 2 -or $r.Fields.Item('Кабинет_откуда').Value -ne '101' -or $r.Fields.Item('Кабинет_куда').Value -ne '202'){throw 'История перемещения неверна'};$r.Close()
 Write-Output 'История и текущая карточка согласованы'
 $app.DoCmd.Close(2,'Учёт_перемещений',2)
 $app.DoCmd.Close(2,'Оборудование',2)
 $app.CloseCurrentDatabase()
} finally {$app.Quit()}
