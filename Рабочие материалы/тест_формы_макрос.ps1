$ErrorActionPreference='Stop'
$app=New-Object -ComObject Access.Application
try {
 $app.OpenCurrentDatabase((Resolve-Path 'Рабочие материалы\База_автоперемещение.accdb').Path)
 $app.DoCmd.OpenForm('Учёт_перемещений',0)
 $f=$app.Forms.Item('Учёт_перемещений')
 $f.Recordset.FindFirst('[Инвентарный_номер]=2')
 $s=$f.Controls.Item('ЖурналПеремещений').Form
 Write-Output ("parent before: " + $f.Recordset.Fields.Item('Кабинет').Value)
 $r=$s.Recordset
 $r.AddNew();$r.Fields.Item('Инвентарный_номер').Value=2;$r.Fields.Item('Дата_перемещения').Value=[datetime]'2026-12-10';$r.Fields.Item('Кабинет_куда').Value='TEST2';$r.Fields.Item('Ответственный_после').Value=2;$r.Update()
 Write-Output ("parent after: " + $f.Recordset.Fields.Item('Кабинет').Value)
 $q=$app.CurrentDb().OpenRecordset('SELECT Кабинет, Табельный_номер FROM Оборудование WHERE Инвентарный_номер=2')
 Write-Output ("database after: " + $q.Fields.Item(0).Value + ' / ' + $q.Fields.Item(1).Value)
 $q.Close()
 $f.Refresh()
 Write-Output ("parent refreshed: " + $f.Recordset.Fields.Item('Кабинет').Value)
} finally { $app.CloseCurrentDatabase(); $app.Quit() }
