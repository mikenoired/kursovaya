$ErrorActionPreference='Stop'
Copy-Item 'База_учёта_техники.accdb' 'Рабочие материалы\База_автопроверка.accdb' -Force
$xml=[IO.File]::ReadAllText((Resolve-Path 'Скрипты базы\Макрос_перемещения.xml').Path,[Text.Encoding]::UTF8)
$temp=Join-Path (Get-Location) 'Рабочие материалы\макрос_импорт.xml';[IO.File]::WriteAllText($temp,$xml,[Text.Encoding]::Unicode)
$app=New-Object -ComObject Access.Application
try {
 $app.OpenCurrentDatabase((Resolve-Path 'Рабочие материалы\База_автопроверка.accdb').Path)
 $app.LoadFromText(12,'Перемещения',$temp)
 $db=$app.CurrentDb()
 foreach($sql in @("INSERT INTO Перемещения (Инвентарный_номер, Дата_перемещения, Кабинет_куда, Ответственный_после) VALUES (2, #12/10/2026#, Null, 1)","INSERT INTO Перемещения (Инвентарный_номер, Дата_перемещения, Кабинет_куда, Ответственный_после) VALUES (2, #01/01/2000#, 'OLD', 1)")) {
   try { $db.Execute($sql,128); Write-Output 'ERROR: INVALID INSERT ACCEPTED' } catch { Write-Output ('EXPECTED REJECTION: '+$_.Exception.Message) }
 }
 $app.DoCmd.OpenForm('Учёт_перемещений',0)
 $f=$app.Forms.Item('Учёт_перемещений');$f.Recordset.FindFirst('[Инвентарный_номер]=2')
 $s=$f.Controls.Item('ЖурналПеремещений').Form;$r=$s.Recordset
 $r.AddNew();$r.Fields.Item('Инвентарный_номер').Value=2;$r.Fields.Item('Дата_перемещения').Value=[datetime]'2026-12-10';$r.Fields.Item('Кабинет_куда').Value='TEST 999';$r.Fields.Item('Ответственный_после').Value=1;$r.Update()
 Write-Output ('FORM EQUIPMENT: '+$f.Recordset.Fields.Item('Кабинет').Value+' / '+$f.Recordset.Fields.Item('Табельный_номер').Value)
 $app.DoCmd.Close(2,'Учёт_перемещений',2)
 $app.CloseCurrentDatabase();$app.OpenCurrentDatabase((Resolve-Path 'Рабочие материалы\База_автопроверка.accdb').Path)
 $r=$app.CurrentDb().OpenRecordset('SELECT Кабинет, Табельный_номер FROM Оборудование WHERE Инвентарный_номер=2');Write-Output ('AFTER REOPEN: '+$r.Fields.Item(0).Value+' / '+$r.Fields.Item(1).Value);$r.Close()
} finally { $app.CloseCurrentDatabase(); $app.Quit() }
