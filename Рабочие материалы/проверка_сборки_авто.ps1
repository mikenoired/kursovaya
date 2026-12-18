$ErrorActionPreference='Stop'
$a=New-Object -ComObject Access.Application
try {
 $a.OpenCurrentDatabase((Resolve-Path 'Рабочие материалы\База_проверка_сценария_авто.accdb').Path)
 $d=$a.CurrentDb()
 $d.Execute("INSERT INTO Перемещения (Инвентарный_номер, Дата_перемещения, Кабинет_куда, Ответственный_после) VALUES (2, #12/10/2026#, 'BUILDTEST', 1)",128)
 $r=$d.OpenRecordset('SELECT Кабинет, Табельный_номер FROM Оборудование WHERE Инвентарный_номер=2')
 if($r.Fields.Item(0).Value -ne 'BUILDTEST' -or $r.Fields.Item(1).Value -ne 1){throw 'Макрос не сработал в восстановленной базе'}
 $r.Close();Write-Output 'RESTORED MACRO OK'
 try {$d.Execute("INSERT INTO Перемещения (Инвентарный_номер, Дата_перемещения, Кабинет_куда, Ответственный_после) VALUES (2, #12/10/2026#, 'ERR', 999999)",128);Write-Output 'INVALID OWNER ACCEPTED'} catch {Write-Output ('INVALID OWNER REJECTED: '+$_.Exception.Message)}
 $r=$d.OpenRecordset("SELECT Count(*) FROM Перемещения WHERE Кабинет_куда='ERR'");Write-Output ('INVALID RECORDS: '+$r.Fields.Item(0).Value);$r.Close()
} finally {$a.CloseCurrentDatabase();$a.Quit()}
