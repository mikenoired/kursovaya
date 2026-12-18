$ErrorActionPreference='Stop'
Copy-Item 'База_учёта_техники.accdb' 'Рабочие материалы\База_готовая_автоперемещение.accdb' -Force
$xml=[IO.File]::ReadAllText((Resolve-Path 'Скрипты базы\Макрос_перемещения.xml').Path,[Text.Encoding]::UTF8)
$temp=Join-Path (Get-Location) 'Рабочие материалы\макрос_импорт.xml';[IO.File]::WriteAllText($temp,$xml,[Text.Encoding]::Unicode)
$app=New-Object -ComObject Access.Application
try {
 $app.OpenCurrentDatabase((Resolve-Path 'Рабочие материалы\База_готовая_автоперемещение.accdb').Path)
 $app.LoadFromText(12,'Перемещения',$temp)
 $app.DoCmd.OpenForm('Учёт_перемещений',1)
 $f=$app.Forms.Item('Учёт_перемещений')
 $f.Controls.Item('Надпись8').Caption='Заполните строку передачи ниже: после сохранения ответственный и кабинет обновятся автоматически.'
 $app.DoCmd.Close(2,'Учёт_перемещений',1)
 $app.SaveAsText(2,'Учёт_перемещений',(Join-Path (Get-Location) 'Скрипты базы\Форма_2.txt'))
} finally { $app.CloseCurrentDatabase(); $app.Quit() }
