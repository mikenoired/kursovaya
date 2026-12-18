$ErrorActionPreference='Stop'
$xml=@'
<DataMacros xmlns="http://schemas.microsoft.com/office/accessservices/2009/11/application"><DataMacro Event="AfterInsert"><Statements>
<Action Name="SetLocalVar"><Argument Name="Name">vInv</Argument><Argument Name="Value">[Инвентарный_номер]</Argument></Action>
<Action Name="SetLocalVar"><Argument Name="Name">vOwner</Argument><Argument Name="Value">[Ответственный_после]</Argument></Action>
<Action Name="SetLocalVar"><Argument Name="Name">vCab</Argument><Argument Name="Value">[Кабинет_куда]</Argument></Action>
<LookUpRecord><Data Alias="eq"><Reference>Оборудование</Reference><WhereCondition>[Инвентарный_номер]=[vInv]</WhereCondition></Data><Statements>
<EditRecord><Data Alias="eq"/><Statements>
<Action Name="SetField"><Argument Name="Field">Табельный_номер</Argument><Argument Name="Value">[vOwner]</Argument></Action>
<Action Name="SetField"><Argument Name="Field">Кабинет</Argument><Argument Name="Value">[vCab]</Argument></Action>
</Statements></EditRecord></Statements></LookUpRecord>
</Statements></DataMacro></DataMacros>
'@
$file=Join-Path (Get-Location) 'Рабочие материалы\макрос_эксперимент.xml'
[IO.File]::WriteAllText($file,$xml,[Text.Encoding]::Unicode)
$app=New-Object -ComObject Access.Application
try {
 $app.OpenCurrentDatabase((Resolve-Path 'Рабочие материалы\База_автоперемещение.accdb').Path)
 $app.LoadFromText(12,'Перемещения',$file)
 Write-Output 'IMPORT OK'
 $db=$app.CurrentDb()
 $db.Execute("INSERT INTO Перемещения (Инвентарный_номер, Дата_перемещения, Кабинет_куда, Ответственный_после) VALUES (2, #12/10/2026#, 'TEST', 1)",128)
 $r=$db.OpenRecordset('SELECT Табельный_номер, Кабинет FROM Оборудование WHERE Инвентарный_номер=2')
 Write-Output ("Owner={0}; Cabinet={1}" -f $r.Fields.Item(0).Value,$r.Fields.Item(1).Value)
 $r.Close()
} finally { $app.CloseCurrentDatabase(); $app.Quit() }
