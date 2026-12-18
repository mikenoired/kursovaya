param([string]$OutputPath = (Join-Path $PSScriptRoot 'База_восстановленная.accdb'))
$ErrorActionPreference='Stop'
if(Test-Path -LiteralPath $OutputPath){throw "Файл уже существует: $OutputPath. Выберите новый путь."}
$engine=New-Object -ComObject DAO.DBEngine.120
$db=$engine.CreateDatabase($OutputPath,';LANGID=0x0419;CP=1251;COUNTRY=0',128)
try {
 foreach($file in @('01_схема.sql','02_данные.sql')){
  if($file -eq '02_данные.sql'){
   $props=Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'свойства_полей.json') | ConvertFrom-Json
   foreach($p in $props){
    $f=$db.TableDefs.Item([string]$p.table).Fields.Item([string]$p.field)
    if($p.property -eq 'DefaultValue'){$f.DefaultValue=[string]$p.value;continue}
    if($p.property -eq 'ValidationRule'){$f.ValidationRule=[string]$p.value;continue}
    if($p.property -eq 'ValidationText'){$f.ValidationText=[string]$p.value;continue}
    $value=if($p.property -eq 'AllowZeroLength'){[bool]$p.value}else{[string]$p.value}
    try {$f.Properties.Item([string]$p.property).Value=$value}
    catch {if($p.property -in @('Format','Caption')){$f.Properties.Append($f.CreateProperty([string]$p.property,10,[string]$p.value))}else{throw "Свойство $($p.table).$($p.field).$($p.property): $($_.Exception.Message)"}}
   }
  }
  foreach($sql in [IO.File]::ReadAllLines((Join-Path $PSScriptRoot $file),[Text.Encoding]::UTF8)){if(![string]::IsNullOrWhiteSpace($sql)){$db.Execute($sql,128)}}
 }
 $queries=Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot '03_запросы.json') | ConvertFrom-Json
 foreach($p in $queries.PSObject.Properties){$null=$db.CreateQueryDef($p.Name,[string]$p.Value)}
} finally {$db.Close()}
$app=New-Object -ComObject Access.Application
try {
 $app.OpenCurrentDatabase($OutputPath,$false)
 $objects=Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot '04_объекты.json') | ConvertFrom-Json
 foreach($obj in $objects){$app.LoadFromText([int]$obj.type,[string]$obj.name,(Join-Path $PSScriptRoot $obj.file))}
 $macro=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'Макрос_перемещения.xml'),[Text.Encoding]::UTF8)
 $macroTemp=Join-Path ([IO.Path]::GetTempPath()) ([IO.Path]::GetRandomFileName()+'.xml')
 try { [IO.File]::WriteAllText($macroTemp,$macro,[Text.Encoding]::Unicode); $app.LoadFromText(12,'Перемещения',$macroTemp) }
 finally { Remove-Item -LiteralPath $macroTemp -ErrorAction SilentlyContinue }
 $app.CloseCurrentDatabase()
} finally {$app.Quit()}
Write-Output "Создана база: $OutputPath"
