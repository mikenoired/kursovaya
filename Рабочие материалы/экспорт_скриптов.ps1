$ErrorActionPreference='Stop'
$root=(Get-Location).Path
$out=Join-Path $root 'Скрипты базы'
New-Item -ItemType Directory -Force $out | Out-Null
$dbpath=Join-Path $root 'База_учёта_техники.accdb'
$engine=New-Object -ComObject DAO.DBEngine.120
$db=$engine.OpenDatabase($dbpath,$false,$true)
$schema=New-Object System.Collections.Generic.List[string]
$data=New-Object System.Collections.Generic.List[string]
$queries=[ordered]@{}
$fieldProps=@()
function Q($n) { '[' + $n.Replace(']',']]') + ']' }
function Literal($value,$type) {
 if($null -eq $value -or $value -is [DBNull]) { return 'NULL' }
 switch($type) {
  8 { return '#'+([datetime]$value).ToString('MM/dd/yyyy HH:mm:ss',[cultureinfo]::InvariantCulture)+'#' }
  10 { return "'"+([string]$value).Replace("'","''")+"'" }
  12 { return "'"+([string]$value).Replace("'","''")+"'" }
  1 { if($value){return 'True'}else{return 'False'} }
  default { return [Convert]::ToString($value,[cultureinfo]::InvariantCulture) }
 }
}
try {
 $tableNames=@('Подразделения','Сотрудники','Категории','Оборудование','Обслуживание','Перемещения')
 foreach($name in $tableNames) {
  $table=$db.TableDefs.Item($name); $defs=@()
  foreach($field in $table.Fields) {
   $typ=switch([int]$field.Type) { 3 {'SMALLINT'} 4 {if(($field.Attributes -band 16) -ne 0){'COUNTER'}else{'LONG'}} 5 {'DOUBLE'} 6 {'CURRENCY'} 8 {'DATETIME'} 10 {'TEXT('+[string]$field.Size+')'} 12 {'MEMO'} default {throw "Неизвестный тип $($field.Type) поля $name.$($field.Name)"} }
   $nullable=if($field.Required){' NOT NULL'}else{''}
   $defs+=((Q $field.Name)+' '+$typ+$nullable)
   foreach($pn in @('AllowZeroLength','DefaultValue','Format','Caption','ValidationRule','ValidationText')){
    try {$pv=$field.Properties.Item($pn).Value; if($null -ne $pv -and "$pv" -ne ''){$fieldProps+=@{table=$name;field=$field.Name;property=$pn;value=$pv}}}catch{}
   }
  }
  $pk=@($table.Indexes | Where-Object {$_.Primary})
  if($pk.Count -ne 1){throw "Не найден единственный первичный ключ $name"}
  $cols=@($pk[0].Fields | ForEach-Object {Q $_.Name}) -join ', '
  $defs+='CONSTRAINT '+(Q ('PK_'+$name))+' PRIMARY KEY ('+$cols+')'
  $schema.Add('CREATE TABLE '+(Q $name)+' ('+($defs -join ', ')+');')
  foreach($index in $table.Indexes){
   if($index.Name -like 'IX_*'){$idxcols=@($index.Fields | ForEach-Object {Q $_.Name}) -join ', ';$prefix=if($index.Unique){'CREATE UNIQUE INDEX '}else{'CREATE INDEX '};$schema.Add($prefix+(Q $index.Name)+' ON '+(Q $name)+' ('+$idxcols+');')}
  }
  $rs=$db.OpenRecordset('SELECT * FROM '+(Q $name))
  while(!$rs.EOF){$names=@();$values=@();foreach($f in $rs.Fields){$names+=(Q $f.Name);$values+=(Literal $f.Value $f.Type)}; $data.Add('INSERT INTO '+(Q $name)+' ('+($names -join ', ')+') VALUES ('+($values -join ', ')+');');$rs.MoveNext()};$rs.Close()
 }
 foreach($rel in $db.Relations){
  if($rel.Name.StartsWith('MSys')){continue}
  $parent=@();$child=@();foreach($f in $rel.Fields){$parent+=(Q $f.Name);$child+=(Q $f.ForeignName)}
  $schema.Add('ALTER TABLE '+(Q $rel.ForeignTable)+' ADD CONSTRAINT '+(Q $rel.Name)+' FOREIGN KEY ('+($child -join ', ')+') REFERENCES '+(Q $rel.Table)+' ('+($parent -join ', ')+');')
 }
 foreach($q in $db.QueryDefs){if(!$q.Name.StartsWith('~')){$queries[$q.Name]=$q.SQL}}
 [IO.File]::WriteAllLines((Join-Path $out '01_схема.sql'),$schema,[Text.UTF8Encoding]::new($true))
 [IO.File]::WriteAllLines((Join-Path $out '02_данные.sql'),$data,[Text.UTF8Encoding]::new($true))
 $json=ConvertTo-Json -InputObject $queries;[IO.File]::WriteAllText((Join-Path $out '03_запросы.json'),$json,[Text.UTF8Encoding]::new($true))
 [IO.File]::WriteAllText((Join-Path $out 'свойства_полей.json'),(ConvertTo-Json -InputObject $fieldProps -Depth 4),[Text.UTF8Encoding]::new($true))
} finally {$db.Close()}
$app=New-Object -ComObject Access.Application
try {
 $app.OpenCurrentDatabase($dbpath,$false)
 $objects=@(); $i=0
 foreach($obj in $app.CurrentProject.AllForms){$i++;$file="Форма_$i.txt";$app.SaveAsText(2,$obj.Name,(Join-Path $out $file));$objects+=@{type=2;name=$obj.Name;file=$file}}
 foreach($obj in $app.CurrentProject.AllReports){$i++;$file="Отчёт_$i.txt";$app.SaveAsText(3,$obj.Name,(Join-Path $out $file));$objects+=@{type=3;name=$obj.Name;file=$file}}
 [IO.File]::WriteAllText((Join-Path $out '04_объекты.json'),(ConvertTo-Json -InputObject $objects),[Text.UTF8Encoding]::new($true))
 $app.CloseCurrentDatabase()
} finally {$app.Quit()}
