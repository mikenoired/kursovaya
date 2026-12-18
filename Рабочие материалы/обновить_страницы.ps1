$ErrorActionPreference='Stop'
$path=(Resolve-Path 'Рабочие материалы\Курсовая_исправление.docx').Path
$pdf=Join-Path (Split-Path $path) 'Проверка_исправленной.pdf'
$word=New-Object -ComObject Word.Application
$word.Visible=$false
try {
 $doc=$word.Documents.Open($path,$false,$false)
 $doc.Repaginate()
 $map=@{}
 foreach($p in $doc.Paragraphs) {
   $s=$p.Range.Text.Trim([char]13,[char]7,' ')
   if ($s -notmatch "`t" -and ($s -match '^(\d+(?:\.\d+){0,2}\s+.+|ВВЕДЕНИЕ|ЗАКЛЮЧЕНИЕ|СПИСОК ИСПОЛЬЗОВАННОЙ ЛИТЕРАТУРЫ|ПРИЛОЖЕНИЕ А)$')) {
     $style=$p.Range.Style.NameLocal
     if($style -match 'Heading|Заголовок') {$map[$s]=$p.Range.Information(3)}
   }
 }
 foreach($p in $doc.Paragraphs) {
   $s=$p.Range.Text.Trim([char]13,[char]7,' ')
   if($s -match '^(.*?)\t\d+$') {
      $key=$Matches[1]; if($map.ContainsKey($key)) { $p.Range.Text=$key+"`t"+$map[$key]+"`r" } else {Write-Output ('NO HEADING: '+$key)}
   }
 }
 $doc.Repaginate(); $doc.Save(); $doc.ExportAsFixedFormat($pdf,17); Write-Output ('pages='+$doc.ComputeStatistics(2)); $doc.Close()
} finally {$word.Quit()}
