$ErrorActionPreference='Stop'
$path=(Resolve-Path 'Рабочие материалы\База_формы_без_кода.accdb').Path
$app=New-Object -ComObject Access.Application
function Label($form,$caption,$left,$top,$width) {$c=$app.CreateControl($form,100,0,'','',$left,$top,$width,300);$c.Caption=$caption;$c.FontSize=10;return $c}
function Input($form,$type,$name,$left,$top,$width,$source='') {$c=$app.CreateControl($form,$type,0,'',$source,$left,$top,$width,330);$c.Name=$name;$c.FontSize=10;return $c}
try {
 $app.OpenCurrentDatabase($path,$false)
 $app.DoCmd.OpenForm('Оборудование',1)
 $f=$app.Forms.Item('Оборудование')
 $owner=$f.Controls.Item('Табельный_номер');$owner.RowSource='SELECT Табельный_номер, ФИО FROM Сотрудники ORDER BY ФИО;';$owner.ColumnCount=2;$owner.ColumnWidths='0;3969';$owner.LimitToList=$true
 $f.Section(0).Height=9600
 $sub=$f.Controls.Item('Внедренный18');$sub.Top=6630;$sub.Height=2550
 $null=Label $f.Name 'Категория *' 345 4140 2300
 $cat=Input $f.Name 111 'КатегорияВыбор' 2730 4140 6500 'Код_категории';$cat.RowSource='SELECT Код_категории, Название FROM Категории ORDER BY Название;';$cat.ColumnCount=2;$cat.ColumnWidths='0;3969';$cat.BoundColumn=1;$cat.LimitToList=$true
 $null=Label $f.Name 'Серийный номер' 345 4650 2300;$null=Input $f.Name 109 'СерийныйНомерПоле' 2730 4650 6500 'Серийный_номер'
 $null=Label $f.Name 'Дата приобретения' 345 5160 2300;$null=Input $f.Name 109 'ДатаПриобретенияПоле' 2730 5160 3000 'Дата_приобретения'
 $null=Label $f.Name 'Кабинет' 345 5670 2300;$null=Input $f.Name 109 'КабинетПоле' 2730 5670 3000 'Кабинет'
 $null=Label $f.Name 'Ремонты выбранного оборудования' 345 6240 8500
 $app.DoCmd.Close(2,'Оборудование',1)
 $f=$app.CreateForm();$name=$f.Name
 $f.Caption='Учёт перемещений';$f.RecordSource='Оборудование';$f.Width=14500;$f.Section(0).Height=6200;$f.DefaultView=0;$f.AutoCenter=$true
 $null=Label $name 'Оборудование (номер)' 400 300 2600
 $null=Input $name 109 'Номер' 3200 300 2800 'Инвентарный_номер'
 $null=Label $name 'Наименование' 400 800 2600
 $null=Input $name 109 'НаименованиеТехники' 3200 800 6500 'Наименование'
 $null=Label $name 'Текущий ответственный' 400 1300 2600
 $c=Input $name 111 'ТекущийОтветственный' 3200 1300 6500 'Табельный_номер';$c.RowSource='SELECT Табельный_номер, ФИО FROM Сотрудники ORDER BY ФИО;';$c.ColumnCount=2;$c.ColumnWidths='0;3969';$c.BoundColumn=1;$c.LimitToList=$true
 $null=Label $name 'Текущий кабинет' 400 1800 2600
 $null=Input $name 109 'ТекущийКабинет' 3200 1800 3000 'Кабинет'
 $info=Label $name 'Сначала добавьте запись передачи ниже (до / после), затем обновите текущего ответственного и кабинет выше.' 400 2300 13000;$info.Height=550
 $sub=$app.CreateControl($name,112,0,'','',400,3000,13500,2800);$sub.Name='ЖурналПеремещений';$sub.SourceObject='Table.Перемещения';$sub.LinkMasterFields='Инвентарный_номер';$sub.LinkChildFields='Инвентарный_номер'
 $app.DoCmd.Save(2,$name);$app.DoCmd.Close(2,$name,1);$app.DoCmd.Rename('Учёт_перемещений',2,$name)
 $app.CloseCurrentDatabase()
} finally {$app.Quit()}
