$ErrorActionPreference='Stop'
$path=(Resolve-Path 'Рабочие материалы\База_формы_рабочая.accdb').Path
$app=New-Object -ComObject Access.Application
function Add-Label($form,$caption,$left,$top,$width) {
 $c=$app.CreateControl($form,100,0,'','',$left,$top,$width,300);$c.Caption=$caption;$c.FontSize=10;return $c
}
function Add-Input($form,$type,$name,$left,$top,$width,$source='') {
 $c=$app.CreateControl($form,$type,0,'',$source,$left,$top,$width,330);$c.Name=$name;$c.FontSize=10;return $c
}
try {
 $app.OpenCurrentDatabase($path,$false)
 $app.DoCmd.OpenForm('Оборудование',1)
 $f=$app.Forms.Item('Оборудование')
 $owner=$f.Controls.Item('Табельный_номер')
 $owner.RowSource='SELECT Табельный_номер, ФИО FROM Сотрудники ORDER BY ФИО;';$owner.ColumnCount=2;$owner.ColumnWidths='0;3969';$owner.LimitToList=$true
 $f.Section(0).Height=9900
 $sub=$f.Controls.Item('Внедренный18');$sub.Top=7050;$sub.Height=2500
 $null=Add-Label $f.Name 'Категория *' 345 4140 2300
 $cat=Add-Input $f.Name 111 'КатегорияВыбор' 2730 4140 6500 'Код_категории'
 $cat.RowSource='SELECT Код_категории, Название FROM Категории ORDER BY Название;';$cat.ColumnCount=2;$cat.ColumnWidths='0;3969';$cat.BoundColumn=1;$cat.LimitToList=$true
 $null=Add-Label $f.Name 'Серийный номер' 345 4650 2300
 $null=Add-Input $f.Name 109 'СерийныйНомерПоле' 2730 4650 6500 'Серийный_номер'
 $null=Add-Label $f.Name 'Дата приобретения' 345 5160 2300
 $null=Add-Input $f.Name 109 'ДатаПриобретенияПоле' 2730 5160 3000 'Дата_приобретения'
 $null=Add-Label $f.Name 'Кабинет' 345 5670 2300
 $null=Add-Input $f.Name 109 'КабинетПоле' 2730 5670 3000 'Кабинет'
 $btn=Add-Input $f.Name 104 'btnMovement' 2730 6180 4000
 $btn.Caption='Зарегистрировать перемещение';$btn.OnClick='[Event Procedure]'
 $f.HasModule=$true
 $code=@'
Private Sub btnMovement_Click()
    If Me.Dirty Then Me.Dirty = False
    DoCmd.OpenForm "Регистрация_перемещения", acNormal
    If Not IsNull(Me![Инвентарный_номер]) Then
        Forms![Регистрация_перемещения]![cboEquipment] = Me![Инвентарный_номер]
    End If
End Sub
'@
 $f.Module.AddFromString($code)
 $app.DoCmd.Close(2,'Оборудование',1)
 $form=$app.CreateForm();$temp=$form.Name
 $form.Caption='Регистрация перемещения';$form.Width=10000;$form.Section(0).Height=5000;$form.DefaultView=0;$form.NavigationButtons=$false;$form.RecordSelectors=$false;$form.DividingLines=$false;$form.AutoCenter=$true
 $null=Add-Label $temp 'Оборудование *' 400 400 2700
 $c=Add-Input $temp 111 'cboEquipment' 3300 400 6000
 $c.RowSource='SELECT Инвентарный_номер, Наименование, Модель FROM Оборудование ORDER BY Инвентарный_номер;';$c.ColumnCount=3;$c.ColumnWidths='850;2835;2268';$c.BoundColumn=1;$c.LimitToList=$true
 $null=Add-Label $temp 'Новый ответственный *' 400 1000 2700
 $c=Add-Input $temp 111 'cboEmployee' 3300 1000 6000
 $c.RowSource='SELECT Табельный_номер, ФИО FROM Сотрудники ORDER BY ФИО;';$c.ColumnCount=2;$c.ColumnWidths='0;4535';$c.BoundColumn=1;$c.LimitToList=$true
 $null=Add-Label $temp 'Новый кабинет *' 400 1600 2700
 $null=Add-Input $temp 109 'txtCabinet' 3300 1600 6000
 $null=Add-Label $temp 'Дата перемещения *' 400 2200 2700
 $c=Add-Input $temp 109 'txtMoveDate' 3300 2200 3000;$c.DefaultValue='=Date()';$c.Format='Short Date'
 $null=Add-Label $temp 'Основание' 400 2800 2700
 $null=Add-Input $temp 109 'txtReason' 3300 2800 6000
 $c=Add-Input $temp 104 'btnRegister' 3300 3500 4000;$c.Caption='Сохранить перемещение';$c.OnClick='[Event Procedure]'
 $status=Add-Label $temp 'Заполните обязательные поля.' 400 4100 9000;$status.Name='lblStatus'
 $form.HasModule=$true
 $code=@'
Option Explicit

Private Sub btnRegister_Click()
    Call RegisterMove
End Sub

Public Function RegisterMove() As Boolean
    On Error GoTo Failed
    RegisterMove = False
    If IsNull(Me.cboEquipment) Or IsNull(Me.cboEmployee) Or IsNull(Me.txtMoveDate) Or Len(Trim(Nz(Me.txtCabinet, ""))) = 0 Then
        Me.lblStatus.Caption = "Заполните оборудование, ответственного, кабинет и дату."
        Exit Function
    End If
    If Not IsDate(Me.txtMoveDate) Then
        Me.lblStatus.Caption = "Укажите корректную дату перемещения."
        Exit Function
    End If
    Dim ws As DAO.Workspace, db As DAO.Database
    Dim equip As DAO.Recordset, moves As DAO.Recordset
    Dim transStarted As Boolean
    Set ws = DBEngine.Workspaces(0)
    Set db = CurrentDb
    Set equip = db.OpenRecordset("SELECT * FROM [Оборудование] WHERE [Инвентарный_номер]=" & CLng(Me.cboEquipment), dbOpenDynaset)
    If equip.EOF Then Err.Raise vbObjectError + 100, , "Оборудование не найдено."
    Set moves = db.OpenRecordset("Перемещения", dbOpenDynaset)
    ws.BeginTrans
    transStarted = True
    moves.AddNew
    moves![Инвентарный_номер] = equip![Инвентарный_номер]
    moves![Дата_перемещения] = CDate(Me.txtMoveDate)
    moves![Кабинет_откуда] = equip![Кабинет]
    moves![Кабинет_куда] = Trim(Me.txtCabinet)
    moves![Ответственный_до] = equip![Табельный_номер]
    moves![Ответственный_после] = CLng(Me.cboEmployee)
    moves![Основание] = Null
    If Len(Trim(Nz(Me.txtReason, ""))) > 0 Then moves![Основание] = Trim(Me.txtReason)
    moves.Update
    equip.Edit
    equip![Табельный_номер] = CLng(Me.cboEmployee)
    equip![Кабинет] = Trim(Me.txtCabinet)
    equip.Update
    ws.CommitTrans
    transStarted = False
    moves.Close
    equip.Close
    If CurrentProject.AllForms("Оборудование").IsLoaded Then Forms![Оборудование].Requery
    Me.lblStatus.Caption = "Перемещение сохранено; карточка обновлена."
    Me.cboEquipment = Null
    Me.cboEmployee = Null
    Me.txtCabinet = Null
    Me.txtReason = Null
    RegisterMove = True
    Exit Function
Failed:
    Dim errText As String
    errText = Err.Description
    If transStarted Then ws.Rollback
    On Error Resume Next
    If Not moves Is Nothing Then moves.Close
    If Not equip Is Nothing Then equip.Close
    Me.lblStatus.Caption = "Не сохранено: " & errText
End Function
'@
 $form.Module.AddFromString($code)
 $app.DoCmd.Save(2,$temp)
 $app.DoCmd.Close(2,$temp,1)
 $app.DoCmd.Rename('Регистрация_перемещения',2,$temp)
 $app.CloseCurrentDatabase()
} finally {$app.Quit()}
