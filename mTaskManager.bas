Attribute VB_Name = "mTaskManager"
'==============================================================================
'  タスク管理 / ガントチャート  ( Excel VBA )
'  ----------------------------------------------------------------------------
'  使い方:
'    1) 新規ブックを .xlsm で保存
'    2) VBE(Alt+F11) で本ファイルをインポート
'    3) マクロ  Setup  を実行  (Alt+F8 → Setup)
'  これで「設定」「タスク」「ダッシュボード」と各タスクの詳細シートが構築されます。
'==============================================================================
Option Explicit

'--- シート名 ----------------------------------------------------------------
Public Const SH_SET  As String = "設定"
Public Const SH_TASK As String = "タスク"
Public Const SH_DASH As String = "ダッシュボード"

'--- ステータス(タスク・サブタスク共通) --------------------------------------
Public Const ST_TODO  As String = "未対応"
Public Const ST_DOING As String = "対応中"
Public Const ST_DONE  As String = "完了"

'--- タスクシートのレイアウト ------------------------------------------------
Public Const T_TITLE_ROW  As Long = 1   ' タイトル
Public Const T_BTN_ROW    As Long = 2   ' ボタン帯
Public Const T_MONTH_ROW  As Long = 3   ' 月ラベル(タイムライン) / 表側は凡例
Public Const T_HEADER_ROW As Long = 4   ' 見出し + 日付ヘッダー
Public Const T_FIRST_DATA As Long = 5   ' 最初のデータ行
Public Const DATA_ROWS    As Long = 300 ' 管理できるタスク数
Public Const DATA_LAST    As Long = 304 ' = T_FIRST_DATA + DATA_ROWS - 1

Public Const T_TL_START_COL As Long = 14 ' タイムライン先頭列 (= N列)
Public Const TL_MAX_DAYS     As Long = 366

'--- 表の列番号 --------------------------------------------------------------
Public Const C_NO     As Long = 1   ' A  No
Public Const C_CAT    As Long = 2   ' B  分類
Public Const C_NAME   As Long = 3   ' C  タスク名(詳細シートへのリンク)
Public Const C_STATUS As Long = 4   ' D  ステータス
Public Const C_PRIO   As Long = 5   ' E  優先度
Public Const C_START  As Long = 6   ' F  開始日
Public Const C_END    As Long = 7   ' G  終了日
Public Const C_DAYS   As Long = 8   ' H  日数
Public Const C_DONE   As Long = 9   ' I  完了日
Public Const C_PLAN   As Long = 10  ' J  予定工数(h)
Public Const C_ACT    As Long = 11  ' K  実績工数(h)
Public Const C_PROG   As Long = 12  ' L  進捗率
Public Const C_NOTE   As Long = 13  ' M  備考

'--- 詳細(サブタスク)シートのレイアウト --------------------------------------
Public Const D_TITLE_ROW  As Long = 1
Public Const D_BTN_ROW    As Long = 2
Public Const D_HEADER_ROW As Long = 3
Public Const D_FIRST_DATA As Long = 4
Public Const D_LAST       As Long = 103   ' サブタスク 100 件
Public Const DC_NO     As Long = 1   ' A  No
Public Const DC_NAME   As Long = 2   ' B  サブタスク名
Public Const DC_STATUS As Long = 3   ' C  ステータス
Public Const DC_DUE    As Long = 4   ' D  期日
Public Const DC_MEMO   As Long = 5   ' E  調査結果・メモ

'--- 色 ----------------------------------------------------------------------
Private Const CLR_TITLE_BG   As Long = 8087324   ' RGB(31,78,120)  濃紺
Private Const CLR_HEADER_BG  As Long = 12874308  ' RGB(68,114,196) 青
Private Const CLR_MONTH_BG   As Long = 15391965  ' RGB(221,231,234)
Private Const CLR_BAR_PLAN   As Long = 15643581  ' RGB(189,215,238) 淡青(予定)
Private Const CLR_BAR_PROG   As Long = 11957550  ' RGB(46,117,182)  濃青(進捗)
Private Const CLR_WEEKEND    As Long = 15658734  ' RGB(238,238,238) 週末
Private Const CLR_TODAY_BG   As Long = 13551615  ' RGB(255,199,206) 今日
Private Const CLR_GRID       As Long = 13948116  ' RGB(212,212,212) 罫線

' ステータス色 (信号機: 未対応=赤 / 対応中=黄 / 完了=緑) … 濃いめ
Private Const CLR_TODO_BG  As Long = 10526970  ' RGB(250,160,160)
Private Const CLR_TODO_FG  As Long = 140       ' RGB(140,0,0)
Private Const CLR_DOING_BG As Long = 5953279   ' RGB(255,214,90)
Private Const CLR_DOING_FG As Long = 20610     ' RGB(130,80,0)
Private Const CLR_DONE_BG  As Long = 9883030   ' RGB(150,205,150)
Private Const CLR_DONE_FG  As Long = 1986560   ' RGB(0,80,30)
' 行全体の色付け (ステータス別・やや濃いめ)
Private Const CLR_ROW_TODO  As Long = 13487615 ' RGB(255,205,205)
Private Const CLR_ROW_DOING As Long = 10546687 ' RGB(255,237,160)
Private Const CLR_ROW_DONE  As Long = 13494733 ' RGB(205,233,205)

'==============================================================================
'  メイン: セットアップ
'==============================================================================
Public Sub Setup()
    Dim wsSet As Worksheet, wsTask As Worksheet, wsDash As Worksheet
    Dim scratch As Worksheet, sh As Worksheet, k As Long, firstSheet As String

    If SheetExists(SH_SET) Or SheetExists(SH_TASK) Or SheetExists(SH_DASH) Then
        If MsgBox("既存のタスク管理シート(設定 / タスク / ダッシュボード)を再構築します。" & vbCrLf & _
                  "これらのシートの内容はすべて削除されます。続行しますか？", _
                  vbYesNo + vbExclamation, "タスク管理セットアップ") <> vbYes Then Exit Sub
    End If

    On Error GoTo CleanUp
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    ' 削除中に最後の1枚を消さないための一時シート
    Set scratch = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))

    ' 以前に作成した詳細(サブタスク)シートを削除
    For k = ThisWorkbook.Worksheets.Count To 1 Step -1
        Set sh = ThisWorkbook.Worksheets(k)
        If IsDetailSheet(sh) Then sh.Delete
    Next k

    DeleteSheetIfExists SH_SET
    DeleteSheetIfExists SH_TASK
    DeleteSheetIfExists SH_DASH

    Set wsSet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    wsSet.Name = SH_SET
    Set wsTask = ThisWorkbook.Worksheets.Add(After:=wsSet)
    wsTask.Name = SH_TASK
    Set wsDash = ThisWorkbook.Worksheets.Add(After:=wsTask)
    wsDash.Name = SH_DASH

    ' 並び順: ダッシュボード → タスク → 設定
    wsDash.Move Before:=ThisWorkbook.Worksheets(1)
    wsTask.Move After:=wsDash
    wsSet.Move After:=wsTask

    BuildSettings wsSet
    CreateNames
    BuildTaskSheet wsTask
    BuildDashboard wsDash
    AddSampleTasks wsTask

    ' タスク名ごとに詳細シートを作成し、サンプルのサブタスクを投入
    CreateSheetsForAllTasks
    firstSheet = GetDetailSheetName(wsTask, T_FIRST_DATA)
    If firstSheet <> "" Then
        If SheetExists(firstSheet) Then AddSampleSubTasks ThisWorkbook.Worksheets(firstSheet)
    End If

    RebuildGantt
    UpdateAllRollups
    RefreshDashboard

    ' 一時シートを除去
    Application.DisplayAlerts = False
    scratch.Delete
    Application.DisplayAlerts = True

    wsTask.Activate
    GoToToday

CleanUp:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    If Err.Number <> 0 Then
        MsgBox "セットアップ中にエラーが発生しました。" & vbCrLf & _
               Err.Number & " : " & Err.Description, vbCritical, "エラー"
    Else
        MsgBox "セットアップが完了しました。" & vbCrLf & _
               "「タスク」シートのボタンから操作できます。", vbInformation, "完了"
    End If
End Sub

'==============================================================================
'  設定シート
'==============================================================================
Private Sub BuildSettings(ws As Worksheet)
    ws.Cells.Clear
    With ws.Range("A1")
        .Value = "設定"
        .Font.Size = 14: .Font.Bold = True: .Font.Color = CLR_TITLE_BG
    End With
    ws.Range("A2").Value = "値を変更したら「タスク」シートの[ガント再構築]を押してください。"
    ws.Range("A2").Font.Color = RGB(120, 120, 120)

    ws.Range("A3").Value = "タイムライン開始日"
    With ws.Range("B3")
        .Value = DateSerial(Year(Date), Month(Date), 1)
        .NumberFormatLocal = "yyyy/mm/dd"
    End With
    ws.Range("A4").Value = "表示日数"
    ws.Range("B4").Value = 90

    ' ステータス
    ws.Range("A6").Value = "ステータス"
    ws.Range("A7").Value = ST_TODO
    ws.Range("A8").Value = ST_DOING
    ws.Range("A9").Value = ST_DONE

    ' 優先度
    ws.Range("C6").Value = "優先度"
    ws.Range("C7").Value = "高"
    ws.Range("C8").Value = "中"
    ws.Range("C9").Value = "低"

    ' 分類
    ws.Range("E6").Value = "分類"
    ws.Range("E7").Value = "計画"
    ws.Range("E8").Value = "設計"
    ws.Range("E9").Value = "開発"
    ws.Range("E10").Value = "調査"
    ws.Range("E11").Value = "評価"
    ws.Range("E12").Value = "リリース"

    ' 見出し装飾
    Dim h As Variant
    For Each h In Array("A6", "C6", "E6")
        With ws.Range(CStr(h))
            .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
            .Interior.Color = CLR_HEADER_BG
        End With
    Next h
    ws.Range("A3:A4").Font.Bold = True

    ws.Columns("A").ColumnWidth = 18
    ws.Columns("B").ColumnWidth = 14
    ws.Columns("C").ColumnWidth = 10
    ws.Columns("D").ColumnWidth = 3
    ws.Columns("E").ColumnWidth = 12

    AddButton ws, "ガント再構築", "RebuildGantt", ws.Range("B6").Left + 10, ws.Range("A2").Top, 110, 22, RGB(68, 114, 196)
End Sub

'==============================================================================
'  名前定義
'==============================================================================
Private Sub CreateNames()
    DeleteNameIfExists "cfgStartDate"
    DeleteNameIfExists "cfgDays"
    DeleteNameIfExists "StatusList"
    DeleteNameIfExists "PrioList"
    DeleteNameIfExists "CatList"
    DeleteNameIfExists "Assignees"
    DeleteNameIfExists "SubStatusList"
    ThisWorkbook.Names.Add Name:="cfgStartDate", RefersTo:="='" & SH_SET & "'!$B$3"
    ThisWorkbook.Names.Add Name:="cfgDays", RefersTo:="='" & SH_SET & "'!$B$4"
    ThisWorkbook.Names.Add Name:="StatusList", RefersTo:="='" & SH_SET & "'!$A$7:$A$9"
    ThisWorkbook.Names.Add Name:="PrioList", RefersTo:="='" & SH_SET & "'!$C$7:$C$9"
    ThisWorkbook.Names.Add Name:="CatList", RefersTo:="='" & SH_SET & "'!$E$7:$E$12"
End Sub

'==============================================================================
'  タスクシート(ガント)
'==============================================================================
Private Sub BuildTaskSheet(ws As Worksheet)
    ws.Cells.Clear
    On Error Resume Next
    Dim shp As Shape
    For Each shp In ws.Shapes: shp.Delete: Next
    On Error GoTo 0

    ' タイトル
    With ws.Range(ws.Cells(T_TITLE_ROW, 1), ws.Cells(T_TITLE_ROW, C_NOTE))
        .Merge
        .Value = "タスク管理 ガントチャート"
        .Font.Size = 14: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = CLR_TITLE_BG
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With

    ' 凡例 (表側 row3)
    With ws.Range(ws.Cells(T_MONTH_ROW, 1), ws.Cells(T_MONTH_ROW, C_NOTE))
        .Merge
        .Value = "凡例:  予定バー(淡青)  進捗バー(濃青)  完了日(緑マーカー)  早期完了(緑帯)  超過(赤帯)  土(青)/日(赤)  今日(赤線)   / 行の色=ステータス(赤:未対応 黄:対応中 緑:完了)  / タスク名クリックで詳細へ"
        .Font.Size = 8: .Font.Color = RGB(90, 90, 90)
        .VerticalAlignment = xlCenter
    End With

    ' 見出し
    Dim heads As Variant, c As Long
    heads = Array("No", "分類", "タスク名", "ステータス", "優先度", _
                  "開始日", "終了日", "日数", "完了日", "予定(h)", "実績(h)", "進捗率", "備考")
    For c = 0 To UBound(heads)
        With ws.Cells(T_HEADER_ROW, c + 1)
            .Value = heads(c)
            .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
            .Interior.Color = CLR_HEADER_BG
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(255, 255, 255)
        End With
    Next c

    ' 行の高さ
    ws.Rows(T_TITLE_ROW).RowHeight = 26
    ws.Rows(T_BTN_ROW).RowHeight = 30
    ws.Rows(T_MONTH_ROW).RowHeight = 16
    ws.Rows(T_HEADER_ROW).RowHeight = 28

    ' 列幅
    ws.Columns(C_NO).ColumnWidth = 4
    ws.Columns(C_CAT).ColumnWidth = 10
    ws.Columns(C_NAME).ColumnWidth = 28
    ws.Columns(C_STATUS).ColumnWidth = 9
    ws.Columns(C_PRIO).ColumnWidth = 7
    ws.Columns(C_START).ColumnWidth = 11
    ws.Columns(C_END).ColumnWidth = 11
    ws.Columns(C_DAYS).ColumnWidth = 6
    ws.Columns(C_DONE).ColumnWidth = 11
    ws.Columns(C_PLAN).ColumnWidth = 8
    ws.Columns(C_ACT).ColumnWidth = 8
    ws.Columns(C_PROG).ColumnWidth = 8
    ws.Columns(C_NOTE).ColumnWidth = 20

    ' データ域の書式
    Dim rngData As Range
    Set rngData = ws.Range(ws.Cells(T_FIRST_DATA, 1), ws.Cells(DATA_LAST, C_NOTE))
    With rngData
        .Font.Size = 10
        .Borders.LineStyle = xlContinuous
        .Borders.Color = CLR_GRID
        .VerticalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(T_FIRST_DATA, C_NO), ws.Cells(DATA_LAST, C_NO)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(T_FIRST_DATA, C_STATUS), ws.Cells(DATA_LAST, C_PRIO)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(T_FIRST_DATA, C_START), ws.Cells(DATA_LAST, C_END)).NumberFormatLocal = "yyyy/mm/dd"
    ws.Range(ws.Cells(T_FIRST_DATA, C_START), ws.Cells(DATA_LAST, C_END)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(T_FIRST_DATA, C_DAYS), ws.Cells(DATA_LAST, C_DAYS)).NumberFormatLocal = "0""日"""
    ws.Range(ws.Cells(T_FIRST_DATA, C_DAYS), ws.Cells(DATA_LAST, C_DAYS)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(T_FIRST_DATA, C_DONE), ws.Cells(DATA_LAST, C_DONE)).NumberFormatLocal = "yyyy/mm/dd"
    ws.Range(ws.Cells(T_FIRST_DATA, C_DONE), ws.Cells(DATA_LAST, C_DONE)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(T_FIRST_DATA, C_PLAN), ws.Cells(DATA_LAST, C_ACT)).NumberFormat = "0.0"
    ws.Range(ws.Cells(T_FIRST_DATA, C_PLAN), ws.Cells(DATA_LAST, C_ACT)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(T_FIRST_DATA, C_PROG), ws.Cells(DATA_LAST, C_PROG)).NumberFormat = "0%"

    ' 日数の式
    ws.Range(ws.Cells(T_FIRST_DATA, C_DAYS), ws.Cells(DATA_LAST, C_DAYS)).FormulaR1C1 = _
        "=IF(AND(RC[-2]<>"""",RC[-1]<>""""),RC[-1]-RC[-2]+1,"""")"

    ' 入力規則
    AddListValidation ws.Range(ws.Cells(T_FIRST_DATA, C_CAT), ws.Cells(DATA_LAST, C_CAT)), "=CatList"
    AddListValidation ws.Range(ws.Cells(T_FIRST_DATA, C_STATUS), ws.Cells(DATA_LAST, C_STATUS)), "=StatusList"
    AddListValidation ws.Range(ws.Cells(T_FIRST_DATA, C_PRIO), ws.Cells(DATA_LAST, C_PRIO)), "=PrioList"
    With ws.Range(ws.Cells(T_FIRST_DATA, C_PROG), ws.Cells(DATA_LAST, C_PROG)).Validation
        .Delete
        .Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, _
             Formula1:="0", Formula2:="1"
        .IgnoreBlank = True
        .InputTitle = "進捗率"
        .InputMessage = "0から1で入力 (例 0.5 = 50%)"
    End With

    ApplyTableCF ws

    ' ボタン (カテゴリごとに配色)
    Dim lft As Single: lft = 4
    ' 追加=緑 / 削除=赤
    lft = lft + AddButton(ws, "タスク追加", "AddTask", lft, 27, 86, 22, RGB(0, 153, 76)) + 4
    lft = lft + AddButton(ws, "行削除", "DeleteTask", lft, 27, 66, 22, RGB(192, 57, 43)) + 8
    ' 抽出/表示=橙
    lft = lft + AddButton(ws, "今日やること", "ShowTodayTasks", lft, 27, 104, 22, RGB(230, 126, 34)) + 4
    lft = lft + AddButton(ws, "全件表示", "ShowAllTasks", lft, 27, 72, 22, RGB(230, 126, 34)) + 8
    ' 反映/集計=紫
    lft = lft + AddButton(ws, "サブタスク反映", "ReflectSubTasks", lft, 27, 104, 22, RGB(123, 80, 163)) + 4
    lft = lft + AddButton(ws, "集計更新", "RefreshDashboard", lft, 27, 78, 22, RGB(123, 80, 163)) + 8
    ' ガント操作=青
    lft = lft + AddButton(ws, "ガント再構築", "RebuildGantt", lft, 27, 96, 22, RGB(68, 114, 196)) + 4
    lft = lft + AddButton(ws, "← 前月", "GanttPrevMonth", lft, 27, 60, 22, RGB(68, 114, 196)) + 4
    lft = lft + AddButton(ws, "← 前週", "GanttPrevWeek", lft, 27, 60, 22, RGB(68, 114, 196)) + 4
    lft = lft + AddButton(ws, "今日", "GanttToday", lft, 27, 48, 22, RGB(68, 114, 196)) + 4
    lft = lft + AddButton(ws, "翌週 →", "GanttNextWeek", lft, 27, 60, 22, RGB(68, 114, 196)) + 4
    lft = lft + AddButton(ws, "翌月 →", "GanttNextMonth", lft, 27, 60, 22, RGB(68, 114, 196)) + 4

    ' 固定枠 / 表示
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ws.Cells(T_FIRST_DATA, T_TL_START_COL).Select
    ActiveWindow.FreezePanes = True
    ws.Cells(T_FIRST_DATA, C_NAME).Select
End Sub

'------------------------------------------------------------------------------
'  表の条件付き書式 (行の色付け + ステータス/優先度セル + 進捗データバー)
'------------------------------------------------------------------------------
Private Sub ApplyTableCF(ws As Worksheet)
    Dim r As Range
    Dim sc As String: sc = ColLetter(C_STATUS)

    ' 行全体の薄い色付け(ステータス別) — ステータス/優先度/完了日/進捗列は除く
    Set r = Application.Union( _
        ws.Range(ws.Cells(T_FIRST_DATA, C_NO), ws.Cells(DATA_LAST, C_NAME)), _
        ws.Range(ws.Cells(T_FIRST_DATA, C_START), ws.Cells(DATA_LAST, C_DAYS)), _
        ws.Range(ws.Cells(T_FIRST_DATA, C_PLAN), ws.Cells(DATA_LAST, C_ACT)), _
        ws.Range(ws.Cells(T_FIRST_DATA, C_NOTE), ws.Cells(DATA_LAST, C_NOTE)))
    r.FormatConditions.Delete
    AddExprFill r, "=$" & sc & "5=""" & ST_DONE & """", CLR_ROW_DONE
    AddExprFill r, "=$" & sc & "5=""" & ST_DOING & """", CLR_ROW_DOING
    AddExprFill r, "=$" & sc & "5=""" & ST_TODO & """", CLR_ROW_TODO

    ' ステータス セル(濃いめ)
    Set r = ws.Range(ws.Cells(T_FIRST_DATA, C_STATUS), ws.Cells(DATA_LAST, C_STATUS))
    r.FormatConditions.Delete
    AddCellRule r, ST_DONE, CLR_DONE_BG, CLR_DONE_FG
    AddCellRule r, ST_DOING, CLR_DOING_BG, CLR_DOING_FG
    AddCellRule r, ST_TODO, CLR_TODO_BG, CLR_TODO_FG

    ' 優先度
    Set r = ws.Range(ws.Cells(T_FIRST_DATA, C_PRIO), ws.Cells(DATA_LAST, C_PRIO))
    r.FormatConditions.Delete
    AddCellRule r, "高", RGB(255, 199, 206), RGB(156, 0, 6)
    AddCellRule r, "中", RGB(255, 235, 156), RGB(156, 101, 0)
    AddCellRule r, "低", RGB(226, 239, 218), RGB(0, 97, 0)

    ' 完了日の色分け (終了日以内=緑 / 超過=赤)
    Set r = ws.Range(ws.Cells(T_FIRST_DATA, C_DONE), ws.Cells(DATA_LAST, C_DONE))
    r.FormatConditions.Delete
    Dim cm As String: cm = ColLetter(C_DONE)
    Dim ce As String: ce = ColLetter(C_END)
    Dim fcE As FormatCondition
    Set fcE = r.FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=AND($" & cm & "5<>"""",$" & ce & "5<>"""",$" & cm & "5<=$" & ce & "5)")
    fcE.Interior.Color = CLR_DONE_BG: fcE.Font.Color = CLR_DONE_FG: fcE.Font.Bold = True
    Dim fcL As FormatCondition
    Set fcL = r.FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=AND($" & cm & "5<>"""",$" & ce & "5<>"""",$" & cm & "5>$" & ce & "5)")
    fcL.Interior.Color = CLR_TODO_BG: fcL.Font.Color = CLR_TODO_FG: fcL.Font.Bold = True

    ' 進捗率 データバー
    Set r = ws.Range(ws.Cells(T_FIRST_DATA, C_PROG), ws.Cells(DATA_LAST, C_PROG))
    r.FormatConditions.Delete
    Dim db As Databar
    Set db = r.FormatConditions.AddDatabar
    db.MinPoint.Modify newtype:=xlConditionValueNumber, newvalue:=0
    db.MaxPoint.Modify newtype:=xlConditionValueNumber, newvalue:=1
    db.BarColor.Color = RGB(99, 190, 123)
    On Error Resume Next
    db.BarFillType = xlDataBarFillSolid
    On Error GoTo 0
End Sub

Private Sub AddExprFill(r As Range, f As String, fillC As Long)
    Dim fc As FormatCondition
    Set fc = r.FormatConditions.Add(Type:=xlExpression, Formula1:=f)
    fc.Interior.Color = fillC
End Sub

Private Sub AddCellRule(r As Range, val As String, fillC As Long, fontC As Long)
    Dim fc As FormatCondition
    Set fc = r.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="""" & val & """")
    fc.Interior.Color = fillC
    fc.Font.Color = fontC
End Sub

'==============================================================================
'  ガント(タイムライン)再構築
'==============================================================================
Public Sub RebuildGantt()
    Dim ws As Worksheet: Set ws = WsTask()
    Dim startD As Date, days As Long
    startD = WsSet().Range("B3").Value
    days = WsSet().Range("B4").Value
    If days < 7 Then days = 7
    If days > TL_MAX_DAYS Then days = TL_MAX_DAYS

    Application.ScreenUpdating = False
    BuildTimelineHeader ws, startD, days
    ApplyGanttCF ws, days
    Application.ScreenUpdating = True
End Sub

Private Sub BuildTimelineHeader(ws As Worksheet, startD As Date, days As Long)
    Dim firstCol As Long: firstCol = T_TL_START_COL
    Dim maxCol As Long:   maxCol = firstCol + TL_MAX_DAYS
    Dim lastCol As Long:  lastCol = firstCol + days - 1

    ' クリア
    ws.Range(ws.Cells(T_MONTH_ROW, firstCol), ws.Cells(T_HEADER_ROW, maxCol)).Clear

    Dim i As Long, col As Long, d As Date, wd As Integer
    For i = 0 To days - 1
        col = firstCol + i
        d = startD + i
        ws.Columns(col).ColumnWidth = 2.6
        With ws.Cells(T_HEADER_ROW, col)
            .Value = d
            .NumberFormatLocal = "d"
            .Font.Size = 8
            .HorizontalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(210, 210, 210)
        End With
        ' 月ラベル
        If i = 0 Or Day(d) = 1 Then
            With ws.Cells(T_MONTH_ROW, col)
                .Value = Format$(d, "yyyy/m")
                .Font.Bold = True: .Font.Size = 9
                .HorizontalAlignment = xlLeft
                .Interior.Color = CLR_MONTH_BG
            End With
        End If
        ' 週末・今日
        wd = Weekday(d, vbMonday)
        If d = Date Then
            ws.Cells(T_HEADER_ROW, col).Interior.Color = CLR_TODAY_BG
            ws.Cells(T_MONTH_ROW, col).Interior.Color = CLR_TODAY_BG
        ElseIf wd = 6 Then
            ws.Cells(T_HEADER_ROW, col).Interior.Color = RGB(218, 232, 252)   ' 土 青
        ElseIf wd = 7 Then
            ws.Cells(T_HEADER_ROW, col).Interior.Color = RGB(252, 224, 225)   ' 日 赤
        End If
    Next i
End Sub

Private Sub ApplyGanttCF(ws As Worksheet, days As Long)
    Dim firstCol As Long: firstCol = T_TL_START_COL
    Dim lastCol As Long:  lastCol = firstCol + days - 1
    Dim cs As String: cs = ColLetter(C_START)
    Dim ce As String: ce = ColLetter(C_END)
    Dim cp As String: cp = ColLetter(C_PROG)
    Dim cm As String: cm = ColLetter(C_DONE)
    Dim tl As String: tl = ColLetter(firstCol)
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(T_FIRST_DATA, firstCol), ws.Cells(DATA_LAST, lastCol))
    rng.FormatConditions.Delete

    Dim fcProg As FormatCondition, fcPlan As FormatCondition
    Dim fcEarly As FormatCondition, fcLate As FormatCondition, fcMark As FormatCondition
    Dim fcSat As FormatCondition, fcSun As FormatCondition, fcToday As FormatCondition

    ' 進捗バー(濃青)
    Set fcProg = rng.FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=AND($" & cs & "5<>"""",$" & ce & "5<>""""," & tl & "$4>=$" & cs & "5," & tl & "$4<=$" & cs & "5+($" & ce & "5-$" & cs & "5)*$" & cp & "5)")
    fcProg.Interior.Color = CLR_BAR_PROG
    ' 予定バー(淡青)
    Set fcPlan = rng.FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=AND($" & cs & "5<>"""",$" & ce & "5<>""""," & tl & "$4>=$" & cs & "5," & tl & "$4<=$" & ce & "5)")
    fcPlan.Interior.Color = CLR_BAR_PLAN
    ' 早期完了バンド(緑): 完了日 < 終了日 の 完了日〜終了日
    Set fcEarly = rng.FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=AND($" & cm & "5<>"""",$" & ce & "5<>"""",$" & cm & "5<$" & ce & "5," & tl & "$4>$" & cm & "5," & tl & "$4<=$" & ce & "5)")
    fcEarly.Interior.Color = RGB(169, 208, 142)
    ' 超過バンド(赤): 完了日 > 終了日 の 終了日〜完了日
    Set fcLate = rng.FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=AND($" & cm & "5<>"""",$" & ce & "5<>"""",$" & cm & "5>$" & ce & "5," & tl & "$4>$" & ce & "5," & tl & "$4<=$" & cm & "5)")
    fcLate.Interior.Color = RGB(244, 150, 150)
    ' 完了日マーカー(緑)
    Set fcMark = rng.FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=AND($" & cm & "5<>""""," & tl & "$4=$" & cm & "5)")
    fcMark.Interior.Color = RGB(0, 176, 80)
    ' 週末: 土(青) / 日(赤)
    Set fcSat = rng.FormatConditions.Add(Type:=xlExpression, Formula1:="=WEEKDAY(" & tl & "$4,2)=6")
    fcSat.Interior.Color = RGB(218, 232, 252)
    Set fcSun = rng.FormatConditions.Add(Type:=xlExpression, Formula1:="=WEEKDAY(" & tl & "$4,2)=7")
    fcSun.Interior.Color = RGB(252, 224, 225)
    ' 今日(赤い縦線)
    Set fcToday = rng.FormatConditions.Add(Type:=xlExpression, Formula1:="=" & tl & "$4=TODAY()")
    fcToday.Borders(xlLeft).LineStyle = xlContinuous
    fcToday.Borders(xlLeft).Color = RGB(255, 0, 0)
    fcToday.Borders(xlLeft).Weight = xlThin
    fcToday.Borders(xlRight).LineStyle = xlContinuous
    fcToday.Borders(xlRight).Color = RGB(255, 0, 0)
    fcToday.Borders(xlRight).Weight = xlThin

    ' 優先順位(高→低): 完了日マーカー > 早期 > 超過 > 進捗 > 予定 > 週末
    fcSun.SetFirstPriority
    fcSat.SetFirstPriority
    fcPlan.SetFirstPriority
    fcProg.SetFirstPriority
    fcLate.SetFirstPriority
    fcEarly.SetFirstPriority
    fcMark.SetFirstPriority
End Sub

'==============================================================================
'  ガント日付移動 (動的)
'==============================================================================
Public Sub GanttPrevWeek():  ShiftGanttDays -7:   End Sub
Public Sub GanttNextWeek():  ShiftGanttDays 7:    End Sub
Public Sub GanttPrevMonth(): ShiftGanttMonths -1: End Sub
Public Sub GanttNextMonth(): ShiftGanttMonths 1:  End Sub

Public Sub GanttToday()
    WsSet().Range("B3").Value = DateSerial(Year(Date), Month(Date), 1)
    RebuildGantt
    GoToToday
End Sub

Private Sub ShiftGanttDays(ByVal d As Long)
    Dim c As Range: Set c = WsSet().Range("B3")
    c.Value = CDate(c.Value) + d
    RebuildGantt
    ScrollToTimelineStart
End Sub

Private Sub ShiftGanttMonths(ByVal m As Long)
    Dim c As Range: Set c = WsSet().Range("B3")
    c.Value = DateAdd("m", m, CDate(c.Value))
    RebuildGantt
    ScrollToTimelineStart
End Sub

Private Sub ScrollToTimelineStart()
    WsTask().Activate
    On Error Resume Next
    ActiveWindow.ScrollColumn = T_TL_START_COL
    On Error GoTo 0
End Sub

'==============================================================================
'  タスク操作
'==============================================================================
Public Sub AddTask()
    Dim ws As Worksheet: Set ws = WsTask()
    Dim r As Long: r = NextTaskRow(ws)
    If r = 0 Then
        MsgBox "これ以上タスクを追加できません(上限 " & DATA_ROWS & " 件)。", vbExclamation
        Exit Sub
    End If

    Dim taskName As String
    taskName = Trim$(InputBox("タスク名を入力してください。", "タスク追加", "新しいタスク"))
    If taskName = "" Then Exit Sub   ' キャンセル / 空欄

    Dim sheetName As String
    sheetName = Trim$(InputBox("このタスクの詳細(サブタスク)シート名を入力してください。" & vbCrLf & _
        "空欄のままにすると詳細シートを作成しません。", "詳細シート名", SanitizeSheetName(taskName)))

    Application.EnableEvents = False
    WriteTask ws, r, "", taskName, ST_TODO, "中", Date, Date + 2, Empty, 8, 0, 0
    RenumberTasks ws
    Dim actual As String
    If sheetName <> "" Then
        actual = CreateDetailSheet(taskName, sheetName)
        SetDetailLink ws, r, actual
    End If
    Application.EnableEvents = True

    ws.Activate
    ws.Cells(r, C_NAME).Select
    If sheetName <> "" Then
        If MsgBox("詳細シート「" & actual & "」を作成しました。今すぐ開きますか？", _
                  vbYesNo + vbQuestion, "詳細シート") = vbYes Then
            ThisWorkbook.Worksheets(actual).Activate
        End If
    End If
End Sub

Public Sub DeleteTask()
    Dim ws As Worksheet: Set ws = WsTask()
    If ActiveSheet.Name <> SH_TASK Then ws.Activate
    Dim r As Long: r = ActiveCell.Row
    If r < T_FIRST_DATA Or r > DATA_LAST Then
        MsgBox "削除したいタスクの行を選択してから押してください。", vbExclamation: Exit Sub
    End If
    If Trim$(CStr(ws.Cells(r, C_NAME).Value)) = "" Then
        MsgBox "選択行は空です。", vbExclamation: Exit Sub
    End If
    If MsgBox("この行のタスクを削除します。よろしいですか？" & vbCrLf & _
              ws.Cells(r, C_NAME).Value, vbYesNo + vbQuestion) <> vbYes Then Exit Sub

    Dim nm As String: nm = GetDetailSheetName(ws, r)
    Application.EnableEvents = False
    If nm <> "" Then
        If SheetExists(nm) Then
            If MsgBox("詳細シート「" & nm & "」も削除しますか？", _
                      vbYesNo + vbExclamation, "詳細シート") = vbYes Then
                Application.DisplayAlerts = False
                ThisWorkbook.Worksheets(nm).Delete
                Application.DisplayAlerts = True
            End If
        End If
    End If
    ws.Cells(r, C_NAME).Hyperlinks.Delete
    ws.Range(ws.Cells(r, 1), ws.Cells(r, C_NOTE)).Delete Shift:=xlUp
    RenumberTasks ws
    Application.EnableEvents = True
End Sub

Public Sub SortByStartDate()
    Dim ws As Worksheet: Set ws = WsTask()
    Dim lastR As Long: lastR = LastTaskRow(ws)
    If lastR < T_FIRST_DATA Then Exit Sub
    Application.EnableEvents = False
    With ws.Sort
        .SortFields.Clear
        .SortFields.Add Key:=ws.Range(ws.Cells(T_FIRST_DATA, C_START), ws.Cells(lastR, C_START)), _
                        SortOn:=xlSortOnValues, Order:=xlAscending
        .SetRange ws.Range(ws.Cells(T_FIRST_DATA, 1), ws.Cells(lastR, C_NOTE))
        .Header = xlNo
        .Apply
    End With
    RenumberTasks ws
    Application.EnableEvents = True
End Sub

Public Sub GoToToday()
    Dim ws As Worksheet: Set ws = WsTask()
    ws.Activate
    Dim startD As Date: startD = WsSet().Range("B3").Value
    Dim offset As Long: offset = CLng(Date - startD)
    If offset < 0 Then offset = 0
    Dim sc As Long: sc = T_TL_START_COL + offset - 3
    If sc < T_TL_START_COL Then sc = T_TL_START_COL
    On Error Resume Next
    ActiveWindow.ScrollColumn = sc
    On Error GoTo 0
End Sub

'==============================================================================
'  今日やること 抽出 (行の表示/非表示)
'==============================================================================
'  未完了で、開始日が本日以前(着手中/予定どおり/超過)のタスクだけ表示
Public Sub ShowTodayTasks()
    Dim ws As Worksheet: Set ws = WsTask()
    ws.Activate
    Application.ScreenUpdating = False
    Dim r As Long, nm As String, st As String, sd As Variant, vis As Boolean
    For r = T_FIRST_DATA To DATA_LAST
        nm = Trim$(CStr(ws.Cells(r, C_NAME).Value))
        If nm = "" Then
            ws.Rows(r).Hidden = True
        Else
            st = CStr(ws.Cells(r, C_STATUS).Value)
            sd = ws.Cells(r, C_START).Value
            vis = (st <> ST_DONE)
            If vis And IsDate(sd) Then vis = (CDate(sd) <= Date)   ' 未来開始は除外
            ws.Rows(r).Hidden = Not vis
        End If
    Next r
    Application.ScreenUpdating = True
    MsgBox "「今日やること」を抽出しました。" & vbCrLf & _
           "(未完了で、開始日が本日以前=着手中/予定/超過 のタスク)" & vbCrLf & _
           "[全件表示] で元に戻せます。", vbInformation, "今日やること"
End Sub

'  抽出を解除して全タスクを表示
Public Sub ShowAllTasks()
    Dim ws As Worksheet: Set ws = WsTask()
    ws.Activate
    Application.ScreenUpdating = False
    ws.Range(ws.Cells(T_FIRST_DATA, 1), ws.Cells(DATA_LAST, 1)).EntireRow.Hidden = False
    Application.ScreenUpdating = True
End Sub

'==============================================================================
'  ダッシュボード
'==============================================================================
Private Sub BuildDashboard(ws As Worksheet)
    ws.Cells.Clear
    On Error Resume Next
    Dim shp As Shape
    For Each shp In ws.Shapes: shp.Delete: Next
    On Error GoTo 0

    With ws.Range("A1:N1")
        .Merge
        .Value = "ダッシュボード"
        .Font.Size = 14: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = CLR_TITLE_BG
        .HorizontalAlignment = xlLeft: .IndentLevel = 1
    End With
    ws.Rows(1).RowHeight = 26

    ' KPI カード(1段目)
    KpiCard ws, 1, 3, "総タスク数", "=COUNTIF('" & SH_TASK & "'!$C$5:$C$304,""?*"")", "0"
    KpiCard ws, 3, 3, ST_DONE, "=COUNTIF('" & SH_TASK & "'!$D$5:$D$304,""" & ST_DONE & """)", "0"
    KpiCard ws, 5, 3, ST_DOING, "=COUNTIF('" & SH_TASK & "'!$D$5:$D$304,""" & ST_DOING & """)", "0"
    KpiCard ws, 7, 3, ST_TODO, "=COUNTIF('" & SH_TASK & "'!$D$5:$D$304,""" & ST_TODO & """)", "0"
    ' KPI カード(2段目)
    KpiCard ws, 1, 6, "完了率", _
        "=IFERROR(COUNTIF('" & SH_TASK & "'!$D$5:$D$304,""" & ST_DONE & """)/COUNTIF('" & SH_TASK & "'!$C$5:$C$304,""?*""),0)", "0%"
    KpiCard ws, 3, 6, "予定工数計", "=SUM('" & SH_TASK & "'!$J$5:$J$304)", "0.0""h"""
    KpiCard ws, 5, 6, "実績工数計", "=SUM('" & SH_TASK & "'!$K$5:$K$304)", "0.0""h"""
    KpiCard ws, 7, 6, "残工数", _
        "=SUM('" & SH_TASK & "'!$J$5:$J$304)-SUM('" & SH_TASK & "'!$K$5:$K$304)", "0.0""h"""

    ' 分類別 工数テーブル 見出し
    Dim cap As Variant, i As Long
    cap = Array("分類", "タスク数", "予定(h)", "実績(h)", "残(h)")
    For i = 0 To UBound(cap)
        With ws.Cells(12, 1 + i)
            .Value = cap(i)
            .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
            .Interior.Color = CLR_HEADER_BG
            .HorizontalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(255, 255, 255)
        End With
    Next i

    ' ステータス別 件数テーブル 見出し
    ws.Cells(12, 7).Value = "ステータス"
    ws.Cells(12, 8).Value = "件数"
    Dim h As Variant
    For Each h In Array(ws.Cells(12, 7), ws.Cells(12, 8))
        With h
            .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
            .Interior.Color = CLR_HEADER_BG: .HorizontalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(255, 255, 255)
        End With
    Next h

    ws.Columns("A").ColumnWidth = 12
    ws.Columns("B:E").ColumnWidth = 9
    ws.Columns("F").ColumnWidth = 2
    ws.Columns("G").ColumnWidth = 11
    ws.Columns("H").ColumnWidth = 8

    AddButton ws, "集計更新", "RefreshDashboard", 4, 27, 96, 22, RGB(123, 80, 163)
    AddButton ws, "タスクへ", "GotoTask", 104, 27, 90, 22, RGB(68, 114, 196)

    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ws.Range("A1").Select
End Sub

Public Sub RefreshDashboard()
    Dim ws As Worksheet: Set ws = WsDash()
    Dim wsT As Worksheet: Set wsT = WsTask()
    Application.ScreenUpdating = False
    MarkDoneDates   ' 完了タスクの完了日を補完

    ' 分類別テーブル本体クリア
    ws.Range(ws.Cells(13, 1), ws.Cells(80, 5)).Clear

    ' 分類一覧(重複なし)取得
    Dim cats As Collection: Set cats = New Collection
    Dim r As Long, cat As String
    On Error Resume Next
    For r = T_FIRST_DATA To DATA_LAST
        cat = Trim$(CStr(wsT.Cells(r, C_CAT).Value))
        If cat <> "" Then cats.Add cat, cat
    Next r
    On Error GoTo 0

    Dim n As Long: n = cats.Count
    Dim row As Long
    For r = 1 To n
        row = 12 + r
        ws.Cells(row, 1).Value = cats(r)
        ws.Cells(row, 2).Formula = "=COUNTIF('" & SH_TASK & "'!$B$5:$B$304,A" & row & ")"
        ws.Cells(row, 3).Formula = "=SUMIF('" & SH_TASK & "'!$B$5:$B$304,A" & row & ",'" & SH_TASK & "'!$J$5:$J$304)"
        ws.Cells(row, 4).Formula = "=SUMIF('" & SH_TASK & "'!$B$5:$B$304,A" & row & ",'" & SH_TASK & "'!$K$5:$K$304)"
        ws.Cells(row, 5).Formula = "=C" & row & "-D" & row
        With ws.Range(ws.Cells(row, 1), ws.Cells(row, 5))
            .Borders.LineStyle = xlContinuous: .Borders.Color = CLR_GRID
            .HorizontalAlignment = xlCenter
        End With
        ws.Cells(row, 1).HorizontalAlignment = xlLeft
        ws.Range(ws.Cells(row, 3), ws.Cells(row, 5)).NumberFormat = "0.0"
    Next r

    ' ステータス別件数
    Dim stv As Variant: stv = Array(ST_TODO, ST_DOING, ST_DONE)
    For r = 0 To 2
        row = 13 + r
        ws.Cells(row, 7).Value = stv(r)
        ws.Cells(row, 8).Formula = "=COUNTIF('" & SH_TASK & "'!$D$5:$D$304,G" & row & ")"
        With ws.Range(ws.Cells(row, 7), ws.Cells(row, 8))
            .Borders.LineStyle = xlContinuous: .Borders.Color = CLR_GRID
        End With
        ws.Cells(row, 8).HorizontalAlignment = xlCenter
    Next r

    BuildDashboardCharts ws, n
    Application.ScreenUpdating = True
End Sub

Private Sub BuildDashboardCharts(ws As Worksheet, n As Long)
    Dim co As ChartObject
    For Each co In ws.ChartObjects: co.Delete: Next

    Dim topPt As Single: topPt = ws.Range("A18").Top
    Dim leftPt As Single: leftPt = ws.Range("A18").Left

    ' 分類別 工数(予定/実績) 縦棒
    If n > 0 Then
        Dim src As Range
        Set src = Application.Union( _
            ws.Range(ws.Cells(12, 1), ws.Cells(12 + n, 1)), _
            ws.Range(ws.Cells(12, 3), ws.Cells(12 + n, 4)))
        Set co = ws.ChartObjects.Add(leftPt, topPt, 430, 250)
        With co.Chart
            .ChartType = xlColumnClustered
            .SetSourceData Source:=src, PlotBy:=xlColumns
            .HasTitle = True
            .ChartTitle.Text = "分類別 工数 (予定 / 実績)"
            .HasLegend = True
        End With
    End If

    ' ステータス別 ドーナツ
    Set co = ws.ChartObjects.Add(leftPt + 445, topPt, 300, 250)
    With co.Chart
        .ChartType = xlDoughnut
        .SetSourceData Source:=ws.Range(ws.Cells(13, 7), ws.Cells(15, 8))
        .HasTitle = True
        .ChartTitle.Text = "ステータス別 タスク数"
        .HasLegend = True
        On Error Resume Next
        .ApplyDataLabels Type:=xlDataLabelsShowValue
        On Error GoTo 0
    End With
End Sub

Public Sub GotoTask()
    WsTask().Activate
End Sub

'==============================================================================
'  サンプルタスク
'==============================================================================
Private Sub AddSampleTasks(ws As Worksheet)
    Dim t As Date: t = Date
    '                                      status    prio  開始    終了    完了日   予定 実績 進捗
    WriteTask ws, 5, "計画", "要件定義", ST_DONE, "高", t - 10, t - 2, t - 4, 16, 14, 1   ' 早期完了(緑)
    WriteTask ws, 6, "設計", "基本設計", ST_DONE, "中", t - 3, t + 4, t + 6, 24, 28, 1    ' 超過完了(赤)
    WriteTask ws, 7, "開発", "実装", ST_DOING, "高", t + 1, t + 15, Empty, 60, 18, 0.3
    WriteTask ws, 8, "評価", "テスト", ST_TODO, "中", t + 12, t + 22, Empty, 32, 0, 0
    WriteTask ws, 9, "リリース", "リリース作業", ST_TODO, "低", t + 20, t + 25, Empty, 8, 0, 0
    RenumberTasks ws
End Sub

Private Sub WriteTask(ws As Worksheet, r As Long, cat As String, nm As String, _
                      status As String, prio As String, sDate As Date, eDate As Date, _
                      doneDate As Variant, plan As Double, act As Double, prog As Double)
    ws.Cells(r, C_CAT).Value = cat
    ws.Cells(r, C_NAME).Value = nm
    ws.Cells(r, C_STATUS).Value = status
    ws.Cells(r, C_PRIO).Value = prio
    ws.Cells(r, C_START).Value = sDate
    ws.Cells(r, C_END).Value = eDate
    ws.Cells(r, C_DAYS).FormulaR1C1 = "=IF(AND(RC[-2]<>"""",RC[-1]<>""""),RC[-1]-RC[-2]+1,"""")"
    If IsDate(doneDate) Then
        ws.Cells(r, C_DONE).Value = doneDate
    Else
        ws.Cells(r, C_DONE).ClearContents
    End If
    ws.Cells(r, C_PLAN).Value = plan
    ws.Cells(r, C_ACT).Value = act
    ws.Cells(r, C_PROG).Value = prog
End Sub

'==============================================================================
'  ユーティリティ
'==============================================================================
Private Function WsTask() As Worksheet: Set WsTask = ThisWorkbook.Worksheets(SH_TASK): End Function
Private Function WsSet() As Worksheet:  Set WsSet = ThisWorkbook.Worksheets(SH_SET):  End Function
Private Function WsDash() As Worksheet: Set WsDash = ThisWorkbook.Worksheets(SH_DASH): End Function

Private Function SheetExists(nm As String) As Boolean
    Dim sh As Worksheet
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
    SheetExists = Not sh Is Nothing
End Function

Private Sub DeleteSheetIfExists(nm As String)
    If SheetExists(nm) Then
        Application.DisplayAlerts = False
        ThisWorkbook.Worksheets(nm).Delete
        Application.DisplayAlerts = True
    End If
End Sub

Private Sub DeleteNameIfExists(nm As String)
    On Error Resume Next
    ThisWorkbook.Names(nm).Delete
    On Error GoTo 0
End Sub

Private Function NextTaskRow(ws As Worksheet) As Long
    Dim r As Long
    For r = T_FIRST_DATA To DATA_LAST
        If Trim$(CStr(ws.Cells(r, C_NAME).Value)) = "" Then NextTaskRow = r: Exit Function
    Next r
    NextTaskRow = 0
End Function

Private Function LastTaskRow(ws As Worksheet) As Long
    Dim r As Long
    For r = DATA_LAST To T_FIRST_DATA Step -1
        If Trim$(CStr(ws.Cells(r, C_NAME).Value)) <> "" Then LastTaskRow = r: Exit Function
    Next r
    LastTaskRow = T_FIRST_DATA - 1
End Function

Private Sub RenumberTasks(ws As Worksheet)
    Dim r As Long, n As Long
    For r = T_FIRST_DATA To DATA_LAST
        If Trim$(CStr(ws.Cells(r, C_NAME).Value)) <> "" Then
            n = n + 1
            ws.Cells(r, C_NO).Value = n
        Else
            ws.Cells(r, C_NO).ClearContents
        End If
    Next r
End Sub

Private Sub AddListValidation(r As Range, listFormula As String)
    With r.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=listFormula
        .IgnoreBlank = True
        .InCellDropdown = True
    End With
End Sub

Private Sub KpiCard(ws As Worksheet, c As Long, r As Long, label As String, _
                    formula As String, fmt As String)
    With ws.Range(ws.Cells(r, c), ws.Cells(r, c + 1))
        .Merge
        .Value = label
        .HorizontalAlignment = xlCenter: .Font.Size = 9
        .Interior.Color = CLR_HEADER_BG: .Font.Color = RGB(255, 255, 255)
        .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(255, 255, 255)
    End With
    With ws.Range(ws.Cells(r + 1, c), ws.Cells(r + 1, c + 1))
        .Merge
        .Formula = formula
        .NumberFormat = fmt
        .HorizontalAlignment = xlCenter: .Font.Size = 14: .Font.Bold = True
        .Interior.Color = RGB(242, 245, 250)
        .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(217, 217, 217)
    End With
End Sub

'  ボタン(角丸四角)を追加し、幅を返す
Private Function AddButton(ws As Worksheet, caption As String, macroName As String, _
                           leftPt As Single, topPt As Single, _
                           widthPt As Single, heightPt As Single, _
                           Optional fillColor As Long = -1) As Single
    Dim sh As Shape
    Set sh = ws.Shapes.AddShape(msoShapeRoundedRectangle, leftPt, topPt, widthPt, heightPt)
    If fillColor < 0 Then fillColor = CLR_HEADER_BG
    sh.Fill.ForeColor.RGB = fillColor
    sh.Line.Visible = msoFalse
    With sh.TextFrame2
        .VerticalAnchor = msoAnchorMiddle
        With .TextRange
            .Text = caption
            .Font.Size = 9
            .Font.Bold = msoTrue
            .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            .ParagraphFormat.Alignment = msoAlignCenter
        End With
    End With
    sh.OnAction = macroName
    AddButton = widthPt
End Function

'  列番号 → 列文字 ("M" など)
Private Function ColLetter(ByVal c As Long) As String
    Dim s As String
    Do
        s = Chr$(65 + (c - 1) Mod 26) & s
        c = (c - 1) \ 26
    Loop While c > 0
    ColLetter = s
End Function

'==============================================================================
'  詳細(サブタスク)シート
'==============================================================================
'  そのシートが詳細(サブタスク)シートかどうか判定
Private Function IsDetailSheet(ws As Worksheet) As Boolean
    If ws.Name = SH_SET Or ws.Name = SH_TASK Or ws.Name = SH_DASH Then Exit Function
    On Error Resume Next
    IsDetailSheet = (CStr(ws.Cells(D_HEADER_ROW, DC_NAME).Value) = "サブタスク名")
    On Error GoTo 0
End Function

'  タスク一覧の各タスクについて、未作成なら詳細シートを作成
Public Sub CreateSheetsForAllTasks()
    Dim ws As Worksheet: Set ws = WsTask()
    Dim r As Long, taskName As String, nm As String, actual As String
    Application.ScreenUpdating = False
    For r = T_FIRST_DATA To DATA_LAST
        taskName = Trim$(CStr(ws.Cells(r, C_NAME).Value))
        If taskName <> "" Then
            nm = GetDetailSheetName(ws, r)
            If nm = "" Or Not SheetExists(nm) Then
                actual = CreateDetailSheet(taskName, taskName)
                SetDetailLink ws, r, actual
            End If
        End If
    Next r
    Application.ScreenUpdating = True
End Sub

Private Function CreateDetailSheet(taskName As String, desiredName As String) As String
    Dim nm As String
    nm = UniqueSheetName(SanitizeSheetName(desiredName))
    Dim sh As Worksheet
    Set sh = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    sh.Name = nm
    BuildDetailSheet sh, taskName
    CreateDetailSheet = nm
End Function

'  シート名に使えない文字を除去し 31 文字以内に
Private Function SanitizeSheetName(ByVal s As String) As String
    Dim bad As Variant, b As Variant
    s = Trim$(s)
    bad = Array(":", "\", "/", "?", "*", "[", "]", "'")
    For Each b In bad
        s = Replace$(s, CStr(b), "_")
    Next b
    If Len(s) = 0 Then s = "タスク"
    If Len(s) > 31 Then s = Left$(s, 31)
    SanitizeSheetName = s
End Function

'  既存と重複しないシート名を返す
Private Function UniqueSheetName(ByVal base As String) As String
    Dim nm As String, i As Long, suffix As String
    nm = base: i = 1
    Do While SheetExists(nm)
        i = i + 1
        suffix = "_" & i
        If Len(base) + Len(suffix) > 31 Then
            nm = Left$(base, 31 - Len(suffix)) & suffix
        Else
            nm = base & suffix
        End If
    Loop
    UniqueSheetName = nm
End Function

'  タスク名セルに詳細シートへのリンクを埋め込む
Private Sub SetDetailLink(ws As Worksheet, r As Long, sheetName As String)
    Dim cel As Range: Set cel = ws.Cells(r, C_NAME)
    Dim disp As String: disp = CStr(cel.Value)
    If disp = "" Then disp = sheetName
    cel.Hyperlinks.Delete
    ws.Hyperlinks.Add Anchor:=cel, Address:="", _
        SubAddress:="'" & sheetName & "'!A1", TextToDisplay:=disp
End Sub

'  タスク行(タスク名セル)に紐づく詳細シート名を取得(無ければ "")
Private Function GetDetailSheetName(ws As Worksheet, r As Long) As String
    Dim cel As Range: Set cel = ws.Cells(r, C_NAME)
    If cel.Hyperlinks.Count > 0 Then
        Dim sa As String: sa = cel.Hyperlinks(1).SubAddress   ' 'Name'!A1
        Dim p As Long: p = InStrRev(sa, "!")
        If p > 0 Then sa = Left$(sa, p - 1)
        sa = Trim$(sa)
        If Len(sa) >= 2 Then
            If Left$(sa, 1) = "'" And Right$(sa, 1) = "'" Then sa = Mid$(sa, 2, Len(sa) - 2)
        End If
        GetDetailSheetName = Replace$(sa, "''", "'")
    Else
        GetDetailSheetName = ""
    End If
End Function

'  詳細シートの雛形を作成
Private Sub BuildDetailSheet(ws As Worksheet, taskName As String)
    ws.Cells.Clear
    On Error Resume Next
    Dim shp As Shape
    For Each shp In ws.Shapes: shp.Delete: Next
    On Error GoTo 0

    ' タイトル
    With ws.Range(ws.Cells(D_TITLE_ROW, 1), ws.Cells(D_TITLE_ROW, DC_MEMO))
        .Merge
        .Value = "タスク詳細: " & taskName
        .Font.Size = 14: .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = CLR_TITLE_BG
        .HorizontalAlignment = xlLeft: .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    ws.Rows(D_TITLE_ROW).RowHeight = 26
    ws.Rows(D_BTN_ROW).RowHeight = 30

    ' 見出し
    Dim heads As Variant, c As Long
    heads = Array("No", "サブタスク名", "ステータス", "期日", "調査結果・メモ")
    For c = 0 To UBound(heads)
        With ws.Cells(D_HEADER_ROW, c + 1)
            .Value = heads(c)
            .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
            .Interior.Color = CLR_HEADER_BG
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(255, 255, 255)
        End With
    Next c
    ws.Rows(D_HEADER_ROW).RowHeight = 24

    ' 列幅
    ws.Columns(DC_NO).ColumnWidth = 4
    ws.Columns(DC_NAME).ColumnWidth = 30
    ws.Columns(DC_STATUS).ColumnWidth = 11
    ws.Columns(DC_DUE).ColumnWidth = 12
    ws.Columns(DC_MEMO).ColumnWidth = 64

    ' データ域
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(D_FIRST_DATA, 1), ws.Cells(D_LAST, DC_MEMO))
    With rng
        .Font.Size = 10
        .Borders.LineStyle = xlContinuous: .Borders.Color = CLR_GRID
        .VerticalAlignment = xlTop
    End With
    ws.Range(ws.Cells(D_FIRST_DATA, DC_NO), ws.Cells(D_LAST, DC_NO)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(D_FIRST_DATA, DC_STATUS), ws.Cells(D_LAST, DC_STATUS)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(D_FIRST_DATA, DC_DUE), ws.Cells(D_LAST, DC_DUE)).NumberFormatLocal = "yyyy/mm/dd"
    ws.Range(ws.Cells(D_FIRST_DATA, DC_DUE), ws.Cells(D_LAST, DC_DUE)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(D_FIRST_DATA, DC_MEMO), ws.Cells(D_LAST, DC_MEMO)).WrapText = True

    ' 入力規則(ステータスはタスクと共通)
    AddListValidation ws.Range(ws.Cells(D_FIRST_DATA, DC_STATUS), ws.Cells(D_LAST, DC_STATUS)), "=StatusList"

    ' ステータス色分け
    Dim rs As Range
    Set rs = ws.Range(ws.Cells(D_FIRST_DATA, DC_STATUS), ws.Cells(D_LAST, DC_STATUS))
    rs.FormatConditions.Delete
    AddCellRule rs, ST_DONE, CLR_DONE_BG, CLR_DONE_FG
    AddCellRule rs, ST_DOING, CLR_DOING_BG, CLR_DOING_FG
    AddCellRule rs, ST_TODO, CLR_TODO_BG, CLR_TODO_FG

    ' ボタン
    AddButton ws, "サブタスク追加", "AddSubTask", 4, 27, 110, 22, RGB(0, 153, 76)
    AddButton ws, "一覧へ反映", "RollupActiveSheet", 118, 27, 96, 22, RGB(123, 80, 163)
    AddButton ws, "タスク一覧へ戻る", "GotoTaskList", 218, 27, 120, 22, RGB(68, 114, 196)

    ' 固定枠 / 表示
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ws.Cells(D_FIRST_DATA, 1).Select
    ActiveWindow.FreezePanes = True
    ws.Cells(D_FIRST_DATA, DC_NAME).Select
End Sub

'  サブタスク追加(詳細シート上で実行)
Public Sub AddSubTask()
    Dim ws As Worksheet: Set ws = ActiveSheet
    If Not IsDetailSheet(ws) Then
        MsgBox "サブタスクは詳細シート上で追加してください。", vbExclamation: Exit Sub
    End If
    Dim r As Long
    For r = D_FIRST_DATA To D_LAST
        If Trim$(CStr(ws.Cells(r, DC_NAME).Value)) = "" Then Exit For
    Next r
    If r > D_LAST Then MsgBox "サブタスクの上限に達しました。", vbExclamation: Exit Sub
    Application.EnableEvents = False
    ws.Cells(r, DC_NAME).Value = "新しいサブタスク"
    ws.Cells(r, DC_STATUS).Value = ST_TODO
    RenumberDetail ws
    Application.EnableEvents = True
    ws.Cells(r, DC_NAME).Select
End Sub

Private Sub RenumberDetail(ws As Worksheet)
    Dim r As Long, n As Long
    For r = D_FIRST_DATA To D_LAST
        If Trim$(CStr(ws.Cells(r, DC_NAME).Value)) <> "" Then
            n = n + 1: ws.Cells(r, DC_NO).Value = n
        Else
            ws.Cells(r, DC_NO).ClearContents
        End If
    Next r
End Sub

Public Sub GotoTaskList()
    WsTask().Activate
End Sub

'==============================================================================
'  選択タスクの詳細シートを開く(無ければ作成)
'==============================================================================
Public Sub OpenDetailSheet()
    Dim ws As Worksheet: Set ws = WsTask()
    If ActiveSheet.Name <> SH_TASK Then ws.Activate
    Dim r As Long: r = ActiveCell.Row
    If r < T_FIRST_DATA Or r > DATA_LAST Then
        MsgBox "タスクの行を選択してください。", vbExclamation: Exit Sub
    End If
    Dim taskName As String: taskName = Trim$(CStr(ws.Cells(r, C_NAME).Value))
    If taskName = "" Then MsgBox "空の行です。", vbExclamation: Exit Sub

    Dim nm As String: nm = GetDetailSheetName(ws, r)
    If nm <> "" Then
        If SheetExists(nm) Then ThisWorkbook.Worksheets(nm).Activate: Exit Sub
    End If

    If MsgBox("このタスクの詳細シートがありません。作成しますか？", vbYesNo + vbQuestion) <> vbYes Then Exit Sub
    Dim sn As String
    sn = Trim$(InputBox("詳細シート名を入力してください。", "詳細シート作成", SanitizeSheetName(taskName)))
    If sn = "" Then Exit Sub
    Application.EnableEvents = False
    Dim actual As String: actual = CreateDetailSheet(taskName, sn)
    SetDetailLink ws, r, actual
    Application.EnableEvents = True
    ThisWorkbook.Worksheets(actual).Activate
End Sub

'==============================================================================
'  サブタスク → タスク一覧へのロールアップ反映
'==============================================================================
'  現在の詳細シートの内容を、対応するタスク行へ反映
Public Sub RollupActiveSheet()
    Dim sh As Worksheet: Set sh = ActiveSheet
    If Not IsDetailSheet(sh) Then
        MsgBox "詳細シート上で実行してください。", vbExclamation: Exit Sub
    End If
    Dim ws As Worksheet: Set ws = WsTask()
    Dim r As Long, found As Long
    For r = T_FIRST_DATA To DATA_LAST
        If StrComp(GetDetailSheetName(ws, r), sh.Name, vbTextCompare) = 0 Then found = r: Exit For
    Next r
    If found = 0 Then
        MsgBox "このシートに対応するタスク行が見つかりませんでした。" & vbCrLf & _
               "(タスク名のリンクが切れている可能性があります)", vbExclamation: Exit Sub
    End If
    RollupRow ws, found, sh
    MsgBox "タスク一覧へ反映しました。", vbInformation
End Sub

'  全タスクのロールアップ反映
Public Sub UpdateAllRollups()
    Dim ws As Worksheet: Set ws = WsTask()
    Dim r As Long, nm As String
    Application.ScreenUpdating = False
    For r = T_FIRST_DATA To DATA_LAST
        If Trim$(CStr(ws.Cells(r, C_NAME).Value)) <> "" Then
            nm = GetDetailSheetName(ws, r)
            If nm <> "" Then
                If SheetExists(nm) Then RollupRow ws, r, ThisWorkbook.Worksheets(nm)
            End If
        End If
    Next r
    Application.ScreenUpdating = True
End Sub

'  ボタン用: 反映 + ダッシュボード更新
Public Sub ReflectSubTasks()
    UpdateAllRollups
    RefreshDashboard
    MsgBox "サブタスクの状況をタスク一覧・ダッシュボードへ反映しました。", vbInformation
End Sub

'==============================================================================
'  完了日の自動入力
'==============================================================================
'  ステータスが「完了」で完了日が空のタスクに、本日を入力(後から手入力で変更可)
Public Sub MarkDoneDates()
    Dim ws As Worksheet: Set ws = WsTask()
    Dim r As Long
    Dim prev As Boolean: prev = Application.EnableEvents
    Application.EnableEvents = False
    For r = T_FIRST_DATA To DATA_LAST
        If CStr(ws.Cells(r, C_STATUS).Value) = ST_DONE Then
            If ws.Cells(r, C_DONE).Value = "" Then ws.Cells(r, C_DONE).Value = Date
        End If
    Next r
    Application.EnableEvents = prev
End Sub

'  ThisWorkbook の Workbook_SheetChange から呼ぶ(任意・即時入力用)
'    Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
'        If Sh.Name = "タスク" Then OnTaskWorksheetChange Target
'    End Sub
Public Sub OnTaskWorksheetChange(ByVal Target As Range)
    On Error GoTo done
    Dim ws As Worksheet: Set ws = WsTask()
    Dim inter As Range
    Set inter = Application.Intersect(Target, ws.Range(ws.Cells(T_FIRST_DATA, C_STATUS), ws.Cells(DATA_LAST, C_STATUS)))
    If inter Is Nothing Then Exit Sub
    Application.EnableEvents = False
    Dim cel As Range
    For Each cel In inter.Cells
        If CStr(cel.Value) = ST_DONE And ws.Cells(cel.Row, C_DONE).Value = "" Then
            ws.Cells(cel.Row, C_DONE).Value = Date
        End If
    Next cel
done:
    Application.EnableEvents = True
End Sub

'  1タスク分のロールアップ: 進捗率=完了/総数、ステータスを自動判定
Private Sub RollupRow(ws As Worksheet, r As Long, sh As Worksheet)
    Dim rr As Long, total As Long, done As Long, doing As Long
    Dim nm As String, st As String
    For rr = D_FIRST_DATA To D_LAST
        nm = Trim$(CStr(sh.Cells(rr, DC_NAME).Value))
        If nm <> "" Then
            total = total + 1
            st = Trim$(CStr(sh.Cells(rr, DC_STATUS).Value))
            If st = ST_DONE Then
                done = done + 1
            ElseIf st = ST_DOING Then
                doing = doing + 1
            End If
        End If
    Next rr
    If total = 0 Then Exit Sub
    Dim prevEvents As Boolean: prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    ws.Cells(r, C_PROG).Value = done / total
    If done = total Then
        ws.Cells(r, C_STATUS).Value = ST_DONE
        If ws.Cells(r, C_DONE).Value = "" Then ws.Cells(r, C_DONE).Value = Date
    ElseIf doing > 0 Or done > 0 Then
        ws.Cells(r, C_STATUS).Value = ST_DOING
    Else
        ws.Cells(r, C_STATUS).Value = ST_TODO
    End If
    Application.EnableEvents = prevEvents
End Sub

'  サンプルのサブタスク(セットアップ時のデモ用)
Private Sub AddSampleSubTasks(ws As Worksheet)
    ws.Cells(D_FIRST_DATA + 0, DC_NAME).Value = "現状調査"
    ws.Cells(D_FIRST_DATA + 0, DC_STATUS).Value = ST_DONE
    ws.Cells(D_FIRST_DATA + 0, DC_MEMO).Value = "既存資料を確認。論点を洗い出した。"
    ws.Cells(D_FIRST_DATA + 1, DC_NAME).Value = "関係者ヒアリング"
    ws.Cells(D_FIRST_DATA + 1, DC_STATUS).Value = ST_DOING
    ws.Cells(D_FIRST_DATA + 1, DC_MEMO).Value = "確認中。"
    ws.Cells(D_FIRST_DATA + 2, DC_NAME).Value = "要件まとめ"
    ws.Cells(D_FIRST_DATA + 2, DC_STATUS).Value = ST_TODO
    RenumberDetail ws
End Sub
