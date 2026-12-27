Attribute VB_Name = "modInvoiceMain"
'Excel の側の処理（表の用意・確かめる・請求書の PDF づくり）。
'計算と確認は modInvoiceLogic、セルの配置は gas/layout.js と同じです。
'メールは送りません。PDF をフォルダに置くところまでです。
Option Explicit

Private Const SH_DATA As String = "請求データ"
Private Const SH_CUSTOMERS As String = "取引先"
Private Const SH_SETTINGS As String = "設定"
Private Const SH_DONE As String = "作成済み"
Private Const SH_CHECK As String = "確認の結果"
Private Const SH_PRINT As String = "印刷用"
Private Const FOLDER_KEY As String = "PDFの保存先フォルダ"
Public Const FIRST_LINE_ROW As Long = 14 '明細の1行目（gas/layout.js と同じ）
Private Const LAYOUT_ROWS As Long = 36

Private Function FindSheet(ByVal name As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = name Then
            Set FindSheet = ws
            Exit Function
        End If
    Next ws
End Function

Private Function EnsureSheet(ByVal name As String, Optional ByVal headers As Variant) As Worksheet
    Dim ws As Worksheet
    Set ws = FindSheet(name)
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = name
        If Not IsMissing(headers) Then
            ws.Range(ws.Cells(1, 1), ws.Cells(1, UBound(headers) - LBound(headers) + 1)).Value = headers
            ws.Rows(1).Font.Bold = True
        End If
    End If
    Set EnsureSheet = ws
End Function

Private Function DoneHeaders() As Variant
    DoneHeaders = Array("請求書番号", "取引先名", "合計（税込）", "ファイル名", "ファイルの場所", "作った日時")
End Function

'はじめに1回：表を用意する
Public Sub SetupSheets()
    Dim ws As Worksheet, keys As Variant, i As Long
    '番号とコードの列は文字にする（打った 001 や 2026-12 が、数や日付に変わらないように）
    If FindSheet(SH_DATA) Is Nothing Then
        Set ws = EnsureSheet(SH_DATA, DataHeaders())
        ws.Range("A2:B" & ws.Rows.Count).NumberFormat = "@"
    End If
    If FindSheet(SH_CUSTOMERS) Is Nothing Then
        Set ws = EnsureSheet(SH_CUSTOMERS, CustomerHeaders())
        ws.Range("A2:A" & ws.Rows.Count).NumberFormat = "@"
    End If
    If FindSheet(SH_SETTINGS) Is Nothing Then
        Set ws = EnsureSheet(SH_SETTINGS, Array("項目", "値"))
        keys = SettingKeys()
        For i = LBound(keys) To UBound(keys)
            ws.Cells(i + 2, 1).Value = keys(i)
            ws.Cells(i + 2, 2).Value = SettingDefault(CStr(keys(i)))
        Next i
        ws.Cells(UBound(keys) + 3, 1).Value = FOLDER_KEY
    End If
    EnsureSheet SH_DONE, DoneHeaders()
    MsgBox "表を用意しました。「設定」に自社名・登録番号・振込先を入れてから、CheckInvoices（確かめる）を実行してください。", vbInformation
End Sub

Private Function ReadValues(ByVal name As String) As Variant
    Dim ws As Worksheet
    Set ws = FindSheet(name)
    If ws Is Nothing Then Exit Function
    If Application.WorksheetFunction.CountA(ws.Cells) = 0 Then Exit Function
    ReadValues = ws.UsedRange.Value
    If Not IsArray(ReadValues) Then ReadValues = Empty
End Function

Private Function ReadSettings() As Collection
    Dim c As New Collection, v As Variant, r As Long, key As String
    v = ReadValues(SH_SETTINGS)
    If IsArray(v) Then
        For r = LBound(v, 1) + 1 To UBound(v, 1)
            key = TextOf(v(r, LBound(v, 2)))
            If key <> "" And Not HasKey(c, key) Then c.Add v(r, LBound(v, 2) + 1), key
        Next r
    End If
    Set ReadSettings = c
End Function

'作成済みの番号をキー、そのときの合計を値にしたもの
Private Function ReadDone() As Collection
    Dim c As New Collection, v As Variant, r As Long, key As String
    v = ReadValues(SH_DONE)
    If IsArray(v) Then
        For r = LBound(v, 1) + 1 To UBound(v, 1)
            key = TextOf(v(r, LBound(v, 2)))
            If key <> "" And Not HasKey(c, key) Then c.Add CellOf(v, r, "合計（税込）"), key
        Next r
    End If
    Set ReadDone = c
End Function

Private Function JoinErrors(ByVal errs As Collection) As String
    Dim e As Variant, s As String
    For Each e In errs
        If s <> "" Then s = s & vbLf
        s = s & CStr(e)
    Next e
    JoinErrors = s
End Function

Private Sub WriteCheck(ByVal ready As Collection, ByVal skipped As Collection, ByVal settingErrors As Collection)
    Dim ws As Worksheet, r As Long, inv As Invoice, e As Variant
    Set ws = EnsureSheet(SH_CHECK)
    ws.Cells.Clear
    ws.Range("A1:E1").Value = Array("請求書番号", "どうなるか", "取引先", "合計（税込）", "直すところ")
    ws.Rows(1).Font.Bold = True
    r = 2
    For Each inv In ready
        ws.Cells(r, 1).Value = CellText(inv.Number)
        ws.Cells(r, 2).Value = "作る"
        ws.Cells(r, 3).Value = CellText(inv.CustomerName)
        ws.Cells(r, 4).Value = inv.Total
        r = r + 1
    Next inv
    For Each inv In skipped
        ws.Cells(r, 1).Value = CellText(inv.Number)
        ws.Cells(r, 2).Value = CellText(inv.Reason)
        ws.Cells(r, 5).Value = CellText(JoinErrors(inv.Errors))
        r = r + 1
    Next inv
    For Each e In settingErrors
        ws.Cells(r, 1).Value = "（設定）"
        ws.Cells(r, 2).Value = "直してください"
        ws.Cells(r, 5).Value = CellText(CStr(e))
        r = r + 1
    Next e
    ws.Columns("D").NumberFormat = "#,##0"
End Sub

Private Function PlanNow(ByVal ready As Collection, ByVal skipped As Collection, ByRef summaryText As String) As Collection
    Dim settingErrors As Collection
    Set settingErrors = PlanInvoices(ReadValues(SH_DATA), ReadValues(SH_CUSTOMERS), ReadSettings(), ReadDone(), ready, skipped)
    WriteCheck ready, skipped, settingErrors
    summaryText = Summary(ready, skipped)
    Set PlanNow = settingErrors
End Function

'確かめるだけ（PDF は作らない）
Public Sub CheckInvoices()
    Dim ready As New Collection, skipped As New Collection, s As String
    PlanNow ready, skipped, s
    MsgBox s & vbLf & "詳しくは「確認の結果」を見てください。", vbInformation
End Sub

Private Function OutputFolder() As String
    Dim folder As String, sep As String
    sep = Application.PathSeparator
    folder = GetSettingValue(ReadSettings(), FOLDER_KEY)
    If folder = "" Then folder = ThisWorkbook.Path & sep & "請求書PDF"
    If Right$(folder, 1) = sep Then folder = Left$(folder, Len(folder) - 1)
    If Dir(folder, vbDirectory) = "" Then MkDir folder
    OutputFolder = folder
End Function

'請求書1枚を「印刷用」のシートに書く（セルの配置は gas/layout.js と同じ）
Private Sub WriteInvoice(ByVal ws As Worksheet, ByVal inv As Invoice, ByVal settings As Collection)
    Dim r As Long, ln As InvoiceLine, notes As String
    ws.Cells.Clear
    ws.Range("A1").Value = "請求書"
    ws.Range("A1:F1").Merge
    ws.Range("A1").Font.Size = 20
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").HorizontalAlignment = xlCenter
    ws.Range("E2").Value = "請求書番号"
    ws.Range("F2").Value = CellText(inv.Number)
    ws.Range("E3").Value = "請求日"
    ws.Range("F3").Value = JpDate(inv.IssueDate)

    ws.Range("A5").Value = CellText(inv.CustomerName & " " & inv.Honorific)
    ws.Range("A5").Font.Size = 14
    ws.Range("A5").Font.Bold = True
    If inv.Zip <> "" Then ws.Range("A6").Value = "〒" & inv.Zip
    ws.Range("A7").Value = CellText(inv.Address)
    If inv.Person <> "" Then ws.Range("A8").Value = CellText(inv.Person & " 様")

    ws.Range("D5").Value = CellText(GetSettingValue(settings, "自社名"))
    If GetSettingValue(settings, "郵便番号") <> "" Then ws.Range("D6").Value = "〒" & GetSettingValue(settings, "郵便番号")
    ws.Range("D7").Value = CellText(GetSettingValue(settings, "住所"))
    If GetSettingValue(settings, "電話") <> "" Then ws.Range("D8").Value = "電話 " & GetSettingValue(settings, "電話")
    ws.Range("D9").Value = "登録番号 " & GetSettingValue(settings, "登録番号")

    ws.Range("A10").Value = "下記のとおり、ご請求申し上げます。"
    ws.Range("A11").Value = "ご請求金額（税込）"
    ws.Range("C11").Value = inv.Total
    ws.Range("C11").NumberFormat = "#,##0""円"""
    ws.Range("A11:C11").Font.Bold = True
    ws.Range("D11").Value = "お支払期限"
    ws.Range("E11").Value = JpDate(inv.DueDate)

    ws.Range(ws.Cells(FIRST_LINE_ROW - 1, 1), ws.Cells(FIRST_LINE_ROW - 1, 6)).Value = Array("品目", "数量", "単位", "単価", "税率", "金額")
    ws.Range(ws.Cells(FIRST_LINE_ROW - 1, 1), ws.Cells(FIRST_LINE_ROW - 1, 6)).Font.Bold = True
    r = FIRST_LINE_ROW
    For Each ln In inv.Lines
        If ln.Rate = 8 Then
            ws.Cells(r, 1).Value = CellText(ln.ItemName & " ※")
        Else
            ws.Cells(r, 1).Value = CellText(ln.ItemName)
        End If
        ws.Cells(r, 2).Value = ln.Qty
        ws.Cells(r, 3).Value = CellText(ln.UnitName)
        ws.Cells(r, 4).Value = ln.UnitPrice
        ws.Cells(r, 5).Value = CStr(ln.Rate) & "%"
        ws.Cells(r, 6).Value = ln.Amount
        If ln.Note <> "" Then
            If notes <> "" Then notes = notes & "／"
            notes = notes & ln.Note
        End If
        r = r + 1
    Next ln
    With ws.Range(ws.Cells(FIRST_LINE_ROW - 1, 1), ws.Cells(FIRST_LINE_ROW + MAX_LINES - 1, 6))
        .Borders.LineStyle = xlContinuous
    End With
    ws.Range(ws.Cells(FIRST_LINE_ROW, 4), ws.Cells(FIRST_LINE_ROW + MAX_LINES - 1, 4)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(FIRST_LINE_ROW, 6), ws.Cells(FIRST_LINE_ROW + MAX_LINES - 1, 6)).NumberFormat = "#,##0"

    r = FIRST_LINE_ROW + MAX_LINES
    ws.Cells(r, 4).Value = "小計（税抜）"
    ws.Cells(r, 6).Value = inv.Subtotal
    r = r + 1
    If inv.Has10 Then
        ws.Cells(r, 2).Value = "10%対象"
        ws.Cells(r, 3).Value = inv.Base10
        ws.Cells(r, 4).Value = "消費税（10%）"
        ws.Cells(r, 6).Value = inv.Tax10
        r = r + 1
    End If
    If inv.Has8 Then
        ws.Cells(r, 2).Value = "8%対象（軽減税率）"
        ws.Cells(r, 3).Value = inv.Base8
        ws.Cells(r, 4).Value = "消費税（8%）"
        ws.Cells(r, 6).Value = inv.Tax8
        r = r + 1
    End If
    ws.Cells(r, 4).Value = "合計（税込）"
    ws.Cells(r, 6).Value = inv.Total
    ws.Range(ws.Cells(r, 4), ws.Cells(r, 6)).Font.Bold = True
    ws.Range(ws.Cells(FIRST_LINE_ROW + MAX_LINES, 3), ws.Cells(r, 6)).NumberFormat = "#,##0"
    If inv.Has8 Then ws.Cells(r + 1, 1).Value = "※は軽減税率（8%）の対象です。"
    ws.Cells(LAYOUT_ROWS - 2, 1).Value = "お振込先：" & GetSettingValue(settings, "振込先")
    If notes <> "" Then ws.Cells(LAYOUT_ROWS, 1).Value = "備考：" & notes
    ws.Columns(1).ColumnWidth = 32
    ws.Range("B:E").ColumnWidth = 12
    ws.Columns(6).ColumnWidth = 18 '請求書番号（INV-20261225-C001 など）が1行に入る幅

    '長い品目・住所・備考などは、切らずに折り返す（gas/layout.js の WRAPS と同じ所・同じ幅）
    ws.Range("F2").WrapText = True
    ws.Rows(2).AutoFit
    With ws.Range(ws.Cells(FIRST_LINE_ROW, 1), ws.Cells(FIRST_LINE_ROW + MAX_LINES - 1, 6))
        .WrapText = True
        .VerticalAlignment = xlTop
        .EntireRow.AutoFit
    End With
    ws.Rows(5).RowHeight = 21
    ws.Rows(7).RowHeight = 18
    ws.Rows(LAYOUT_ROWS - 2).RowHeight = 18
    ws.Rows(LAYOUT_ROWS).RowHeight = 18
    WrapBlock ws, 5, "A", "C", 40, 21
    WrapBlock ws, 5, "D", "F", 40, 21
    WrapBlock ws, 7, "A", "C", 54, 18
    WrapBlock ws, 7, "D", "F", 40, 18
    WrapBlock ws, LAYOUT_ROWS - 2, "A", "F", 90, 18
    WrapBlock ws, LAYOUT_ROWS, "A", "F", 90, 18
End Sub

'横のセルとつないで折り返す。つないだセルは高さが自動で変わらないので、行の数から決める
Private Sub WrapBlock(ByVal ws As Worksheet, ByVal r As Long, ByVal fromCol As String, ByVal toCol As String, ByVal half As Long, ByVal lineHeight As Double)
    Dim h As Double
    h = TextLines(CStr(ws.Range(fromCol & r).Value), half) * lineHeight
    If h > 400 Then h = 400 'Excel の行の高さは 409 まで
    With ws.Range(fromCol & r & ":" & toCol & r)
        .Merge
        .WrapText = True
        .VerticalAlignment = xlTop
    End With
    If h > ws.Rows(r).RowHeight Then ws.Rows(r).RowHeight = h
End Sub

Private Sub PreparePage(ByVal ws As Worksheet)
    On Error Resume Next 'プリンターの設定が無い Mac などで、ページの設定が失敗しても続ける
    With ws.PageSetup
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .PrintArea = "$A$1:$F$" & LAYOUT_ROWS
    End With
    On Error GoTo 0
End Sub

'請求書の PDF を作る
Public Sub CreateInvoices()
    Dim ready As New Collection, skipped As New Collection, s As String
    Dim settings As Collection, folder As String, path As String
    Dim ws As Worksheet, doneWs As Worksheet, inv As Invoice, made As Long, failed As String, nextRow As Long

    PlanNow ready, skipped, s
    If ready.Count = 0 Then
        MsgBox "作る請求書がありません（" & s & "）。「確認の結果」を見てください。", vbInformation
        Exit Sub
    End If
    If MsgBox(s & vbLf & "PDF を作りますか？", vbOKCancel + vbQuestion) <> vbOK Then Exit Sub

    Set settings = ReadSettings()
    On Error GoTo Failed
    folder = OutputFolder()
    Set ws = EnsureSheet(SH_PRINT)
    Set doneWs = EnsureSheet(SH_DONE, DoneHeaders())
    PreparePage ws
    Application.ScreenUpdating = False
    For Each inv In ready
        path = folder & Application.PathSeparator & inv.FileName
        If Dir(path) <> "" Then
            failed = inv.Number & "：同じ名前のファイルがすでにあります（" & path & "）"
            Exit For
        End If
        WriteInvoice ws, inv, settings
        ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=path, Quality:=xlQualityStandard, _
            IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=False
        nextRow = doneWs.Cells(doneWs.Rows.Count, 1).End(xlUp).Row + 1
        doneWs.Cells(nextRow, 1).Value = CellText(inv.Number)
        doneWs.Cells(nextRow, 2).Value = CellText(inv.CustomerName)
        doneWs.Cells(nextRow, 3).Value = inv.Total
        doneWs.Cells(nextRow, 4).Value = CellText(inv.FileName)
        doneWs.Cells(nextRow, 5).Value = path
        doneWs.Cells(nextRow, 6).Value = Now
        made = made + 1
    Next inv
    Application.ScreenUpdating = True
    If failed <> "" Then
        MsgBox "請求書を " & made & "件 作りました。" & vbLf & "止まったところ：" & failed, vbExclamation
    Else
        MsgBox "請求書を " & made & "件 作りました。" & vbLf & folder, vbInformation
    End If
    Exit Sub
Failed:
    Application.ScreenUpdating = True
    MsgBox "請求書を " & made & "件 作ったところで止まりました。" & vbLf & Err.Description & vbLf & _
           "作った分は「作成済み」に書いてあります。直してから、もう一度実行すると続きから作ります。", vbExclamation
End Sub
