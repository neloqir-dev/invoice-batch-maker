Attribute VB_Name = "modInvoiceLogic"
'請求書づくりの計算と確認。gas/logic.js と同じ決まりを VBA で書いたものです。
'Windows と Mac の両方の Excel で動くように、Scripting.Dictionary・正規表現・CreateObject は使っていません。
Option Explicit

Public Const MAX_LINES As Long = 15
Private Const DATE_CELL_MESSAGE As String = "が日付に変わっています。セルの表示形式を文字（書式なしテキスト）にして、入れ直してください"

Public Function DataHeaders() As Variant
    DataHeaders = Array("請求書番号", "取引先コード", "請求日", "支払期限", "品目", "数量", "単位", "単価", "税率", "備考")
End Function

Public Function CustomerHeaders() As Variant
    CustomerHeaders = Array("取引先コード", "取引先名", "敬称", "郵便番号", "住所", "担当者")
End Function

Public Function SettingKeys() As Variant
    SettingKeys = Array("自社名", "登録番号", "郵便番号", "住所", "電話", "振込先", "端数処理", "支払期限", "番号の頭")
End Function

Public Function SettingDefault(ByVal key As String) As String
    Select Case key
        Case "端数処理": SettingDefault = "切り捨て"
        Case "支払期限": SettingDefault = "翌月末"
        Case "番号の頭": SettingDefault = "INV-"
        Case Else: SettingDefault = ""
    End Select
End Function

'Collection に、そのキーがあるか（キーの大文字・小文字は区別されません）
Public Function HasKey(ByVal c As Collection, ByVal key As String) As Boolean
    Dim dummy As Boolean
    On Error GoTo NotFound
    dummy = IsObject(c.Item(key))
    HasKey = True
    Exit Function
NotFound:
    HasKey = False
End Function

Public Function GetSettingValue(ByVal settings As Collection, ByVal key As String) As String
    Dim v As String
    If HasKey(settings, key) Then v = TextOf(settings.Item(key))
    If v = "" Then v = SettingDefault(key)
    GetSettingValue = v
End Function

Public Function TextOf(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then
        TextOf = ""
    Else
        TextOf = Trim$(Replace(CStr(v), "　", " "))
    End If
End Function

'全角の数字・記号を半角に（StrConv は Mac で使えないことがあるため、自分で置きかえる）
Public Function ToHalf(ByVal s As String) As String
    Dim i As Long, code As Long, out As String, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536
        If code >= &HFF01& And code <= &HFF5E& Then
            out = out & ChrW(code - &HFEE0&)
        Else
            out = out & ch
        End If
    Next i
    ToHalf = out
End Function

Private Function Pad2(ByVal n As Long) As String
    Pad2 = Right$("0" & CStr(n), 2)
End Function

Public Function IsoOf(ByVal d As Date) As String
    IsoOf = CStr(Year(d)) & "-" & Pad2(Month(d)) & "-" & Pad2(Day(d))
End Function

'日付を "yyyy-mm-dd" にそろえる。読めなければ ""
Public Function NormalizeDate(ByVal v As Variant) As String
    Dim t As String, parts() As String, y As Long, m As Long, d As Long, dt As Date
    If VarType(v) = vbDate Then
        NormalizeDate = IsoOf(v)
        Exit Function
    End If
    t = ToHalf(TextOf(v))
    t = Replace(Replace(Replace(t, "年", "-"), "月", "-"), "日", "")
    t = Replace(t, "/", "-")
    parts = Split(t, "-")
    If UBound(parts) <> 2 Then Exit Function
    If Not (parts(0) Like "####") Then Exit Function
    If Not (parts(1) Like "#" Or parts(1) Like "##") Then Exit Function
    If Not (parts(2) Like "#" Or parts(2) Like "##") Then Exit Function
    y = CLng(parts(0)): m = CLng(parts(1)): d = CLng(parts(2))
    If m < 1 Or m > 12 Or d < 1 Or d > 31 Then Exit Function
    dt = DateSerial(y, m, d)
    If Year(dt) <> y Or Month(dt) <> m Or Day(dt) <> d Then Exit Function
    NormalizeDate = IsoOf(dt)
End Function

Private Sub SplitIso(ByVal iso As String, ByRef y As Long, ByRef m As Long, ByRef d As Long)
    y = CLng(Left$(iso, 4))
    m = CLng(Mid$(iso, 6, 2))
    d = CLng(Mid$(iso, 9, 2))
End Sub

Public Function DueDateFor(ByVal issueIso As String, ByVal rule As String) As String
    Dim y As Long, m As Long, d As Long
    SplitIso issueIso, y, m, d
    Select Case rule
        Case "当月末": DueDateFor = IsoOf(DateSerial(y, m + 1, 0))
        Case "30日後": DueDateFor = IsoOf(DateSerial(y, m, d + 30))
        Case Else: DueDateFor = IsoOf(DateSerial(y, m + 2, 0)) '翌月末
    End Select
End Function

Public Function JpDate(ByVal iso As String) As String
    Dim y As Long, m As Long, d As Long
    SplitIso iso, y, m, d
    JpDate = CStr(y) & "年" & CStr(m) & "月" & CStr(d) & "日"
End Function

'"1,200" や "１２００円" を数に。読めなければ ok = False
Public Function ParseNumber(ByVal v As Variant, ByRef ok As Boolean) As Double
    Dim t As String, i As Long, ch As String, dots As Long, digits As Long
    ok = False
    Select Case VarType(v)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            ParseNumber = CDbl(v)
            ok = True
            Exit Function
    End Select
    t = ToHalf(TextOf(v))
    t = Replace(Replace(Replace(Replace(Replace(t, ",", ""), "円", ""), "\", ""), "￥", ""), " ", "")
    If t = "" Then Exit Function
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch = "-" Then
            If i <> 1 Then Exit Function
        ElseIf ch = "." Then
            dots = dots + 1
            If dots > 1 Or i = Len(t) Then Exit Function
        ElseIf ch Like "#" Then
            digits = digits + 1
        Else
            Exit Function
        End If
    Next i
    If digits = 0 Then Exit Function
    ParseNumber = Val(t) 'Val は地域の設定によらず "." を小数点として読む
    ok = True
End Function

'10 か 8 を返す。読めなければ 0
Public Function ParseRate(ByVal v As Variant) As Long
    Dim d As Double, t As String
    Select Case VarType(v)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            d = CDbl(v)
            If d > 0 And d < 1 Then d = d * 100 'セルが % の書式（0.1）のとき
            If Abs(d - 10) < 0.000001 Then ParseRate = 10
            If Abs(d - 8) < 0.000001 Then ParseRate = 8
            Exit Function
    End Select
    t = Replace(Replace(ToHalf(TextOf(v)), "%", ""), "％", "")
    If t = "10" Then ParseRate = 10
    If t = "8" Then ParseRate = 8
End Function

'分子 / 100 を、決めた端数処理で整数にする（マイナスは、0 の側に向けて同じ処理）
Public Function RoundHundredths(ByVal numerator As Double, ByVal mode As String) As Double
    Dim s As Double, a As Double, r As Double
    s = 1
    If numerator < 0 Then s = -1
    a = Abs(numerator)
    Select Case mode
        Case "四捨五入": r = Int((a + 50) / 100)
        Case "切り上げ": r = -Int(-a / 100)
        Case Else: r = Int(a / 100)
    End Select
    RoundHundredths = s * r
End Function

Public Function LineAmount(ByVal qty As Double, ByVal unitPrice As Double, ByVal mode As String) As Double
    Dim q100 As Double
    q100 = Int(qty * 100 + 0.5)
    LineAmount = RoundHundredths(q100 * unitPrice, mode)
End Function

Public Function TaxFor(ByVal base As Double, ByVal rate As Long, ByVal mode As String) As Double
    TaxFor = RoundHundredths(base * rate, mode)
End Function

Public Function SafeFileName(ByVal s As String) As String
    Dim bad As Variant, i As Long
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|", vbCr, vbLf, vbTab)
    For i = LBound(bad) To UBound(bad)
        s = Replace(s, bad(i), "_")
    Next i
    SafeFileName = Trim$(s)
End Function

Private Function CharWidth(ByVal ch As String) As Long
    Dim code As Long
    code = AscW(ch)
    If code < 0 Then code = code + 65536
    If code <= &HFF& Or (code >= &HFF61& And code <= &HFF9F&) Then
        CharWidth = 1
    Else
        CharWidth = 2
    End If
End Function

'半角を1、全角を2と数えたときの幅が half の所に入れると、何行になるか（gas/layout.js の textLines と同じ）
Public Function TextLines(ByVal s As String, ByVal half As Long) As Long
    Dim i As Long, w As Long, n As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = vbLf Then
            n = n + LinesFor(w, half)
            w = 0
        Else
            w = w + CharWidth(ch)
        End If
    Next i
    TextLines = n + LinesFor(w, half)
End Function

Private Function LinesFor(ByVal w As Long, ByVal half As Long) As Long
    LinesFor = (w + half - 1) \ half
    If LinesFor < 1 Then LinesFor = 1
End Function

'セルに書く文字が、数・日付・式に変わらないように、先頭に ' を付ける（' はセルの値には入らない）
Public Function CellText(ByVal s As String) As String
    If s <> "" Then CellText = "'" & s
End Function

Public Function YenText(ByVal n As Double) As String
    YenText = Format$(n, "#,##0") & "円"
End Function

Public Function CheckSettings(ByVal settings As Collection) As Collection
    Dim errs As New Collection, v As String
    If GetSettingValue(settings, "自社名") = "" Then errs.Add "「設定」の自社名が空です"
    If Not (GetSettingValue(settings, "登録番号") Like "T#############") Then errs.Add "「設定」の登録番号は、T と13桁の数字で入れてください（適格請求書に要ります）"
    If GetSettingValue(settings, "振込先") = "" Then errs.Add "「設定」の振込先が空です"
    v = GetSettingValue(settings, "端数処理")
    If v <> "切り捨て" And v <> "四捨五入" And v <> "切り上げ" Then errs.Add "「設定」の端数処理は、切り捨て・四捨五入・切り上げ のどれかにしてください"
    v = GetSettingValue(settings, "支払期限")
    If v <> "翌月末" And v <> "当月末" And v <> "30日後" Then errs.Add "「設定」の支払期限は、翌月末・当月末・30日後 のどれかにしてください"
    Set CheckSettings = errs
End Function

'表（Range.Value の2次元の配列。1行目が見出し）の、見出しの列番号。無ければ 0
Public Function HeaderIndex(ByVal values As Variant, ByVal name As String) As Long
    Dim c As Long
    For c = LBound(values, 2) To UBound(values, 2)
        If TextOf(values(LBound(values, 1), c)) = name Then
            HeaderIndex = c
            Exit Function
        End If
    Next c
End Function

Public Function CellOf(ByVal values As Variant, ByVal r As Long, ByVal name As String) As Variant
    Dim c As Long
    c = HeaderIndex(values, name)
    If c = 0 Then
        CellOf = Empty
    Else
        CellOf = values(r, c)
    End If
End Function

Private Function RowIsBlank(ByVal values As Variant, ByVal r As Long) As Boolean
    Dim h As Variant
    For Each h In DataHeaders()
        If TextOf(CellOf(values, r, CStr(h))) <> "" Then Exit Function
    Next h
    RowIsBlank = True
End Function

Private Sub AddRowError(ByVal errs As Collection, ByVal r As Long, ByVal field As String, ByVal msg As String)
    errs.Add CStr(r) & "行目の" & field & "：" & msg
End Sub

'1行を読む。直すところは errs に足す
Public Function ReadLine(ByVal values As Variant, ByVal r As Long, ByVal mode As String, ByVal errs As Collection) As InvoiceLine
    Dim ln As New InvoiceLine, ok As Boolean, before As Long
    before = errs.Count
    ln.RowNumber = r
    '「2026-12」のような番号は、Excel の側で日付に変わることがある。そのまま使うと、ちがう番号になる
    If VarType(CellOf(values, r, "請求書番号")) = vbDate Then
        ln.BadNumber = True
        AddRowError errs, r, "請求書番号", "請求書番号" & DATE_CELL_MESSAGE
    Else
        ln.InvoiceNumber = TextOf(CellOf(values, r, "請求書番号"))
    End If
    If VarType(CellOf(values, r, "取引先コード")) = vbDate Then
        AddRowError errs, r, "取引先コード", "取引先コード" & DATE_CELL_MESSAGE
    Else
        ln.CustomerCode = TextOf(CellOf(values, r, "取引先コード"))
        If ln.CustomerCode = "" Then AddRowError errs, r, "取引先コード", "取引先コードが空です"
    End If
    ln.IssueDate = NormalizeDate(CellOf(values, r, "請求日"))
    If ln.IssueDate = "" Then AddRowError errs, r, "請求日", "請求日が日付として読めません（例：2026-12-25）"
    If TextOf(CellOf(values, r, "支払期限")) <> "" Then
        ln.DueDate = NormalizeDate(CellOf(values, r, "支払期限"))
        If ln.DueDate = "" Then
            AddRowError errs, r, "支払期限", "支払期限が日付として読めません"
        ElseIf ln.IssueDate <> "" And ln.DueDate < ln.IssueDate Then
            AddRowError errs, r, "支払期限", "支払期限が請求日より前です"
        End If
    End If
    ln.ItemName = TextOf(CellOf(values, r, "品目"))
    If ln.ItemName = "" Then AddRowError errs, r, "品目", "品目が空です"
    ln.Qty = ParseNumber(CellOf(values, r, "数量"), ok)
    If Not ok Then
        AddRowError errs, r, "数量", "数量が数として読めません"
    ElseIf ln.Qty <= 0 Then
        AddRowError errs, r, "数量", "数量は0より大きくしてください（値引きは、単価をマイナスにします）"
    ElseIf Abs(Int(ln.Qty * 100 + 0.5) - ln.Qty * 100) > 0.000001 Then
        AddRowError errs, r, "数量", "数量は小数第2位までにしてください"
    End If
    ln.UnitName = TextOf(CellOf(values, r, "単位"))
    ln.UnitPrice = ParseNumber(CellOf(values, r, "単価"), ok)
    If Not ok Then
        AddRowError errs, r, "単価", "単価が数として読めません"
    ElseIf Int(ln.UnitPrice) <> ln.UnitPrice Then
        AddRowError errs, r, "単価", "単価は円の整数にしてください"
    End If
    ln.Rate = ParseRate(CellOf(values, r, "税率"))
    If ln.Rate = 0 Then AddRowError errs, r, "税率", "税率は 10 か 8 にしてください（8 は軽減税率）"
    ln.Note = TextOf(CellOf(values, r, "備考"))
    If errs.Count = before Then ln.Amount = LineAmount(ln.Qty, ln.UnitPrice, mode)
    Set ReadLine = ln
End Function

Private Sub AddDistinct(ByVal c As Collection, ByVal v As String)
    If v = "" Then Exit Sub
    If Not HasKey(c, "k" & v) Then c.Add v, "k" & v
End Sub

Private Function JoinCollection(ByVal c As Collection, ByVal sep As String) As String
    Dim v As Variant, s As String
    For Each v In c
        If s <> "" Then s = s & sep
        s = s & CStr(v)
    Next v
    JoinCollection = s
End Function

'「取引先」の表から探して、請求書に写す。戻り値は、そのコードの行の数（2以上なら、どちらの宛先か決められない）
Private Function FillCustomer(ByVal custValues As Variant, ByVal inv As Invoice) As Long
    Dim r As Long, found As Long
    If Not IsArray(custValues) Then Exit Function
    For r = LBound(custValues, 1) + 1 To UBound(custValues, 1)
        If TextOf(CellOf(custValues, r, "取引先コード")) = inv.CustomerCode Then
            found = found + 1
            inv.CustomerName = TextOf(CellOf(custValues, r, "取引先名"))
            inv.Honorific = TextOf(CellOf(custValues, r, "敬称"))
            If inv.Honorific = "" Then inv.Honorific = "御中"
            inv.Zip = TextOf(CellOf(custValues, r, "郵便番号"))
            inv.Address = TextOf(CellOf(custValues, r, "住所"))
            inv.Person = TextOf(CellOf(custValues, r, "担当者"))
        End If
    Next r
    FillCustomer = found
End Function

Private Sub BuildTotals(ByVal inv As Invoice, ByVal mode As String, ByVal dueRule As String)
    Dim ln As InvoiceLine
    For Each ln In inv.Lines
        If ln.Rate = 10 Then
            inv.Has10 = True
            inv.Base10 = inv.Base10 + ln.Amount
        Else
            inv.Has8 = True
            inv.Base8 = inv.Base8 + ln.Amount
        End If
        If inv.DueDate = "" And ln.DueDate <> "" Then inv.DueDate = ln.DueDate
    Next ln
    If inv.Has10 Then inv.Tax10 = TaxFor(inv.Base10, 10, mode)
    If inv.Has8 Then inv.Tax8 = TaxFor(inv.Base8, 8, mode)
    inv.Subtotal = inv.Base10 + inv.Base8
    inv.TaxTotal = inv.Tax10 + inv.Tax8
    inv.Total = inv.Subtotal + inv.TaxTotal
    If inv.DueDate = "" Then inv.DueDate = DueDateFor(inv.IssueDate, dueRule)
    inv.FileName = SafeFileName("請求書_" & inv.Number & "_" & inv.CustomerName) & ".pdf"
End Sub

'表の行から請求書を組み立て、作るもの（ready）と作らないもの（skipped）に分ける。
'doneKeys は、作成済みの番号をキー、そのときの合計を値にしたもの。戻り値は「設定」の直すところ
Public Function PlanInvoices(ByVal dataValues As Variant, ByVal custValues As Variant, ByVal settings As Collection, _
                             ByVal doneKeys As Collection, ByVal ready As Collection, ByVal skipped As Collection) As Collection
    Dim settingErrors As Collection, groups As New Collection, order As New Collection
    Dim mode As String, prefix As String, r As Long, key As String
    Dim inv As Invoice, ln As InvoiceLine, errs As Collection, e As Variant, k As Variant
    Dim codes As Collection, dates As Collection, dues As Collection
    Dim custCount As Long, doneTotal As Double, ok As Boolean

    Set settingErrors = CheckSettings(settings)
    mode = GetSettingValue(settings, "端数処理")
    prefix = GetSettingValue(settings, "番号の頭")

    If IsArray(dataValues) Then
        For r = LBound(dataValues, 1) + 1 To UBound(dataValues, 1)
            If Not RowIsBlank(dataValues, r) Then
                Set errs = New Collection
                Set ln = ReadLine(dataValues, r, mode, errs)
                If ln.BadNumber Then
                    key = "（番号を決められない行 " & CStr(r) & "）"
                ElseIf ln.InvoiceNumber <> "" Then
                    key = ln.InvoiceNumber
                ElseIf ln.CustomerCode <> "" And ln.IssueDate <> "" Then
                    key = prefix & Replace(ln.IssueDate, "-", "") & "-" & ln.CustomerCode
                Else
                    key = "（番号を決められない行 " & CStr(r) & "）"
                End If
                If Not HasKey(groups, key) Then
                    Set inv = New Invoice
                    inv.Number = key
                    inv.CustomerCode = ln.CustomerCode
                    inv.IssueDate = ln.IssueDate
                    groups.Add inv, key
                    order.Add key
                End If
                Set inv = groups.Item(key)
                inv.Lines.Add ln
                For Each e In errs
                    inv.Errors.Add e
                Next e
            End If
        Next r
    End If

    For Each k In order
        Set inv = groups.Item(CStr(k))
        Set codes = New Collection: Set dates = New Collection: Set dues = New Collection
        For Each ln In inv.Lines
            AddDistinct codes, ln.CustomerCode
            AddDistinct dates, ln.IssueDate
            AddDistinct dues, ln.DueDate
        Next ln
        If codes.Count > 1 Then inv.Errors.Add "同じ請求書番号に、別の取引先が入っています（" & JoinCollection(codes, "・") & "）"
        If dates.Count > 1 Then inv.Errors.Add "同じ請求書番号に、別の請求日が入っています（" & JoinCollection(dates, "・") & "）"
        If dues.Count > 1 Then inv.Errors.Add "同じ請求書番号に、別の支払期限が入っています（" & JoinCollection(dues, "・") & "）"
        If inv.CustomerCode <> "" Then
            custCount = FillCustomer(custValues, inv)
            If custCount = 0 Then
                inv.Errors.Add "取引先「" & inv.CustomerCode & "」が「取引先」の表にありません"
            ElseIf custCount > 1 Then
                inv.Errors.Add "取引先「" & inv.CustomerCode & "」が「取引先」の表に" & custCount & "行あります。1行にしてください"
            ElseIf inv.CustomerName = "" Then
                inv.Errors.Add "取引先「" & inv.CustomerCode & "」の取引先名が空です"
            End If
        End If
        If inv.Lines.Count > MAX_LINES Then inv.Errors.Add "明細が" & MAX_LINES & "行を超えています（" & inv.Lines.Count & "行）。請求書を分けてください"
        If inv.Errors.Count = 0 Then
            BuildTotals inv, mode, GetSettingValue(settings, "支払期限")
            If inv.Total <= 0 Then inv.Errors.Add "合計が0円以下です"
            If inv.Base10 < 0 Then inv.Errors.Add "10%の対象の合計がマイナスです"
            If inv.Base8 < 0 Then inv.Errors.Add "8%の対象の合計がマイナスです"
        End If
        If inv.Errors.Count > 0 Then
            inv.Reason = "直すところがあります"
            skipped.Add inv
        ElseIf HasKey(doneKeys, inv.Number) Then
            '作ったときの合計とくらべる（あとから足した行に気づくため）
            doneTotal = ParseNumber(doneKeys.Item(inv.Number), ok)
            If ok And doneTotal <> inv.Total Then
                inv.Reason = "作成済みですが、合計が変わっています"
                inv.Errors.Add "作成済みの合計は " & YenText(doneTotal) & "、いまの表では " & YenText(inv.Total) & " です。あとから足した行は、別の請求書番号を書くと作れます"
            Else
                inv.Reason = "作成済みなので飛ばしました"
            End If
            skipped.Add inv
        ElseIf settingErrors.Count > 0 Then
            inv.Reason = "「設定」を直してください"
            For Each e In settingErrors
                inv.Errors.Add e
            Next e
            skipped.Add inv
        Else
            ready.Add inv
        End If
    Next k
    Set PlanInvoices = settingErrors
End Function

Public Function Summary(ByVal ready As Collection, ByVal skipped As Collection) As String
    Dim inv As Invoice, doneCount As Long, badCount As Long, s As String
    For Each inv In skipped
        If inv.Reason = "作成済みなので飛ばしました" Then
            doneCount = doneCount + 1
        Else
            badCount = badCount + 1
        End If
    Next inv
    s = "作る請求書 " & ready.Count & "件"
    If doneCount > 0 Then s = s & "、作成済みで飛ばす " & doneCount & "件"
    If badCount > 0 Then s = s & "、直すところがあって作らない " & badCount & "件"
    Summary = s
End Function
