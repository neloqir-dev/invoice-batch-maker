Attribute VB_Name = "modSelfTest"
'計算の決まりを確かめる（tests/cases.json と同じ例）。
'Excel で RunSelfTest を実行すると、合わなかった数を出します。イミディエイト ウィンドウに中身を書きます。
Option Explicit

Private failures As Long
Private checks As Long

Private Sub Check(ByVal label As String, ByVal actual As Variant, ByVal expected As Variant)
    checks = checks + 1
    If CStr(actual) <> CStr(expected) Then
        failures = failures + 1
        Debug.Print "合わない: " & label & " 出た値=" & CStr(actual) & " 期待=" & CStr(expected)
    End If
End Sub

Public Sub RunSelfTest()
    failures = 0
    checks = 0
    Check "lineAmount", LineAmount(1, 80000, "切り捨て"), 80000
    Check "lineAmount", LineAmount(2.5, 8000, "切り捨て"), 20000
    Check "lineAmount", LineAmount(1.25, 333, "切り捨て"), 416
    Check "lineAmount", LineAmount(1.25, 333, "四捨五入"), 416
    Check "lineAmount", LineAmount(1.25, 333, "切り上げ"), 417
    Check "lineAmount", LineAmount(0.5, 999, "四捨五入"), 500
    Check "lineAmount", LineAmount(1, -3000, "切り捨て"), -3000
    Check "lineAmount", LineAmount(0.5, -999, "切り捨て"), -499
    Check "taxFor", TaxFor(101000, 10, "切り捨て"), 10100
    Check "taxFor", TaxFor(1620, 8, "切り捨て"), 129
    Check "taxFor", TaxFor(1620, 8, "四捨五入"), 130
    Check "taxFor", TaxFor(1620, 8, "切り上げ"), 130
    Check "taxFor", TaxFor(1625, 8, "四捨五入"), 130
    Check "taxFor", TaxFor(12345, 10, "四捨五入"), 1235
    Check "taxFor", TaxFor(12344, 10, "四捨五入"), 1234
    Check "dueDateFor", DueDateFor("2026-12-25", "翌月末"), "2027-01-31"
    Check "dueDateFor", DueDateFor("2027-01-31", "翌月末"), "2027-02-28"
    Check "dueDateFor", DueDateFor("2028-01-15", "翌月末"), "2028-02-29"
    Check "dueDateFor", DueDateFor("2026-11-10", "当月末"), "2026-11-30"
    Check "dueDateFor", DueDateFor("2026-12-20", "30日後"), "2027-01-19"
    Check "textLines", TextLines("", 90), 1
    Check "textLines", TextLines("あいうえお", 10), 1
    Check "textLines", TextLines("あいうえおか", 10), 2
    Check "textLines", TextLines("abcdefghijk", 10), 2
    Check "textLines", TextLines("ｱｲｳｴｵ", 5), 1
    Check "normalizeDate", NormalizeDate("2026/12/5"), "2026-12-05"
    Check "normalizeDate", NormalizeDate("2026年12月5日"), "2026-12-05"
    Check "normalizeDate", NormalizeDate("2026-02-30"), ""
    Check "normalizeDate", NormalizeDate(DateSerial(2026, 12, 5)), "2026-12-05"
    Check "parseRate", ParseRate("10%"), 10
    Check "parseRate", ParseRate(0.08), 8
    Check "parseRate", ParseRate("5"), 0
    Check "safeFileName", SafeFileName("a/b:c"), "a_b_c"
    Check "jpDate", JpDate("2027-01-05"), "2027年1月5日"
    Dim ok As Boolean
    Check "parseNumber", ParseNumber("1,200", ok), 1200
    Check "parseNumber ok", ok, True
    ParseNumber "たくさん", ok
    Check "parseNumber ng", ok, False
    Debug.Print "確かめた数: " & checks & " / 合わなかった数: " & failures
    If failures = 0 Then
        MsgBox "計算の確かめ：" & checks & "件すべて合いました。", vbInformation
    Else
        MsgBox "計算の確かめ：" & failures & "件が合いませんでした（イミディエイト ウィンドウを見てください）。", vbExclamation
    End If
End Sub
