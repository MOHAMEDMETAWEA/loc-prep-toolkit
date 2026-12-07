Attribute VB_Name = "modSelfTest"
Option Explicit

' ===========================================================================
'  modSelfTest  -  self checks for the string logic
'
'  Run RunSelfTests after you import the modules. It needs no workbook data
'  and no files: it exercises the CSV writer/parser and the placeholder
'  signature directly, so a green result means the pieces the other two
'  macros rely on are behaving.
' ===========================================================================

Public Sub RunSelfTests()
    Dim passed As Long
    Dim failed As Long
    Dim failures As String

    Check "escape plain text", CsvEscape("hello"), "hello", passed, failed, failures
    Check "escape comma", CsvEscape("a,b"), """a,b""", passed, failed, failures
    Check "escape quote", CsvEscape("say ""hi"""), """say """"hi""""""", passed, failed, failures
    Check "escape newline", CsvEscape("one" & vbLf & "two"), """one" & vbLf & "two""", passed, failed, failures

    ' Round trip: two rows, quoted comma, embedded newline, doubled quote.
    Dim csv As Variant
    Dim text As String
    text = "ID,Target" & vbCrLf _
         & "a.1," & CsvEscape("Xin chào, bạn") & vbCrLf _
         & "a.2," & CsvEscape("dòng một" & vbLf & "dòng hai") & vbCrLf _
         & "a.3," & CsvEscape("anh ấy nói ""ok""") & vbCrLf
    csv = ParseCsv(text)
    Check "parse row count", CStr(UBound(csv, 1)), "4", passed, failed, failures
    Check "parse column count", CStr(UBound(csv, 2)), "2", passed, failed, failures
    Check "parse quoted comma", CStr(csv(2, 2)), "Xin chào, bạn", passed, failed, failures
    Check "parse embedded newline", CStr(csv(3, 2)), "dòng một" & vbLf & "dòng hai", passed, failed, failures
    Check "parse doubled quote", CStr(csv(4, 2)), "anh ấy nói ""ok""", passed, failed, failures

    ' A byte order mark must not become part of the first header cell.
    Dim withBom As Variant
    withBom = ParseCsv(ChrW(65279) & "ID,Target" & vbLf & "x,1" & vbLf)
    Check "parse strips BOM", CStr(withBom(1, 1)), "ID", passed, failed, failures

    ' Placeholder signatures: order must not matter, content and count must.
    Check "sig empty", TokenSignature("Xin chào"), "", passed, failed, failures
    Check "sig two tokens", TokenSignature("{1} of {0}"), "{0}|{1}", passed, failed, failures
    Check "sig order insensitive", TokenSignature("{0} {1}"), TokenSignature("{1} {0}"), passed, failed, failures
    Check "sig count matters", CStr(TokenSignature("{0} {0}") = TokenSignature("{0}")), "False", passed, failed, failures
    Check "sig percent", TokenSignature("Còn %d lần"), "%d", passed, failed, failures
    Check "sig percent literal", TokenSignature("Giảm 50%"), "", passed, failed, failures
    Check "sig tags", TokenSignature("Đọc <b>điều khoản</b>"), "</b>|<b>", passed, failed, failures
    Check "sig not maths", TokenSignature("a < b and c > d"), "", passed, failed, failures

    ' TrimText must eat ordinary and non-breaking spaces.
    Check "trim spaces", TrimText("  Xin chào  "), "Xin chào", passed, failed, failures
    Check "trim nbsp", TrimText(ChrW(160) & "abc" & ChrW(160)), "abc", passed, failed, failures

    If failed = 0 Then
        MsgBox passed & " self checks passed." & vbCrLf & vbCrLf _
               & "The string logic is behaving. You can run ScanAndExport now.", _
               vbInformation, "LocPrep self test"
    Else
        MsgBox passed & " passed, " & failed & " failed." & vbCrLf & vbCrLf & failures, _
               vbCritical, "LocPrep self test"
    End If
End Sub

Private Sub Check(ByVal label As String, ByVal actual As String, ByVal expected As String, _
                  ByRef passed As Long, ByRef failed As Long, ByRef failures As String)
    If actual = expected Then
        passed = passed + 1
        Debug.Print "PASS  " & label
    Else
        failed = failed + 1
        failures = failures & "- " & label & ": expected [" & expected & "], got [" & actual & "]" & vbCrLf
        Debug.Print "FAIL  " & label & " expected [" & expected & "] got [" & actual & "]"
    End If
End Sub
