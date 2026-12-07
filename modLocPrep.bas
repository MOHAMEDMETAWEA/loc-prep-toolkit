Attribute VB_Name = "modLocPrep"
Option Explicit

' ===========================================================================
'  modLocPrep  -  localization file preparation for Excel
'
'  What it does
'    1. CreateSampleSheet   builds a demo "Strings" sheet so you can try the
'                           tool without any other files
'    2. ScanAndExport       checks every row, writes a report sheet, and
'                           exports the rows that still need work to a
'                           UTF-8 CSV for the translator
'    3. ImportTranslations  reads the finished CSV back and fills the Target
'                           column, matched on ID
'
'  Sheet layout expected on the "Strings" sheet (row 1 holds the headers)
'     A  ID        unique string key, never translated
'     B  Context   optional note for the translator (screen, file, comment)
'     C  Source    source text
'     D  Target    translation; empty means not translated yet
'     E  Issue     written by the macro, one status per row
'
'  Requirements: Excel on Windows (ADODB and Scripting.Dictionary ship with
'  it). No VBA reference needs to be added; everything is late bound.
' ===========================================================================

Private Const APP_TITLE As String = "LocPrep"

' --- Sheet and column layout: change these if your sheet is laid out differently
Private Const SHEET_STRINGS As String = "Strings"
Private Const SHEET_REPORT As String = "LocPrep_Report"
Private Const HEADER_ROW As Long = 1
Private Const FIRST_DATA_ROW As Long = 2
Private Const COL_ID As Long = 1
Private Const COL_CONTEXT As Long = 2
Private Const COL_SOURCE As Long = 3
Private Const COL_TARGET As Long = 4
Private Const COL_ISSUE As Long = 5

' --- Row status values
Private Const ST_OK As String = "OK"
Private Const ST_EMPTY_TARGET As String = "EMPTY_TARGET"
Private Const ST_SAME_AS_SOURCE As String = "SAME_AS_SOURCE"
Private Const ST_PLACEHOLDER As String = "PLACEHOLDER_MISMATCH"
Private Const ST_WHITESPACE As String = "WHITESPACE_MISMATCH"
Private Const ST_NO_SOURCE As String = "MISSING_SOURCE"
Private Const ST_NO_ID As String = "MISSING_ID"
Private Const ST_DUPLICATE As String = "DUPLICATE_ID"

' ---------------------------------------------------------------------------
'  1. Entry points
' ---------------------------------------------------------------------------

' Scan the Strings sheet, write the report, and export the rows that still
' need work. This is the macro to put on a button.
Public Sub ScanAndExport()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim results As Variant
    Dim needWork As Long
    Dim savePath As Variant
    Dim csvText As String

    On Error GoTo Failed

    Set ws = StringsSheet()
    If ws Is Nothing Then Exit Sub
    lastRow = LastDataRow(ws)
    If lastRow < FIRST_DATA_ROW Then
        MsgBox "The '" & SHEET_STRINGS & "' sheet has no data rows.", vbExclamation, APP_TITLE
        Exit Sub
    End If

    results = ScanRows(ws, lastRow)
    needWork = CountNeedingWork(results)

    If needWork = 0 Then
        WriteReport ws, results, vbNullString, 0
        MsgBox "Nothing needs translating: all " & (lastRow - FIRST_DATA_ROW + 1) _
               & " row(s) already have a target.", vbInformation, APP_TITLE
        Exit Sub
    End If

    savePath = AskSavePath()
    If VarType(savePath) = vbBoolean Then Exit Sub   ' user cancelled

    csvText = BuildExportCsv(results)
    WriteTextFileUtf8 CStr(savePath), csvText
    WriteReport ws, results, CStr(savePath), needWork

    MsgBox needWork & " row(s) exported to:" & vbCrLf & CStr(savePath) & vbCrLf & vbCrLf _
           & "Counts and per-row issues are on the '" & SHEET_REPORT & "' sheet.", _
           vbInformation, APP_TITLE
    Exit Sub

Failed:
    MsgBox "Scan failed: " & Err.Description, vbCritical, APP_TITLE
End Sub

' Read a translator's finished CSV back into the Target column.
Public Sub ImportTranslations()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim path As Variant
    Dim raw As String
    Dim csv As Variant
    Dim colId As Long
    Dim colTarget As Long
    Dim rowIndex As Object
    Dim r As Long
    Dim id As String
    Dim incoming As String
    Dim existing As String
    Dim updated As Long
    Dim unchanged As Long
    Dim blank As Long
    Dim unknown As Long
    Dim unknownList As String
    Dim duplicateIds As Long
    Dim backupName As String

    On Error GoTo Failed

    Set ws = StringsSheet()
    If ws Is Nothing Then Exit Sub
    lastRow = LastDataRow(ws)
    If lastRow < FIRST_DATA_ROW Then
        MsgBox "The '" & SHEET_STRINGS & "' sheet has no data rows.", vbExclamation, APP_TITLE
        Exit Sub
    End If

    path = AskOpenPath()
    If VarType(path) = vbBoolean Then Exit Sub   ' user cancelled

    raw = ReadTextFileUtf8(CStr(path))
    csv = ParseCsv(raw)

    If UBound(csv, 1) < 2 Then
        MsgBox "That file has no data rows (only a header, or nothing at all).", vbExclamation, APP_TITLE
        Exit Sub
    End If

    colId = FindColumn(csv, "id")
    colTarget = FindColumn(csv, "target")
    If colId = 0 Or colTarget = 0 Then
        MsgBox "The CSV must have a header row with 'ID' and 'Target' columns.", vbExclamation, APP_TITLE
        Exit Sub
    End If

    ' Map every ID on the sheet to its row so the import is a lookup, not a scan.
    Set rowIndex = CreateObject("Scripting.Dictionary")
    rowIndex.CompareMode = 1   ' vbTextCompare
    duplicateIds = 0
    For r = FIRST_DATA_ROW To lastRow
        id = TrimText(CellText(ws.Cells(r, COL_ID).Value))
        If Len(id) > 0 Then
            If rowIndex.Exists(id) Then
                duplicateIds = duplicateIds + 1
            Else
                rowIndex.Add id, r
            End If
        End If
    Next r

    ' Back up the sheet before overwriting anything.
    backupName = BackupSheet(ws)

    unknownList = vbNullString
    For r = 2 To UBound(csv, 1)
        id = TrimText(CStr(csv(r, colId)))
        If Len(id) > 0 Then
            If Not rowIndex.Exists(id) Then
                unknown = unknown + 1
                If unknown <= 10 Then
                    unknownList = unknownList & vbCrLf & "  " & id
                End If
            Else
                incoming = CStr(csv(r, colTarget))
                If Len(TrimText(incoming)) = 0 Then
                    blank = blank + 1
                Else
                    existing = CellText(ws.Cells(rowIndex(id), COL_TARGET).Value)
                    If TrimText(existing) = TrimText(incoming) Then
                        unchanged = unchanged + 1
                    Else
                        ws.Cells(rowIndex(id), COL_TARGET).Value = incoming
                        updated = updated + 1
                    End If
                End If
            End If
        End If
    Next r

    WriteImportReport ws, updated, unchanged, blank, unknown, duplicateIds, backupName, unknownList

    MsgBox "Import finished." & vbCrLf & vbCrLf _
           & "Updated:   " & updated & vbCrLf _
           & "Unchanged: " & unchanged & vbCrLf _
           & "Empty in CSV (skipped): " & blank & vbCrLf _
           & "Unknown ID (skipped):   " & unknown & vbCrLf & vbCrLf _
           & "Backup of the sheet: " & backupName, vbInformation, APP_TITLE
    Exit Sub

Failed:
    MsgBox "Import failed: " & Err.Description, vbCritical, APP_TITLE
End Sub

' Build a small demo sheet with a realistic mix of clean and broken rows.
Public Sub CreateSampleSheet()
    Dim ws As Worksheet
    Dim data As Variant
    Dim r As Long
    Dim c As Long

    On Error GoTo Failed

    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets(SHEET_STRINGS).Delete
    On Error GoTo Failed
    Application.DisplayAlerts = True

    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = SHEET_STRINGS

    data = SampleData()
    For r = 1 To UBound(data, 1)
        For c = 1 To UBound(data, 2)
            ws.Cells(r, c).Value = data(r, c)
        Next c
    Next r

    With ws.Range(ws.Cells(HEADER_ROW, 1), ws.Cells(HEADER_ROW, UBound(data, 2)))
        .Font.Bold = True
    End With
    ws.Columns(COL_SOURCE).ColumnWidth = 46
    ws.Columns(COL_TARGET).ColumnWidth = 46
    ws.Columns(COL_CONTEXT).ColumnWidth = 28
    ws.Columns(COL_ISSUE).ColumnWidth = 22

    MsgBox "Sample sheet created. Run ScanAndExport next.", vbInformation, APP_TITLE
    Exit Sub

Failed:
    Application.DisplayAlerts = True
    MsgBox "Could not create the sample sheet: " & Err.Description, vbCritical, APP_TITLE
End Sub

' ---------------------------------------------------------------------------
'  2. Scanning
' ---------------------------------------------------------------------------

' Check every data row and return a 2D array:
'   (row, 1) sheet row  (row, 2) ID  (row, 3) context
'   (row, 4) source     (row, 5) target  (row, 6) status  (row, 7) note
Private Function ScanRows(ByVal ws As Worksheet, ByVal lastRow As Long) As Variant
    Dim out() As Variant
    Dim r As Long
    Dim idx As Long
    Dim id As String
    Dim ctx As String
    Dim src As String
    Dim tgt As String
    Dim status As String
    Dim note As String
    Dim seen As Object
    Dim rowCount As Long

    rowCount = lastRow - FIRST_DATA_ROW + 1
    ReDim out(1 To rowCount, 1 To 7)

    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = 1   ' vbTextCompare

    For r = FIRST_DATA_ROW To lastRow
        idx = r - FIRST_DATA_ROW + 1
        id = TrimText(CellText(ws.Cells(r, COL_ID).Value))
        ctx = CellText(ws.Cells(r, COL_CONTEXT).Value)
        src = CellText(ws.Cells(r, COL_SOURCE).Value)
        tgt = CellText(ws.Cells(r, COL_TARGET).Value)
        status = ST_OK
        note = vbNullString

        If Len(id) = 0 Then
            status = ST_NO_ID
            note = "ID is empty, so this row cannot be matched on import."
        ElseIf seen.Exists(id) Then
            status = ST_DUPLICATE
            note = "Same ID also used on row " & seen(id) & "."
        Else
            seen.Add id, r
        End If

        If status = ST_OK Then
            If Len(TrimText(src)) = 0 Then
                status = ST_NO_SOURCE
                note = "Source text is empty."
            ElseIf Len(TrimText(tgt)) = 0 Then
                status = ST_EMPTY_TARGET
                note = "Not translated yet."
            Else
                If TokenSignature(src) <> TokenSignature(tgt) Then
                    status = ST_PLACEHOLDER
                    note = "Source placeholders [" & TokenSignature(src) _
                           & "] differ from target [" & TokenSignature(tgt) & "]."
                ElseIf HasEdgeSpace(src) <> HasEdgeSpace(tgt) Then
                    status = ST_WHITESPACE
                    note = "Leading or trailing space does not match the source."
                ElseIf LCase$(TrimText(src)) = LCase$(TrimText(tgt)) Then
                    status = ST_SAME_AS_SOURCE
                    note = "Target is identical to the source; likely untranslated."
                End If
            End If
        End If

        out(idx, 1) = r
        out(idx, 2) = id
        out(idx, 3) = ctx
        out(idx, 4) = src
        out(idx, 5) = tgt
        out(idx, 6) = status
        out(idx, 7) = note

        ' Mirror the status into the sheet so the translator sees it too.
        ws.Cells(r, COL_ISSUE).Value = status
    Next r

    ScanRows = out
End Function

' A row is exported when a translator can still do something with it.
Private Function NeedsWork(ByVal status As String) As Boolean
    Select Case status
        Case ST_EMPTY_TARGET, ST_SAME_AS_SOURCE, ST_PLACEHOLDER, ST_WHITESPACE
            NeedsWork = True
        Case Else
            NeedsWork = False
    End Select
End Function

Private Function CountNeedingWork(ByVal results As Variant) As Long
    Dim r As Long
    Dim n As Long

    For r = 1 To UBound(results, 1)
        If NeedsWork(CStr(results(r, 6))) Then n = n + 1
    Next r
    CountNeedingWork = n
End Function

' ---------------------------------------------------------------------------
'  3. Export
' ---------------------------------------------------------------------------

Private Function BuildExportCsv(ByVal results As Variant) As String
    Dim sb As String
    Dim r As Long
    Dim line As String

    sb = "ID,Source,Target,Issue,Context,Row" & vbCrLf

    For r = 1 To UBound(results, 1)
        If NeedsWork(CStr(results(r, 6))) Then
            line = CsvEscape(CStr(results(r, 2))) & "," _
                 & CsvEscape(CStr(results(r, 4))) & "," _
                 & CsvEscape(CStr(results(r, 5))) & "," _
                 & CsvEscape(CStr(results(r, 6))) & "," _
                 & CsvEscape(CStr(results(r, 3))) & "," _
                 & CStr(results(r, 1))
            sb = sb & line & vbCrLf
        End If
    Next r

    BuildExportCsv = sb
End Function

' ---------------------------------------------------------------------------
'  4. Reports
' ---------------------------------------------------------------------------

Private Sub WriteReport(ByVal ws As Worksheet, ByVal results As Variant, _
                        ByVal exportPath As String, ByVal exported As Long)
    Dim rep As Worksheet
    Dim r As Long
    Dim outRow As Long
    Dim counts As Object
    Dim status As String
    Dim total As Long

    Set rep = ReportSheet()
    rep.Cells.Clear
    rep.Cells.Font.Bold = False

    Set counts = CreateObject("Scripting.Dictionary")
    counts.CompareMode = 1
    total = UBound(results, 1)

    For r = 1 To total
        status = CStr(results(r, 6))
        If counts.Exists(status) Then
            counts(status) = counts(status) + 1
        Else
            counts.Add status, 1
        End If
    Next r

    With rep
        .Cells(1, 1).Value = "LocPrep report"
        .Cells(1, 1).Font.Bold = True
        .Cells(2, 1).Value = "Run at"
        .Cells(2, 2).Value = Format$(Now, "yyyy-mm-dd hh:nn:ss")
        .Cells(3, 1).Value = "Sheet"
        .Cells(3, 2).Value = ws.Name
        .Cells(4, 1).Value = "Data rows"
        .Cells(4, 2).Value = total
        .Cells(5, 1).Value = "Translated (OK)"
        .Cells(5, 2).Value = StatusCount(counts, ST_OK)
        .Cells(6, 1).Value = "Empty target"
        .Cells(6, 2).Value = StatusCount(counts, ST_EMPTY_TARGET)
        .Cells(7, 1).Value = "Same as source"
        .Cells(7, 2).Value = StatusCount(counts, ST_SAME_AS_SOURCE)
        .Cells(8, 1).Value = "Placeholder mismatch"
        .Cells(8, 2).Value = StatusCount(counts, ST_PLACEHOLDER)
        .Cells(9, 1).Value = "Whitespace mismatch"
        .Cells(9, 2).Value = StatusCount(counts, ST_WHITESPACE)
        .Cells(10, 1).Value = "Missing source"
        .Cells(10, 2).Value = StatusCount(counts, ST_NO_SOURCE)
        .Cells(11, 1).Value = "Missing ID"
        .Cells(11, 2).Value = StatusCount(counts, ST_NO_ID)
        .Cells(12, 1).Value = "Duplicate ID"
        .Cells(12, 2).Value = StatusCount(counts, ST_DUPLICATE)
        .Cells(13, 1).Value = "Rows exported"
        .Cells(13, 2).Value = exported
        .Cells(14, 1).Value = "Export file"
        .Cells(14, 2).Value = exportPath
        .Range(.Cells(2, 1), .Cells(14, 1)).Font.Bold = True
    End With

    outRow = 16
    rep.Cells(outRow, 1).Value = "Row"
    rep.Cells(outRow, 2).Value = "ID"
    rep.Cells(outRow, 3).Value = "Status"
    rep.Cells(outRow, 4).Value = "Note"
    rep.Range(rep.Cells(outRow, 1), rep.Cells(outRow, 4)).Font.Bold = True

    For r = 1 To total
        If CStr(results(r, 6)) <> ST_OK Then
            outRow = outRow + 1
            rep.Cells(outRow, 1).Value = results(r, 1)
            rep.Cells(outRow, 2).Value = results(r, 2)
            rep.Cells(outRow, 3).Value = results(r, 6)
            rep.Cells(outRow, 4).Value = results(r, 7)
        End If
    Next r

    rep.Columns(1).ColumnWidth = 22
    rep.Columns(2).ColumnWidth = 26
    rep.Columns(3).ColumnWidth = 22
    rep.Columns(4).ColumnWidth = 80
    rep.Activate
    rep.Range("A1").Select
End Sub

Private Sub WriteImportReport(ByVal ws As Worksheet, ByVal updated As Long, _
                              ByVal unchanged As Long, ByVal blank As Long, _
                              ByVal unknown As Long, ByVal duplicateIds As Long, _
                              ByVal backupName As String, ByVal unknownList As String)
    Dim rep As Worksheet

    Set rep = ReportSheet()
    rep.Cells.Clear

    With rep
        .Cells(1, 1).Value = "LocPrep import report"
        .Cells(1, 1).Font.Bold = True
        .Cells(2, 1).Value = "Run at"
        .Cells(2, 2).Value = Format$(Now, "yyyy-mm-dd hh:nn:ss")
        .Cells(3, 1).Value = "Sheet"
        .Cells(3, 2).Value = ws.Name
        .Cells(4, 1).Value = "Targets updated"
        .Cells(4, 2).Value = updated
        .Cells(5, 1).Value = "Unchanged"
        .Cells(5, 2).Value = unchanged
        .Cells(6, 1).Value = "Empty in CSV (skipped)"
        .Cells(6, 2).Value = blank
        .Cells(7, 1).Value = "Unknown ID (skipped)"
        .Cells(7, 2).Value = unknown
        .Cells(8, 1).Value = "Duplicate IDs on sheet"
        .Cells(8, 2).Value = duplicateIds
        .Cells(9, 1).Value = "Backup sheet"
        .Cells(9, 2).Value = backupName
        .Range(.Cells(2, 1), .Cells(9, 1)).Font.Bold = True
    End With

    If Len(unknownList) > 0 Then
        rep.Cells(11, 1).Value = "First unknown IDs"
        rep.Cells(11, 1).Font.Bold = True
        rep.Cells(12, 1).Value = unknownList
    End If

    rep.Columns(1).ColumnWidth = 28
    rep.Columns(2).ColumnWidth = 40
    rep.Activate
End Sub

' ---------------------------------------------------------------------------
'  5. Small helpers
' ---------------------------------------------------------------------------

' Placeholder and inline-tag signature of a string, sorted so that only the
' set and the multiplicity matter. Catches the classic localization bug:
' a translation that drops {0} or renames <b>.
Public Function TokenSignature(ByVal s As String) As String
    Dim list As Collection
    Dim i As Long
    Dim n As Long
    Dim ch As String
    Dim k As Long
    Dim tok As String
    Dim arr() As String
    Dim j As Long
    Dim tmp As String

    Set list = New Collection
    n = Len(s)
    i = 1

    Do While i <= n
        ch = Mid$(s, i, 1)
        If ch = "{" Then
            k = InStr(i + 1, s, "}")
            If k > 0 Then
                list.Add "{" & Mid$(s, i + 1, k - i - 1) & "}"
                i = k + 1
            Else
                i = i + 1
            End If
        ElseIf ch = "%" Then
            tok = "%"
            k = i + 1
            Do While k <= n
                ch = Mid$(s, k, 1)
                If IsWordChar(ch) Then
                    tok = tok & ch
                    k = k + 1
                Else
                    Exit Do
                End If
            Loop
            If Len(tok) > 1 Then list.Add tok
            i = k
        ElseIf ch = "<" Then
            k = InStr(i + 1, s, ">")
            If k > 0 Then
                tok = Mid$(s, i + 1, k - i - 1)
                If IsTagName(tok) Then
                    list.Add "<" & LCase$(tok) & ">"
                    i = k + 1
                Else
                    i = i + 1
                End If
            Else
                i = i + 1
            End If
        Else
            i = i + 1
        End If
    Loop

    If list.Count = 0 Then
        TokenSignature = vbNullString
        Exit Function
    End If

    ReDim arr(1 To list.Count)
    For i = 1 To list.Count
        arr(i) = CStr(list(i))
    Next i

    ' Insertion sort: token lists are short.
    For i = 2 To UBound(arr)
        tmp = arr(i)
        j = i - 1
        Do While j >= 1
            If arr(j) > tmp Then
                arr(j + 1) = arr(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        arr(j + 1) = tmp
    Next i

    TokenSignature = Join(arr, "|")
End Function

' True when the string starts or ends with a space, tab or non-breaking space.
Private Function HasEdgeSpace(ByVal s As String) As Boolean
    Dim firstCh As String
    Dim lastCh As String

    If Len(s) = 0 Then
        HasEdgeSpace = False
        Exit Function
    End If
    firstCh = Left$(s, 1)
    lastCh = Right$(s, 1)
    HasEdgeSpace = IsSpaceChar(firstCh) Or IsSpaceChar(lastCh)
End Function

Private Function IsSpaceChar(ByVal ch As String) As Boolean
    IsSpaceChar = (ch = " " Or ch = vbTab Or ch = ChrW(160))
End Function

Private Function IsWordChar(ByVal ch As String) As Boolean
    Dim code As Long
    code = AscW(ch)
    If code < 0 Then code = code + 65536
    IsWordChar = (ch = "_" Or ch = "$" Or ch = ".") _
                 Or (code >= 48 And code <= 57) _
                 Or (code >= 65 And code <= 90) _
                 Or (code >= 97 And code <= 122)
End Function

' A <...> run counts as a tag only when it looks like markup, not maths.
Private Function IsTagName(ByVal name As String) As Boolean
    Dim i As Long
    Dim ch As String
    Dim hasLetter As Boolean
    Dim code As Long

    If Len(name) = 0 Or Len(name) > 24 Then
        IsTagName = False
        Exit Function
    End If
    For i = 1 To Len(name)
        ch = Mid$(name, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536
        If (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Then
            hasLetter = True
        ElseIf ch = "/" Or ch = "-" Then
            ' allowed
        Else
            IsTagName = False
            Exit Function
        End If
    Next i
    IsTagName = hasLetter
End Function

' Trim spaces, tabs and non-breaking spaces from both ends.
Public Function TrimText(ByVal s As String) As String
    Dim t As String

    t = s
    Do While Len(t) > 0
        If IsSpaceChar(Left$(t, 1)) Then
            t = Mid$(t, 2)
        Else
            Exit Do
        End If
    Loop
    Do While Len(t) > 0
        If IsSpaceChar(Right$(t, 1)) Then
            t = Left$(t, Len(t) - 1)
        Else
            Exit Do
        End If
    Loop
    TrimText = t
End Function

Private Function CellText(ByVal v As Variant) As String
    If IsError(v) Then
        CellText = vbNullString
    ElseIf IsNull(v) Then
        CellText = vbNullString
    ElseIf IsEmpty(v) Then
        CellText = vbNullString
    Else
        CellText = CStr(v)
    End If
End Function

Private Function StatusCount(counts As Object, ByVal status As String) As Long
    If counts.Exists(status) Then
        StatusCount = counts(status)
    Else
        StatusCount = 0
    End If
End Function

Private Function StringsSheet() As Worksheet
    On Error Resume Next
    Set StringsSheet = ThisWorkbook.Worksheets(SHEET_STRINGS)
    On Error GoTo 0
    If StringsSheet Is Nothing Then
        MsgBox "No sheet named '" & SHEET_STRINGS & "' in this workbook." & vbCrLf & vbCrLf _
               & "Rename your sheet, or run CreateSampleSheet to make a demo one.", _
               vbExclamation, APP_TITLE
    End If
End Function

Private Function ReportSheet() As Worksheet
    Dim rep As Worksheet

    On Error Resume Next
    Set rep = ThisWorkbook.Worksheets(SHEET_REPORT)
    On Error GoTo 0

    If rep Is Nothing Then
        Set rep = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        rep.Name = SHEET_REPORT
    End If
    Set ReportSheet = rep
End Function

Private Function LastDataRow(ByVal ws As Worksheet) As Long
    Dim last As Long

    last = ws.Cells(ws.Rows.Count, COL_ID).End(xlUp).Row
    If ws.Cells(ws.Rows.Count, COL_SOURCE).End(xlUp).Row > last Then
        last = ws.Cells(ws.Rows.Count, COL_SOURCE).End(xlUp).Row
    End If
    If ws.Cells(ws.Rows.Count, COL_TARGET).End(xlUp).Row > last Then
        last = ws.Cells(ws.Rows.Count, COL_TARGET).End(xlUp).Row
    End If
    LastDataRow = last
End Function

Private Function AskSavePath() As Variant
    Dim suggested As String
    Dim folder As String

    folder = ThisWorkbook.Path
    If Len(folder) = 0 Then folder = Environ$("USERPROFILE")
    suggested = folder & Application.PathSeparator & "strings_to_translate_" _
                & Format$(Now, "yyyymmdd_hhnnss") & ".csv"

    AskSavePath = Application.GetSaveAsFilename( _
        InitialFileName:=suggested, _
        FileFilter:="CSV file (*.csv), *.csv", _
        Title:="Where should the translator file go?")
End Function

Private Function AskOpenPath() As Variant
    AskOpenPath = Application.GetOpenFilename( _
        FileFilter:="CSV file (*.csv), *.csv", _
        Title:="Pick the finished translation file")
End Function

' Copy the Strings sheet to a timestamped backup sheet and return its name.
Private Function BackupSheet(ByVal ws As Worksheet) As String
    Dim name As String
    Dim copy As Worksheet

    name = ws.Name & "_backup_" & Format$(Now, "yyyymmdd_hhnnss")
    If Len(name) > 31 Then name = Left$(name, 31)

    ws.Copy After:=ws
    Set copy = ActiveSheet
    On Error Resume Next
    copy.Name = name
    On Error GoTo 0
    BackupSheet = copy.Name
End Function

Private Function FindColumn(ByVal csv As Variant, ByVal headerName As String) As Long
    Dim c As Long

    For c = 1 To UBound(csv, 2)
        If LCase$(TrimText(CStr(csv(1, c)))) = LCase$(headerName) Then
            FindColumn = c
            Exit Function
        End If
    Next c
    FindColumn = 0
End Function

' Demo data: two clean rows, then one row per problem the scanner detects.
Private Function SampleData() As Variant
    Dim d(1 To 9, 1 To 4) As Variant

    d(1, 1) = "ID"
    d(1, 2) = "Context"
    d(1, 3) = "Source"
    d(1, 4) = "Target"

    d(2, 1) = "login.title"
    d(2, 2) = "Login screen, heading"
    d(2, 3) = "Sign in to your account"
    d(2, 4) = "Đăng nhập vào tài khoản của bạn"

    d(3, 1) = "login.error"
    d(3, 2) = "Login screen, error line"
    d(3, 3) = "Wrong password. {0} attempts left."
    d(3, 4) = "Sai mật khẩu. Còn {0} lần thử."

    d(4, 1) = "cart.total"
    d(4, 2) = "Cart footer"
    d(4, 3) = "Total: {0} for {1} item(s)"
    d(4, 4) = "Tổng: {0}"

    d(5, 1) = "cart.empty"
    d(5, 2) = "Cart, empty state"
    d(5, 3) = "Your cart is empty."
    d(5, 4) = vbNullString

    d(6, 1) = "menu.settings"
    d(6, 2) = "Main menu"
    d(6, 3) = "Settings"
    d(6, 4) = "Settings"

    d(7, 1) = "footer.legal"
    d(7, 2) = "Footer, small print"
    d(7, 3) = "Read the <b>terms</b> before you continue"
    d(7, 4) = "Đọc các điều khoản trước khi tiếp tục"

    d(8, 1) = "button.save "
    d(8, 2) = "Toolbar, note the trailing space in the ID"
    d(8, 3) = " Save "
    d(8, 4) = "Lưu"

    d(9, 1) = vbNullString
    d(9, 2) = "Row with no ID at all"
    d(9, 3) = "Orphan string"
    d(9, 4) = "Chuỗi mồ côi"

    SampleData = d
End Function
