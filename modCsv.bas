Attribute VB_Name = "modCsv"
Option Explicit

' ===========================================================================
'  modCsv  -  CSV and UTF-8 text helpers for the localization prep tool
'
'  Why this module exists: localization strings are full of commas, quotes,
'  newlines, Vietnamese diacritics and Arabic script. Excel's own text import
'  mangles all four, so the toolkit reads and writes the exchange file itself.
'
'  All file work goes through ADODB.Stream with late binding, so the workbook
'  needs no extra reference (ADODB ships with Windows).
' ===========================================================================

' Escape one value for a comma-separated file (RFC 4180 style):
' wrap in quotes when the value contains a comma, a quote, CR or LF, and
' double any quote inside it.
Public Function CsvEscape(ByVal value As String) As String
    Dim out As String

    out = value
    If InStr(out, """") > 0 Then
        out = Replace(out, """", """""")
    End If
    If InStr(out, ",") > 0 Or InStr(out, """") > 0 _
       Or InStr(out, vbLf) > 0 Or InStr(out, vbCr) > 0 Then
        out = """" & out & """"
    End If
    CsvEscape = out
End Function

' Parse a whole CSV document into a 2D array: (1 To rows, 1 To columns).
' Handles quoted fields, doubled quotes and line breaks inside quotes, which
' is what translators' exports actually contain. A UTF-8 byte order mark and
' a trailing newline are both tolerated.
Public Function ParseCsv(ByVal text As String) As Variant
    Dim rows As Collection
    Dim fields As Collection
    Dim i As Long
    Dim n As Long
    Dim ch As String
    Dim cur As String
    Dim inQuotes As Boolean
    Dim maxCols As Long
    Dim rowArr() As String
    Dim out() As Variant
    Dim r As Long
    Dim c As Long
    Dim rowCount As Long
    Dim fieldCount As Long

    Set rows = New Collection
    Set fields = New Collection
    cur = vbNullString
    inQuotes = False

    ' Drop a leading BOM if the file was written by Excel.
    If Len(text) > 0 Then
        If AscW(Left$(text, 1)) = 65279 Then text = Mid$(text, 2)
    End If

    ' Normalise line endings so the scanner only has to look for LF.
    text = Replace(text, vbCrLf, vbLf)
    text = Replace(text, vbCr, vbLf)
    n = Len(text)

    For i = 1 To n
        ch = Mid$(text, i, 1)
        If inQuotes Then
            If ch = """" Then
                If i < n Then
                    If Mid$(text, i + 1, 1) = """" Then
                        cur = cur & """"
                        i = i + 1
                    Else
                        inQuotes = False
                    End If
                Else
                    inQuotes = False
                End If
            Else
                cur = cur & ch
            End If
        Else
            Select Case ch
                Case """"
                    inQuotes = True
                Case ","
                    fields.Add cur
                    cur = vbNullString
                Case vbLf
                    fields.Add cur
                    rows.Add FieldsToArray(fields)
                    Set fields = New Collection
                    cur = vbNullString
                Case Else
                    cur = cur & ch
            End Select
        End If
    Next i

    ' Flush the last field and row when the file does not end with a newline.
    If Len(cur) > 0 Or fields.Count > 0 Then
        fields.Add cur
        rows.Add FieldsToArray(fields)
    End If

    rowCount = rows.Count
    If rowCount = 0 Then
        ReDim out(1 To 1, 1 To 1)
        out(1, 1) = vbNullString
        ParseCsv = out
        Exit Function
    End If

    maxCols = 1
    For r = 1 To rowCount
        rowArr = rows(r)
        fieldCount = UBound(rowArr) - LBound(rowArr) + 1
        If fieldCount > maxCols Then maxCols = fieldCount
    Next r

    ReDim out(1 To rowCount, 1 To maxCols)
    For r = 1 To rowCount
        rowArr = rows(r)
        fieldCount = UBound(rowArr) - LBound(rowArr) + 1
        For c = 1 To maxCols
            If c <= fieldCount Then
                out(r, c) = rowArr(LBound(rowArr) + c - 1)
            Else
                out(r, c) = vbNullString
            End If
        Next c
    Next r

    ParseCsv = out
End Function

' Read a text file as UTF-8. A BOM, if present, is stripped.
Public Function ReadTextFileUtf8(ByVal filePath As String) As String
    Dim st As Object
    Dim text As String

    Set st = CreateObject("ADODB.Stream")
    st.Type = 2            ' adTypeText
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile filePath
    text = st.ReadText(-1) ' adReadAll
    st.Close
    Set st = Nothing

    If Len(text) > 0 Then
        If AscW(Left$(text, 1)) = 65279 Then text = Mid$(text, 2)
    End If
    ReadTextFileUtf8 = text
End Function

' Write a text file as UTF-8 with a BOM.
' The BOM is deliberate: Excel only detects UTF-8 in a .csv when it is there,
' so a translator who double-clicks the file sees Vietnamese and Arabic
' correctly instead of mojibake. CAT tools (memoQ, Trados, Phrase) accept it.
Public Sub WriteTextFileUtf8(ByVal filePath As String, ByVal text As String)
    Dim st As Object

    Set st = CreateObject("ADODB.Stream")
    st.Type = 2            ' adTypeText
    st.Charset = "utf-8"
    st.Open
    st.WriteText text
    st.SaveToFile filePath, 2 ' adSaveCreateOverWrite
    st.Close
    Set st = Nothing
End Sub

' Internal: turn a Collection of field strings into a 1-based String array.
Private Function FieldsToArray(ByVal fields As Collection) As String()
    Dim arr() As String
    Dim i As Long

    If fields.Count = 0 Then
        ReDim arr(1 To 1)
        arr(1) = vbNullString
        FieldsToArray = arr
        Exit Function
    End If

    ReDim arr(1 To fields.Count)
    For i = 1 To fields.Count
        arr(i) = CStr(fields(i))
    Next i
    FieldsToArray = arr
End Function
