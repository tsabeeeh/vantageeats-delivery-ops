Attribute VB_Name = "modUtil"
Option Explicit

' ===========================================================================
'  modUtil - shared helpers
'  Nothing in here knows a sheet rangeName or a column number: callers ask for a
'  sheet or a named range by rangeName and get a clear error when it is missing.
' ===========================================================================

Public Const APP_NAME As String = "Vantage Eats Group - Delivery Operations Control"

' --- sheets and named ranges ----------------------------------------------

Public Function SheetByName(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then
        Err.Raise vbObjectError + 1001, "modUtil.SheetByName", _
                  "Sheet '" & sheetName & "' is missing from this workbook."
    End If
    Set SheetByName = ws
End Function

Public Function LastRowOf(ByVal ws As Worksheet, Optional ByVal col As Long = 1) As Long
    LastRowOf = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

Public Function ConfigNumber(ByVal rangeName As String) As Double
    Dim rng As Range

    On Error Resume Next
    Set rng = ThisWorkbook.Names(rangeName).RefersToRange
    On Error GoTo 0

    If rng Is Nothing Then
        Err.Raise vbObjectError + 1002, "modUtil.ConfigNumber", _
                  "Named range '" & rangeName & "' is missing from 02_Settings."
    End If
    ConfigNumber = CDbl(rng.Value)
End Function

Public Function ConfigText(ByVal rangeName As String) As String
    Dim rng As Range

    On Error Resume Next
    Set rng = ThisWorkbook.Names(rangeName).RefersToRange
    On Error GoTo 0

    If rng Is Nothing Then
        Err.Raise vbObjectError + 1003, "modUtil.ConfigText", _
                  "Named range '" & rangeName & "' is missing from 02_Settings."
    End If
    ConfigText = CStr(rng.Value)
End Function

' --- dates and numbers ----------------------------------------------------

' The raw sheets store timestamps as text (yyyy-mm-dd hh:mm:ss) so the file is
' portable across regional settings. Parse them explicitly rather than letting
' CDate guess.
Public Function ParseStamp(ByVal s As String) As Double
    Dim d As Date
    Dim t As Date
    Dim parts() As String
    Dim ymd() As String
    Dim hms() As String

    s = Trim$(s)
    If Len(s) = 0 Then
        ParseStamp = 0
        Exit Function
    End If

    parts = Split(s, " ")
    If UBound(parts) < 1 Then
        ParseStamp = 0
        Exit Function
    End If

    ymd = Split(parts(0), "-")
    hms = Split(parts(1), ":")
    If UBound(ymd) < 2 Or UBound(hms) < 2 Then
        ParseStamp = 0
        Exit Function
    End If

    d = DateSerial(CLng(ymd(0)), CLng(ymd(1)), CLng(ymd(2)))
    t = TimeSerial(CLng(hms(0)), CLng(hms(1)), CLng(hms(2)))
    ParseStamp = CDbl(d) + CDbl(t)
End Function

Public Function MinutesBetween(ByVal startStamp As Double, ByVal endStamp As Double) As Double
    If startStamp <= 0 Or endStamp <= 0 Then
        MinutesBetween = -1
    Else
        MinutesBetween = (endStamp - startStamp) * 1440#
    End If
End Function

Public Function RoundTo(ByVal amount As Double, ByVal digits As Long) As Double
    RoundTo = Int(amount * 10 ^ digits + 0.5) / 10 ^ digits
End Function

' --- sorting and lookup ---------------------------------------------------
' Index lookups use a sorted copy of the keys plus a binary search, so no
' dictionary object is needed and the code runs the same on Windows and Mac.

Public Sub SortKeysWithPos(ByRef keys() As String, ByRef pos() As Long, ByVal n As Long)
    Dim gap As Long
    Dim i As Long
    Dim j As Long
    Dim tmpKey As String
    Dim tmpPos As Long

    If n < 2 Then Exit Sub

    gap = n \ 2
    Do While gap > 0
        For i = gap To n - 1
            tmpKey = keys(i)
            tmpPos = pos(i)
            j = i
            Do While j >= gap
                If StrComp(keys(j - gap), tmpKey, vbTextCompare) <= 0 Then Exit Do
                keys(j) = keys(j - gap)
                pos(j) = pos(j - gap)
                j = j - gap
            Loop
            keys(j) = tmpKey
            pos(j) = tmpPos
        Next i
        gap = gap \ 2
    Loop
End Sub

Public Function BinarySearch(ByRef sortedKeys() As String, ByVal n As Long, _
                             ByVal key As String) As Long
    Dim lo As Long
    Dim hi As Long
    Dim midIdx As Long
    Dim cmp As Long

    lo = 0
    hi = n - 1

    Do While lo <= hi
        midIdx = (lo + hi) \ 2
        cmp = StrComp(sortedKeys(midIdx), key, vbTextCompare)
        If cmp = 0 Then
            BinarySearch = midIdx
            Exit Function
        ElseIf cmp < 0 Then
            lo = midIdx + 1
        Else
            hi = midIdx - 1
        End If
    Loop

    BinarySearch = -1
End Function

' --- reporting helpers ----------------------------------------------------

Public Sub SetStatus(ByVal message As String)
    On Error Resume Next
    SheetByName("01_ControlPanel").Range("C3").Value = message
    On Error GoTo 0
End Sub

Public Sub LogStep(ByVal stepName As String, ByVal rowsRead As Long, _
                   ByVal secondsTaken As Double, ByVal result As String)
    Dim ws As Worksheet
    Dim r As Long

    On Error GoTo CleanFail
    Set ws = SheetByName("01_ControlPanel")
    r = 15
    ws.Rows(r).Insert Shift:=xlDown
    ws.Cells(r, 2).Value = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    ws.Cells(r, 3).Value = stepName
    ws.Cells(r, 4).Value = rowsRead
    ws.Cells(r, 5).Value = RoundTo(secondsTaken, 2)
    ws.Cells(r, 6).Value = result
    ws.Cells(r, 5).NumberFormat = "0.00"
    ws.Cells(r, 4).NumberFormat = "#,##0"
    Exit Sub

CleanFail:
    ' A missing log area must never stop the analysis itself.
End Sub

Public Sub ClearBody(ByVal ws As Worksheet, ByVal firstRow As Long)
    Dim lastRow As Long

    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If lastRow >= firstRow Then
        ws.Range(ws.Cells(firstRow, 1), ws.Cells(lastRow, 30)).ClearContents
    End If
End Sub

' Clear only the block a writer owns, so the section bars and column headers
' that live between blocks survive a refresh.
Public Sub ClearRange(ByVal ws As Worksheet, ByVal r1 As Long, ByVal c1 As Long, _
                      ByVal r2 As Long, ByVal c2 As Long)
    If r2 >= r1 Then
        ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2)).ClearContents
    End If
End Sub

Public Function ElapsedText(ByVal startTime As Single) As String
    ElapsedText = Format$(Timer - startTime, "0.0") & "s"
End Function
