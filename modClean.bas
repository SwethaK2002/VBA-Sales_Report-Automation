Attribute VB_Name = "modClean"
Option Explicit
 
Public Sub CleanData(ws As Worksheet)
    Dim lastRow As Long, lastCol As Long, r As Long
    Dim rng As Range
 
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
 
    ' 1) Trim whitespace and fix casing on every text cell
    Dim c As Range
    For Each c In ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, lastCol))
        If Not IsEmpty(c.Value) And Not IsNumeric(c.Value) Then
            c.Value = Application.WorksheetFunction.Trim(c.Value)
        End If
    Next c
 
    ' Proper-case the CustomerName and Salesperson columns (adjust column letters to your layout)
    ProperCaseColumn ws, "CustomerName", lastRow
    ProperCaseColumn ws, "Salesperson", lastRow
    ProperCaseColumn ws, "Region", lastRow
 
    ' 2) Standardize the OrderDate column to real dates (handles mixed text formats)
    StandardizeDates ws, "OrderDate", lastRow
 
    ' 3) Remove exact duplicate rows
    Set rng = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))
    rng.RemoveDuplicates Columns:=Array(1, 2, 3, 4, 5, 6, 7, 8, 9), Header:=xlYes
 
    ' 4) Remove rows with blank key fields or invalid quantity (recompute lastRow first)
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Dim custCol As Long, qtyCol As Long
    custCol = FindColumn(ws, "CustomerName")
    qtyCol = FindColumn(ws, "Quantity")
 
    For r = lastRow To 2 Step -1   ' bottom-up so deleting rows doesn't skip the next one
        If Trim(ws.Cells(r, custCol).Value) = "" Then
            ws.Rows(r).Delete
        ElseIf IsNumeric(ws.Cells(r, qtyCol).Value) Then
            If ws.Cells(r, qtyCol).Value <= 0 Then ws.Rows(r).Delete
        End If
    Next r
 
    ' 5) Add a calculated LineTotal column at the end
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Dim qCol As Long, pCol As Long, totCol As Long
    qCol = FindColumn(ws, "Quantity")
    pCol = FindColumn(ws, "UnitPrice")
    totCol = lastCol + 1
    ws.Cells(1, totCol).Value = "LineTotal"
    ws.Range(ws.Cells(2, totCol), ws.Cells(lastRow, totCol)).FormulaR1C1 = _
        "=RC" & qCol & "*RC" & pCol
End Sub
Private Sub ProperCaseColumn(ws As Worksheet, headerName As String, lastRow As Long)
    Dim col As Long, r As Long
    col = FindColumn(ws, headerName)
    If col = 0 Then Exit Sub
    For r = 2 To lastRow
        If Not IsEmpty(ws.Cells(r, col).Value) Then
            ws.Cells(r, col).Value = StrConv(Trim(ws.Cells(r, col).Value), vbProperCase)
        End If
    Next r
End Sub
 
Private Sub StandardizeDates(ws As Worksheet, headerName As String, lastRow As Long)
    Dim col As Long, r As Long, raw As String, d As Date
    col = FindColumn(ws, headerName)
    If col = 0 Then Exit Sub
    For r = 2 To lastRow
        raw = Trim(CStr(ws.Cells(r, col).Value))
        If raw <> "" Then
            If TryParseDate(raw, d) Then
                ws.Cells(r, col).Value = d
                ws.Cells(r, col).NumberFormat = "dd-mmm-yyyy"
            End If
        End If
    Next r
End Sub
 
' Handles dd-mm-yyyy, mm/dd/yyyy, yyyy-mm-dd, dd/mm/yy without relying on
' regional CDate() guessing, which is the #1 source of silent date bugs.
Private Function TryParseDate(ByVal s As String, ByRef result As Date) As Boolean
    Dim parts() As String
    Dim sep As String
    On Error GoTo Fail
 
    If InStr(s, "-") > 0 Then sep = "-" Else sep = "/"
    parts = Split(s, sep)
 
    If UBound(parts) <> 2 Then GoTo Fail
 
    If Len(parts(0)) = 4 Then                     ' yyyy-mm-dd
        result = DateSerial(CInt(parts(0)), CInt(parts(1)), CInt(parts(2)))
    ElseIf CInt(parts(0)) > 12 Then                ' dd-mm-yyyy / dd/mm/yy
        result = DateSerial(FullYear(parts(2)), CInt(parts(1)), CInt(parts(0)))
    Else                                            ' ambiguous -> treat as mm/dd/yyyy (source system default)
        result = DateSerial(FullYear(parts(2)), CInt(parts(0)), CInt(parts(1)))
    End If
    TryParseDate = True
    Exit Function
Fail:
    TryParseDate = False
End Function
 
Private Function FullYear(ByVal yr As String) As Integer
    If Len(yr) = 2 Then
    
        FullYear = 2000 + CInt(yr)
    Else
        FullYear = CInt(yr)
    End If
End Function
 
Public Function FindColumn(ws As Worksheet, headerName As String) As Long
    Dim lastCol As Long, i As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For i = 1 To lastCol
        If Trim(ws.Cells(1, i).Value) = headerName Then
            FindColumn = i
            Exit Function
        End If
    Next i
    FindColumn = 0
End Function


