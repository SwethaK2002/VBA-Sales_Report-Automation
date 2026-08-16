Attribute VB_Name = "modFormat"
Option Explicit
 
Public Sub FormatData(ws As Worksheet)
    Dim lastRow As Long, lastCol As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
 
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol))
        .Font.Bold = True
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
    End With
 
    Dim dataRange As Range
    Set dataRange = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))
    With dataRange.Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(200, 200, 200)
    End With
 
    ' Currency formatting on price/total columns
    Dim priceCol As Long, totalCol As Long
    priceCol = modClean.FindColumn(ws, "UnitPrice")
    totalCol = modClean.FindColumn(ws, "LineTotal")
    If priceCol > 0 Then ws.Range(ws.Cells(2, priceCol), ws.Cells(lastRow, priceCol)).NumberFormat = "#,##0"
    If totalCol > 0 Then ws.Range(ws.Cells(2, totalCol), ws.Cells(lastRow, totalCol)).NumberFormat = "#,##0"
 
    ws.Rows(1).Font.Name = "Calibri"
    ws.Columns.AutoFit
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol)).AutoFilter
End Sub

