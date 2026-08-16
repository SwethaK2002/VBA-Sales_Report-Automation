Attribute VB_Name = "modDashboard"
Option Explicit
 
Public Sub BuildDashboard(dataWs As Worksheet, pivotWs As Worksheet, ByVal dashSheetName As String)
    Dim wb As Workbook, ws As Worksheet
    Set wb = ThisWorkbook
 
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Worksheets(dashSheetName).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    Set ws = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    ws.Name = dashSheetName
 
    ws.Range("B2").Value = "SALES PERFORMANCE DASHBOARD"
    ws.Range("B2").Font.Size = 18
    ws.Range("B2").Font.Bold = True
 
    Dim lastRow As Long, totCol As Long, qtyCol As Long
    lastRow = dataWs.Cells(dataWs.Rows.Count, 1).End(xlUp).Row
    totCol = modClean.FindColumn(dataWs, "LineTotal")
    qtyCol = modClean.FindColumn(dataWs, "Quantity")
 
    ' KPI cards - formulas, not hardcoded numbers, so the dashboard is dynamic
    ws.Range("B4").Value = "Total Revenue"
    ws.Range("B5").Formula = "=SUM('" & dataWs.Name & "'!" & _
        dataWs.Range(dataWs.Cells(2, totCol), dataWs.Cells(lastRow, totCol)).Address & ")"
    ws.Range("B5").NumberFormat = "#,##0"
    ws.Range("B5").Font.Size = 20
 
    ws.Range("D4").Value = "Total Units Sold"
    ws.Range("D5").Formula = "=SUM('" & dataWs.Name & "'!" & _
        dataWs.Range(dataWs.Cells(2, qtyCol), dataWs.Cells(lastRow, qtyCol)).Address & ")"
    ws.Range("D5").Font.Size = 20
 
    ws.Range("F4").Value = "Total Orders"
    ws.Range("F5").Formula = "=COUNTA('" & dataWs.Name & "'!A2:A" & lastRow & ")"
    ws.Range("F5").Font.Size = 20
 
    ' Copy the chart onto the dashboard
' Copy the chart onto the dashboard
Application.ScreenUpdating = True
pivotWs.Activate
DoEvents

Dim srcShape As Shape
Set srcShape = pivotWs.Shapes("SalesChart")
srcShape.Copy

ws.Activate
DoEvents
ws.Paste Destination:=ws.Range("B8")

Dim newShp As Shape
Set newShp = ws.Shapes(ws.Shapes.Count)
newShp.Name = "DashChart"
newShp.Left = ws.Range("B8").Left
newShp.Top = ws.Range("B8").Top

Application.ScreenUpdating = False
 
    ws.Tab.Color = RGB(31, 78, 121)
    ws.Range("A1").Select
End Sub


