Attribute VB_Name = "modPivot"
Option Explicit
 
Public Sub BuildPivot(sourceWs As Worksheet, ByVal pivotSheetName As String)
    Dim wb As Workbook, pvtCache As PivotCache, pvtTable As PivotTable
    Dim wsPivot As Worksheet
    Dim lastRow As Long, lastCol As Long
    Dim srcRange As Range
 
    Set wb = ThisWorkbook
    lastRow = sourceWs.Cells(sourceWs.Rows.Count, 1).End(xlUp).Row
    lastCol = sourceWs.Cells(1, sourceWs.Columns.Count).End(xlToLeft).Column
    Set srcRange = sourceWs.Range(sourceWs.Cells(1, 1), sourceWs.Cells(lastRow, lastCol))
 
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Worksheets(pivotSheetName).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    Set wsPivot = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    wsPivot.Name = pivotSheetName
 
    Set pvtCache = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=srcRange)
    Set pvtTable = pvtCache.CreatePivotTable(TableDestination:=wsPivot.Range("A3"), TableName:="SalesPivot")
 
    With pvtTable
        .PivotFields("Region").Orientation = xlRowField
        .PivotFields("Category").Orientation = xlColumnField
        With .PivotFields("LineTotal")
            .Orientation = xlDataField
            .Function = xlSum
            .NumberFormat = "#,##0"
            .Caption = "Total Sales"
        End With
        .PivotFields("Quantity").Orientation = xlDataField
        With .DataFields(2)
            .Function = xlSum
            .Caption = "Total Qty"
        End With
    End With
 
    wsPivot.Range("A1").Value = "Sales Summary by Region & Category"
    wsPivot.Range("A1").Font.Bold = True
    wsPivot.Range("A1").Font.Size = 14
End Sub

