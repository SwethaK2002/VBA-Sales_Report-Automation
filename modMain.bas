Attribute VB_Name = "modMain"
Option Explicit
 
Public Sub RunFullReport()
    Dim csvPath As String
    Dim dataWs As Worksheet, pivotWs As Worksheet
 
    On Error GoTo ErrHandler
    modUtils.OptimizeStart
 
    csvPath = ThisWorkbook.Path & "\Raw_Sales_Data.csv"
 
    Set dataWs = modImport.ImportRawCSV(csvPath, "CleanData")
    modClean.CleanData dataWs
    modFormat.FormatData dataWs
 
    modPivot.BuildPivot dataWs, "PivotSummary"
    Set pivotWs = ThisWorkbook.Worksheets("PivotSummary")
    modChart.BuildChart pivotWs
 
    modDashboard.BuildDashboard dataWs, pivotWs, "Dashboard"
    modExportPDF.ExportDashboardToPDF ThisWorkbook.Worksheets("Dashboard"), ThisWorkbook.Path & "\Reports"
 
    modUtils.OptimizeEnd
    MsgBox "Report generated successfully.", vbInformation
    Exit Sub
 
ErrHandler:
    modUtils.OptimizeEnd   ' ALWAYS restore Excel settings, even on failure
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
End Sub

