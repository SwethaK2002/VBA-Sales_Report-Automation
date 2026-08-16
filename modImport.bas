Attribute VB_Name = "modImport"

Option Explicit
 
Public Function ImportRawCSV(ByVal csvPath As String, ByVal targetSheetName As String) As Worksheet
    Dim wb As Workbook
    Dim wsTarget As Worksheet
    Dim wsSource As Worksheet
 
    Set wb = ThisWorkbook
 
    ' Remove any previous version of this sheet so re-running the macro is safe
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Worksheets(targetSheetName).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
 
    Set wsTarget = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    wsTarget.Name = targetSheetName
 
    ' Pull the CSV in via QueryTables - keeps text/number types sane and is fast
    With wsTarget.QueryTables.Add(Connection:="TEXT;" & csvPath, Destination:=wsTarget.Range("A1"))
        .TextFileParseType = xlDelimited
        .TextFileCommaDelimiter = True
        .TextFileConsecutiveDelimiter = False
        .TextFilePlatform = xlWindows
        .TextFileTrailingMinusNumbers = True
        .Refresh BackgroundQuery:=False
        .Delete   ' drop the query link once the data has landed - keeps the file portable
    End With
 
    Set ImportRawCSV = wsTarget
End Function


