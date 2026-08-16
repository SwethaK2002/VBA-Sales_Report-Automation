Attribute VB_Name = "modExportPDF"
Option Explicit
 
Public Sub ExportDashboardToPDF(ws As Worksheet, ByVal outputFolder As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(outputFolder) Then fso.CreateFolder outputFolder
 
    Dim fileName As String
    fileName = outputFolder & "\SalesReport_" & Format(Now, "yyyy-mm-dd_hhmm") & ".pdf"
 
    ws.ExportAsFixedFormat Type:=xlTypePDF, _
        fileName:=fileName, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=False
 
    MsgBox "Report exported to:" & vbCrLf & fileName, vbInformation
End Sub


