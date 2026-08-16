Attribute VB_Name = "modFileAutomation"
Option Explicit
 
Public Sub ProcessAllFilesInFolder(ByVal folderPath As String)
    Dim fileName As String
    Dim processedCount As Long
 
    If Right(folderPath, 1) <> "\" Then folderPath = folderPath & "\"
    fileName = Dir(folderPath & "*.csv")
 
    Do While fileName <> ""
        Dim ws As Worksheet
        Set ws = modImport.ImportRawCSV(folderPath & fileName, "RawImport_" & Format(processedCount, "00"))
        modClean.CleanData ws
        modFormat.FormatData ws
        processedCount = processedCount + 1
        fileName = Dir   ' move to the next file in the folder
    Loop
 
    MsgBox processedCount & " file(s) processed from: " & folderPath, vbInformation
End Sub
 
' Archive a processed file so it isn't picked up again tomorrow
Public Sub ArchiveFile(ByVal filePath As String, ByVal archiveFolder As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(archiveFolder) Then fso.CreateFolder archiveFolder
    fso.MoveFile filePath, archiveFolder & "\" & fso.GetFileName(filePath)
End Sub

