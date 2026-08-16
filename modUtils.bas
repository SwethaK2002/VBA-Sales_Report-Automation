Attribute VB_Name = "modUtils"
Option Explicit
 
Public Sub OptimizeStart()
    With Application
        .ScreenUpdating = False      ' stop Redraw the screen on every change
        .Calculation = xlCalculationManual  ' stop recalculating on every cell write
        .EnableEvents = False        ' stop worksheet Change/Open events firing mid-run
        .DisplayAlerts = False       ' suppress "overwrite file?" / "delete sheet?" prompts
        .Cursor = xlWait
    End With
End Sub
 
Public Sub OptimizeEnd()
    With Application
        .ScreenUpdating = True
        .Calculation = xlCalculationAutomatic
        .EnableEvents = True
        .DisplayAlerts = True
        .Cursor = xlDefault
    End With
End Sub

