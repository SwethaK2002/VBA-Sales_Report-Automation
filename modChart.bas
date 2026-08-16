Attribute VB_Name = "modChart"
Option Explicit
 
Public Sub BuildChart(pivotWs As Worksheet)
    Dim pt As PivotTable
    Set pt = pivotWs.PivotTables("SalesPivot")

    On Error Resume Next
    pivotWs.ChartObjects("SalesChart").Delete
    On Error GoTo 0

    pivotWs.Activate
    DoEvents

    Dim shp As Shape
    Set shp = pivotWs.Shapes.AddChart2(201, xlColumnClustered, _
        pivotWs.Range("A20").Left, pivotWs.Range("A20").Top, 450, 280)

    shp.Chart.SetSourceData Source:=pt.TableRange1
    shp.Name = "SalesChart"

With shp.Chart
    .HasTitle = True
    .ChartTitle.Text = "Total Sales by Region & Category"
    .Axes(xlCategory).HasTitle = True
    .Axes(xlCategory).AxisTitle.Text = "Region"
    .Axes(xlValue).HasTitle = True
    .Axes(xlValue).AxisTitle.Text = "Total Sales"
    .HasLegend = True                        ' <-- ADD THIS
    .Legend.Position = xlLegendPositionBottom
End With
End Sub


