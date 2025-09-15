
'========================================
' VBA Module: KPI Dashboard Macros
' Purpose: Update KPIs, conditional formatting, and dashboard elements
' Author: Business Intelligence Team
' Date: September 2025
'========================================

Option Explicit

Public Sub UpdateAllKPIs()
    '
    ' Master procedure to update all KPI dashboards
    '
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    On Error GoTo ErrorHandler

    ' Update different KPI categories
    Call UpdateSalesKPIs
    Call UpdateAllowanceKPIs
    Call UpdateInventoryKPIs
    Call UpdateCompetitorKPIs

    ' Apply conditional formatting
    Call ApplyKPIFormatting

    ' Update charts and visualizations
    Call UpdateDashboardCharts

    ' Save monthly snapshot
    Call SaveMonthlySnapshot

    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic

    MsgBox "All KPIs updated successfully!", vbInformation, "KPI Update Complete"

    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    MsgBox "Error updating KPIs: " & Err.Description, vbCritical, "KPI Update Error"
End Sub

Private Sub UpdateSalesKPIs()
    '
    ' Update sales-related KPIs
    '
    Dim wsKPI As Worksheet
    Dim wsData As Worksheet
    Dim totalSales As Double
    Dim totalTarget As Double
    Dim achievement As Double
    Dim growth As Double

    Set wsKPI = ThisWorkbook.Worksheets("KPI_Dashboard")
    Set wsData = ThisWorkbook.Worksheets("Sales_Data")

    ' Calculate total sales for current month
    totalSales = Application.WorksheetFunction.SumIf(wsData.Range("E:E"), Format(Date, "yyyy-mm"), wsData.Range("G:G"))
    totalTarget = Application.WorksheetFunction.SumIf(wsData.Range("E:E"), Format(Date, "yyyy-mm"), wsData.Range("F:F"))

    ' Calculate achievement percentage
    If totalTarget > 0 Then
        achievement = (totalSales / totalTarget) * 100
    Else
        achievement = 0
    End If

    ' Update KPI cells
    wsKPI.Range("C3").Value = totalSales
    wsKPI.Range("C4").Value = totalTarget
    wsKPI.Range("C5").Value = achievement

    ' Format achievement cell
    If achievement >= 100 Then
        wsKPI.Range("C5").Interior.Color = RGB(146, 208, 80)  ' Green
    ElseIf achievement >= 90 Then
        wsKPI.Range("C5").Interior.Color = RGB(255, 192, 0)   ' Yellow
    Else
        wsKPI.Range("C5").Interior.Color = RGB(255, 99, 71)   ' Red
    End If

    ' Calculate growth vs last month
    Call CalculateGrowthMetrics(wsKPI, wsData)
End Sub

Private Sub UpdateAllowanceKPIs()
    '
    ' Update allowance-related KPIs
    '
    Dim wsKPI As Worksheet
    Dim wsAllowance As Worksheet
    Dim totalAllowance As Double
    Dim budgetedAllowance As Double
    Dim utilizationPercent As Double

    Set wsKPI = ThisWorkbook.Worksheets("KPI_Dashboard")
    Set wsAllowance = ThisWorkbook.Worksheets("Allowance_Data")

    ' Calculate total allowances for current month
    totalAllowance = Application.WorksheetFunction.SumIf(wsAllowance.Range("C:C"), Format(Date, "yyyy-mm"), wsAllowance.Range("G:G"))

    ' Budgeted allowance (assumed 10% of sales target)
    budgetedAllowance = ThisWorkbook.Worksheets("Sales_Data").Range("C4").Value * 0.1

    ' Calculate utilization
    If budgetedAllowance > 0 Then
        utilizationPercent = (totalAllowance / budgetedAllowance) * 100
    Else
        utilizationPercent = 0
    End If

    ' Update KPI cells
    wsKPI.Range("F3").Value = totalAllowance
    wsKPI.Range("F4").Value = budgetedAllowance
    wsKPI.Range("F5").Value = utilizationPercent

    ' Apply conditional formatting
    If utilizationPercent <= 100 Then
        wsKPI.Range("F5").Interior.Color = RGB(146, 208, 80)  ' Green
    ElseIf utilizationPercent <= 110 Then
        wsKPI.Range("F5").Interior.Color = RGB(255, 192, 0)   ' Yellow
    Else
        wsKPI.Range("F5").Interior.Color = RGB(255, 99, 71)   ' Red
    End If
End Sub

Private Sub UpdateInventoryKPIs()
    '
    ' Update inventory-related KPIs
    '
    Dim wsKPI As Worksheet
    Dim wsInventory As Worksheet
    Dim totalStockValue As Double
    Dim lowStockItems As Long
    Dim overStockItems As Long
    Dim stockTurnover As Double

    Set wsKPI = ThisWorkbook.Worksheets("KPI_Dashboard")
    Set wsInventory = ThisWorkbook.Worksheets("Inventory_Data")

    ' Calculate total stock value
    totalStockValue = Application.WorksheetFunction.Sum(wsInventory.Range("K:K"))

    ' Count low stock and overstock items
    lowStockItems = Application.WorksheetFunction.CountIf(wsInventory.Range("L:L"), "Low")
    overStockItems = Application.WorksheetFunction.CountIf(wsInventory.Range("L:L"), "High")

    ' Update KPI cells
    wsKPI.Range("I3").Value = totalStockValue
    wsKPI.Range("I4").Value = lowStockItems
    wsKPI.Range("I5").Value = overStockItems

    ' Apply status indicators
    If lowStockItems > 10 Then
        wsKPI.Range("I4").Interior.Color = RGB(255, 99, 71)   ' Red
    ElseIf lowStockItems > 5 Then
        wsKPI.Range("I4").Interior.Color = RGB(255, 192, 0)   ' Yellow
    Else
        wsKPI.Range("I4").Interior.Color = RGB(146, 208, 80)  ' Green
    End If
End Sub

Private Sub UpdateCompetitorKPIs()
    '
    ' Update competitor analysis KPIs
    '
    Dim wsKPI As Worksheet
    Dim wsCompetitor As Worksheet
    Dim activeSchemes As Long
    Dim avgDiscount As Double
    Dim marketThreat As String

    Set wsKPI = ThisWorkbook.Worksheets("KPI_Dashboard")
    Set wsCompetitor = ThisWorkbook.Worksheets("Competitor_Data")

    ' Count active schemes this month
    activeSchemes = Application.WorksheetFunction.CountIf(wsCompetitor.Range("D:D"), Format(Date, "yyyy-mm"))

    ' Calculate average discount offered by competitors
    avgDiscount = Application.WorksheetFunction.AverageIf(wsCompetitor.Range("D:D"), Format(Date, "yyyy-mm"), wsCompetitor.Range("E:E"))

    ' Determine market threat level
    If avgDiscount > 20 Then
        marketThreat = "HIGH"
        wsKPI.Range("L5").Interior.Color = RGB(255, 99, 71)   ' Red
    ElseIf avgDiscount > 15 Then
        marketThreat = "MEDIUM"
        wsKPI.Range("L5").Interior.Color = RGB(255, 192, 0)   ' Yellow
    Else
        marketThreat = "LOW"
        wsKPI.Range("L5").Interior.Color = RGB(146, 208, 80)  ' Green
    End If

    ' Update KPI cells
    wsKPI.Range("L3").Value = activeSchemes
    wsKPI.Range("L4").Value = avgDiscount
    wsKPI.Range("L5").Value = marketThreat
End Sub

Private Sub CalculateGrowthMetrics(wsKPI As Worksheet, wsData As Worksheet)
    '
    ' Calculate month-over-month and year-over-year growth
    '
    Dim currentMonth As String
    Dim lastMonth As String
    Dim currentSales As Double
    Dim lastMonthSales As Double
    Dim growth As Double

    currentMonth = Format(Date, "yyyy-mm")
    lastMonth = Format(DateAdd("m", -1, Date), "yyyy-mm")

    ' Get sales figures
    currentSales = Application.WorksheetFunction.SumIf(wsData.Range("E:E"), currentMonth, wsData.Range("G:G"))
    lastMonthSales = Application.WorksheetFunction.SumIf(wsData.Range("E:E"), lastMonth, wsData.Range("G:G"))

    ' Calculate growth percentage
    If lastMonthSales > 0 Then
        growth = ((currentSales - lastMonthSales) / lastMonthSales) * 100
    Else
        growth = 0
    End If

    ' Update growth cell
    wsKPI.Range("C6").Value = growth

    ' Apply conditional formatting
    If growth > 5 Then
        wsKPI.Range("C6").Interior.Color = RGB(146, 208, 80)  ' Green
    ElseIf growth > 0 Then
        wsKPI.Range("C6").Interior.Color = RGB(255, 192, 0)   ' Yellow
    Else
        wsKPI.Range("C6").Interior.Color = RGB(255, 99, 71)   ' Red
    End If
End Sub

Private Sub ApplyKPIFormatting()
    '
    ' Apply conditional formatting and styling to KPI dashboard
    '
    Dim wsKPI As Worksheet
    Set wsKPI = ThisWorkbook.Worksheets("KPI_Dashboard")

    ' Format header row
    With wsKPI.Range("A1:M1")
        .Font.Bold = True
        .Font.Size = 14
        .Interior.Color = RGB(68, 114, 196)
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
    End With

    ' Format KPI labels
    With wsKPI.Range("A:A,D:D,G:G,J:J")
        .Font.Bold = True
        .Interior.Color = RGB(217, 225, 242)
    End With

    ' Add borders
    With wsKPI.Range("A1:M20")
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
    End With

    ' Format numbers
    wsKPI.Range("C3:C4,F3:F4,I3").NumberFormat = "#,##0"
    wsKPI.Range("C5:C6,F5,L4").NumberFormat = "0.0%"
End Sub

Private Sub UpdateDashboardCharts()
    '
    ' Update charts on the dashboard
    '
    Dim wsKPI As Worksheet
    Dim chartObj As ChartObject

    Set wsKPI = ThisWorkbook.Worksheets("KPI_Dashboard")

    ' Update sales trend chart
    If wsKPI.ChartObjects.Count > 0 Then
        For Each chartObj In wsKPI.ChartObjects
            chartObj.Chart.Refresh
        Next chartObj
    End If

    ' Create new charts if they don't exist
    Call CreateKPICharts(wsKPI)
End Sub

Private Sub CreateKPICharts(ws As Worksheet)
    '
    ' Create visualization charts for KPI dashboard
    '
    Dim chartObj As ChartObject
    Dim chart As Chart

    ' Sales Achievement Gauge Chart
    Set chartObj = ws.ChartObjects.Add(Left:=50, Top:=300, Width:=300, Height:=200)
    Set chart = chartObj.Chart

    With chart
        .ChartType = xlDoughnut
        .SetSourceData Source:=ws.Range("B3:C5")
        .HasTitle = True
        .ChartTitle.Text = "Sales Achievement vs Target"
    End With

    ' Regional Performance Chart
    Set chartObj = ws.ChartObjects.Add(Left:=400, Top:=300, Width:=300, Height:=200)
    Set chart = chartObj.Chart

    With chart
        .ChartType = xlColumnClustered
        .HasTitle = True
        .ChartTitle.Text = "Regional Performance Comparison"
    End With
End Sub

Private Sub SaveMonthlySnapshot()
    '
    ' Save monthly KPI snapshot for historical tracking
    '
    Dim wsSnapshot As Worksheet
    Dim wsKPI As Worksheet
    Dim lastRow As Long
    Dim currentMonth As String

    Set wsKPI = ThisWorkbook.Worksheets("KPI_Dashboard")

    ' Create snapshot worksheet if it doesn't exist
    On Error Resume Next
    Set wsSnapshot = ThisWorkbook.Worksheets("KPI_Snapshots")
    On Error GoTo 0

    If wsSnapshot Is Nothing Then
        Set wsSnapshot = ThisWorkbook.Worksheets.Add
        wsSnapshot.Name = "KPI_Snapshots"

        ' Add headers
        wsSnapshot.Range("A1:H1").Value = Array("Month", "Total_Sales", "Sales_Achievement", "Total_Allowance", "Stock_Value", "Low_Stock_Items", "Competitor_Schemes", "Market_Threat")
    End If

    ' Find last row
    lastRow = wsSnapshot.Cells(wsSnapshot.Rows.Count, 1).End(xlUp).Row + 1
    currentMonth = Format(Date, "yyyy-mm")

    ' Add current month data
    With wsSnapshot
        .Cells(lastRow, 1).Value = currentMonth
        .Cells(lastRow, 2).Value = wsKPI.Range("C3").Value
        .Cells(lastRow, 3).Value = wsKPI.Range("C5").Value
        .Cells(lastRow, 4).Value = wsKPI.Range("F3").Value
        .Cells(lastRow, 5).Value = wsKPI.Range("I3").Value
        .Cells(lastRow, 6).Value = wsKPI.Range("I4").Value
        .Cells(lastRow, 7).Value = wsKPI.Range("L3").Value
        .Cells(lastRow, 8).Value = wsKPI.Range("L5").Value
    End With
End Sub

Public Sub CreateRegionalComparisonPivot()
    '
    ' Create pivot table for regional comparison
    '
    Dim wsData As Worksheet
    Dim wsPivot As Worksheet
    Dim pc As PivotCache
    Dim pt As PivotTable
    Dim dataRange As Range

    Set wsData = ThisWorkbook.Worksheets("Sales_Data")

    ' Create new worksheet for pivot
    On Error Resume Next
    Set wsPivot = ThisWorkbook.Worksheets("Regional_Analysis")
    On Error GoTo 0

    If wsPivot Is Nothing Then
        Set wsPivot = ThisWorkbook.Worksheets.Add
        wsPivot.Name = "Regional_Analysis"
    Else
        wsPivot.Cells.Clear
    End If

    ' Define data range
    Set dataRange = wsData.UsedRange

    ' Create pivot cache and table
    Set pc = ThisWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=dataRange)
    Set pt = pc.CreatePivotTable(TableDestination:=wsPivot.Range("A1"))

    ' Configure pivot table
    With pt
        .PivotFields("Region").Orientation = xlRowField
        .PivotFields("Territory").Orientation = xlRowField
        .PivotFields("Actual_Sales").Orientation = xlDataField
        .PivotFields("Target_Sales").Orientation = xlDataField
        .PivotFields("Margin_Amount").Orientation = xlDataField

        ' Add calculated field for achievement
        .CalculatedFields.Add "Achievement%", "=Actual_Sales/Target_Sales*100"
        .PivotFields("Achievement%").Orientation = xlDataField
    End With

    ' Format pivot table
    pt.TableStyle2 = "PivotStyleMedium9"
End Sub
