
'========================================
' VBA Module: PowerPoint Export Automation
' Purpose: Export Excel data and charts to PowerPoint presentations
' Author: Business Intelligence Team
' Date: September 2025
'========================================

Option Explicit

Public Sub ExportToPowerPoint()
    '
    ' Main procedure to export all reports to PowerPoint
    '
    Application.ScreenUpdating = False

    On Error GoTo ErrorHandler

    ' Export different types of presentations
    Call CreateSalesPerformancePresentation
    Call CreateInventoryMarginPresentation
    Call CreateMonthlyYTDPresentation

    Application.ScreenUpdating = True

    MsgBox "PowerPoint presentations created successfully!", vbInformation, "Export Complete"

    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    MsgBox "Error creating PowerPoint presentations: " & Err.Description, vbCritical, "Export Error"
End Sub

Private Sub CreateSalesPerformancePresentation()
    '
    ' Create sales performance presentation for management
    '
    Dim pptApp As Object
    Dim pptPres As Object
    Dim pptSlide As Object
    Dim pptShape As Object
    Dim wsKPI As Worksheet
    Dim chartObj As ChartObject
    Dim templatePath As String

    Set wsKPI = ThisWorkbook.Worksheets("KPI_Dashboard")
    templatePath = ThisWorkbook.Path & "\Sales_Performance_Mgmt.pptx"

    ' Create PowerPoint application
    Set pptApp = CreateObject("PowerPoint.Application")
    pptApp.Visible = True

    ' Open template or create new presentation
    On Error Resume Next
    Set pptPres = pptApp.Presentations.Open(templatePath)
    On Error GoTo 0

    If pptPres Is Nothing Then
        Set pptPres = pptApp.Presentations.Add
        Call CreateSalesSlideTemplate(pptPres)
    End If

    ' Update Slide 1: Executive Summary
    Set pptSlide = pptPres.Slides(1)
    Call UpdateExecutiveSummarySlide(pptSlide, wsKPI)

    ' Update Slide 2: Regional Performance
    If pptPres.Slides.Count >= 2 Then
        Set pptSlide = pptPres.Slides(2)
        Call UpdateRegionalPerformanceSlide(pptSlide, wsKPI)
    End If

    ' Update Slide 3: Sales Trends
    If pptPres.Slides.Count >= 3 Then
        Set pptSlide = pptPres.Slides(3)
        Call UpdateSalesTrendsSlide(pptSlide, wsKPI)
    End If

    ' Save presentation
    pptPres.SaveAs ThisWorkbook.Path & "\Sales_Performance_" & Format(Date, "yyyymmdd") & ".pptx"

    ' Cleanup
    Set pptShape = Nothing
    Set pptSlide = Nothing
    Set pptPres = Nothing
    pptApp.Quit
    Set pptApp = Nothing
End Sub

Private Sub CreateInventoryMarginPresentation()
    '
    ' Create inventory and margin status presentation
    '
    Dim pptApp As Object
    Dim pptPres As Object
    Dim pptSlide As Object
    Dim wsInventory As Worksheet
    Dim templatePath As String

    Set wsInventory = ThisWorkbook.Worksheets("Inventory_Data")
    templatePath = ThisWorkbook.Path & "\Inventory_Margin_Status.pptx"

    Set pptApp = CreateObject("PowerPoint.Application")
    pptApp.Visible = True

    ' Open template or create new
    On Error Resume Next
    Set pptPres = pptApp.Presentations.Open(templatePath)
    On Error GoTo 0

    If pptPres Is Nothing Then
        Set pptPres = pptApp.Presentations.Add
        Call CreateInventorySlideTemplate(pptPres)
    End If

    ' Update slides with current data
    Set pptSlide = pptPres.Slides(1)
    Call UpdateInventoryStatusSlide(pptSlide, wsInventory)

    ' Save presentation
    pptPres.SaveAs ThisWorkbook.Path & "\Inventory_Status_" & Format(Date, "yyyymmdd") & ".pptx"

    ' Cleanup
    Set pptSlide = Nothing
    Set pptPres = Nothing
    pptApp.Quit
    Set pptApp = Nothing
End Sub

Private Sub CreateMonthlyYTDPresentation()
    '
    ' Create monthly and YTD performance presentation
    '
    Dim pptApp As Object
    Dim pptPres As Object
    Dim pptSlide As Object
    Dim wsMonthly As Worksheet
    Dim wsYTD As Worksheet
    Dim templatePath As String

    Set wsMonthly = ThisWorkbook.Worksheets("Monthly_Report")
    Set wsYTD = ThisWorkbook.Worksheets("YTD_Report")
    templatePath = ThisWorkbook.Path & "\Monthly_YTD_Report.pptx"

    Set pptApp = CreateObject("PowerPoint.Application")
    pptApp.Visible = True

    ' Open template
    On Error Resume Next
    Set pptPres = pptApp.Presentations.Open(templatePath)
    On Error GoTo 0

    If pptPres Is Nothing Then
        Set pptPres = pptApp.Presentations.Add
        Call CreateMonthlyYTDSlideTemplate(pptPres)
    End If

    ' Update monthly performance slide
    Set pptSlide = pptPres.Slides(1)
    Call UpdateMonthlyPerformanceSlide(pptSlide, wsMonthly)

    ' Update YTD performance slide
    If pptPres.Slides.Count >= 2 Then
        Set pptSlide = pptPres.Slides(2)
        Call UpdateYTDPerformanceSlide(pptSlide, wsYTD)
    End If

    ' Save presentation
    pptPres.SaveAs ThisWorkbook.Path & "\Monthly_YTD_" & Format(Date, "yyyymmdd") & ".pptx"

    ' Cleanup
    Set pptSlide = Nothing
    Set pptPres = Nothing
    pptApp.Quit
    Set pptApp = Nothing
End Sub

Private Sub UpdateExecutiveSummarySlide(pptSlide As Object, wsKPI As Worksheet)
    '
    ' Update executive summary slide with key metrics
    '
    Dim pptShape As Object
    Dim totalSales As Double
    Dim achievement As Double
    Dim growth As Double

    ' Get values from KPI dashboard
    totalSales = wsKPI.Range("C3").Value
    achievement = wsKPI.Range("C5").Value
    growth = wsKPI.Range("C6").Value

    ' Update title
    Set pptShape = pptSlide.Shapes("Title1")
    pptShape.TextFrame.TextRange.Text = "Executive Summary - " & Format(Date, "mmmm yyyy")

    ' Update key metrics
    On Error Resume Next
    Set pptShape = pptSlide.Shapes("TotalSales")
    If Not pptShape Is Nothing Then
        pptShape.TextFrame.TextRange.Text = "Total Sales: " & Format(totalSales, "#,##0")
    End If

    Set pptShape = pptSlide.Shapes("Achievement")
    If Not pptShape Is Nothing Then
        pptShape.TextFrame.TextRange.Text = "Target Achievement: " & Format(achievement, "0.0%")
    End If

    Set pptShape = pptSlide.Shapes("Growth")
    If Not pptShape Is Nothing Then
        pptShape.TextFrame.TextRange.Text = "Month-over-Month Growth: " & Format(growth, "0.0%")
    End If
    On Error GoTo 0

    ' Copy and paste KPI chart
    Call CopyChartToPowerPoint(pptSlide, wsKPI, "KPI_Chart", 400, 200)
End Sub

Private Sub UpdateRegionalPerformanceSlide(pptSlide As Object, wsKPI As Worksheet)
    '
    ' Update regional performance comparison slide
    '
    Dim pptShape As Object
    Dim wsRegional As Worksheet

    Set wsRegional = ThisWorkbook.Worksheets("Regional_Analysis")

    ' Update slide title
    Set pptShape = pptSlide.Shapes("Title1")
    pptShape.TextFrame.TextRange.Text = "Regional Performance Analysis - " & Format(Date, "mmmm yyyy")

    ' Copy regional pivot table
    Call CopyRangeToSlide(pptSlide, wsRegional.Range("A1:F15"), "RegionalTable", 50, 150)

    ' Copy regional chart if exists
    If wsRegional.ChartObjects.Count > 0 Then
        Call CopyChartToPowerPoint(pptSlide, wsRegional, "RegionalChart", 400, 150)
    End If
End Sub

Private Sub UpdateSalesTrendsSlide(pptSlide As Object, wsKPI As Worksheet)
    '
    ' Update sales trends and forecasting slide
    '
    Dim pptShape As Object
    Dim wsTrends As Worksheet

    ' Update slide title
    Set pptShape = pptSlide.Shapes("Title1")
    pptShape.TextFrame.TextRange.Text = "Sales Trends & Analysis - " & Format(Date, "mmmm yyyy")

    ' Add trend analysis content
    Set pptShape = pptSlide.Shapes("TrendAnalysis")
    If Not pptShape Is Nothing Then
        pptShape.TextFrame.TextRange.Text = _
            "Key Trends:" & vbCrLf & _
            "• " & GetTopPerformingRegion() & " is the top performing region" & vbCrLf & _
            "• Sales growth trend: " & GetGrowthTrend() & vbCrLf & _
            "• Seasonal factors: " & GetSeasonalInsights()
    End If
End Sub

Private Sub UpdateInventoryStatusSlide(pptSlide As Object, wsInventory As Worksheet)
    '
    ' Update inventory status slide
    '
    Dim pptShape As Object
    Dim wsKPI As Worksheet

    Set wsKPI = ThisWorkbook.Worksheets("KPI_Dashboard")

    ' Update slide title
    Set pptShape = pptSlide.Shapes("Title1")
    pptShape.TextFrame.TextRange.Text = "Inventory Status Report - " & Format(Date, "dd-mmm-yyyy")

    ' Update inventory metrics
    On Error Resume Next
    Set pptShape = pptSlide.Shapes("StockValue")
    If Not pptShape Is Nothing Then
        pptShape.TextFrame.TextRange.Text = "Total Stock Value: " & Format(wsKPI.Range("I3").Value, "#,##0")
    End If

    Set pptShape = pptSlide.Shapes("LowStock")
    If Not pptShape Is Nothing Then
        pptShape.TextFrame.TextRange.Text = "Low Stock Items: " & wsKPI.Range("I4").Value
    End If

    Set pptShape = pptSlide.Shapes("OverStock")
    If Not pptShape Is Nothing Then
        pptShape.TextFrame.TextRange.Text = "Overstock Items: " & wsKPI.Range("I5").Value
    End If
    On Error GoTo 0
End Sub

Private Sub UpdateMonthlyPerformanceSlide(pptSlide As Object, wsMonthly As Worksheet)
    '
    ' Update monthly performance slide
    '
    Dim pptShape As Object

    Set pptShape = pptSlide.Shapes("Title1")
    pptShape.TextFrame.TextRange.Text = "Monthly Performance Review - " & Format(Date, "mmmm yyyy")

    ' Copy monthly summary table
    Call CopyRangeToSlide(pptSlide, wsMonthly.Range("A1:F10"), "MonthlyTable", 50, 150)
End Sub

Private Sub UpdateYTDPerformanceSlide(pptSlide As Object, wsYTD As Worksheet)
    '
    ' Update YTD performance slide
    '
    Dim pptShape As Object

    Set pptShape = pptSlide.Shapes("Title1")
    pptShape.TextFrame.TextRange.Text = "Year-to-Date Performance - " & Format(Date, "yyyy")

    ' Copy YTD summary
    Call CopyRangeToSlide(pptSlide, wsYTD.Range("A1:F10"), "YTDTable", 50, 150)
End Sub

Private Sub CopyChartToPowerPoint(pptSlide As Object, ws As Worksheet, shapeName As String, leftPos As Long, topPos As Long)
    '
    ' Copy Excel chart to PowerPoint slide
    '
    Dim chartObj As ChartObject
    Dim pptShape As Object

    If ws.ChartObjects.Count > 0 Then
        Set chartObj = ws.ChartObjects(1)
        chartObj.Copy

        ' Paste chart to PowerPoint
        Set pptShape = pptSlide.Shapes.Paste
        With pptShape
            .Left = leftPos
            .Top = topPos
            .Width = 350
            .Height = 250
        End With
    End If
End Sub

Private Sub CopyRangeToSlide(pptSlide As Object, rng As Range, shapeName As String, leftPos As Long, topPos As Long)
    '
    ' Copy Excel range to PowerPoint slide as table
    '
    Dim pptShape As Object

    rng.Copy

    ' Paste as table in PowerPoint
    Set pptShape = pptSlide.Shapes.PasteSpecial(2)  ' ppPasteEnhancedMetafile
    With pptShape
        .Left = leftPos
        .Top = topPos
    End With

    Application.CutCopyMode = False
End Sub

Private Function GetTopPerformingRegion() As String
    '
    ' Get the top performing region
    '
    Dim wsData As Worksheet
    Dim maxSales As Double
    Dim topRegion As String

    Set wsData = ThisWorkbook.Worksheets("Sales_Data")

    ' Simple logic to find top region (would be more complex in real scenario)
    topRegion = "North"  ' Placeholder
    GetTopPerformingRegion = topRegion
End Function

Private Function GetGrowthTrend() As String
    '
    ' Analyze growth trend
    '
    Dim wsKPI As Worksheet
    Dim growth As Double

    Set wsKPI = ThisWorkbook.Worksheets("KPI_Dashboard")
    growth = wsKPI.Range("C6").Value

    If growth > 5 Then
        GetGrowthTrend = "Strong upward trend"
    ElseIf growth > 0 Then
        GetGrowthTrend = "Moderate positive growth"
    Else
        GetGrowthTrend = "Declining trend - requires attention"
    End If
End Function

Private Function GetSeasonalInsights() As String
    '
    ' Provide seasonal insights
    '
    Dim currentMonth As Integer
    currentMonth = Month(Date)

    Select Case currentMonth
        Case 1, 2, 3
            GetSeasonalInsights = "Q1 typically shows slower growth"
        Case 4, 5, 6
            GetSeasonalInsights = "Q2 shows seasonal uptick"
        Case 7, 8, 9
            GetSeasonalInsights = "Q3 summer season impact"
        Case 10, 11, 12
            GetSeasonalInsights = "Q4 festival season boost expected"
    End Select
End Function

Private Sub CreateSalesSlideTemplate(pptPres As Object)
    '
    ' Create sales presentation template slides
    '
    Dim pptSlide As Object

    ' Slide 1: Executive Summary
    Set pptSlide = pptPres.Slides.Add(1, 1)  ' ppLayoutTitle
    pptSlide.Shapes("Title 1").TextFrame.TextRange.Text = "Executive Summary"
    pptSlide.Shapes("Title 1").Name = "Title1"

    ' Add placeholder shapes
    With pptSlide.Shapes.AddTextbox(1, 50, 100, 200, 50)
        .Name = "TotalSales"
        .TextFrame.TextRange.Text = "Total Sales: [VALUE]"
    End With

    ' Additional slides would be created similarly
End Sub

Private Sub CreateInventorySlideTemplate(pptPres As Object)
    '
    ' Create inventory presentation template
    '
    Dim pptSlide As Object

    Set pptSlide = pptPres.Slides.Add(1, 1)
    pptSlide.Shapes("Title 1").TextFrame.TextRange.Text = "Inventory Status"
    pptSlide.Shapes("Title 1").Name = "Title1"
End Sub

Private Sub CreateMonthlyYTDSlideTemplate(pptPres As Object)
    '
    ' Create monthly/YTD presentation template
    '
    Dim pptSlide As Object

    ' Monthly slide
    Set pptSlide = pptPres.Slides.Add(1, 1)
    pptSlide.Shapes("Title 1").TextFrame.TextRange.Text = "Monthly Performance"
    pptSlide.Shapes("Title 1").Name = "Title1"

    ' YTD slide
    Set pptSlide = pptPres.Slides.Add(2, 1)
    pptSlide.Shapes("Title 1").TextFrame.TextRange.Text = "YTD Performance"
    pptSlide.Shapes("Title 1").Name = "Title1"
End Sub
