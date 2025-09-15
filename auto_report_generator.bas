
'========================================
' VBA Module: Auto Report Generator
' Purpose: Automate report generation, data refresh, and export
' Author: Business Intelligence Team
' Date: September 2025
'========================================

Option Explicit

Public Sub GenerateAllReports()
    '
    ' Main procedure to generate all required reports
    '
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    On Error GoTo ErrorHandler

    ' Update data connections
    Call RefreshAllDataConnections

    ' Generate different report types
    Call GenerateDailyReport
    Call GenerateWeeklyReport
    Call GenerateMonthlyReport
    Call GenerateYTDReport

    ' Export to PowerPoint
    Call ExportToPowerPoint

    ' Send email notifications
    Call SendReportNotifications

    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic

    MsgBox "All reports generated successfully!", vbInformation, "Report Generation Complete"

    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    MsgBox "Error in report generation: " & Err.Description, vbCritical, "Error"
End Sub

Private Sub RefreshAllDataConnections()
    '
    ' Refresh all external data connections
    '
    Dim conn As WorkbookConnection
    Dim qt As QueryTable
    Dim ws As Worksheet

    ' Refresh workbook connections
    For Each conn In ThisWorkbook.Connections
        conn.Refresh
    Next conn

    ' Refresh query tables
    For Each ws In ThisWorkbook.Worksheets
        For Each qt In ws.QueryTables
            qt.Refresh BackgroundQuery:=False
        Next qt
    Next ws

    ' Wait for all refreshes to complete
    Application.Wait Now + TimeValue("00:00:03")
End Sub

Private Sub GenerateDailyReport()
    '
    ' Generate daily sales and performance report
    '
    Dim wsDaily As Worksheet
    Dim lastRow As Long
    Dim currentDate As String

    Set wsDaily = ThisWorkbook.Worksheets("Daily_Report")
    currentDate = Format(Date, "yyyy-mm-dd")

    ' Clear previous data
    wsDaily.Range("A10:Z1000").ClearContents

    ' Add current date
    wsDaily.Range("B2").Value = "Daily Report for " & currentDate

    ' Auto-filter and summarize data
    Call ApplyDailyFilters(wsDaily)

    ' Format the report
    Call FormatDailyReport(wsDaily)

    ' Save as PDF
    wsDaily.ExportAsFixedFormat Type:=xlTypePDF, _
        Filename:=ThisWorkbook.Path & "\Daily_Report_" & Format(Date, "yyyymmdd") & ".pdf"
End Sub

Private Sub GenerateWeeklyReport()
    '
    ' Generate weekly performance summary
    '
    Dim wsWeekly As Worksheet
    Dim startDate As Date
    Dim endDate As Date

    Set wsWeekly = ThisWorkbook.Worksheets("Weekly_Report")

    ' Calculate week dates
    startDate = Date - Weekday(Date) + 2  ' Monday
    endDate = startDate + 6               ' Sunday

    wsWeekly.Range("B2").Value = "Weekly Report: " & Format(startDate, "dd-mmm") & " to " & Format(endDate, "dd-mmm")

    Call ApplyWeeklyFilters(wsWeekly, startDate, endDate)
    Call FormatWeeklyReport(wsWeekly)
End Sub

Private Sub GenerateMonthlyReport()
    '
    ' Generate monthly business performance report
    '
    Dim wsMonthly As Worksheet
    Dim currentMonth As String

    Set wsMonthly = ThisWorkbook.Worksheets("Monthly_Report")
    currentMonth = Format(Date, "mmmm yyyy")

    wsMonthly.Range("B2").Value = "Monthly Business Performance - " & currentMonth

    ' Generate pivot tables for monthly analysis
    Call CreateMonthlyPivotTables(wsMonthly)

    ' Add charts
    Call CreateMonthlyCharts(wsMonthly)

    Call FormatMonthlyReport(wsMonthly)
End Sub

Private Sub GenerateYTDReport()
    '
    ' Generate Year-to-Date performance report
    '
    Dim wsYTD As Worksheet
    Dim yearStart As Date
    Dim currentDate As Date

    Set wsYTD = ThisWorkbook.Worksheets("YTD_Report")
    yearStart = DateSerial(Year(Date), 1, 1)
    currentDate = Date

    wsYTD.Range("B2").Value = "YTD Performance Report - " & Format(yearStart, "dd-mmm-yyyy") & " to " & Format(currentDate, "dd-mmm-yyyy")

    Call ApplyYTDFilters(wsYTD, yearStart, currentDate)
    Call FormatYTDReport(wsYTD)
End Sub

Private Sub ApplyDailyFilters(ws As Worksheet)
    ' Apply filters for daily data
    ' Implementation specific to daily requirements
End Sub

Private Sub ApplyWeeklyFilters(ws As Worksheet, startDate As Date, endDate As Date)
    ' Apply filters for weekly data
    ' Implementation specific to weekly requirements
End Sub

Private Sub ApplyYTDFilters(ws As Worksheet, startDate As Date, endDate As Date)
    ' Apply filters for YTD data
    ' Implementation specific to YTD requirements
End Sub

Private Sub FormatDailyReport(ws As Worksheet)
    ' Format daily report layout
    With ws.Range("A1:J20")
        .Font.Name = "Calibri"
        .Font.Size = 10
    End With

    ' Header formatting
    With ws.Range("A1:J5")
        .Font.Bold = True
        .Interior.Color = RGB(68, 114, 196)
        .Font.Color = RGB(255, 255, 255)
    End With
End Sub

Private Sub FormatWeeklyReport(ws As Worksheet)
    ' Format weekly report layout
    ' Similar formatting as daily but with weekly-specific styling
End Sub

Private Sub FormatMonthlyReport(ws As Worksheet)
    ' Format monthly report layout
    ' Enhanced formatting for management presentation
End Sub

Private Sub FormatYTDReport(ws As Worksheet)
    ' Format YTD report layout
    ' Comprehensive formatting for annual review
End Sub

Private Sub CreateMonthlyPivotTables(ws As Worksheet)
    '
    ' Create pivot tables for monthly analysis
    '
    Dim pt As PivotTable
    Dim pc As PivotCache
    Dim dataRange As Range

    ' Define data range
    Set dataRange = ThisWorkbook.Worksheets("Data").UsedRange

    ' Create pivot cache
    Set pc = ThisWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=dataRange)

    ' Create pivot table for regional performance
    Set pt = pc.CreatePivotTable(TableDestination:=ws.Range("A15"))

    With pt
        .PivotFields("Region").Orientation = xlRowField
        .PivotFields("Actual_Sales").Orientation = xlDataField
        .PivotFields("Target_Sales").Orientation = xlDataField
    End With
End Sub

Private Sub CreateMonthlyCharts(ws As Worksheet)
    '
    ' Create charts for monthly visualization
    '
    Dim chartObj As ChartObject
    Dim chart As Chart

    ' Create sales performance chart
    Set chartObj = ws.ChartObjects.Add(Left:=300, Top:=50, Width:=400, Height:=250)
    Set chart = chartObj.Chart

    With chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=ws.Range("A15:C25")
        .HasTitle = True
        .ChartTitle.Text = "Monthly Sales Performance by Region"
    End With
End Sub

Private Sub SendReportNotifications()
    '
    ' Send email notifications about report completion
    '
    Dim OutApp As Object
    Dim OutMail As Object
    Dim reportDate As String

    reportDate = Format(Date, "dd-mmm-yyyy")

    Set OutApp = CreateObject("Outlook.Application")
    Set OutMail = OutApp.CreateItem(0)

    With OutMail
        .To = "management@company.com"
        .CC = "analytics.team@company.com"
        .Subject = "Daily Business Intelligence Reports - " & reportDate
        .Body = "Dear Team," & vbCrLf & vbCrLf & _
                "The daily business intelligence reports have been generated and are available for review." & vbCrLf & _
                "Report Date: " & reportDate & vbCrLf & vbCrLf & _
                "Please find the reports in the shared drive." & vbCrLf & vbCrLf & _
                "Best regards," & vbCrLf & _
                "BI Analytics Team"
        .Attachments.Add ThisWorkbook.Path & "\Daily_Report_" & Format(Date, "yyyymmdd") & ".pdf"
        .Send
    End With

    Set OutMail = Nothing
    Set OutApp = Nothing
End Sub
