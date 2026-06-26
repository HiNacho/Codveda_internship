Attribute VB_Name = "DashboardBuilder"
Option Explicit

' ==========================================
' EXECUTIVE STOCK ANALYTICS DASHBOARD BUILDER
' Cyberpunk Corporate Aesthetic (Deep Charcoal & Neon Accents)
' Fully Functional Data Engine, Glowing Charts, Slicers, & Dynamic KPIs
' Layout Mimics Tesla's Web-App Dashboard Design
' ==========================================

Public Sub CreateExecutiveDashboard()
    ' Turn off screen updating and alerts for performance and smooth transition
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    Dim ws As Worksheet
    Dim wsPivot As Worksheet
    Dim wsData As Worksheet
    Dim i As Long
    
    On Error GoTo ErrorHandler
    
    ' ------------------------------------------
    ' 1. WORKSHEET INITIALIZATION
    ' ------------------------------------------
    ' Ensure the source data worksheet "cleaned_stock_prices" exists
    On Error Resume Next
    Set wsData = ActiveWorkbook.Worksheets("cleaned_stock_prices")
    On Error GoTo ErrorHandler
    
    If wsData Is Nothing Then
        MsgBox "Error: The source data sheet 'cleaned_stock_prices' was not found in this workbook. Please make sure the data is imported first.", vbCritical, "Data Missing"
        Exit Sub
    End If
    
    ' Set up or clear the Dashboard sheet
    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets("Dashboard")
    On Error GoTo ErrorHandler
    
    If Not ws Is Nothing Then
        ws.Cells.Clear
        ws.Cells.ClearFormats
        
        ' Delete all existing shapes and charts in reverse
        For i = ws.Shapes.Count To 1 Step -1
            ws.Shapes(i).Delete
        Next i
    Else
        Set ws = ActiveWorkbook.Worksheets.Add(After:=wsData)
        ws.name = "Dashboard"
    End If
    
    ' Set up or clear the Dashboard_Pivot sheet
    On Error Resume Next
    Set wsPivot = ActiveWorkbook.Worksheets("Dashboard_Pivot")
    On Error GoTo ErrorHandler
    
    If Not wsPivot Is Nothing Then
        wsPivot.Cells.Clear
        wsPivot.Cells.ClearFormats
    Else
        Set wsPivot = ActiveWorkbook.Worksheets.Add(After:=ws)
        wsPivot.name = "Dashboard_Pivot"
    End If
    
    ' Hide the pivot data sheet to keep the workbook clean
    wsPivot.Visible = 0 ' xlSheetHidden = 0
    
    ' Activate the Dashboard sheet
    ws.Activate
    
    ' Hide gridlines on the active window for a clean canvas
    ActiveWindow.DisplayGridlines = False
    
    ' Set background canvas to deep charcoal RGB(10, 13, 20)
    ws.Cells.Interior.Color = RGB(10, 13, 20)
    
    ' Adjust row heights for clean spacing
    ws.Rows("1:100").RowHeight = 20
    ws.Rows("2").RowHeight = 35 ' Main Header
    ws.Rows("3").RowHeight = 25 ' Sub Header
    
    ' ------------------------------------------
    ' 2. PIVOT DATA TABLES GENERATION
    ' ------------------------------------------
    ' Find the last row of source data
    Dim dataLastRow As Long
    dataLastRow = wsData.Cells(wsData.Rows.Count, "A").End(-4162).Row ' -4162 = xlUp
    
    ' Generate "Year-Month" (Col H) and "Year" (Col I) columns in source data for monthly and yearly trend options
    Dim dateVals As Variant
    dateVals = wsData.Range("B1:B" & dataLastRow).Value
    
    Dim ymVals() As Variant
    Dim yVals() As Variant
    ReDim ymVals(1 To dataLastRow, 1 To 1)
    ReDim yVals(1 To dataLastRow, 1 To 1)
    ymVals(1, 1) = "Year-Month"
    yVals(1, 1) = "Year"
    
    Dim r As Long
    Dim dVal As Variant
    Dim parseYear As String
    Dim parseMonth As String
    Dim strDate As String
    Dim firstSlash As Integer
    Dim secondSlash As Integer
    Dim parsedDate As Date
    
    For r = 2 To dataLastRow
        dVal = dateVals(r, 1)
        parseYear = ""
        parseMonth = ""
        
        If VarType(dVal) = 7 Then ' 7 = vbDate
            parseYear = Format(dVal, "yyyy")
            parseMonth = Format(dVal, "mm")
        Else
            strDate = Trim(CStr(dVal))
            If IsNumeric(strDate) And Len(strDate) > 0 Then
                ' Handle Excel serial dates read as numeric strings
                On Error Resume Next
                parsedDate = CDate(Val(strDate))
                parseYear = Format(parsedDate, "yyyy")
                parseMonth = Format(parsedDate, "mm")
                On Error GoTo ErrorHandler
            ElseIf IsDate(strDate) Then
                On Error Resume Next
                parsedDate = CDate(strDate)
                parseYear = Format(parsedDate, "yyyy")
                parseMonth = Format(parsedDate, "mm")
                On Error GoTo ErrorHandler
            End If
            
            ' Fallback or manual override to prevent locale corruption
            If parseYear = "" Or parseMonth = "" Then
                If InStr(strDate, "-") > 0 Then
                    ' Format: YYYY-MM-DD
                    parseYear = Left(strDate, 4)
                    parseMonth = Mid(strDate, 6, 2)
                ElseIf InStr(strDate, "/") > 0 Then
                    ' Format: DD/MM/YYYY
                    parseYear = Right(strDate, 4)
                    firstSlash = InStr(strDate, "/")
                    secondSlash = InStr(firstSlash + 1, strDate, "/")
                    If firstSlash > 0 And secondSlash > 0 Then
                        parseMonth = Mid(strDate, firstSlash + 1, secondSlash - firstSlash - 1)
                        If Len(parseMonth) = 1 Then parseMonth = "0" & parseMonth
                    Else
                        parseMonth = "01"
                    End If
                Else
                    parseYear = "2014"
                    parseMonth = "01"
                End If
            End If
        End If
        
        ' Clean up two-digit years (e.g. "14" -> "2014")
        If Len(parseYear) = 2 Then
            parseYear = "20" & parseYear
        ElseIf Len(parseYear) <> 4 Then
            parseYear = "2014" ' Default fallback
        End If
        
        ' Clean up month
        If Len(parseMonth) = 1 Then
            parseMonth = "0" & parseMonth
        ElseIf Len(parseMonth) <> 2 Then
            parseMonth = "01"
        End If
        
        ymVals(r, 1) = parseYear & "-" & parseMonth
        yVals(r, 1) = parseYear
    Next r
    
    ' Format Column H and I as Text (@) so Excel does not attempt to auto-parse them as dates
    wsData.Columns("H:I").NumberFormat = "@"
    
    ' Write arrays back to columns H and I
    wsData.Range("H1:H" & dataLastRow).Value = ymVals
    wsData.Range("I1:I" & dataLastRow).Value = yVals
    
    Dim dataRange As Range
    Set dataRange = wsData.Range("A1:I" & dataLastRow)
    
    ' Create a workbook pivot cache
    Dim pc As PivotCache
    Set pc = ActiveWorkbook.PivotCaches.Create(SourceType:=1, SourceData:=dataRange) ' 1 = xlDatabase
    
    ' Create five separate Pivot Tables to support independent charts and dynamic titles
    Dim ptPrice As PivotTable
    Dim ptVolume As PivotTable
    Dim ptVolatility As PivotTable
    Dim ptOpenClose As PivotTable
    Dim ptSelectedSymbol As PivotTable
    
    Set ptPrice = pc.CreatePivotTable(TableDestination:=wsPivot.Range("A1"), TableName:="PivotPrice")
    Set ptVolume = pc.CreatePivotTable(TableDestination:=wsPivot.Range("D1"), TableName:="PivotVolume")
    Set ptVolatility = pc.CreatePivotTable(TableDestination:=wsPivot.Range("G1"), TableName:="PivotVolatility")
    Set ptOpenClose = pc.CreatePivotTable(TableDestination:=wsPivot.Range("K1"), TableName:="PivotOpenClose")
    Set ptSelectedSymbol = pc.CreatePivotTable(TableDestination:=wsPivot.Range("O1"), TableName:="PivotSelectedSymbol")
    
    ' Configure Pivot Tables - Disable automatic updates and grand totals
    With ptPrice
        .ManualUpdate = True
        .ColumnGrand = False
        .RowGrand = False
    End With
    With ptVolume
        .ManualUpdate = True
        .ColumnGrand = False
        .RowGrand = False
    End With
    With ptVolatility
        .ManualUpdate = True
        .ColumnGrand = False
        .RowGrand = False
    End With
    With ptOpenClose
        .ManualUpdate = True
        .ColumnGrand = False
        .RowGrand = False
    End With
    With ptSelectedSymbol
        .ManualUpdate = True
        .ColumnGrand = False
        .RowGrand = False
    End With
    
    ' Set up Rows (Year-Month) for tables 1, 2, 3, 4
    With ptPrice.PivotFields("Year-Month")
        .Orientation = 1 ' 1 = xlRowField
        .Position = 1
    End With
    With ptVolume.PivotFields("Year-Month")
        .Orientation = 1 ' 1 = xlRowField
        .Position = 1
    End With
    With ptVolatility.PivotFields("Year-Month")
        .Orientation = 1 ' 1 = xlRowField
        .Position = 1
    End With
    With ptOpenClose.PivotFields("Year-Month")
        .Orientation = 1 ' 1 = xlRowField
        .Position = 1
    End With
    
    ' Set up Rows (symbol) for table 5
    With ptSelectedSymbol.PivotFields("symbol")
        .Orientation = 1 ' 1 = xlRowField
        .Position = 1
    End With
    
    ' Set up Values
    ' ptPrice: Average of close
    With ptPrice.PivotFields("close")
        .Orientation = 4 ' 4 = xlDataField
        .Function = -4106 ' -4106 = xlAverage
        .name = "Avg Close"
        .NumberFormat = "$#,##0.00"
    End With
    
    ' ptVolume: Sum of volume
    With ptVolume.PivotFields("volume")
        .Orientation = 4 ' 4 = xlDataField
        .Function = -4157 ' -4157 = xlSum
        .name = "Total Volume"
        .NumberFormat = "#,##0"
    End With
    
    ' ptVolatility: Average of high, Average of low
    With ptVolatility.PivotFields("high")
        .Orientation = 4 ' 4 = xlDataField
        .Function = -4106 ' -4106 = xlAverage
        .name = "Avg High"
        .NumberFormat = "$#,##0.00"
    End With
    With ptVolatility.PivotFields("low")
        .Orientation = 4 ' 4 = xlDataField
        .Function = -4106 ' -4106 = xlAverage
        .name = "Avg Low"
        .NumberFormat = "$#,##0.00"
    End With
    
    ' ptOpenClose: Average of open, Average of close
    With ptOpenClose.PivotFields("open")
        .Orientation = 4 ' 4 = xlDataField
        .Function = -4106 ' -4106 = xlAverage
        .name = "Avg Open"
        .NumberFormat = "$#,##0.00"
    End With
    With ptOpenClose.PivotFields("close")
        .Orientation = 4 ' 4 = xlDataField
        .Function = -4106 ' -4106 = xlAverage
        .name = "Avg Close " ' Note space to avoid duplicate field name
        .NumberFormat = "$#,##0.00"
    End With
    
    ' Re-enable updates to calculate Pivot Tables
    ptPrice.ManualUpdate = False
    ptVolume.ManualUpdate = False
    ptVolatility.ManualUpdate = False
    ptOpenClose.ManualUpdate = False
    ptSelectedSymbol.ManualUpdate = False
    
    ' ------------------------------------------
    ' 3. SIDEBAR PANEL & SLICERS
    ' ------------------------------------------
    ' Set column widths for Columns A, B, and C (Total ≈ 240px)
    ws.Columns("A").ColumnWidth = 12
    ws.Columns("B").ColumnWidth = 12
    ws.Columns("C").ColumnWidth = 8
    
    ' Color the sidebar background to slightly lighter dark: RGB(16, 22, 34)
    ws.Range("A1:C75").Interior.Color = RGB(16, 22, 34)
    
    ' Apply structural border to the right side of the sidebar
    With ws.Range("C1:C75").Borders(10) ' 10 = xlEdgeRight
        .LineStyle = 1 ' xlContinuous
        .Color = RGB(40, 48, 68)
        .Weight = 2 ' xlThin = 2
    End With
    
    ' Header labels for the Sidebar
    With ws.Range("A2")
        .Value = "STOCK ANALYTICS"
        .Font.name = "Segoe UI"
        .Font.Size = 14
        .Font.Bold = True
        .Font.Color = RGB(240, 240, 240)
        .HorizontalAlignment = -4131 ' -4131 = xlLeft
    End With
    
    With ws.Range("A3")
        .Value = "DATA ENGINE v2026"
        .Font.name = "Segoe UI"
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = RGB(168, 85, 247)
        .HorizontalAlignment = -4131 ' -4131 = xlLeft
    End With
    
    ' Subtle horizontal divider below headers
    With ws.Range("A4:C4").Borders(9) ' 9 = xlEdgeBottom
        .LineStyle = 1 ' xlContinuous
        .Color = RGB(30, 41, 59)
        .Weight = 2
    End With
    
    ' Clear old slicer caches to prevent duplicate name conflicts
    Dim sc As SlicerCache
    On Error Resume Next
    For Each sc In ActiveWorkbook.SlicerCaches
        sc.Delete
    Next sc
    On Error GoTo ErrorHandler
    
    ' Create Slicers on the Dashboard sheet
    Dim scSymbol As SlicerCache
    Dim scDate As SlicerCache
    Dim slSymbol As Slicer
    Dim slDate As Slicer
    
    ' Symbol Slicer (Columns A:C, Row 6 down to 20)
    Set scSymbol = ActiveWorkbook.SlicerCaches.Add(ptPrice, "symbol", "Slicer_Symbol")
    Set slSymbol = scSymbol.Slicers.Add(ws, , "SymbolSlicer", "SELECT SYMBOL", 100, 15, 210, 300)
    slSymbol.Style = "SlicerStyleDark5"
    slSymbol.DisplayHeader = False
    
    ' Year Slicer (Columns A:C, Row 21 down to 35)
    Set scDate = ActiveWorkbook.SlicerCaches.Add(ptPrice, "Year", "Slicer_Year")
    Set slDate = scDate.Slicers.Add(ws, , "YearSlicer", "SELECT YEAR", 415, 15, 210, 150)
    slDate.Style = "SlicerStyleDark5"
    slDate.DisplayHeader = False
    
    ' Connect Slicers to all five pivot tables
    scSymbol.PivotTables.AddPivotTable ptVolume
    scSymbol.PivotTables.AddPivotTable ptVolatility
    scSymbol.PivotTables.AddPivotTable ptOpenClose
    scSymbol.PivotTables.AddPivotTable ptSelectedSymbol
    
    scDate.PivotTables.AddPivotTable ptVolume
    scDate.PivotTables.AddPivotTable ptVolatility
    scDate.PivotTables.AddPivotTable ptOpenClose
    scDate.PivotTables.AddPivotTable ptSelectedSymbol
    
    ' Clear symbol filter first
    scSymbol.ClearAllFilters
    
    ' Select the first stock symbol by default (e.g. "A") to avoid displaying combined symbols
    Dim firstSymbol As String
    Dim si As SlicerItem
    firstSymbol = ""
    
    For Each si In scSymbol.SlicerItems
        If si.HasData Then
            firstSymbol = si.name
            Exit For
        End If
    Next si
    
    If firstSymbol <> "" Then
        On Error Resume Next
        scSymbol.SlicerItems(firstSymbol).Selected = True
        For Each si In scSymbol.SlicerItems
            If si.name <> firstSymbol Then
                si.Selected = False
            End If
        Next si
        On Error GoTo ErrorHandler
    End If
    
    ' Clear date filters so that the entire line chart displays by default
    scDate.ClearAllFilters
    
    ' ------------------------------------------
    ' 4. DYNAMIC HIDDEN KPI CELLS SETUP
    ' ------------------------------------------
    ' Set formulas in column AA (which will be hidden off-screen)
    ' AA1: Latest Close (last value in PivotPrice Column B)
    ws.Range("AA1").Formula = "=IFERROR(INDEX(Dashboard_Pivot!B:B, MATCH(9.99999999999999E+307, Dashboard_Pivot!B:B)), 0)"
    ws.Range("AA1").NumberFormat = "$#,##0.00"
    
    ' AA2: Total Volume (Sum of all filtered volumes in PivotVolume Column E)
    ws.Range("AA2").Formula = "=IFERROR(SUM(Dashboard_Pivot!E:E), 0)"
    ws.Range("AA2").NumberFormat = "#,##0"
    
    ' AA3: Period Return ( (Latest Close - First Close) / First Close )
    ' First Close is in Dashboard_Pivot!B3
    ws.Range("AA3").Formula = "=IFERROR((AA1 - Dashboard_Pivot!B3) / Dashboard_Pivot!B3, 0)"
    ws.Range("AA3").NumberFormat = "0.00%"
    
    ' Mask values by setting text color to match the canvas background
    ws.Range("AA1:AA3").Font.Color = RGB(10, 13, 20)
    
    ' ------------------------------------------
    ' 5. DYNAMIC WEB-APP METRIC HEADERS (TOP LEFT)
    ' ------------------------------------------
    ' E2: Selected Stock Symbol
    With ws.Range("E2")
        .Formula = "=IF(ISERROR(Dashboard_Pivot!O2), ""ALL SYMBOLS"", Dashboard_Pivot!O2)"
        .Font.name = "Segoe UI"
        .Font.Size = 24
        .Font.Bold = True
        .Font.Color = RGB(240, 240, 240)
        .HorizontalAlignment = -4131 ' -4131 = xlLeft
    End With
    
    ' E3: Dynamic price and return summary
    With ws.Range("E3")
        .Formula = "=""PRICE: "" & TEXT(AA1, ""$#,##0.00"") & ""   ( "" & TEXT(AA3, ""+0.00%;-0.00%;0.00%"") & "" )"""
        .Font.name = "Segoe UI"
        .Font.Size = 16
        .Font.Bold = True
        .Font.Color = RGB(0, 240, 255) ' Neon Cyan
        .HorizontalAlignment = -4131 ' -4131 = xlLeft
    End With
    
    ' ------------------------------------------
    ' 6. VERTICAL KPI CARDS STACK (RIGHT SIDE)
    ' ------------------------------------------
    ' Stack three cards vertically next to the main chart (Left: 1070)
    ' Card 1: Latest Close (Neon Cyan Accent)
    CreateKPICardBackground ws, "kpi_close_bg", 120, 1070, 220, 100, RGB(0, 240, 255)
    CreateKPILinkedTextBox ws, "kpi_close", 120, 1070, 220, 100, "LATEST CLOSE", "=Dashboard!$AA$1", RGB(0, 240, 255), 20
    
    ' Card 2: Volume Traded (Muted Slate Accent, White Font)
    CreateKPICardBackground ws, "kpi_volume_bg", 245, 1070, 220, 100, RGB(45, 55, 72)
    CreateKPILinkedTextBox ws, "kpi_volume", 245, 1070, 220, 100, "VOLUME TRADED", "=Dashboard!$AA$2", RGB(255, 255, 255), 18
    
    ' Card 3: Period Return (Muted Slate Accent, White Font)
    CreateKPICardBackground ws, "kpi_return_bg", 370, 1070, 220, 100, RGB(45, 55, 72)
    CreateKPILinkedTextBox ws, "kpi_return", 370, 1070, 220, 100, "PERIOD RETURN", "=Dashboard!$AA$3", RGB(255, 255, 255), 18
    
    ' ------------------------------------------
    ' 7. CHART CONTAINERS & INTERACTIVE CHARTS
    ' ------------------------------------------
    ' Main Visual Panel: Price Trend
    CreateContainerPanel ws, "panel_main_chart", 120, 300, 750, 350, _
                         ChrW(&HD83D) & ChrW(&HDEC8) & " PRICE TREND OVER TIME"
                         
    ' Main Chart (Smooth Line, Neon Cyan with Neon Cyan Glow)
    CreatePivotChart ws, "chart_price", ptPrice, 4, 155, 310, 730, 305, False, _
                     RGB(0, 240, 255), 0, True
                     
    ' Bottom Visual Panels (Horizontal Row, Top: 490)
    ' 1. Volume Panel
    CreateContainerPanel ws, "panel_sub_chart1", 490, 300, 320, 260, _
                         ChrW(&HD83D) & ChrW(&HDECA) & " VOLUMETRIC ANALYSIS"
    CreatePivotChart ws, "chart_volume", ptVolume, 51, 525, 310, 300, 215, False, _
                     RGB(168, 85, 247), 0, False
                     
    ' 2. Volatility Panel (High vs Low)
    CreateContainerPanel ws, "panel_sub_chart2", 490, 640, 320, 260, _
                         ChrW(&H26A1) & " VOLATILITY SPREAD (H/L)"
    CreatePivotChart ws, "chart_volatility", ptVolatility, 4, 525, 650, 300, 215, True, _
                     RGB(239, 68, 68), RGB(59, 130, 246), True
                     
    ' 3. Open vs Close Panel
    CreateContainerPanel ws, "panel_sub_chart3", 490, 980, 310, 260, _
                         ChrW(&H21C4) & " OPEN VS CLOSE PRICE"
    CreatePivotChart ws, "chart_openclose", ptOpenClose, 51, 525, 990, 290, 215, True, _
                     RGB(0, 240, 255), RGB(168, 85, 247), False
                     
    ' Select cell A1 to remove active highlight borders
    ws.Range("A1").Select
    
    ' Restore Excel settings
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    MsgBox "Stock Analytics Dashboard created successfully!", vbInformation, "System Ready"
    Exit Sub
    
ErrorHandler:
    ' Restore settings in case of crash
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "An error occurred during dashboard generation: " & Err.Description, vbCritical, "System Error"
End Sub

' Helper Sub to Create a KPI Background Panel
Private Sub CreateKPICardBackground(ws As Worksheet, name As String, top As Double, left As Double, width As Double, height As Double, borderColor As Long)
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(5, left, top, width, height) ' 5 = msoShapeRoundedRectangle
    shp.name = name
    
    On Error Resume Next
    shp.Adjustments.Item(1) = 0.12
    On Error GoTo 0
    
    ' Dark navy-grey fill
    With shp.Fill
        .Visible = -1 ' msoTrue
        .Solid
        .ForeColor.RGB = RGB(22, 28, 45)
    End With
    
    ' Colored thin border
    With shp.Line
        .Visible = -1 ' msoTrue
        .ForeColor.RGB = borderColor
        .Weight = 2
        .Style = 1
    End With
End Sub

' Helper Sub to Create a Dynamic Formula-Linked Textbox Layer
Private Sub CreateKPILinkedTextBox(ws As Worksheet, baseName As String, top As Double, left As Double, width As Double, height As Double, _
                                   titleText As String, formulaText As String, valueColor As Long, valueSize As Integer)
    Dim lblShp As Shape
    Dim valShp As Shape
    
    ' 1. Create Label Textbox (Static text)
    Set lblShp = ws.Shapes.AddTextbox(1, left + 12, top + 10, width - 24, 20) ' 1 = msoOrientationHorizontal
    lblShp.name = baseName & "_lbl"
    lblShp.Fill.Visible = msoFalse
    lblShp.Line.Visible = msoFalse
    
    With lblShp.TextFrame
        .MarginLeft = 0
        .MarginRight = 0
        .MarginTop = 0
        .MarginBottom = 0
        .HorizontalAlignment = -4131 ' -4131 = xlLeft
        .Characters.Text = titleText
        With .Characters.Font
            .name = "Segoe UI"
            .Size = 9
            .Color = RGB(140, 150, 160)
            .Bold = False
        End With
    End With
    
    ' 2. Create Value Textbox (Linked to cell formula)
    Set valShp = ws.Shapes.AddTextbox(1, left + 12, top + 34, width - 24, 42)
    valShp.name = baseName & "_val"
    valShp.Fill.Visible = msoFalse
    valShp.Line.Visible = msoFalse
    
    ' Link shape content to cell formula
    valShp.DrawingObject.Formula = formulaText
    
    With valShp.TextFrame
        .MarginLeft = 0
        .MarginRight = 0
        .MarginTop = 0
        .MarginBottom = 0
        .HorizontalAlignment = -4131 ' -4131 = xlLeft
        .VerticalAlignment = -4108 ' -4108 = xlVAlignCenter
        With .Characters.Font
            .name = "Segoe UI"
            .Size = valueSize
            .Color = valueColor
            .Bold = True
        End With
    End With
End Sub

' Helper Sub to Create a Chart Background Panel
Private Sub CreateContainerPanel(ws As Worksheet, name As String, top As Double, left As Double, width As Double, height As Double, _
                                 titleText As String)
    Dim shp As Shape
    Dim tf As TextFrame
    
    Set shp = ws.Shapes.AddShape(5, left, top, width, height)
    shp.name = name
    
    On Error Resume Next
    shp.Adjustments.Item(1) = 0.06
    On Error GoTo 0
    
    With shp.Fill
        .Visible = -1 ' msoTrue
        .Solid
        .ForeColor.RGB = RGB(18, 24, 38)
    End With
    
    With shp.Line
        .Visible = -1 ' msoTrue
        .ForeColor.RGB = RGB(40, 48, 68)
        .Weight = 1.5
        .Style = 1
    End With
    
    Set tf = shp.TextFrame
    tf.MarginLeft = 12
    tf.MarginRight = 12
    tf.MarginTop = 10
    tf.MarginBottom = 10
    tf.VerticalAlignment = -4160 ' -4160 = xlVAlignTop
    tf.HorizontalAlignment = -4108 ' -4108 = xlCenter
    
    tf.Characters.Text = titleText
    With tf.Characters.Font
        .name = "Segoe UI"
        .Size = 11
        .Bold = True
        .Color = RGB(140, 150, 165)
    End With
End Sub

' Helper Sub to Create and Format a Cyberpunk-styled Pivot Chart
Private Sub CreatePivotChart(ws As Worksheet, name As String, pt As PivotTable, chartType As Integer, _
                             top As Double, left As Double, width As Double, height As Double, _
                             showLegend As Boolean, primaryColor As Long, secondaryColor As Long, applyGlow As Boolean)
    Dim co As ChartObject
    Dim ax As Axis
    Dim srs As Series
    Dim seriesIndex As Integer
    
    ' Add a blank chart object
    Set co = ws.ChartObjects.Add(left, top, width, height)
    co.name = name
    
    ' Link data source to Pivot Table
    co.Chart.SetSourceData pt.TableRange1
    co.Chart.chartType = chartType
    
    ' Hide Pivot Chart Field Dropdowns
    On Error Resume Next
    co.Chart.ShowAllFieldButtons = False
    On Error GoTo 0
    
    ' Format Chart Area (Transparent background, no borders)
    co.Chart.ChartArea.Format.Fill.Visible = msoFalse
    co.Chart.ChartArea.Format.Line.Visible = msoFalse
    
    ' Format Plot Area (Transparent background, no borders)
    co.Chart.PlotArea.Format.Fill.Visible = msoFalse
    co.Chart.PlotArea.Format.Line.Visible = msoFalse
    
    ' Remove title
    co.Chart.HasTitle = False
    
    ' Set up Legend
    If showLegend Then
        co.Chart.HasLegend = True
        With co.Chart.Legend
            .Position = -4160 ' -4160 = xlTop
            On Error Resume Next
            .Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(140, 150, 165)
            .Format.TextFrame2.TextRange.Font.name = "Segoe UI"
            .Format.TextFrame2.TextRange.Font.Size = 8
            On Error GoTo 0
        End With
    Else
        co.Chart.HasLegend = False
    End If
    
    ' Format Category Axis (X-Axis)
    On Error Resume Next
    Set ax = co.Chart.Axes(1) ' 1 = xlCategory
    If Not ax Is Nothing Then
        ax.Format.Line.ForeColor.RGB = RGB(40, 48, 68) ' Dark slate border line
        ax.Format.Line.Weight = 1
        ax.TickLabels.Font.name = "Segoe UI"
        ax.TickLabels.Font.Size = 8
        ax.TickLabels.Font.Color = RGB(140, 150, 165)
        ax.HasMajorGridlines = False
    End If
    
    ' Format Value Axis (Y-Axis)
    Set ax = co.Chart.Axes(2) ' 2 = xlValue
    If Not ax Is Nothing Then
        ax.Format.Line.Visible = msoFalse ' No line
        ax.TickLabels.Font.name = "Segoe UI"
        ax.TickLabels.Font.Size = 8
        ax.TickLabels.Font.Color = RGB(140, 150, 165)
        
        ' Add subtle horizontal gridlines
        ax.HasMajorGridlines = True
        ax.MajorGridlines.Format.Line.ForeColor.RGB = RGB(30, 41, 59)
        ax.MajorGridlines.Format.Line.Weight = 0.5
    End If
    On Error GoTo 0
    
    ' Style Series Colors and Weights
    seriesIndex = 1
    For Each srs In co.Chart.SeriesCollection
        If chartType = 4 Then ' 4 = xlLine
            srs.Format.Line.Weight = 2.25
            If seriesIndex = 1 Then
                srs.Format.Line.ForeColor.RGB = primaryColor
            Else
                srs.Format.Line.ForeColor.RGB = secondaryColor
            End If
            srs.Smooth = True
            srs.MarkerStyle = -4142 ' -4142 = xlNone
            
            ' Apply glowing line effect if requested
            If applyGlow Then
                On Error Resume Next
                srs.Format.Glow.Radius = 6
                srs.Format.Glow.Color.RGB = srs.Format.Line.ForeColor.RGB
                On Error GoTo 0
            End If
        ElseIf chartType = 51 Then ' 51 = xlColumnClustered
            If seriesIndex = 1 Then
                srs.Format.Fill.ForeColor.RGB = primaryColor
            Else
                srs.Format.Fill.ForeColor.RGB = secondaryColor
            End If
            srs.Format.Line.Visible = msoFalse
        End If
        seriesIndex = seriesIndex + 1
    Next srs
    
    ' Improve Column thickness (GapWidth)
    If chartType = 51 Then
        On Error Resume Next
        co.Chart.ChartGroups(1).GapWidth = 90
        On Error GoTo 0
    End If
End Sub
