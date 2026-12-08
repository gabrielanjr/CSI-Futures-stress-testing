
' ---------------------------------------------------------------------------
'  Dashboard sheet
' ---------------------------------------------------------------------------
Private Sub BuildDashboard()
    Dim ws As Worksheet
    gStep = "dashboard start"
    Set ws = shDash
    gStep = "dashboard clear"
    ws.Cells.Clear
    gStep = "dashboard shapes"
    Do While ws.Shapes.Count > 0
        ws.Shapes(1).Delete
    Loop

    gStep = "dashboard widths"
    ws.Columns("A:A").ColumnWidth = 10
    ws.Columns("B:B").ColumnWidth = 26
    ws.Columns("C:C").ColumnWidth = 13
    ws.Columns("D:D").ColumnWidth = 16
    ws.Columns("E:E").ColumnWidth = 10
    ws.Columns("F:F").ColumnWidth = 16
    ws.Columns("G:G").ColumnWidth = 11
    ws.Columns("H:H").ColumnWidth = 10
    ws.Columns("I:I").ColumnWidth = 14
    ws.Columns("J:J").ColumnWidth = 14
    ws.Columns("K:K").ColumnWidth = 13
    ws.Columns("L:L").ColumnWidth = 13
    ws.Columns("M:M").ColumnWidth = 13
    ws.Columns("N:N").ColumnWidth = 13

    gStep = "dashboard title"
    ws.Range("A1:N2").Merge
    ws.Range("A1").Value = "CSI Futures Stress Lab"
    ws.Range("A1").Font.Size = 22
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Color = vbWhite
    ws.Range("A1").Interior.Color = RGB(15, 23, 42)
    ws.Range("A1").HorizontalAlignment = xlLeft
    ws.Range("A1").VerticalAlignment = xlCenter
    ws.Range("A1").IndentLevel = 1

    ws.Range("A3").Value = "Ready."
    ws.Range("A3").Font.Size = 10
    ws.Range("A3").Font.Color = RGB(71, 85, 105)
    ws.Range("A3").Font.Italic = True

    ws.Range("A5").Value = "Mode"
    ws.Range("B5").Value = "Relative"
    ws.Range("C5").Value = "Preset"
    ws.Range("D5").Value = "All"
    ws.Range("E5").Value = "Cross"
    ws.Range("F5").Value = "All"
    ws.Range("G5").Value = "Severity"
    ws.Range("H5").Value = 1
    FormatHeader ws.Range("A5:H5")
    ws.Range("A5:H5").Interior.Color = RGB(241, 245, 249)
    ws.Range("A5:H5").Font.Color = RGB(71, 85, 105)
    ws.Range("B5").Interior.Color = RGB(254, 249, 195)
    ws.Range("D5").Interior.Color = RGB(254, 249, 195)
    ws.Range("F5").Interior.Color = RGB(254, 249, 195)
    ws.Range("H5").Interior.Color = RGB(254, 249, 195)
    ws.Range("B5,D5,F5,H5").Borders.LineStyle = xlContinuous
    ws.Range("B5,D5,F5,H5").Borders.Color = RGB(203, 213, 225)
    ws.Range("H5").NumberFormat = "0.00"

    AddListValidation ws.Range("B5"), "Relative,Absolute,Basis,Manual"
    AddListValidation ws.Range("D5"), "All,No shock,parallel_up,parallel_down,small_up,small_down,large_up,large_down,rotation_small,rotation_large,crash,squeeze"
    AddListValidation ws.Range("F5"), "All,same,small_amp,large_amp,divergence,im_only"
    With ws.Range("H5").Validation
        .Delete
        .Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="0.1", Formula2:="10"
    End With

    gStep = "dashboard buttons"
    MakeButton ws, "btnRun", "Run stress", "RunStress", ws.Range("K5").Left, ws.Range("K5").Top, 95, 28, RGB(13, 148, 136)
    MakeButton ws, "btnReset", "Reset", "ResetDashboard", ws.Range("M5").Left, ws.Range("M5").Top, 62, 28, RGB(100, 116, 139)
    MakeButton ws, "btnExport", "Export CSV", "ExportScenarios", ws.Range("N5").Left, ws.Range("N5").Top, 82, 28, RGB(30, 64, 175)

    ' KPI cards
    gStep = "dashboard kpi"
    Dim k As Long
    Dim labels As Variant
    labels = Array("Gross USD", "Futures USD", "Worst stress loss", "Limit utilisation", "Net delta USD", "Net bias %", "Portfolio BPV")
    For k = 0 To 6
        gStep = "dashboard kpi " & CStr(k)
        Dim c1 As Long, c2 As Long
        Dim rLabel As Range, rValue As Range, rCard As Range
        c1 = 1 + k * 2
        c2 = c1 + 1
        Set rLabel = ws.Cells(8, c1).Resize(1, c2 - c1 + 1)
        Set rValue = ws.Cells(9, c1).Resize(2, c2 - c1 + 1)
        Set rCard = ws.Cells(8, c1).Resize(3, c2 - c1 + 1)
        rLabel.Merge
        rLabel.Value = UCase(labels(k))
        rLabel.Font.Size = 8
        rLabel.Font.Bold = True
        rLabel.Font.Color = RGB(100, 116, 139)
        rLabel.HorizontalAlignment = xlLeft
        rValue.Merge
        rValue.Value = "-"
        rValue.Font.Size = 14
        rValue.Font.Bold = True
        rValue.Font.Color = RGB(15, 23, 42)
        rValue.HorizontalAlignment = xlLeft
        rValue.VerticalAlignment = xlCenter
        rCard.Interior.Color = RGB(248, 250, 252)
        rCard.Borders.LineStyle = xlContinuous
        rCard.Borders.Color = RGB(226, 232, 240)
    Next k

    ' Worst-10 table
    gStep = "dashboard top table"
    ws.Range("A12").Value = "Worst 10 scenarios"
    SectionBar ws.Range("A12:G12")
    Dim hdr As Variant
    hdr = Array("#", "Scenario", "P&L USD", "Loss USD", "% Gross", "BPV USD", "dB bp")
    For k = 0 To UBound(hdr)
        ws.Cells(13, k + 1).Value = hdr(k)
    Next k
    FormatHeader ws.Range("A13:G13")
    ws.Range("A13:G13").Interior.Color = RGB(241, 245, 249)
    ws.Range("A13:G13").Font.Color = RGB(71, 85, 105)
    ws.Range("A13:G13").Font.Size = 8.5
    ws.Range("A14:G23").NumberFormat = "#,##0;[Red]-#,##0"
    ws.Range("E14:E23").NumberFormat = "0.00%"
    ws.Range("A14:A23").HorizontalAlignment = xlCenter

    ' Selected scenario panel
    gStep = "dashboard selected panel"
    ws.Range("I12").Value = "Selected scenario"
    SectionBar ws.Range("I12:N12")
    ws.Range("I13:N13").Merge
    ws.Range("I13").Value = "-"
    ws.Range("I13").Font.Bold = True
    ws.Range("I13").Font.Size = 10
    ws.Range("I13").Interior.Color = RGB(236, 254, 255)
    ws.Range("I13").Borders.LineStyle = xlContinuous
    ws.Range("I13").Borders.Color = RGB(153, 246, 228)

    Dim selLabels As Variant
    selLabels = Array("P&L USD", "Loss USD", "BPV USD", "Spot USD", "Borrow USD", "Inter USD", "Residual USD", "BPV x dB", "Worst dB", "Severity")
    Dim sr As Long, sc As Long
    For k = 0 To 9
        sr = 14 + (k \ 2)
        sc = 9 + (k Mod 2) * 3
        ws.Cells(sr, sc).Value = selLabels(k)
        ws.Cells(sr, sc).Font.Size = 8
        ws.Cells(sr, sc).Font.Color = RGB(100, 116, 139)
        ws.Cells(sr, sc + 1).Value = "-"
        ws.Cells(sr, sc + 1).Font.Bold = True
        ws.Cells(sr, sc + 1).NumberFormat = "#,##0;[Red]-#,##0"
    Next k
    ws.Range("J14:L18").NumberFormat = "#,##0;[Red]-#,##0"
    ws.Range("M14:N18").NumberFormat = "0.00"
    ws.Range("I14:N18").Borders.LineStyle = xlContinuous
    ws.Range("I14:N18").Borders.Color = RGB(226, 232, 240)
    ws.Range("I14:N18").Interior.Color = RGB(248, 250, 252)

    ' Matrix
    gStep = "dashboard matrix"
    ws.Range("A25").Value = "P&L matrix (USD)"
    SectionBar ws.Range("A25:G25")
    ws.Range("A26").Value = "Index"
    ws.Range("B26").Value = "M1"
    ws.Range("C26").Value = "M2"
    ws.Range("D26").Value = "Q1"
    ws.Range("E26").Value = "Q2"
    ws.Range("F26").Value = "Stock"
    ws.Range("G26").Value = "Total"
    FormatHeader ws.Range("A26:G26")
    ws.Range("A27").Value = "IH"
    ws.Range("A28").Value = "IF"
    ws.Range("A29").Value = "IC"
    ws.Range("A30").Value = "IM"
    ws.Range("A31").Value = "Total"
    ws.Range("B27:G31").NumberFormat = "#,##0;[Red]-#,##0"
    ws.Range("A27:G31").Borders.LineStyle = xlContinuous
    ws.Range("A27:G31").Borders.Color = RGB(226, 232, 240)
    ws.Range("A31:G31").Font.Bold = True

    ' Attribution
    gStep = "dashboard attribution"
    ws.Range("H25:N25").Merge
    ws.Range("H25").Value = "Attribution"
    SectionBar ws.Range("H25:N25")
    ws.Range("H26").Value = "Factor"
    ws.Range("I26").Value = "USD"
    ws.Range("J26").Value = "% gross"
    FormatHeader ws.Range("H26:J26")
    ws.Range("H27").Value = "Spot"
    ws.Range("H28").Value = "Borrow"
    ws.Range("H29").Value = "Interaction"
    ws.Range("H30").Value = "Residual"
    ws.Range("H31").Value = "Total"
    ws.Range("I27:I31").NumberFormat = "#,##0;[Red]-#,##0"
    ws.Range("J27:J31").NumberFormat = "0.00%"
    ws.Range("H27:J31").Borders.LineStyle = xlContinuous
    ws.Range("H27:J31").Borders.Color = RGB(226, 232, 240)
    ws.Range("H31:J31").Font.Bold = True

    ' Curve section
    gStep = "dashboard curves"
    ws.Range("A33:N33").Merge
    ws.Range("A33").Value = "Borrow curves - base vs stressed (annualised %)"
    SectionBar ws.Range("A33:N33")

    ws.Range("A35").Value = "Click any worst-10 row to drill down. Full scenario table is on Scenarios."
    ws.Range("A35").Font.Size = 8
    ws.Range("A35").Font.Color = RGB(100, 116, 139)
    ws.Range("A35:N35").Merge

    ws.Tab.Color = RGB(15, 23, 42)
    gStep = "dashboard done"
End Sub

' ---------------------------------------------------------------------------
'  LegDetail sheet
' ---------------------------------------------------------------------------
Private Sub BuildLegDetail()
    Dim ws As Worksheet
    Set ws = shLeg
    ws.Cells.Clear
    ws.Columns("A:A").ColumnWidth = 20
    ws.Columns("B:B").ColumnWidth = 9
    ws.Columns("C:C").ColumnWidth = 9
    ws.Columns("D:H").ColumnWidth = 13
    ws.Columns("I:I").ColumnWidth = 15
    ws.Columns("J:L").ColumnWidth = 13

    ws.Range("A1:L1").Merge
    ws.Range("A1").Value = "Selected scenario - stock and futures exposures"
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Color = vbWhite
    ws.Range("A1").Interior.Color = RGB(15, 23, 42)
    ws.Range("A1").HorizontalAlignment = xlLeft
    ws.Range("A1").IndentLevel = 1

    ws.Range("A3").Value = "Scenario: -"
    ws.Range("A3").Font.Bold = True
    ws.Range("A4").Value = "Spot uses net delta; Borrow uses futures notional. Negative P&L is red."
    ws.Range("A4").Font.Size = 9
    ws.Range("A4").Font.Color = RGB(100, 116, 139)

    Dim hdr As Variant
    hdr = Array("Index", "Kind", "Qty / lots", "Base F", "Stress F", "dB bp", "Notional USDm", "BPV USD/bp", "P&L USD", "Spot", "Borrow", "Interaction")
    Dim c As Long
    For c = 0 To UBound(hdr)
        ws.Cells(5, c + 1).Value = hdr(c)
    Next c
    FormatHeader ws.Range("A5:L5")
    ws.Range("A5:L5").Interior.Color = RGB(241, 245, 249)
    ws.Range("A5:L5").Font.Color = RGB(71, 85, 105)
    ws.Range("A5:L5").Font.Size = 8.5

    ws.Range("C6:C25").NumberFormat = "0"
    ws.Range("D6:F25").NumberFormat = "#,##0.00"
    ws.Range("G6:G25").NumberFormat = "#,##0.00;[Red]-#,##0.00"
    ws.Range("H6:I25").NumberFormatLocal = "[$-409]$#,##0"
    ws.Range("J6:L25").NumberFormatLocal = "[$-409]$#,##0"
    ws.Range("A6:L25").Borders.LineStyle = xlContinuous
    ws.Range("A6:L25").Borders.Color = RGB(226, 232, 240)
    ws.Range("A27").Value = "Total"
    ws.Range("A27").Font.Bold = True
    ws.Range("I27").Formula = "=SUM(I6:I25)"
    ws.Range("J27").Formula = "=SUM(J6:J25)"
    ws.Range("K27").Formula = "=SUM(K6:K25)"
    ws.Range("G27").Formula = "=SUM(G6:G25)"
    ws.Range("H27").Formula = "=SUM(H6:H25)"
    ws.Range("I27").NumberFormatLocal = "[$-409]$#,##0"
    ws.Range("A27:L27").Borders.LineStyle = xlContinuous
    ws.Range("A27:L27").Borders.Color = RGB(148, 163, 184)

    With ws.Range("I6:I25").FormatConditions.Add(xlCellValue, xlLess, "0")
        .Font.Color = RGB(220, 38, 38)
    End With
    ws.Tab.Color = RGB(100, 116, 139)
End Sub

' ---------------------------------------------------------------------------
'  CurveData sheet
' ---------------------------------------------------------------------------
Private Sub BuildCurveData()
    Dim ws As Worksheet
    Set ws = shCurve
    ws.Cells.Clear
    ws.Range("A1").Value = "Tenor"
    ws.Range("B1").Value = "Days"
    Dim i As Long
    For i = 1 To N_IDX
        ws.Cells(1, 2 + (i - 1) * 2 + 1).Value = IdxName(i) & " Base"
        ws.Cells(1, 2 + (i - 1) * 2 + 2).Value = IdxName(i) & " Stress"
    Next i
    Dim j As Long
    For j = 1 To N_TEN
        ws.Cells(j + 1, 1).Value = TenName(j)
    Next j
    FormatHeader ws.Range("A1:J1")
    ws.Range("A1:J1").Interior.Color = RGB(241, 245, 249)
    ws.Range("A1:J1").Font.Color = RGB(71, 85, 105)
    ws.Range("A1:J1").Font.Size = 8
    ws.Columns("A:A").ColumnWidth = 10
    ws.Columns("B:J").ColumnWidth = 12
    ws.Range("B2:J5").NumberFormat = "0.000"
    ws.Tab.Color = RGB(148, 163, 184)
End Sub

' ---------------------------------------------------------------------------
'  Defaults and controls
' ---------------------------------------------------------------------------
Private Sub LoadDefaults()
    shInputs.Range("C3").Value = DateSerial(2026, 12, 4)
    shInputs.Range("C4").Value = 6.7
    shInputs.Range("C5").Value = 1000000

    shInputs.Range("B9").Value = DateSerial(2026, 12, 18)
    shInputs.Range("C9").Value = DateSerial(2027, 1, 15)
    shInputs.Range("D9").Value = DateSerial(2027, 3, 19)
    shInputs.Range("E9").Value = DateSerial(2027, 6, 18)

    shInputs.Range("B10").Value = 2600
    shInputs.Range("C10").Value = 3800
    shInputs.Range("D10").Value = 6500
    shInputs.Range("E10").Value = 7200

    Dim b(1 To 4, 1 To 4) As Double
    b(1, 1) = 4#: b(1, 2) = 4.2002: b(1, 3) = 4.5001: b(1, 4) = 4.6
    b(2, 1) = 4.7999: b(2, 2) = 5#: b(2, 3) = 5.1: b(2, 4) = 5#
    b(3, 1) = 6.5002: b(3, 2) = 7#: b(3, 3) = 6.8: b(3, 4) = 6.5
    b(4, 1) = 7.4999: b(4, 2) = 8.0001: b(4, 3) = 8.5: b(4, 4) = 8#
    shInputs.Range("B14:E17").Value = b

    Dim st(1 To 4) As Double
    st(2) = 10#
    shInputs.Range("B21:B24").Value = Application.WorksheetFunction.Transpose(st)

    Dim fn(1 To 4, 1 To 4) As Double
    fn(2, 1) = -4#
    fn(2, 2) = -5#
    shInputs.Range("B28:E31").Value = fn

    shInputs.Range("B60:E61").Value = 0

    shDash.Range("B5").Value = "Relative"
    shDash.Range("D5").Value = "All"
    shDash.Range("F5").Value = "All"
    shDash.Range("H5").Value = 1
    ClearScenarios
    SetStatus "Ready. Edit Inputs, choose mode and click Run stress.", True
End Sub

Private Sub ClearScenarios()
    On Error Resume Next
    shScen.Range("A2:AK" & MAX_ROWS).ClearContents
    On Error GoTo 0
    gRow = 1
    gLastRow = 1
End Sub

Public Sub ResetDashboard()
    SetSheets
    LoadDefaults
    RunStress
End Sub

' ---------------------------------------------------------------------------
'  Charts and buttons
' ---------------------------------------------------------------------------
Private Sub CreateCharts()
    Dim ws As Worksheet
    Set ws = shDash
    On Error Resume Next
    ws.ChartObjects.Delete
    On Error GoTo 0

    Dim i As Long, co As ChartObject, ch As Chart
    For i = 1 To N_IDX
        Set co = ws.ChartObjects.Add(ws.Range("A34").Left + (i - 1) * 310, ws.Range("A34").Top, 292, 170)
        co.Name = "cht" & IdxName(i)
        Set ch = co.Chart
        ch.ChartType = xlLine
        ch.SetSourceData Source:=shCurve.Range(shCurve.Cells(1, 3 + (i - 1) * 2), shCurve.Cells(5, 4 + (i - 1) * 2))
        ch.SeriesCollection(1).Name = "Base"
        ch.SeriesCollection(2).Name = "Stressed"
        ch.SeriesCollection(1).XValues = shCurve.Range("A2:A5")
        ch.SeriesCollection(2).XValues = shCurve.Range("A2:A5")
        ch.SeriesCollection(1).Format.Line.ForeColor.RGB = RGB(100, 116, 139)
        ch.SeriesCollection(2).Format.Line.ForeColor.RGB = RGB(13, 148, 136)
        ch.SeriesCollection(2).Format.Line.DashStyle = msoLineDash
        ch.HasTitle = True
        ch.ChartTitle.Text = IdxName(i) & " borrow curve"
        ch.ChartTitle.Font.Size = 10
        ch.HasLegend = True
        ch.Legend.Position = xlLegendPositionBottom
        ch.Legend.Font.Size = 8
        ch.Axes(xlValue).HasTitle = True
        ch.Axes(xlValue).AxisTitle.Text = "Ann. borrow (%)"
        ch.Axes(xlValue).AxisTitle.Font.Size = 8
        ch.Axes(xlValue).TickLabels.Font.Size = 8
        ch.Axes(xlCategory).TickLabels.Font.Size = 8
        ch.ChartArea.Font.Size = 8
    Next i
End Sub

Private Sub MakeButton(ByVal ws As Worksheet, ByVal nm As String, ByVal caption As String, ByVal macroName As String, _
                       ByVal leftPos As Double, ByVal topPos As Double, ByVal w As Double, ByVal h As Double, ByVal color As Long)
    On Error Resume Next
    ws.Shapes(nm).Delete
    On Error GoTo 0
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, leftPos, topPos, w, h)
    shp.Name = nm
    shp.Fill.ForeColor.RGB = color
    shp.Line.Visible = msoFalse
    shp.TextFrame2.TextRange.Text = caption
    shp.TextFrame2.TextRange.Font.Size = 9
    shp.TextFrame2.TextRange.Font.Bold = msoTrue
    shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = vbWhite
    shp.TextFrame2.HorizontalAnchor = msoAnchorCenter
    shp.TextFrame2.VerticalAnchor = msoAnchorMiddle
    shp.OnAction = macroName
End Sub

' ---------------------------------------------------------------------------
'  Small formatting helpers
' ---------------------------------------------------------------------------
Public Sub FormatHeader(rng As Range)
    rng.Font.Bold = True
    rng.Font.Size = 9
    rng.Font.Color = RGB(71, 85, 105)
    rng.Interior.Color = RGB(241, 245, 249)
    rng.HorizontalAlignment = xlCenter
    rng.VerticalAlignment = xlCenter
    rng.Borders.LineStyle = xlContinuous
    rng.Borders.Color = RGB(203, 213, 225)
End Sub

Private Sub SectionBar(rng As Range)
    rng.Merge
    rng.Interior.Color = RGB(15, 23, 42)
    rng.Font.Color = vbWhite
    rng.Font.Bold = True
    rng.Font.Size = 10
    rng.HorizontalAlignment = xlLeft
    rng.IndentLevel = 1
End Sub

Private Sub AddListValidation(rng As Range, ByVal items As String)
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=items
        .IgnoreBlank = True
        .InCellDropdown = True
    End With
End Sub
