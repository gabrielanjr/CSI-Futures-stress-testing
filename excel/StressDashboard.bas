Attribute VB_Name = "modStress"
Option Explicit

' ============================================================================
'  CSI Futures Stress Lab - Excel VBA dashboard
'  Engine + workbook builder.  ASCII-only source; UI text in English.
'  Python 3.6-compatible project companion; this file is VBA, not Python.
' ============================================================================

Public shDash As Worksheet
Public shInputs As Worksheet
Public shScen As Worksheet
Public shLeg As Worksheet
Public shCurve As Worksheet
Public shReadMe As Worksheet

Public gRendering As Boolean
Public gLastRow As Long
Public gStep As String
Private gRow As Long
Private gSelectedRow As Long

Private Const N_IDX As Long = 4
Private Const N_TEN As Long = 4
Private Const TOP_FIRST As Long = 14
Private Const TOP_LAST As Long = 23
Private Const MAX_ROWS As Long = 20000

Public Type MarketState
    valuation As Date
    fx As Double
    limit As Double
    expiry(1 To 4) As Date
    spot(1 To 4) As Double
    b0(1 To 4, 1 To 4) As Double
    stock(1 To 4) As Double
    futNotional(1 To 4, 1 To 4) As Double
    netDelta(1 To 4) As Double
    netBiasPct(1 To 4) As Double
End Type

Public Type EvalResult
    pnl As Double
    loss As Double
    spot As Double
    borrow As Double
    inter As Double
    gross As Double
    net As Double
    bpv As Double
    worstDb As Double
End Type

Private gMarket As MarketState

' ---------------------------------------------------------------------------
'  Workbook builder
' ---------------------------------------------------------------------------
Public Sub BuildWorkbook(Optional ByVal skipRun As Boolean = False)
    Dim i As Long
    Dim errMsg As String
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error GoTo fail

    Set shReadMe = ThisWorkbook.Worksheets(1)
    shReadMe.Name = "ReadMe"
    For i = ThisWorkbook.Worksheets.Count To 2 Step -1
        ThisWorkbook.Worksheets(i).Delete
    Next i

    BuildReadMe
    Set shInputs = AddSheet("Inputs")
    BuildInputs
    Set shScen = AddSheet("Scenarios")
    BuildScenarios
    Set shDash = AddSheet("Dashboard")
    BuildDashboard
    EnsureDashboardEvent
    Set shLeg = AddSheet("LegDetail")
    BuildLegDetail
    Set shCurve = AddSheet("CurveData")
    BuildCurveData

    LoadDefaults
    CreateCharts
    If Not skipRun Then RunStress

    shDash.Activate
    ActiveWindow.DisplayGridlines = False
    Application.ScreenUpdating = True
    Exit Sub
fail:
    errMsg = Err.Description
    Application.ScreenUpdating = True
    Debug.Print "BuildWorkbook failed: " & errMsg
    On Error Resume Next
    ThisWorkbook.Worksheets(1).Range("A40").Value = "BUILD FAILED: " & errMsg
    ThisWorkbook.Worksheets(1).Range("A41").Value = "STEP: " & gStep
    ThisWorkbook.Worksheets(1).Range("A40").Font.Color = RGB(220, 38, 38)
    ThisWorkbook.Worksheets(1).Range("A41").Font.Color = RGB(220, 38, 38)
    On Error GoTo 0
    If Application.Visible Then MsgBox "Build failed: " & errMsg, vbCritical
End Sub

Private Function AddSheet(ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = nm
    Set AddSheet = ws
End Function

' ---------------------------------------------------------------------------
'  ReadMe sheet
' ---------------------------------------------------------------------------
Private Sub BuildReadMe()
    Dim ws As Worksheet
    Set ws = shReadMe
    ws.Cells.Clear
    ws.Columns("A:A").ColumnWidth = 118
    ws.Rows("1:1").RowHeight = 26

    ws.Range("A1").Value = "CSI Futures Stress Lab - Excel VBA dashboard"
    ws.Range("A1").Font.Size = 18
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Color = RGB(15, 23, 42)
    ws.Range("A2").Value = "A-share index futures - relative spot shocks - absolute & relative Borrow shocks - IR-BPV"
    ws.Range("A2").Font.Size = 11
    ws.Range("A2").Font.Color = RGB(71, 85, 105)
    ws.Range("A3").Value = "Version 1.0.0 | Windows Excel with macros (.xlsm) | analysis only, no orders"
    ws.Range("A3").Font.Size = 9
    ws.Range("A3").Font.Color = RGB(100, 116, 139)

    Dim lines1 As Variant, lines2 As Variant, lines3 As Variant
    lines1 = Array( _
        "", _
        "1. QUICK START", _
        "   Enable macros when Excel asks. Go to Inputs, edit valuation date, FX, limit, expiries, spots,", _
        "   Borrow, stock inventory and futures notional. Go to Dashboard, choose mode / preset / cross / severity, click Run stress.", _
        "", _
        "2. TABS", _
        "   Dashboard  - control panel, KPI cards, worst 10, selected scenario, P&L matrix, attribution, curves.", _
        "   Inputs     - market snapshot, stock inventory and 16 futures notionals; the only sheet you need to edit.", _
        "   Scenarios  - full evaluated scenario table, sorted by P&L ascending; click a Dashboard row to drill down.", _
        "   LegDetail  - 20 legs (4 stock + 16 futures), base/stress price, delta Borrow, MV, BPV, P&L.", _
        "   CurveData  - chart source data (base and stressed Borrow by index and tenor).", _
        "", _
        "3. THREE SHOCK LANGUAGES", _
        "   Relative Borrow : db = b0 * relative shock% * cross[i] * severity.", _
        "   Absolute Borrow : db = bp / 10000 * cross[i] * severity.", _
        "   Basis bp -> Borrow : q is spot-relative futures basis bp; db = -(q/10000) / tau.", _
        "   Manual : four spot returns and four per-index absolute Borrow bp, one scenario.", _
        "   Spot is always a relative return: S1 = S0 * (1 + s).  It is never an index point shock.", _
        "" _
    )
    lines2 = Array( _
        "4. FORMULAS", _
        "   tau = (expiry - valuation) / 365   (ACT/365, no negative DTE).", _
        "   F0 = S0 * (1 - b0*tau);  F1 = S0*(1+s) * (1 - (b0+db)*tau).", _
        "   Net delta USDm = stock inventory USDm + sum of futures notional USDm.", _
        "   Spot P&L USD = net delta USDm * spot return * 1,000,000.", _
        "   Borrow P&L USD = -futures notional USDm * tau * db * 1,000,000.", _
        "   BPV USD/bp = -futures notional USDm * tau / 10000 * 1,000,000.", _
        "   Total P&L = spot on net delta + borrow on futures notional.", _
        "   The lots table is a reference conversion only; it is not an input and is not used by the engine.", _
        "", _
        "5. WHAT IT DOES NOT DO", _
        "   It uses model prices, not the Python CLI's market-quote bridge; results can differ by quote basis.", _
        "   It does not include fees, margin, historical replay, reverse sizing, ADV or execution liquidity.", _
        "   It is not a live feed and it does not place, route or simulate orders.", _
        "   Default prices and Borrow are SYNTHETIC, not market observations.", _
        "", _
        "6. FILES", _
        "   excel/CSI_Futures_Stress_Dashboard.xlsm   this workbook", _
        "   excel/StressDashboard.bas                 VBA source (importable)", _
        "   excel/README.md                           English/Chinese guide" _
    )
    lines3 = Array( _
        "   dashboard/index.html                      standalone browser version", _
        "", _
        "7. VALIDATION", _
        "   Checks: zero shock, BPV sign, absolute +50bp, relative -10%, basis q/tau conversion,", _
        "   net delta = stock + futures notional, and spot P&L on net delta." _
    )

    WriteReadLines ws, 5, lines1
    WriteReadLines ws, 5 + UBound(lines1) + 1, lines2
    WriteReadLines ws, 5 + UBound(lines1) + 1 + UBound(lines2) + 1, lines3

    ws.Range("A4").Value = "Read this first / Start here"
    ws.Range("A4").Font.Bold = True
    ws.Range("A4").Font.Size = 12
    ws.Range("A4").Font.Color = RGB(13, 148, 136)
    ws.Tab.Color = RGB(15, 23, 42)
End Sub

Private Sub WriteReadLines(ByVal ws As Worksheet, ByVal startRow As Long, ByRef arr As Variant)
    Dim i As Long
    For i = 0 To UBound(arr)
        ws.Cells(startRow + i, 1).Value = arr(i)
        ws.Cells(startRow + i, 1).VerticalAlignment = xlTop
        ws.Cells(startRow + i, 1).WrapText = True
    Next i
End Sub

' ---------------------------------------------------------------------------
'  Inputs sheet
' ---------------------------------------------------------------------------
Private Sub BuildInputs()
    Dim ws As Worksheet
    Dim i As Long, j As Long, r As Long
    Set ws = shInputs
    ws.Cells.Clear
    ws.Columns("A:A").ColumnWidth = 24
    ws.Columns("B:B").ColumnWidth = 16
    ws.Columns("C:F").ColumnWidth = 14

    ws.Range("A1:F1").Merge
    ws.Range("A1").Value = "Market snapshot, stock inventory and futures notional"
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Color = vbWhite
    ws.Range("A1").Interior.Color = RGB(15, 23, 42)
    ws.Range("A1").HorizontalAlignment = xlLeft
    ws.Range("A1").IndentLevel = 1

    ws.Range("A3").Value = "Valuation date"
    ws.Range("A4").Value = "FX USD/CNY"
    ws.Range("A5").Value = "Stress limit (USD)"
    ws.Range("C3").Value = DateSerial(2026, 12, 4)
    ws.Range("C4").Value = 6.7
    ws.Range("C5").Value = 1000000
    ws.Range("C3").NumberFormat = "yyyy-mm-dd"
    ws.Range("C4").NumberFormat = "0.0000"
    ws.Range("C5").NumberFormatLocal = "[$-409]$#,##0"
    ws.Range("C3:C5").Interior.Color = RGB(254, 249, 195)
    ws.Range("C3:C5").Borders.LineStyle = xlContinuous
    ws.Range("C3:C5").Borders.Color = RGB(203, 213, 225)

    ws.Range("A7").Value = "Expiry / spot / Borrow"
    ws.Range("A7").Font.Bold = True
    ws.Range("A7").Font.Color = RGB(13, 148, 136)
    ws.Range("A8").Value = "Index"
    ws.Range("B8").Value = "M1"
    ws.Range("C8").Value = "M2"
    ws.Range("D8").Value = "Q1"
    ws.Range("E8").Value = "Q2"
    ws.Range("A9").Value = "Expiry"
    ws.Range("A10").Value = "Spot"
    ws.Range("A12").Value = "Borrow % (annualised)"
    ws.Range("A12").Font.Bold = True
    ws.Range("A12").Font.Color = RGB(13, 148, 136)
    ws.Range("A13").Value = "Index"
    ws.Range("B13").Value = "M1"
    ws.Range("C13").Value = "M2"
    ws.Range("D13").Value = "Q1"
    ws.Range("E13").Value = "Q2"
    ws.Range("A14").Value = "IH"
    ws.Range("A15").Value = "IF"
    ws.Range("A16").Value = "IC"
    ws.Range("A17").Value = "IM"

    ws.Range("A19").Value = "Stock inventory (USDm, long + / short -)"
    ws.Range("A19").Font.Bold = True
    ws.Range("A19").Font.Color = RGB(13, 148, 136)
    ws.Range("A20").Value = "Index"
    ws.Range("B20").Value = "Stock USDm"
    ws.Range("A21").Value = "IH"
    ws.Range("A22").Value = "IF"
    ws.Range("A23").Value = "IC"
    ws.Range("A24").Value = "IM"

    ws.Range("A26").Value = "Index futures notional (USDm, long + / short -)"
    ws.Range("A26").Font.Bold = True
    ws.Range("A26").Font.Color = RGB(13, 148, 136)
    ws.Range("A27").Value = "Index"
    ws.Range("B27").Value = "M1"
    ws.Range("C27").Value = "M2"
    ws.Range("D27").Value = "Q1"
    ws.Range("E27").Value = "Q2"
    ws.Range("F27").Value = "Total"
    ws.Range("A28").Value = "IH"
    ws.Range("A29").Value = "IF"
    ws.Range("A30").Value = "IC"
    ws.Range("A31").Value = "IM"

    ws.Range("A33").Value = "Net delta bias = stock inventory + futures notional (auto)"
    ws.Range("A33").Font.Bold = True
    ws.Range("A33").Font.Color = RGB(13, 148, 136)
    ws.Range("A34").Value = "Index"
    ws.Range("B34").Value = "Stock USDm"
    ws.Range("C34").Value = "Futures USDm"
    ws.Range("D34").Value = "Net USDm"
    ws.Range("E34").Value = "Net bias %"
    ws.Range("A35").Value = "IH"
    ws.Range("A36").Value = "IF"
    ws.Range("A37").Value = "IC"
    ws.Range("A38").Value = "IM"

    ws.Range("A40").Value = "Futures notional to lots (reference only, not an input)"
    ws.Range("A40").Font.Bold = True
    ws.Range("A40").Font.Color = RGB(13, 148, 136)
    ws.Range("A41").Value = "Index"
    ws.Range("B41").Value = "Tenor"
    ws.Range("C41").Value = "Base F"
    ws.Range("D41").Value = "Multiplier"
    ws.Range("E41").Value = "Exact lots"
    ws.Range("F41").Value = "Rounded lots"

    ws.Range("A59").Value = "Manual shock (only Mode = Manual)"
    ws.Range("A59").Font.Bold = True
    ws.Range("A59").Font.Color = RGB(13, 148, 136)
    ws.Range("A60").Value = "Spot return %"
    ws.Range("A61").Value = "Borrow delta bp"
    ws.Range("B60:E61").Value = 0

    ws.Range("A63").Value = "Status"
    ws.Range("A63").Font.Bold = True
    ws.Range("B63").Value = "Ready."
    ws.Range("B63").Font.Color = RGB(71, 85, 105)

    Dim rng As Range
    Set rng = ws.Range("A8:E8")
    FormatHeader rng
    ws.Range("A9:A10").Interior.Color = RGB(241, 245, 249)
    ws.Range("A9:A10").Font.Color = RGB(71, 85, 105)
    ws.Range("A9:A10").Font.Bold = True
    ws.Range("A9:A10").Borders.LineStyle = xlContinuous
    ws.Range("A9:A10").Borders.Color = RGB(203, 213, 225)
    Set rng = ws.Range("A13:E13")
    FormatHeader rng
    Set rng = ws.Range("A20:B20")
    FormatHeader rng
    Set rng = ws.Range("A27:F27")
    FormatHeader rng
    Set rng = ws.Range("A34:E34")
    FormatHeader rng
    Set rng = ws.Range("A41:F41")
    FormatHeader rng

    ws.Range("B9:E9").NumberFormat = "yyyy-mm-dd"
    ws.Range("B10:E10").NumberFormat = "#,##0.00"
    ws.Range("B14:E17").NumberFormat = "0.0000"
    ws.Range("B21:B24").NumberFormat = "#,##0.00;[Red]-#,##0.00"
    ws.Range("B28:F31").NumberFormat = "#,##0.00;[Red]-#,##0.00"
    ws.Range("B35:E38").NumberFormat = "#,##0.00;[Red]-#,##0.00"
    ws.Range("E35:E38").NumberFormat = "0.00%;[Red]-0.00%"
    ws.Range("C42:F57").NumberFormat = "#,##0.00"
    ws.Range("B60:E61").NumberFormat = "0.00"

    ws.Range("B9:E10").Interior.Color = RGB(254, 249, 195)
    ws.Range("B14:E17").Interior.Color = RGB(254, 249, 195)
    ws.Range("B21:B24").Interior.Color = RGB(254, 249, 195)
    ws.Range("B28:E31").Interior.Color = RGB(254, 249, 195)
    ws.Range("B60:E61").Interior.Color = RGB(254, 249, 195)
    ws.Range("B9:E10").Borders.LineStyle = xlContinuous
    ws.Range("B14:E17").Borders.LineStyle = xlContinuous
    ws.Range("B21:B24").Borders.LineStyle = xlContinuous
    ws.Range("B28:F31").Borders.LineStyle = xlContinuous
    ws.Range("B35:E38").Borders.LineStyle = xlContinuous
    ws.Range("B60:E61").Borders.LineStyle = xlContinuous

    ' Auto formulas: futures total, net delta and net bias.
    For i = 1 To 4
        ws.Cells(27 + i, 6).Formula = "=SUM(B" & CStr(27 + i) & ":E" & CStr(27 + i) & ")"
        ws.Cells(34 + i, 2).Formula = "=B" & CStr(20 + i)
        ws.Cells(34 + i, 3).Formula = "=F" & CStr(27 + i)
        ws.Cells(34 + i, 4).Formula = "=B" & CStr(34 + i) & "+C" & CStr(34 + i)
        ws.Cells(34 + i, 5).Formula = "=IF(B" & CStr(34 + i) & "=0,0,D" & CStr(34 + i) & "/ABS(B" & CStr(34 + i) & "))"
    Next i

    ' Reference-only lots conversion table.
    r = 41
    For i = 1 To 4
        For j = 1 To 4
            r = r + 1
            ws.Cells(r, 1).Value = Choose(i, "IH", "IF", "IC", "IM")
            ws.Cells(r, 2).Value = Choose(j, "M1", "M2", "Q1", "Q2")
            ws.Cells(r, 3).Formula = "=" & ws.Cells(10, i + 1).Address(False, False) & _
                "*(1-" & ws.Cells(13 + i, j + 1).Address(False, False) & "/100*(" & _
                ws.Cells(9, j + 1).Address(False, False) & "-$C$3)/365)"
            ws.Cells(r, 4).Value = IIf(i <= 2, 300, 200)
            ws.Cells(r, 5).Formula = "=" & ws.Cells(27 + i, j + 1).Address(False, False) & _
                "*1000000/(" & CStr(IIf(i <= 2, 300, 200)) & "*C" & CStr(r) & ")"
            ws.Cells(r, 6).Formula = "=ROUND(E" & CStr(r) & ",0)"
        Next j
    Next i

    ws.Tab.Color = RGB(13, 148, 136)

    ws.Range("A65").Value = "Notes"
    ws.Range("A65").Font.Bold = True
    ws.Range("A66").Value = "Yellow cells are editable. Borrow is annualised %, decimal (4.0 = 4.0%)."
    ws.Range("A67").Value = "Stock inventory and futures notional are USD millions, signed (long + / short -)."
    ws.Range("A68").Value = "Net delta bias is automatic: stock inventory + futures notional for each index."
    ws.Range("A69").Value = "It is the spot-stress exposure: spot P&L = net delta x spot return."
    ws.Range("A70").Value = "Lots table is reference only; it is not used by the engine and is not an input."
    ws.Range("A71").Value = "Manual spot is a relative return; manual Borrow delta is parallel across tenors."
    ws.Range("A66:A71").Font.Size = 9
    ws.Range("A66:A71").Font.Color = RGB(100, 116, 139)
    ws.Range("A66:A71").WrapText = True
    For i = 66 To 71
        ws.Range("A" & CStr(i) & ":F" & CStr(i)).Merge
    Next i
End Sub

' ---------------------------------------------------------------------------
'  Scenarios sheet
' ---------------------------------------------------------------------------
Private Sub BuildScenarios()
    Dim ws As Worksheet
    Set ws = shScen
    ws.Cells.Clear
    ws.Rows("1:1").RowHeight = 34

    Dim h As Variant
    h = Array("Rank", "ScenarioID", "Mode", "SpotKey", "ShockKey", "CrossKey", "Severity", _
              "Spot_IH", "Spot_IF", "Spot_IC", "Spot_IM", _
              "Db_IH_M1", "Db_IH_M2", "Db_IH_Q1", "Db_IH_Q2", _
              "Db_IF_M1", "Db_IF_M2", "Db_IF_Q1", "Db_IF_Q2", _
              "Db_IC_M1", "Db_IC_M2", "Db_IC_Q1", "Db_IC_Q2", _
              "Db_IM_M1", "Db_IM_M2", "Db_IM_Q1", "Db_IM_Q2", _
              "PnL_USD", "Loss_USD", "Spot_USD", "Borrow_USD", "Inter_USD", _
              "BPV_USD", "Gross_USD", "WorstDbBp", "PnL_CNY", "Net_USD")
    Dim c As Long
    For c = 0 To UBound(h)
        ws.Cells(1, c + 1).Value = h(c)
    Next c

    With ws.Range("A1:AK1")
        .Font.Bold = True
        .Font.Size = 9
        .Font.Color = vbWhite
        .Interior.Color = RGB(15, 23, 42)
        .VerticalAlignment = xlCenter
        .WrapText = True
        .HorizontalAlignment = xlCenter
    End With

    ws.Columns("A:A").ColumnWidth = 6
    ws.Columns("B:B").ColumnWidth = 44
    ws.Columns("C:C").ColumnWidth = 10
    ws.Columns("D:F").ColumnWidth = 14
    ws.Columns("G:G").ColumnWidth = 8
    ws.Columns("H:AA").ColumnWidth = 8.5
    ws.Columns("AB:AK").ColumnWidth = 13

    ws.Range("A2:AK" & MAX_ROWS).NumberFormat = "0.00"
    ws.Range("AB:AK").NumberFormat = "#,##0.00;[Red]-#,##0.00"
    ws.Range("A2:A" & MAX_ROWS).NumberFormat = "0"
    ws.Range("G2:G" & MAX_ROWS).NumberFormat = "0.00"
    ws.Range("B2:B" & MAX_ROWS).NumberFormat = "@"
    ws.Range("A2:A" & MAX_ROWS).HorizontalAlignment = xlCenter

    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    ws.Range("A1:AK1").AutoFilter
    ws.Tab.Color = RGB(100, 116, 139)
End Sub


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


' ---------------------------------------------------------------------------
'  Engine
' ---------------------------------------------------------------------------
Public Sub RunStress()
    Dim m As MarketState
    On Error GoTo fail

    Trace "run start"
    SetSheets
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    gRendering = True

    ReadMarket m
    Trace "read market"
    Trace "before init"
    InitShapes
    Trace "after init"
    gRow = 1
    gSelectedRow = 2
    shScen.Range("A2:AK" & MAX_ROWS).ClearContents
    Trace "cleared"
    Trace "calling generate"
    GenerateScenarios m
    Trace "generated " & CStr(gRow - 1)
    gLastRow = gRow
    If gLastRow < 2 Then Err.Raise vbObjectError + 100, "RunStress", "No scenarios were generated."

    SortScenarios
    Trace "sorted"
    WriteRanks
    Trace "ranked"
    RenderDashboard m
    Trace "rendered"
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    gRendering = False
    Trace "run done"
    Exit Sub

fail:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    gRendering = False
    Trace "FAILED: " & Err.Description
    SetStatus "ERROR: " & Err.Description, False
    Debug.Print "RunStress failed: " & Err.Description
    If Application.Visible Then MsgBox "Stress run failed: " & Err.Description, vbCritical
End Sub

Private Sub Trace(ByVal msg As String)
    On Error Resume Next
    Dim f As Integer
    f = FreeFile
    Open ThisWorkbook.path & "\build_trace.txt" For Append As #f
    Print #f, Format$(Now, "hh:mm:ss") & " " & msg
    Close #f
    On Error GoTo 0
End Sub

Private Sub ReadMarket(ByRef m As MarketState)
    Dim i As Long, j As Long
    On Error GoTo bad

    Trace "read header"
    Trace "types " & TypeName(shInputs.Range("C3").Value) & "/" & TypeName(shInputs.Range("C4").Value) & "/" & TypeName(shInputs.Range("C5").Value)
    Trace "types2 " & TypeName(shInputs.Range("B21").Value) & "/" & TypeName(shInputs.Range("B28").Value) & "/" & TypeName(shInputs.Range("B9").Value)
    m.valuation = CDate(shInputs.Range("C3").Value)
    m.fx = CDbl(shInputs.Range("C4").Value)
    m.limit = CDbl(shInputs.Range("C5").Value)
    If m.fx <= 0 Then Err.Raise vbObjectError + 101, "Inputs", "FX must be positive."
    If m.limit < 0 Then Err.Raise vbObjectError + 101, "Inputs", "Stress limit cannot be negative."

    For j = 1 To N_TEN
        m.expiry(j) = CDate(shInputs.Cells(9, j + 1).Value)
        If m.expiry(j) <= m.valuation Then
            Err.Raise vbObjectError + 101, "Inputs", "Expiry " & TenName(j) & " must be after the valuation date."
        End If
    Next j

    For i = 1 To N_IDX
        Trace "read index " & CStr(i)
        m.spot(i) = CDbl(shInputs.Cells(10, i + 1).Value)
        If m.spot(i) <= 0 Then Err.Raise vbObjectError + 101, "Inputs", "Spot for " & IdxName(i) & " must be positive."
        Trace "spot ok " & CStr(i) & "=" & CStr(m.spot(i))
        m.stock(i) = CDbl(shInputs.Cells(20 + i, 2).Value)
        Trace "stock ok " & CStr(i) & "=" & CStr(m.stock(i))
        m.netDelta(i) = m.stock(i)
        For j = 1 To N_TEN
            Trace "b " & CStr(i) & "," & CStr(j)
            m.b0(i, j) = CDbl(shInputs.Cells(13 + i, j + 1).Value) / 100#
            Trace "fut " & CStr(i) & "," & CStr(j)
            m.futNotional(i, j) = CDbl(shInputs.Cells(27 + i, j + 1).Value)
            m.netDelta(i) = m.netDelta(i) + m.futNotional(i, j)
        Next j
        If Abs(m.stock(i)) > 0# Then
            m.netBiasPct(i) = m.netDelta(i) / Abs(m.stock(i))
        Else
            m.netBiasPct(i) = 0#
        End If
    Next i
    gMarket = m
    Exit Sub

bad:
    Err.Raise vbObjectError + 101, "Inputs", "Cannot read Inputs: " & Err.Description
End Sub

Private Sub SetSheets()
    On Error Resume Next
    Set shDash = ThisWorkbook.Worksheets("Dashboard")
    Set shInputs = ThisWorkbook.Worksheets("Inputs")
    Set shScen = ThisWorkbook.Worksheets("Scenarios")
    Set shLeg = ThisWorkbook.Worksheets("LegDetail")
    Set shCurve = ThisWorkbook.Worksheets("CurveData")
    Set shReadMe = ThisWorkbook.Worksheets("ReadMe")
    If gLastRow < 2 Then gLastRow = shScen.Cells(shScen.Rows.Count, 1).End(xlUp).Row
    On Error GoTo 0
End Sub

Private Function GetMode() As String
    Dim s As String
    s = UCase$(Trim$(CStr(shDash.Range("B5").Value)))
    Select Case s
        Case "RELATIVE": GetMode = "RELATIVE"
        Case "ABSOLUTE": GetMode = "ABSOLUTE"
        Case "BASIS": GetMode = "BASIS"
        Case "MANUAL": GetMode = "MANUAL"
        Case Else: Err.Raise vbObjectError + 102, "Dashboard", "Unknown mode: " & s
    End Select
End Function

Private Function GetPreset() As String
    GetPreset = UCase$(Trim$(CStr(shDash.Range("D5").Value)))
End Function

Private Function GetCross() As String
    GetCross = UCase$(Trim$(CStr(shDash.Range("F5").Value)))
End Function

Private Function GetSeverity() As Double
    Dim v As Double
    v = CDbl(shDash.Range("H5").Value)
    If v < 0.1 Or v > 10# Then Err.Raise vbObjectError + 102, "Dashboard", "Severity must be between 0.1 and 10."
    GetSeverity = v
End Function

Private Function IdxName(ByVal i As Long) As String
    Select Case i
        Case 1: IdxName = "IH"
        Case 2: IdxName = "IF"
        Case 3: IdxName = "IC"
        Case 4: IdxName = "IM"
    End Select
End Function

Private Function TenName(ByVal j As Long) As String
    Select Case j
        Case 1: TenName = "M1"
        Case 2: TenName = "M2"
        Case 3: TenName = "Q1"
        Case 4: TenName = "Q2"
    End Select
End Function

Private Function Mult(ByVal i As Long) As Double
    If i <= 2 Then
        Mult = 300#
    Else
        Mult = 200#
    End If
End Function

Private Function TauYears(ByRef m As MarketState, ByVal j As Long) As Double
    Dim d As Double
    d = m.expiry(j) - m.valuation
    If d <= 0 Then Err.Raise vbObjectError + 103, "Engine", "Non-positive DTE at " & TenName(j)
    TauYears = d / 365#
End Function

' ---------------------------------------------------------------------------
'  Scenario grids
' ---------------------------------------------------------------------------
Private Sub InitShapes()
End Sub

Private Function SpotShockPct(ByVal s As Long, ByVal i As Long) As Double
    Select Case s
        Case 1: SpotShockPct = 0#
        Case 2: SpotShockPct = 10#
        Case 3: SpotShockPct = -10#
        Case 4
            Select Case i
                Case 1: SpotShockPct = 3#
                Case 2: SpotShockPct = 5#
                Case 3: SpotShockPct = 10#
                Case 4: SpotShockPct = 15#
            End Select
        Case 5
            Select Case i
                Case 1: SpotShockPct = -3#
                Case 2: SpotShockPct = -5#
                Case 3: SpotShockPct = -10#
                Case 4: SpotShockPct = -15#
            End Select
        Case 6
            Select Case i
                Case 1: SpotShockPct = 15#
                Case 2: SpotShockPct = 10#
                Case 3: SpotShockPct = 5#
                Case 4: SpotShockPct = 3#
            End Select
        Case 7
            Select Case i
                Case 1: SpotShockPct = -15#
                Case 2: SpotShockPct = -10#
                Case 3: SpotShockPct = -5#
                Case 4: SpotShockPct = -3#
            End Select
        Case 8
            Select Case i
                Case 1: SpotShockPct = -5#
                Case 2: SpotShockPct = -3#
                Case 3: SpotShockPct = 5#
                Case 4: SpotShockPct = 10#
            End Select
        Case 9
            Select Case i
                Case 1: SpotShockPct = 10#
                Case 2: SpotShockPct = 5#
                Case 3: SpotShockPct = -3#
                Case 4: SpotShockPct = -5#
            End Select
        Case 10
            Select Case i
                Case 1: SpotShockPct = -15#
                Case 2: SpotShockPct = -18#
                Case 3: SpotShockPct = -22#
                Case 4: SpotShockPct = -25#
            End Select
        Case 11
            Select Case i
                Case 1: SpotShockPct = 8#
                Case 2: SpotShockPct = 10#
                Case 3: SpotShockPct = 15#
                Case 4: SpotShockPct = 20#
            End Select
    End Select
End Function

Private Function SpotKey(ByVal s As Long) As String
    Select Case s
        Case 1: SpotKey = "neutral"
        Case 2: SpotKey = "parallel_up"
        Case 3: SpotKey = "parallel_down"
        Case 4: SpotKey = "small_up"
        Case 5: SpotKey = "small_down"
        Case 6: SpotKey = "large_up"
        Case 7: SpotKey = "large_down"
        Case 8: SpotKey = "rotation_small"
        Case 9: SpotKey = "rotation_large"
        Case 10: SpotKey = "crash"
        Case 11: SpotKey = "squeeze"
    End Select
End Function

Private Function CrossFactor(ByVal x As Long, ByVal i As Long) As Double
    Select Case x
        Case 1: CrossFactor = 1#
        Case 2
            Select Case i
                Case 1: CrossFactor = 0.5
                Case 2: CrossFactor = 0.75
                Case 3: CrossFactor = 1.25
                Case 4: CrossFactor = 1.5
            End Select
        Case 3
            Select Case i
                Case 1: CrossFactor = 1.5
                Case 2: CrossFactor = 1.25
                Case 3: CrossFactor = 0.75
                Case 4: CrossFactor = 0.5
            End Select
        Case 4
            If i <= 2 Then CrossFactor = 1# Else CrossFactor = -1#
        Case 5
            If i = 4 Then CrossFactor = 1# Else CrossFactor = 0#
    End Select
End Function

Private Function CrossKey(ByVal x As Long) As String
    Select Case x
        Case 1: CrossKey = "same"
        Case 2: CrossKey = "small_amp"
        Case 3: CrossKey = "large_amp"
        Case 4: CrossKey = "divergence"
        Case 5: CrossKey = "im_only"
    End Select
End Function

Private Function RelShock(ByVal k As Long) As Double
    Select Case k
        Case 1: RelShock = -100#
        Case 2: RelShock = -75#
        Case 3: RelShock = -50#
        Case 4: RelShock = -25#
        Case 5: RelShock = -10#
        Case 6: RelShock = 10#
        Case 7: RelShock = 25#
        Case 8: RelShock = 50#
        Case 9: RelShock = 75#
        Case 10: RelShock = 100#
    End Select
End Function

Private Function RelShockKey(ByVal k As Long) As String
    RelShockKey = ShockLabel(RelShock(k))
End Function

Private Function AbsShock(ByVal k As Long) As Double
    Select Case k
        Case 1: AbsShock = 10#
        Case 2: AbsShock = -10#
        Case 3: AbsShock = 25#
        Case 4: AbsShock = -25#
        Case 5: AbsShock = 50#
        Case 6: AbsShock = -50#
        Case 7: AbsShock = 100#
        Case 8: AbsShock = -100#
        Case 9: AbsShock = 300#
        Case 10: AbsShock = -300#
        Case 11: AbsShock = 500#
        Case 12: AbsShock = -500#
        Case 13: AbsShock = 800#
        Case 14: AbsShock = -800#
    End Select
End Function

Private Function BasisShock(ByVal k As Long) As Double
    Select Case k
        Case 1: BasisShock = -400#
        Case 2: BasisShock = -300#
        Case 3: BasisShock = -200#
        Case 4: BasisShock = -100#
        Case 5: BasisShock = 100#
        Case 6: BasisShock = 200#
        Case 7: BasisShock = 300#
        Case 8: BasisShock = 400#
    End Select
End Function

Private Function ShockLabel(ByVal v As Double) As String
    If v > 0 Then
        ShockLabel = "p" & Format$(v, "0")
    ElseIf v < 0 Then
        ShockLabel = "m" & Format$(-v, "0")
    Else
        ShockLabel = "zero"
    End If
End Function

Private Function PresetAllows(ByVal preset As String, ByVal sKey As String, ByVal isZero As Boolean) As Boolean
    If preset = "ALL" Then
        PresetAllows = True
    ElseIf preset = "NO SHOCK" Then
        PresetAllows = isZero
    Else
        PresetAllows = (UCase$(preset) = UCase$(sKey))
    End If
End Function

' ---------------------------------------------------------------------------
'  Scenario generation
' ---------------------------------------------------------------------------
Private Sub GenerateScenarios(ByRef m As MarketState)
    Dim mode As String, preset As String, crossSel As String
    Dim sev As Double
    Dim s As Long, k As Long, x As Long, i As Long, j As Long
    Dim spotPct(1 To 4) As Double
    Dim dbBp(1 To 4, 1 To 4) As Double
    Dim x0 As Long, x1 As Long, nShock As Long
    Dim tau As Double
    Dim shockTag As String

    Trace "before controls"
    mode = GetMode()
    Trace "mode " & mode
    preset = GetPreset()
    Trace "preset " & preset
    crossSel = GetCross()
    Trace "cross " & crossSel
    sev = GetSeverity()
    Trace "severity " & CStr(sev)

    If mode = "MANUAL" Then
        For i = 1 To 4
            spotPct(i) = CDbl(shInputs.Cells(60, i + 1).Value)
            For j = 1 To 4
                dbBp(i, j) = CDbl(shInputs.Cells(61, i + 1).Value)
            Next j
        Next i
        EmitScenario m, "Manual", "manual", "manual", "manual", 1#, spotPct, dbBp, "manual:one"
        Exit Sub
    End If

    If crossSel = "ALL" Then
        x0 = 1: x1 = 5
    Else
        x0 = 0
        For x = 1 To 5
            If CrossKey(x) = LCase$(crossSel) Then x0 = x
        Next x
        If x0 = 0 Then Err.Raise vbObjectError + 104, "Dashboard", "Unknown cross shape: " & crossSel
        x1 = x0
    End If

    Select Case mode
        Case "RELATIVE": nShock = 10
        Case "ABSOLUTE": nShock = 14
        Case "BASIS": nShock = 8
    End Select

    For s = 1 To 11
        Trace "spot " & CStr(s)
        For i = 1 To 4
            spotPct(i) = SpotShockPct(s, i)
        Next i

        ' zero shock once per spot
        If PresetAllows(preset, SpotKey(s), True) Then
            For i = 1 To 4
                For j = 1 To 4
                    dbBp(i, j) = 0#
                Next j
            Next i
            EmitScenario m, mode, SpotKey(s), "zero", "same", 1#, spotPct, dbBp, _
                         LCase$(mode) & ":zero:" & SpotKey(s)
        End If

        For k = 1 To nShock
            If PresetAllows(preset, SpotKey(s), False) Then
                Select Case mode
                    Case "RELATIVE": shockTag = ShockLabel(RelShock(k))
                    Case "ABSOLUTE": shockTag = ShockLabel(AbsShock(k))
                    Case "BASIS": shockTag = "q" & ShockLabel(BasisShock(k))
                End Select
                For x = x0 To x1
                    For i = 1 To 4
                        For j = 1 To 4
                            tau = TauYears(m, j)
                            Select Case mode
                                Case "RELATIVE"
                                    dbBp(i, j) = m.b0(i, j) * RelShock(k) / 100# * CrossFactor(x, i) * sev * 10000#
                                Case "ABSOLUTE"
                                    dbBp(i, j) = AbsShock(k) / 10000# * CrossFactor(x, i) * sev * 10000#
                                Case "BASIS"
                                    dbBp(i, j) = -BasisShock(k) * CrossFactor(x, i) * sev / tau
                            End Select
                        Next j
                    Next i
                    EmitScenario m, mode, SpotKey(s), shockTag, CrossKey(x), sev, spotPct, dbBp, _
                                 LCase$(mode) & ":" & SpotKey(s) & ":" & shockTag & ":" & CrossKey(x)
                Next x
            End If
        Next k
    Next s
End Sub

Private Sub EmitScenario(ByRef m As MarketState, ByVal mode As String, ByVal sKey As String, _
                         ByVal shockKey As String, ByVal xKey As String, ByVal sev As Double, _
                         ByRef spotPct() As Double, ByRef dbBp() As Double, ByVal id As String)
    Dim r As EvalResult
    Dim i As Long, j As Long
    r = EvaluateScenario(m, spotPct, dbBp)

    gRow = gRow + 1
    If gRow > MAX_ROWS Then Err.Raise vbObjectError + 105, "Scenarios", "Scenario table overflow."
    With shScen
        .Cells(gRow, 1).Value = 0
        .Cells(gRow, 2).Value = id
        .Cells(gRow, 3).Value = mode
        .Cells(gRow, 4).Value = sKey
        .Cells(gRow, 5).Value = shockKey
        .Cells(gRow, 6).Value = xKey
        .Cells(gRow, 7).Value = sev
        For i = 1 To 4
            .Cells(gRow, 7 + i).Value = spotPct(i)
        Next i
        For i = 1 To 4
            For j = 1 To 4
                .Cells(gRow, 11 + (i - 1) * 4 + j).Value = dbBp(i, j)
            Next j
        Next i
        .Cells(gRow, 28).Value = r.pnl
        .Cells(gRow, 29).Value = r.loss
        .Cells(gRow, 30).Value = r.spot
        .Cells(gRow, 31).Value = r.borrow
        .Cells(gRow, 32).Value = r.inter
        .Cells(gRow, 33).Value = r.bpv
        .Cells(gRow, 34).Value = r.gross
        .Cells(gRow, 35).Value = r.worstDb
        .Cells(gRow, 36).Value = r.pnl * m.fx
        .Cells(gRow, 37).Value = r.net
    End With
End Sub

Private Function EvaluateScenario(ByRef m As MarketState, ByRef spotPct() As Double, ByRef dbBp() As Double) As EvalResult
    Dim r As EvalResult
    Dim i As Long, j As Long
    Dim tau As Double, s As Double, db As Double
    Dim nf As Double, p As Double, spotLeg As Double

    For i = 1 To 4
        s = spotPct(i) / 100#
        spotLeg = m.netDelta(i) * 1000000# * s
        r.spot = r.spot + spotLeg
        r.pnl = r.pnl + spotLeg
        r.gross = r.gross + Abs(m.stock(i)) * 1000000#
        r.net = r.net + m.stock(i) * 1000000#

        For j = 1 To 4
            tau = TauYears(m, j)
            db = dbBp(i, j) / 10000#
            nf = m.futNotional(i, j) * 1000000#

            p = -nf * tau * db
            r.pnl = r.pnl + p
            r.borrow = r.borrow - nf * tau * db
            r.bpv = r.bpv - nf / 10000# * tau
            r.gross = r.gross + Abs(nf)
            r.net = r.net + nf

            If Abs(dbBp(i, j)) > Abs(r.worstDb) Then r.worstDb = dbBp(i, j)
        Next j
    Next i
    r.inter = 0#
    r.loss = -r.pnl
    If r.loss < 0 Then r.loss = 0#
    EvaluateScenario = r
End Function

' ---------------------------------------------------------------------------
'  Sort and rank
' ---------------------------------------------------------------------------
Private Sub SortScenarios()
    If gLastRow < 3 Then Exit Sub
    With shScen.Sort
        .SortFields.Clear
        .SortFields.Add Key:=shScen.Range("AB2:AB" & gLastRow), Order:=xlAscending
        .SetRange shScen.Range("A1:AK" & gLastRow)
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .Apply
    End With
End Sub

Private Sub WriteRanks()
    Dim r As Long
    For r = 2 To gLastRow
        shScen.Cells(r, 1).Value = r - 1
    Next r
End Sub

' ---------------------------------------------------------------------------
'  Dashboard rendering
' ---------------------------------------------------------------------------
Private Sub RenderDashboard(ByRef m As MarketState)
    Dim r As Long, src As Long
    Dim pnl As Double, loss As Double, gross As Double

    shDash.Range("A14:G23").ClearContents
    For r = 1 To 10
        src = r + 1
        If src <= gLastRow Then
            pnl = CDbl(shScen.Cells(src, 28).Value)
            loss = CDbl(shScen.Cells(src, 29).Value)
            gross = CDbl(shScen.Cells(src, 34).Value)
            shDash.Cells(13 + r, 1).Value = r
            shDash.Cells(13 + r, 2).Value = shScen.Cells(src, 2).Value
            shDash.Cells(13 + r, 3).Value = pnl
            shDash.Cells(13 + r, 4).Value = loss
            If gross <> 0 Then shDash.Cells(13 + r, 5).Value = pnl / gross Else shDash.Cells(13 + r, 5).Value = 0
            shDash.Cells(13 + r, 6).Value = shScen.Cells(src, 33).Value
            shDash.Cells(13 + r, 7).Value = shScen.Cells(src, 35).Value
            If pnl < 0 Then
                shDash.Cells(13 + r, 3).Font.Color = RGB(220, 38, 38)
            Else
                shDash.Cells(13 + r, 3).Font.Color = RGB(15, 23, 42)
            End If
        End If
    Next r

    If gSelectedRow < 2 Or gSelectedRow > gLastRow Then gSelectedRow = 2

    ' KPI cards use the worst row and the current net delta exposure.
    Dim nd As Double, st As Double, fn As Double
    Dim jj As Long
    For r = 1 To N_IDX
        nd = nd + m.netDelta(r) * 1000000#
        st = st + Abs(m.stock(r)) * 1000000#
        For jj = 1 To N_TEN
            fn = fn + m.futNotional(r, jj) * 1000000#
        Next jj
    Next r

    shDash.Range("A9").Value = shScen.Cells(2, 34).Value
    shDash.Range("C9").Value = fn
    shDash.Range("E9").Value = shScen.Cells(2, 29).Value
    If m.limit > 0 Then shDash.Range("G9").Value = CDbl(shScen.Cells(2, 29).Value) / m.limit Else shDash.Range("G9").Value = 0
    shDash.Range("I9").Value = nd
    If st > 0# Then shDash.Range("K9").Value = nd / st Else shDash.Range("K9").Value = 0#
    shDash.Range("M9").Value = shScen.Cells(2, 33).Value

    shDash.Range("A9").NumberFormatLocal = "[$-409]$#,##0"
    shDash.Range("C9").NumberFormatLocal = "[$-409]$#,##0"
    shDash.Range("E9").NumberFormatLocal = "[$-409]$#,##0"
    shDash.Range("G9").NumberFormat = "0.0%"
    shDash.Range("I9").NumberFormatLocal = "[$-409]$#,##0"
    shDash.Range("K9").NumberFormat = "0.0%"
    shDash.Range("M9").NumberFormatLocal = "[$-409]$#,##0"

    RenderSelected m
    RenderMatrix m
    RenderCurves m

    SetStatus "Evaluated " & Format$(gLastRow - 1, "#,##0") & " scenarios | mode " & GetMode() & " | severity x" & Format$(GetSeverity(), "0.0"), True
End Sub

Private Sub RenderSelected(ByRef m As MarketState)
    Dim rowNo As Long
    Dim pnl As Double, spot As Double, borrow As Double, inter As Double, gross As Double, bpv As Double
    rowNo = gSelectedRow

    pnl = CDbl(shScen.Cells(rowNo, 28).Value)
    spot = CDbl(shScen.Cells(rowNo, 30).Value)
    borrow = CDbl(shScen.Cells(rowNo, 31).Value)
    inter = CDbl(shScen.Cells(rowNo, 32).Value)
    gross = CDbl(shScen.Cells(rowNo, 34).Value)
    bpv = CDbl(shScen.Cells(rowNo, 33).Value)

    shDash.Range("I13").Value = shScen.Cells(rowNo, 2).Value
    shDash.Range("J14").Value = pnl
    shDash.Range("M14").Value = shScen.Cells(rowNo, 29).Value
    shDash.Range("J15").Value = bpv
    shDash.Range("M15").Value = spot
    shDash.Range("J16").Value = borrow
    shDash.Range("M16").Value = inter
    shDash.Range("J17").Value = pnl - spot - borrow - inter
    ' BPV x dB is leg-weighted; because P&L is linear in dB it equals the Borrow P&L.
    shDash.Range("M17").Value = borrow
    shDash.Range("J18").Value = shScen.Cells(rowNo, 35).Value
    shDash.Range("M18").Value = shScen.Cells(rowNo, 7).Value

    shDash.Range("J14,M14,J15,M15,J16,M16,J17,M17").NumberFormatLocal = "[$-409]$#,##0"
    shDash.Range("J18").NumberFormat = "0"
    shDash.Range("M18").NumberFormat = "0.00"

    ' Attribution
    shDash.Range("I27").Value = spot
    shDash.Range("I28").Value = borrow
    shDash.Range("I29").Value = inter
    shDash.Range("I30").Value = pnl - spot - borrow - inter
    shDash.Range("I31").Value = pnl
    If gross <> 0 Then
        shDash.Range("J27").Value = spot / Abs(gross)
        shDash.Range("J28").Value = borrow / Abs(gross)
        shDash.Range("J29").Value = inter / Abs(gross)
        shDash.Range("J30").Value = (pnl - spot - borrow - inter) / Abs(gross)
        shDash.Range("J31").Value = pnl / Abs(gross)
    Else
        shDash.Range("J27:J31").Value = 0
    End If
    shDash.Range("I27:I31").NumberFormatLocal = "[$-409]$#,##0"
    shDash.Range("J27:J31").NumberFormat = "0.00%"

    RenderLegs m
End Sub

Private Sub RenderLegs(ByRef m As MarketState)
    Dim i As Long, j As Long, r As Long
    Dim spotPct(1 To 4) As Double
    Dim dbBp(1 To 4, 1 To 4) As Double
    Dim s As Double, tau As Double
    Dim b0 As Double, db As Double, f0 As Double, f1 As Double
    Dim nf As Double, lots As Double, bpv As Double
    Dim p As Double, ps As Double, pb As Double
    Dim totP As Double, totS As Double, totB As Double

    ReadRow gSelectedRow, spotPct, dbBp
    shLeg.Range("A3").Value = "Scenario: " & shScen.Cells(gSelectedRow, 2).Value
    shLeg.Range("A4").Value = "Spot uses net delta; Borrow uses futures notional. Negative P&L is red."
    shLeg.Range("A6:L25").ClearContents
    r = 5

    ' Stock inventory rows
    For i = 1 To 4
        r = r + 1
        s = spotPct(i) / 100#
        ps = m.stock(i) * 1000000# * s
        shLeg.Cells(r, 1).Value = IdxName(i)
        shLeg.Cells(r, 2).Value = "Stock"
        shLeg.Cells(r, 3).Value = 0
        shLeg.Cells(r, 4).Value = m.spot(i)
        shLeg.Cells(r, 5).Value = m.spot(i) * (1# + s)
        shLeg.Cells(r, 6).Value = 0
        shLeg.Cells(r, 7).Value = m.stock(i)
        shLeg.Cells(r, 8).Value = 0
        shLeg.Cells(r, 9).Value = ps
        shLeg.Cells(r, 10).Value = ps
        shLeg.Cells(r, 11).Value = 0
        shLeg.Cells(r, 12).Value = 0
        If ps < 0 Then shLeg.Cells(r, 9).Font.Color = RGB(220, 38, 38)
        totP = totP + ps
        totS = totS + ps
    Next i

    ' Futures rows
    For i = 1 To 4
        s = spotPct(i) / 100#
        For j = 1 To 4
            r = r + 1
            tau = TauYears(m, j)
            b0 = m.b0(i, j)
            db = dbBp(i, j) / 10000#
            f0 = m.spot(i) * (1# - b0 * tau)
            f1 = m.spot(i) * (1# + s) * (1# - (b0 + db) * tau)
            nf = m.futNotional(i, j)
            lots = nf * 1000000# / (Mult(i) * f0)
            bpv = -nf * 1000000# / 10000# * tau
            p = nf * 1000000# * (s - tau * db)
            ps = nf * 1000000# * s
            pb = -nf * 1000000# * tau * db

            shLeg.Cells(r, 1).Value = IdxName(i)
            shLeg.Cells(r, 2).Value = TenName(j)
            shLeg.Cells(r, 3).Value = lots
            shLeg.Cells(r, 4).Value = f0
            shLeg.Cells(r, 5).Value = f1
            shLeg.Cells(r, 6).Value = dbBp(i, j)
            shLeg.Cells(r, 7).Value = nf
            shLeg.Cells(r, 8).Value = bpv
            shLeg.Cells(r, 9).Value = p
            shLeg.Cells(r, 10).Value = ps
            shLeg.Cells(r, 11).Value = pb
            shLeg.Cells(r, 12).Value = 0
            If p < 0 Then shLeg.Cells(r, 9).Font.Color = RGB(220, 38, 38)

            totP = totP + p
            totS = totS + ps
            totB = totB + pb
        Next j
    Next i

    shLeg.Range("A27").Value = "Total"
    shLeg.Range("G27").Value = 0
    shLeg.Range("I27").Value = totP
    shLeg.Range("J27").Value = totS
    shLeg.Range("K27").Value = totB
    shLeg.Range("L27").Value = 0
    shLeg.Range("C6:C25").NumberFormat = "#,##0.0"
    shLeg.Range("D6:F25").NumberFormat = "0.00"
    shLeg.Range("G6:G25").NumberFormat = "#,##0.00;[Red]-#,##0.00"
    shLeg.Range("H6:I27").NumberFormatLocal = "[$-409]$#,##0"
    shLeg.Range("J6:L27").NumberFormatLocal = "[$-409]$#,##0"
End Sub

Private Sub RenderMatrix(ByRef m As MarketState)
    Dim i As Long, j As Long
    Dim spotPct(1 To 4) As Double
    Dim dbBp(1 To 4, 1 To 4) As Double
    Dim leg As Double, rowTot As Double, colTot(1 To 4) As Double, grand As Double, stockTotal As Double

    ReadRow gSelectedRow, spotPct, dbBp
    shDash.Range("B27:G31").ClearContents
    For i = 1 To 4
        rowTot = 0#
        For j = 1 To 4
            leg = LegPnl(m, i, j, spotPct, dbBp)
            shDash.Cells(26 + i, 1 + j).Value = leg
            rowTot = rowTot + leg
            colTot(j) = colTot(j) + leg
            grand = grand + leg
        Next j
        Dim stk As Double
        stk = m.stock(i) * 1000000# * spotPct(i) / 100#
        shDash.Cells(26 + i, 6).Value = stk
        shDash.Cells(26 + i, 7).Value = rowTot + stk
        stockTotal = stockTotal + stk
        grand = grand + stk
    Next i
    For j = 1 To 4
        shDash.Cells(31, 1 + j).Value = colTot(j)
    Next j
    shDash.Cells(31, 6).Value = stockTotal
    shDash.Cells(31, 7).Value = grand
    shDash.Range("B27:G31").NumberFormatLocal = "[$-409]$#,##0"
End Sub

Private Function LegPnl(ByRef m As MarketState, ByVal i As Long, ByVal j As Long, _
                        ByRef spotPct() As Double, ByRef dbBp() As Double) As Double
    Dim tau As Double, db As Double
    tau = TauYears(m, j)
    db = dbBp(i, j) / 10000#
    LegPnl = m.futNotional(i, j) * 1000000# * (spotPct(i) / 100# - tau * db)
End Function

Private Sub RenderCurves(ByRef m As MarketState)
    Dim i As Long, j As Long
    Dim spotPct(1 To 4) As Double
    Dim dbBp(1 To 4, 1 To 4) As Double
    ReadRow gSelectedRow, spotPct, dbBp
    For j = 1 To 4
        shCurve.Cells(j + 1, 1).Value = TenName(j)
        shCurve.Cells(j + 1, 2).Value = TauYears(m, j) * 365#
        For i = 1 To 4
            shCurve.Cells(j + 1, 3 + (i - 1) * 2).Value = m.b0(i, j) * 100#
            shCurve.Cells(j + 1, 4 + (i - 1) * 2).Value = (m.b0(i, j) + dbBp(i, j) / 10000#) * 100#
        Next i
    Next j
End Sub

Private Sub ReadRow(ByVal rowNo As Long, ByRef spotPct() As Double, ByRef dbBp() As Double)
    Dim i As Long, j As Long
    For i = 1 To 4
        spotPct(i) = CDbl(shScen.Cells(rowNo, 7 + i).Value)
        For j = 1 To 4
            dbBp(i, j) = CDbl(shScen.Cells(rowNo, 11 + (i - 1) * 4 + j).Value)
        Next j
    Next i
End Sub

' ---------------------------------------------------------------------------
'  Interaction, export, status
' ---------------------------------------------------------------------------
Public Sub ShowWorstRow()
    Dim r As Long
    SetSheets
    ReadMarket gMarket
    On Error GoTo fail
    r = ActiveCell.Row
    If r < 14 Or r > 23 Then Exit Sub
    If r - 13 > gLastRow - 1 Then Exit Sub
    gSelectedRow = r - 12
    RenderSelected gMarket
    RenderMatrix gMarket
    RenderCurves gMarket
    SetStatus "Selected rank " & Format$(r - 13, "0") & ": " & shDash.Cells(r, 2).Value, True
    Exit Sub
fail:
    SetStatus "ShowWorstRow failed: " & Err.Description, False
End Sub

Public Sub ExportScenarios()
    Dim wb As Workbook, path As String
    SetSheets
    On Error GoTo fail
    If gLastRow < 2 Then
        SetStatus "Run a stress test before exporting.", False
        Exit Sub
    End If
    path = ThisWorkbook.path
    If Len(path) = 0 Then path = Environ$("USERPROFILE") & "\Desktop"
    path = path & "\scenarios_export.csv"

    Set wb = Workbooks.Add
    shScen.Range("A1:AK" & gLastRow).Copy wb.Worksheets(1).Range("A1")
    Application.DisplayAlerts = False
    wb.SaveAs Filename:=path, FileFormat:=xlCSV
    wb.Close SaveChanges:=False
    Application.DisplayAlerts = True
    SetStatus "Exported " & Format$(gLastRow - 1, "#,##0") & " scenarios to " & path, True
    Exit Sub
fail:
    Application.DisplayAlerts = True
    SetStatus "Export failed: " & Err.Description, False
End Sub

Public Sub SetStatus(ByVal msg As String, ByVal ok As Boolean)
    On Error Resume Next
    shInputs.Range("B63").Value = msg
    shDash.Range("A3").Value = msg
    If ok Then
        shInputs.Range("B63").Font.Color = RGB(13, 148, 136)
        shDash.Range("A3").Font.Color = RGB(13, 148, 136)
    Else
        shInputs.Range("B63").Font.Color = RGB(220, 38, 38)
        shDash.Range("A3").Font.Color = RGB(220, 38, 38)
    End If
    On Error GoTo 0
End Sub

Private Sub EnsureDashboardEvent()
    On Error Resume Next
    Dim cm As Object
    Set cm = ThisWorkbook.VBProject.VBComponents(shDash.CodeName).CodeModule
    cm.DeleteLines 1, cm.CountOfLines
    cm.AddFromString "Private Sub Worksheet_SelectionChange(ByVal Target As Range)" & vbCrLf & _
                     "    If Target.Cells.Count > 1 Then Exit Sub" & vbCrLf & _
                     "    If Target.Row >= 14 And Target.Row <= 23 Then" & vbCrLf & _
                     "        modStress.ShowWorstRow" & vbCrLf & _
                     "    End If" & vbCrLf & _
                     "End Sub"
    On Error GoTo 0
End Sub












