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
    qty(1 To 4, 1 To 4) As Double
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
        "   Borrow and lot positions. Go to Dashboard, choose mode / preset / cross / severity, click Run stress.", _
        "", _
        "2. TABS", _
        "   Dashboard  - control panel, KPI cards, worst 10, selected scenario, P&L matrix, attribution, curves.", _
        "   Inputs     - market snapshot and 16 signed lot positions; the only sheet you need to edit.", _
        "   Scenarios  - full evaluated scenario table, sorted by P&L ascending; click a Dashboard row to drill down.", _
        "   LegDetail  - 16 legs of the selected scenario, base/stress price, delta Borrow, MV, BPV, P&L.", _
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
        "   P&L USD = lots * multiplier * (F1 - F0) / FX.", _
        "   MV USD  = lots * multiplier * F0 / FX;  BPV = -signed MV / 10000 * tau.", _
        "   Spot factor = qty*mult*(S1-S0)*(1-b0*tau)/FX.", _
        "   Borrow factor = qty*mult*(-S0*tau*db)/FX.", _
        "   Interaction = qty*mult*(-(S1-S0)*tau*db)/FX.", _
        "   Spot + Borrow + Interaction + residual = total P&L.  Full revaluation is authoritative.", _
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
        "   The VBA engine mirrors the HTML model tests: zero shock, BPV sign, absolute +50bp, relative -10%,", _
        "   basis q/tau conversion, relative spot, full-revaluation reconciliation and ranking." _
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
    Set ws = shInputs
    ws.Cells.Clear
    ws.Columns("A:A").ColumnWidth = 24
    ws.Columns("B:E").ColumnWidth = 14
    ws.Columns("F:F").ColumnWidth = 3

    ws.Range("A1:F1").Merge
    ws.Range("A1").Value = "Market snapshot and positions"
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
    ws.Range("C5").NumberFormat = "$#,##0"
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

    ws.Range("A19").Value = "Positions (lots, long + / short -)"
    ws.Range("A19").Font.Bold = True
    ws.Range("A19").Font.Color = RGB(13, 148, 136)
    ws.Range("A20").Value = "Index"
    ws.Range("B20").Value = "M1"
    ws.Range("C20").Value = "M2"
    ws.Range("D20").Value = "Q1"
    ws.Range("E20").Value = "Q2"
    ws.Range("A21").Value = "IH"
    ws.Range("A22").Value = "IF"
    ws.Range("A23").Value = "IC"
    ws.Range("A24").Value = "IM"

    ws.Range("A26").Value = "Manual shock (only Mode = Manual)"
    ws.Range("A26").Font.Bold = True
    ws.Range("A26").Font.Color = RGB(13, 148, 136)
    ws.Range("A27").Value = "Spot return %"
    ws.Range("A28").Value = "Borrow delta bp"
    ws.Range("B27").Value = 0
    ws.Range("C27").Value = 0
    ws.Range("D27").Value = 0
    ws.Range("E27").Value = 0
    ws.Range("B28").Value = 0
    ws.Range("C28").Value = 0
    ws.Range("D28").Value = 0
    ws.Range("E28").Value = 0

    ws.Range("A30").Value = "Status"
    ws.Range("A30").Font.Bold = True
    ws.Range("B30").Value = "Ready."
    ws.Range("B30").Font.Color = RGB(71, 85, 105)

    Dim rng As Range
    Set rng = ws.Range("A8:E10")
    FormatHeader rng
    Set rng = ws.Range("A13:E13")
    FormatHeader rng
    Set rng = ws.Range("A20:E20")
    FormatHeader rng

    ws.Range("B9:E9").NumberFormat = "yyyy-mm-dd"
    ws.Range("B10:E10").NumberFormat = "#,##0.00"
    ws.Range("B14:E17").NumberFormat = "0.0000"
    ws.Range("B21:E24").NumberFormat = "0"
    ws.Range("B27:E28").NumberFormat = "0.00"
    ws.Range("B9:E10").Interior.Color = RGB(254, 249, 195)
    ws.Range("B14:E17").Interior.Color = RGB(254, 249, 195)
    ws.Range("B21:E24").Interior.Color = RGB(254, 249, 195)
    ws.Range("B27:E28").Interior.Color = RGB(254, 249, 195)
    ws.Range("B9:E10").Borders.LineStyle = xlContinuous
    ws.Range("B14:E17").Borders.LineStyle = xlContinuous
    ws.Range("B21:E24").Borders.LineStyle = xlContinuous
    ws.Range("B27:E28").Borders.LineStyle = xlContinuous
    ws.Tab.Color = RGB(13, 148, 136)

    ws.Range("A32").Value = "Notes"
    ws.Range("A32").Font.Bold = True
    ws.Range("A33").Value = "Yellow cells are editable. Borrow is annualised %, decimal (4.0 = 4.0%)."
    ws.Range("A34").Value = "DTE uses ACT/365; an expiry on or before the valuation date is rejected."
    ws.Range("A35").Value = "Positions are lots, not notional. Multipliers: IH/IF 300, IC/IM 200 CNY/point."
    ws.Range("A36").Value = "Manual spot is a relative return; manual Borrow delta is parallel across tenors."
    ws.Range("A33:A36").Font.Size = 9
    ws.Range("A33:A36").Font.Color = RGB(100, 116, 139)
    ws.Range("A33:A36").WrapText = True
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
