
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











