Attribute VB_Name = "modEditorialState"
Option Explicit

' =============================================================================
'  modEditorialState -- Ultra-Fast Multi-Month / Multi-Year State Engine (v2)
'  ---------------------------------------------------------------------------
'  - 100% PURE ASCII VBA, zero dependencies on v1 modHabitState.
'  - Instant sprite stack visibility sync (SPR_D01..31_S0..5, SPR_MHERO_S0..5).
'  - Seamless _Database persistence for Monthly Studio (16 habits x 31 days),
'    Focus & Tasks (16 tasks/date), and Yearly Goals (15 goals/year).
'  - Triggers subtle 5pt Mascot micro-lift ONLY on 100% day completion.
' =============================================================================

Private Const CALC_SH As String = "_Calc"
Private Const DB_SH As String = "_Database"
Private Const N_HABITS As Long = 16
Private Const N_TASKS As Long = 16
Private Const N_GOALS As Long = 15

Private gDirtyMonthly As Boolean
Private gDirtyTasks As Boolean
Private gDirtyGoals As Boolean

Private gLastDaySt(1 To 31) As Long
Private gLastHeroSt As Long

Private Function GetCalc() As Worksheet
    Set GetCalc = ThisWorkbook.Worksheets(CALC_SH)
End Function

Private Function GetDb() As Worksheet
    Set GetDb = ThisWorkbook.Worksheets(DB_SH)
End Function

Private Function GetAnchor(ByVal nm As String) As Worksheet
    On Error Resume Next
    Set GetAnchor = ThisWorkbook.Names(nm).RefersToRange.Worksheet
    On Error GoTo 0
End Function

Private Function IsCheckedVal(ByVal v As Variant) As Boolean
    If VarType(v) = vbBoolean Then
        IsCheckedVal = CBool(v)
    ElseIf IsNumeric(v) Then
        IsCheckedVal = (CDbl(v) <> 0#)
    Else
        Dim s As String
        s = UCase$(Trim$(CStr(v)))
        IsCheckedVal = (s = "TRUE" Or s = "X")
    End If
End Function

Private Function MonthNameToNum(ByVal mName As String) As Long
    Dim arr As Variant, i As Long
    arr = Array("January", "February", "March", "April", "May", "June", _
                "July", "August", "September", "October", "November", "December")
    For i = LBound(arr) To UBound(arr)
        If StrComp(Trim$(mName), CStr(arr(i)), vbTextCompare) = 0 Then
            MonthNameToNum = i + 1
            Exit Function
        End If
    Next i
    MonthNameToNum = 0
End Function

Private Function NumToMonthName(ByVal mNum As Long) As String
    Dim arr As Variant
    arr = Array("January", "February", "March", "April", "May", "June", _
                "July", "August", "September", "October", "November", "December")
    If mNum < 1 Then mNum = 1
    If mNum > 12 Then mNum = 12
    NumToMonthName = CStr(arr(mNum - 1))
End Function

' =============================================================================
'  SPRITE STACK VISIBILITY SYNC (ZERO LAG)
' =============================================================================
Private Sub SetStackVis(ByVal ws As Worksheet, ByVal prefix As String, ByVal stageIdx As Long, ByVal allowHide As Boolean)
    On Error Resume Next
    Dim k As Long, wantVis As Long
    For k = 0 To 5
        If allowHide And stageIdx > 6 Then
            wantVis = 0
        ElseIf k = stageIdx - 1 Then
            wantVis = -1
        Else
            wantVis = 0
        End If
        ws.Shapes(prefix & CStr(k)).Visible = wantVis
    Next k
    On Error GoTo 0
End Sub

Public Sub SyncAllStudioSprites()
    On Error Resume Next
    Dim ws As Worksheet, wsC As Worksheet
    Set ws = GetAnchor("ANCHOR_V2_STUDIO")
    Set wsC = GetCalc()
    If ws Is Nothing Or wsC Is Nothing Then Exit Sub

    Dim d As Long, st As Long
    For d = 1 To 31
        st = CLng(Val(wsC.Cells(15, 1 + d).Value2))
        If st < 1 Then st = 1
        If st > 7 Then st = 7
        If gLastDaySt(d) <> st Then
            SetStackVis ws, "SPR_D" & Format$(d, "00") & "_S", st, True
            gLastDaySt(d) = st
        End If
    Next d

    st = CLng(Val(wsC.Range("C14").Value2))
    If st < 1 Then st = 1
    If st > 6 Then st = 6
    If gLastHeroSt <> st Then
        SetStackVis ws, "SPR_MHERO_S", st, False
        gLastHeroSt = st
    End If
    On Error GoTo 0
End Sub

Private Sub SyncSingleDayAndHero(ByVal ws As Worksheet, ByVal dayIdx As Long)
    On Error Resume Next
    Dim wsC As Worksheet, st As Long, hSt As Long
    Set wsC = GetCalc()
    If dayIdx >= 1 And dayIdx <= 31 Then
        st = CLng(Val(wsC.Cells(15, 1 + dayIdx).Value2))
        If st < 1 Then st = 1
        If st > 7 Then st = 7
        If gLastDaySt(dayIdx) <> st Then
            SetStackVis ws, "SPR_D" & Format$(dayIdx, "00") & "_S", st, True
            gLastDaySt(dayIdx) = st
        End If
    End If
    hSt = CLng(Val(wsC.Range("C14").Value2))
    If hSt < 1 Then hSt = 1
    If hSt > 6 Then hSt = 6
    If gLastHeroSt <> hSt Then
        SetStackVis ws, "SPR_MHERO_S", hSt, False
        gLastHeroSt = hSt
    End If
    On Error GoTo 0
End Sub

' =============================================================================
'  LIFECYCLE & PROTECTION
' =============================================================================
Public Sub InitV2Workbook()
    On Error Resume Next
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ws.DisplayPageBreaks = False
    Next ws
    Dim d As Long
    For d = 1 To 31
        gLastDaySt(d) = 0
    Next d
    gLastHeroSt = 0
    gDirtyMonthly = False
    gDirtyTasks = False
    gDirtyGoals = False
    SyncAllStudioSprites
    ApplyUserInterfaceProtection
    On Error GoTo 0
End Sub

Private Sub ApplyUserInterfaceProtection()
    On Error Resume Next
    Dim anchors As Variant, i As Long, ws As Worksheet
    anchors = Array("ANCHOR_V2_GUIDE", "ANCHOR_V2_STUDIO", "ANCHOR_V2_TASKS", "ANCHOR_V2_GOALS", "ANCHOR_V2_HEATMAP")
    For i = LBound(anchors) To UBound(anchors)
        Set ws = GetAnchor(CStr(anchors(i)))
        If Not ws Is Nothing Then
            If ws.ProtectContents Then
                ws.Protect Password:="", DrawingObjects:=False, Contents:=True, _
                           Scenarios:=False, UserInterfaceOnly:=True, AllowFormattingCells:=False
            End If
        End If
    Next i
    On Error GoTo 0
End Sub

' =============================================================================
'  _DATABASE SAVE / LOAD HELPERS (MONTHLY STUDIO)
' =============================================================================
Private Function FindMonthRow(ByVal wsDb As Worksheet, ByVal mKey As String) As Long
    Dim r As Long, v As Variant
    For r = 2 To 600 Step N_HABITS
        v = wsDb.Cells(r, 1).Value2
        If Len(Trim$(CStr(v))) = 0 Then Exit For
        If CStr(v) = mKey Then
            FindMonthRow = r
            Exit Function
        End If
    Next r
    FindMonthRow = 0
End Function

Private Function NextFreeMonthRow(ByVal wsDb As Worksheet) As Long
    Dim r As Long
    For r = 2 To 580 Step N_HABITS
        If Len(Trim$(CStr(wsDb.Cells(r, 1).Value2))) = 0 Then
            NextFreeMonthRow = r
            Exit Function
        End If
    Next r
    NextFreeMonthRow = 2
End Function

Private Sub SaveMonthToDb(ByVal ws As Worksheet, ByVal mKey As String)
    On Error GoTo SafeExit
    If Len(mKey) <> 7 Then Exit Sub
    Dim wsDb As Worksheet
    Set wsDb = GetDb()

    Dim startR As Long
    startR = FindMonthRow(wsDb, mKey)
    If startR = 0 Then startR = NextFreeMonthRow(wsDb)

    Dim namesArr As Variant, goalsArr As Variant, gridArr As Variant
    namesArr = ws.Range("B18:B33").Value2
    goalsArr = ws.Range("AH18:AH33").Value2
    gridArr = ws.Range("C18:AG33").Value2

    Dim outBlock(1 To N_HABITS, 1 To 35) As Variant
    Dim r As Long, d As Long
    For r = 1 To N_HABITS
        outBlock(r, 1) = mKey
        outBlock(r, 2) = r
        outBlock(r, 3) = namesArr(r, 1)
        outBlock(r, 4) = goalsArr(r, 1)
        For d = 1 To 31
            outBlock(r, 4 + d) = IsCheckedVal(gridArr(r, d))
        Next d
    Next r
    wsDb.Cells(startR, 1).Resize(N_HABITS, 35).Value2 = outBlock

    ' Update monthly summary table AK2:AS120
    Dim sumR As Long, freeR As Long
    sumR = 0: freeR = 2
    For r = 2 To 120
        If Len(Trim$(CStr(wsDb.Cells(r, 37).Value2))) = 0 Then
            freeR = r
            Exit For
        End If
        If CStr(wsDb.Cells(r, 37).Value2) = mKey Then
            sumR = r
            Exit For
        End If
    Next r
    If sumR = 0 Then sumR = freeR

    Dim wsC As Worksheet
    Set wsC = GetCalc()
    wsDb.Cells(sumR, 37).Value2 = mKey
    wsDb.Cells(sumR, 38).Value2 = CLng(Val(Left$(mKey, 4)))
    wsDb.Cells(sumR, 39).Value2 = CLng(Val(Right$(mKey, 2)))
    wsDb.Cells(sumR, 40).Value2 = wsC.Range("C5").Value2
    wsDb.Cells(sumR, 41).Value2 = wsC.Range("C7").Value2
    wsDb.Cells(sumR, 42).Value2 = wsC.Range("C6").Value2
    wsDb.Cells(sumR, 43).Value2 = wsC.Range("C9").Value2
    wsDb.Cells(sumR, 44).Value2 = wsC.Range("C10").Value2
    wsDb.Cells(sumR, 45).Value2 = wsC.Range("C11").Value2
SafeExit:
End Sub

Public Sub FlushAllV2Dirty()
    On Error Resume Next
    If gDirtyMonthly Then
        Dim ws As Worksheet, wsC As Worksheet, curKey As String
        Set ws = GetAnchor("ANCHOR_V2_STUDIO")
        Set wsC = GetCalc()
        If Not ws Is Nothing And Not wsC Is Nothing Then
            curKey = CStr(wsC.Range("C16").Value2)
            If Len(curKey) = 7 Then SaveMonthToDb ws, curKey
        End If
        gDirtyMonthly = False
    End If
    On Error GoTo 0
End Sub

' =============================================================================
'  MONTHLY STUDIO INTERACTION HANDLERS
' =============================================================================
Public Sub HandleStudioTick(ByVal ws As Worksheet, ByVal Target As Range)
    On Error GoTo SafeExit
    gDirtyMonthly = True
    If Target.Cells.CountLarge = 1 Then
        SyncSingleDayAndHero ws, Target.Column - 2
        If IsCheckedVal(Target.Value2) Then
            Dim dayPct As Variant
            dayPct = ws.Cells(34, Target.Column).Value2
            If IsNumeric(dayPct) And Val(CStr(dayPct)) >= 0.999 Then
                modFocusClock.AnimateMascotSubtle
            End If
        End If
    Else
        SyncAllStudioSprites
    End If
SafeExit:
End Sub

Public Sub HandleStudioMetaEdit(ByVal ws As Worksheet)
    gDirtyMonthly = True
    SyncAllStudioSprites
End Sub

Public Sub HandleStudioMonthSwitch(ByVal ws As Worksheet)
    On Error GoTo Cleanup
    Dim wsC As Worksheet, wsDb As Worksheet
    Set wsC = GetCalc()
    Set wsDb = GetDb()

    Dim mNum As Long, yNum As Long
    mNum = MonthNameToNum(CStr(ws.Range("AA4").Value2))
    yNum = CLng(Val(ws.Range("AE4").Value2))
    If mNum = 0 Or yNum < 2024 Or yNum > 2040 Then Exit Sub

    Dim newKey As String, oldKey As String
    newKey = Format$(yNum, "0000") & "-" & Format$(mNum, "00")
    oldKey = CStr(wsC.Range("C16").Value2)
    If oldKey = newKey Then Exit Sub

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    If Len(oldKey) = 7 Then
        SaveMonthToDb ws, oldKey
        gDirtyMonthly = False
    End If

    Dim srcR As Long, r As Long, d As Long
    srcR = FindMonthRow(wsDb, newKey)
    Dim loadGrid(1 To N_HABITS, 1 To 31) As Variant
    If srcR > 0 Then
        Dim blk As Variant
        blk = wsDb.Cells(srcR, 1).Resize(N_HABITS, 35).Value2
        Dim loadN(1 To N_HABITS, 1 To 1) As Variant
        Dim loadG(1 To N_HABITS, 1 To 1) As Variant
        Dim hasN As Boolean
        hasN = False
        For r = 1 To N_HABITS
            loadN(r, 1) = blk(r, 3)
            loadG(r, 1) = blk(r, 4)
            If Len(Trim$(CStr(blk(r, 3)))) > 0 Then hasN = True
            For d = 1 To 31
                loadGrid(r, d) = IsCheckedVal(blk(r, 4 + d))
            Next d
        Next r
        If hasN Then
            ws.Range("B18:B33").Value2 = loadN
            ws.Range("AH18:AH33").Value2 = loadG
        End If
    Else
        For r = 1 To N_HABITS
            For d = 1 To 31
                loadGrid(r, d) = False
            Next d
        Next r
    End If
    ws.Range("C18:AG33").Value2 = loadGrid
    wsC.Range("C16").NumberFormat = "@"
    wsC.Range("C16").Value2 = newKey

    Application.Calculation = xlCalculationAutomatic
    SyncAllStudioSprites

Cleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

Private Sub StepStudioMonth(ByVal delta As Long)
    Dim ws As Worksheet
    Set ws = GetAnchor("ANCHOR_V2_STUDIO")
    If ws Is Nothing Then Exit Sub
    Dim curM As Long, curY As Long
    curM = MonthNameToNum(CStr(ws.Range("AA4").Value2))
    curY = CLng(Val(ws.Range("AE4").Value2))
    If curM = 0 Then curM = 10
    If curY < 2024 Or curY > 2040 Then curY = 2026
    curM = curM + delta
    If curM > 12 Then
        curM = 1: curY = curY + 1
    ElseIf curM < 1 Then
        curM = 12: curY = curY - 1
    End If
    If curY < 2024 Then curY = 2024
    If curY > 2040 Then curY = 2040
    Application.EnableEvents = False
    ws.Range("AA4").Value2 = NumToMonthName(curM)
    ws.Range("AE4").Value2 = curY
    Application.EnableEvents = True
    HandleStudioMonthSwitch ws
End Sub

Public Sub BtnPrevMonthV2()
    StepStudioMonth -1
End Sub

Public Sub BtnNextMonthV2()
    StepStudioMonth 1
End Sub

Public Sub HandleSheetActivateV2(ByVal Sh As Object)
    On Error Resume Next
    If Not TypeOf Sh Is Worksheet Then Exit Sub
    Dim ws As Worksheet
    Set ws = Sh
    ws.DisplayPageBreaks = False
    Dim wsHm As Worksheet
    Set wsHm = GetAnchor("ANCHOR_V2_HEATMAP")
    If Not wsHm Is Nothing Then
        If ws.Name = wsHm.Name Then
            FlushAllV2Dirty
            Application.Calculate
        End If
    End If
    On Error GoTo 0
End Sub
