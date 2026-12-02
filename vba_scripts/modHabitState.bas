Attribute VB_Name = "modHabitState"
Option Explicit

' =============================================================================
'  modHabitState -- Habit Tracker v3.6 TURBO PERFORMANCE + RICH FX ENGINE
'  ---------------------------------------------------------------------------
'  - 100% PURE ASCII VBA (ZERO Vietnamese/Emoji string literals in VBA code!)
'    All Vietnamese Toast/Button texts live in hidden `_Calc!BA8:BA23`.
'  - Native Pre-Placed Sprite Stacks (`SPR_*_S0..S5`) + Stage-Diff Cache:
'    ZERO slow Camera-Tool Linked Pictures! Only changed slots flip `.Visible`!
'  - O(1) In-Memory `_Database` Index using cross-platform Pure-VBA Collection
'    (100% compatible with BOTH Windows Excel & macOS Excel -- NO ActiveX!)
'  - Bulk `.Value2` 2D Variant array transfers + Lazy-Flush Dirty Flags:
'    ZERO `_Database` writes on single checkbox ticks!
'  - Surgical Calculation + `EnableAnimations = False` during data swaps
'  - Full v3.5 FX Suite intact (Hero Bounce, Sparkle Burst, Non-Blocking Toast,
'    Quick-Action Pastel Pill Buttons, Annual Hall Spotlight) + 1-Click
'    `SyncSpritesFromAssets` custom sprite refresh!
' =============================================================================

Private Const CALC_SHEET As String = "_Calc"
Private Const DB_SHEET As String = "_Database"
Private Const ASSETS_SHEET As String = "_Assets"
Private Const N_HABITS As Long = 20
Private Const N_FORM_ROWS As Long = 20
Private Const N_GOALS As Long = 20
Private Const N_TASKS As Long = 20

Private Const MSO_DIAMOND As Long = 4
Private Const MSO_ROUNDED_RECT As Long = 5
Private Const MSO_OVAL As Long = 9
Private Const MSO_HEXAGON As Long = 10
Private Const MSO_CROSS As Long = 11
Private Const MSO_HEART As Long = 21
Private Const MSO_LIGHTNING As Long = 22
Private Const MSO_STAR_5 As Long = 92
Private Const MSO_CLOUD As Long = 179
Private Const MSO_STAR_4 As Long = 187
Private Const MSO_FALSE As Long = 0
Private Const MSO_TRUE As Long = -1

' ---- O(1) In-Memory _Database Indexes (Pure-VBA Collection -> Win & Mac!) ----
Private gDbIndexed As Boolean
Private gMonthIndex As Collection
Private gMonthSumIndex As Collection
Private gGoalsIndex As Collection
Private gGoalsSumIndex As Collection
Private gDailyIndex As Collection
Private gMonthNextRow As Long
Private gMonthSumNextRow As Long
Private gGoalsNextRow As Long
Private gGoalsSumNextRow As Long
Private gDailyNextRow As Long

' ---- Lazy-Flush Dirty Flags (ZERO _Database writes on single ticks!) ----
Private gDirtyMonthly As Boolean
Private gDirtyDaily As Boolean
Private gDirtyGoals As Boolean

' ---- Native Sprite Stack Stage-Diff Caches (0=uninit, 1..maxSlot=S0..Smax, maxSlot+1=hidden) ----
Private gLastDayStage(1 To 31) As Long
Private gLastMHero As Long
Private gLastDHero As Long
Private gLastGHero As Long
Private gLastAHero As Long
Private gLastBHero As Long
Private gLastAMonth(1 To 12) As Long

' ---- O(1) Direct Shape Object Reference Caches (supports 6-stage 0..5, 7-stage 0..6, 8-stage 0..7!) ----
Private gMaxStageCached As Boolean
Private gMaxStageVal As Long
Private gShpCachedM As Boolean
Private gDayShp(1 To 31, 0 To 7) As Shape
Private gMHeroShp(0 To 7) As Shape
Private gShpCachedA As Boolean
Private gAMonthShp(1 To 12, 0 To 7) As Shape
Private gAHeroShp(0 To 7) As Shape
Private gBHeroShp(0 To 7) As Shape
Private gShpCachedD As Boolean
Private gDHeroShp(0 To 7) As Shape
Private gShpCachedG As Boolean
Private gGHeroShp(0 To 7) As Shape

' ---- Non-Blocking Toast State (O(1) reuse + guaranteed zero-orphan delete on close!) ----
Private gToastDueTime As Double
Private gToastScheduled As Boolean
Private gToastSheetName As String
Private gToastShp As Shape
Private gWsCalc As Worksheet
Private gWsDb As Worksheet
Private gFXCached As Boolean
Private gFXVal As Boolean

' ---- Real Ctrl+Z Undo Engine (In-Memory Shadow Snapshots + Application.OnUndo) ----
Private gSnapTrReady As Boolean
Private gSnapTrKey As String
Private gSnapTrGrid As Variant
Private gSnapTrNames As Variant
Private gSnapTrGoals As Variant

Private gSnapDtReady As Boolean
Private gSnapDtKey As String
Private gSnapDtBlock As Variant
Private gSnapDtNote As Variant

Private gSnapYgReady As Boolean
Private gSnapYgYear As Long
Private gSnapYgBlock As Variant

' gUndoKind: 1=TrackerGrid, 2=TrackerMeta, 3=DailyTasks, 4=YearlyGoals
Private gUndoReady As Boolean
Private gUndoKind As Long
Private gUndoKey As String
Private gUndoSingleCell As Boolean
Private gUndoRow As Long
Private gUndoCol As Long
Private gUndoOldVal As Variant
Private gUndoGrid As Variant
Private gUndoNames As Variant
Private gUndoGoals As Variant
Private gUndoBlock As Variant
Private gUndoNote As Variant

' =============================================================================
'  INTERNAL HELPERS (100% PURE ASCII)
' =============================================================================
Private Function MonthNameToNum(ByVal mName As String) As Long
    Select Case LCase$(Trim$(mName))
        Case "january":   MonthNameToNum = 1
        Case "february":  MonthNameToNum = 2
        Case "march":     MonthNameToNum = 3
        Case "april":     MonthNameToNum = 4
        Case "may":       MonthNameToNum = 5
        Case "june":      MonthNameToNum = 6
        Case "july":      MonthNameToNum = 7
        Case "august":    MonthNameToNum = 8
        Case "september": MonthNameToNum = 9
        Case "october":   MonthNameToNum = 10
        Case "november":  MonthNameToNum = 11
        Case "december":  MonthNameToNum = 12
        Case Else:        MonthNameToNum = 0
    End Select
End Function

Private Function NumToMonthName(ByVal mNum As Long) As String
    Select Case mNum
        Case 1:  NumToMonthName = "January"
        Case 2:  NumToMonthName = "February"
        Case 3:  NumToMonthName = "March"
        Case 4:  NumToMonthName = "April"
        Case 5:  NumToMonthName = "May"
        Case 6:  NumToMonthName = "June"
        Case 7:  NumToMonthName = "July"
        Case 8:  NumToMonthName = "August"
        Case 9:  NumToMonthName = "September"
        Case 10: NumToMonthName = "October"
        Case 11: NumToMonthName = "November"
        Case 12: NumToMonthName = "December"
        Case Else: NumToMonthName = "October"
    End Select
End Function

Private Function IsCellChecked(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Then
        IsCellChecked = False
    ElseIf VarType(v) = vbBoolean Then
        IsCellChecked = CBool(v)
    Else
        Dim s As String
        s = Trim$(CStr(v))
        IsCellChecked = (s = ChrW$(10003) Or UCase$(s) = "TRUE")
    End If
End Function

Private Function KeyToString(ByVal v As Variant) As String
    If IsEmpty(v) Or IsError(v) Then
        KeyToString = ""
    ElseIf VarType(v) = vbDate Then
        KeyToString = Format$(CDate(v), "yyyy-mm-dd")
    Else
        KeyToString = Trim$(CStr(v))
    End If
End Function

Private Function GetMaxStage() As Long
    If gMaxStageCached Then
        GetMaxStage = gMaxStageVal
        Exit Function
    End If
    On Error Resume Next
    Dim v As Variant
    v = ThisWorkbook.Names("CFG_MAX_STAGE").RefersToRange.Value2
    If IsNumeric(v) Then
        Dim m As Long
        m = CLng(v)
        If m >= 5 And m <= 7 Then
            gMaxStageVal = m
            gMaxStageCached = True
            GetMaxStage = gMaxStageVal
            Exit Function
        End If
    End If
    gMaxStageVal = 5
    gMaxStageCached = True
    GetMaxStage = 5
    On Error GoTo 0
End Function

Private Function StageVal(ByVal v As Variant, ByVal allowHide As Boolean) As Long
    Dim maxSlot As Long, hideSlot As Long
    maxSlot = GetMaxStage() + 1
    hideSlot = maxSlot + 1
    Dim n As Long
    If IsError(v) Or IsEmpty(v) Or Not IsNumeric(v) Then
        n = 1
    Else
        n = CLng(v)
    End If
    If n < 1 Then n = 1
    If allowHide Then
        If n > hideSlot Then n = hideSlot
    Else
        If n > maxSlot Then n = maxSlot
    End If
    StageVal = n
End Function

Private Function GetAnchorSheet(ByVal anchorName As String) As Worksheet
    On Error Resume Next
    Set GetAnchorSheet = ThisWorkbook.Names(anchorName).RefersToRange.Worksheet
    On Error GoTo 0
End Function

Private Function GetGrownThreshold() As Double
    On Error Resume Next
    Dim v As Variant
    v = ThisWorkbook.Names("CFG_THR_3").RefersToRange.Value2
    If IsNumeric(v) And CDbl(v) > 0 And CDbl(v) <= 1 Then
        GetGrownThreshold = CDbl(v)
    Else
        GetGrownThreshold = 0.75
    End If
    On Error GoTo 0
End Function

Public Function IsFXEnabled() As Boolean
    If gFXCached Then
        IsFXEnabled = gFXVal
        Exit Function
    End If
    On Error Resume Next
    Dim v As Variant
    v = GetCalcSheet().Range("BA1").Value2
    If VarType(v) = vbBoolean Then
        gFXVal = CBool(v)
    Else
        gFXVal = True
    End If
    gFXCached = True
    IsFXEnabled = gFXVal
    On Error GoTo 0
End Function

Public Sub RefreshFXCache()
    gFXCached = False
    Dim dummy As Boolean
    dummy = IsFXEnabled()
End Sub

Private Function GetFxMsg(ByVal rowIdx As Long) As String
    On Error Resume Next
    GetFxMsg = CStr(ThisWorkbook.Worksheets(CALC_SHEET).Cells(rowIdx, 53).Value2)
    On Error GoTo 0
End Function

Private Function HexToRgbLong(ByVal hexStr As String, ByVal fallbackRgb As Long) As Long
    On Error GoTo UseFallback
    Dim s As String
    s = Replace$(Trim$(hexStr), "#", "")
    If Len(s) <> 6 Then GoTo UseFallback
    Dim r As Long, g As Long, b As Long
    r = CLng("&H" & Mid$(s, 1, 2))
    g = CLng("&H" & Mid$(s, 3, 2))
    b = CLng("&H" & Mid$(s, 5, 2))
    HexToRgbLong = RGB(r, g, b)
    Exit Function
UseFallback:
    HexToRgbLong = fallbackRgb
End Function

Private Function GetThemeRgb(ByVal calcRow As Long, ByVal fallbackRgb As Long) As Long
    On Error Resume Next
    Dim s As String
    s = CStr(ThisWorkbook.Worksheets(CALC_SHEET).Cells(calcRow, 53).Value2)
    GetThemeRgb = HexToRgbLong(s, fallbackRgb)
    On Error GoTo 0
End Function

Private Sub WaitSec(ByVal secs As Double)
    Dim t0 As Double
    t0 = Timer
    Do While (Timer - t0) < secs
        DoEvents
        If Timer < t0 Then Exit Do
    Loop
End Sub

' =============================================================================
'  O(1) PURE-VBA COLLECTION INDEX ENGINE FOR `_Database` (WIN & MAC SAFE!)
' =============================================================================
Private Function ColLookup(ByVal col As Collection, ByVal k As String) As Long
    If col Is Nothing Or Len(k) = 0 Then
        ColLookup = 0
        Exit Function
    End If
    On Error Resume Next
    ColLookup = CLng(col(k))
    If Err.Number <> 0 Then
        ColLookup = 0
        Err.Clear
    End If
    On Error GoTo 0
End Function

Private Sub ColPut(ByVal col As Collection, ByVal k As String, ByVal rowNum As Long)
    If col Is Nothing Or Len(k) = 0 Then Exit Sub
    On Error Resume Next
    col.Remove k
    Err.Clear
    col.Add rowNum, k
    On Error GoTo 0
End Sub

Private Sub IndexColumn(ByVal wsDb As Worksheet, ByVal keyCol As Long, ByVal stepSize As Long, _
                        ByRef outCol As Collection, ByRef outNextRow As Long)
    Set outCol = New Collection
    Dim lastRow As Long
    lastRow = wsDb.Cells(wsDb.Rows.Count, keyCol).End(xlUp).Row
    If lastRow < 2 Then
        outNextRow = 2
        Exit Sub
    End If
    outNextRow = lastRow + 1
    Dim arr As Variant
    arr = wsDb.Cells(2, keyCol).Resize(lastRow - 1, 1).Value2
    Dim k As String
    If lastRow = 2 Then
        k = KeyToString(arr)
        If Len(k) > 0 Then ColPut outCol, k, 2
        Exit Sub
    End If
    Dim i As Long
    For i = 1 To UBound(arr, 1) Step stepSize
        k = KeyToString(arr(i, 1))
        If Len(k) > 0 Then
            ColPut outCol, k, i + 1
        End If
    Next i
End Sub

Private Sub EnsureDbIndexes(ByVal wsDb As Worksheet)
    If gDbIndexed And Not (gMonthIndex Is Nothing) And Not (gDailyIndex Is Nothing) And Not (gGoalsIndex Is Nothing) Then
        Exit Sub
    End If
    IndexColumn wsDb, 1, N_HABITS, gMonthIndex, gMonthNextRow
    IndexColumn wsDb, 37, 1, gMonthSumIndex, gMonthSumNextRow
    IndexColumn wsDb, 47, N_GOALS, gGoalsIndex, gGoalsNextRow
    IndexColumn wsDb, 55, 1, gGoalsSumIndex, gGoalsSumNextRow
    IndexColumn wsDb, 59, N_TASKS, gDailyIndex, gDailyNextRow
    gDbIndexed = True
End Sub

' =============================================================================
'  NATIVE PRE-PLACED SPRITE STACK DIFF ENGINE (ZERO CAMERA LINKED PICTURES!)
' =============================================================================
Private Function GetSlotShapeName(ByVal prefix As String, ByVal stage1toN As Long) As String
    Dim s As Long, maxSlot As Long
    maxSlot = GetMaxStage() + 1
    s = stage1toN
    If s < 1 Then s = 1
    If s > maxSlot Then s = maxSlot
    GetSlotShapeName = prefix & CStr(s - 1)
End Function

Private Sub EnsureMonthlyShapeCache(ByVal ws As Worksheet)
    If gShpCachedM Then Exit Sub
    On Error Resume Next
    Dim maxS As Long
    maxS = GetMaxStage()
    Dim shp As Shape, nm As String, dNum As Long, sNum As Long
    For Each shp In ws.Shapes
        nm = shp.Name
        If Left$(nm, 5) = "SPR_D" And Len(nm) = 10 Then
            dNum = CLng(Mid$(nm, 6, 2))
            sNum = CLng(Right$(nm, 1))
            If dNum >= 1 And dNum <= 31 And sNum >= 0 And sNum <= maxS Then
                Set gDayShp(dNum, sNum) = shp
            End If
        ElseIf Left$(nm, 11) = "SPR_MHERO_S" And Len(nm) = 12 Then
            sNum = CLng(Right$(nm, 1))
            If sNum >= 0 And sNum <= maxS Then Set gMHeroShp(sNum) = shp
        End If
    Next shp
    gShpCachedM = True
    On Error GoTo 0
End Sub

Private Sub EnsureAnnualShapeCache(ByVal ws As Worksheet)
    If gShpCachedA Then Exit Sub
    On Error Resume Next
    Dim maxS As Long
    maxS = GetMaxStage()
    Dim shp As Shape, nm As String, mNum As Long, sNum As Long
    For Each shp In ws.Shapes
        nm = shp.Name
        If Left$(nm, 6) = "SPR_AM" And Len(nm) = 11 Then
            mNum = CLng(Mid$(nm, 7, 2))
            sNum = CLng(Right$(nm, 1))
            If mNum >= 1 And mNum <= 12 And sNum >= 0 And sNum <= maxS Then
                Set gAMonthShp(mNum, sNum) = shp
            End If
        ElseIf Left$(nm, 11) = "SPR_AHERO_S" And Len(nm) = 12 Then
            sNum = CLng(Right$(nm, 1))
            If sNum >= 0 And sNum <= maxS Then Set gAHeroShp(sNum) = shp
        ElseIf Left$(nm, 11) = "SPR_BHERO_S" And Len(nm) = 12 Then
            sNum = CLng(Right$(nm, 1))
            If sNum >= 0 And sNum <= maxS Then Set gBHeroShp(sNum) = shp
        End If
    Next shp
    gShpCachedA = True
    On Error GoTo 0
End Sub

Private Sub EnsureDailyShapeCache(ByVal ws As Worksheet)
    If gShpCachedD Then Exit Sub
    On Error Resume Next
    Dim maxS As Long
    maxS = GetMaxStage()
    Dim shp As Shape, nm As String, sNum As Long
    For Each shp In ws.Shapes
        nm = shp.Name
        If Left$(nm, 11) = "SPR_DHERO_S" And Len(nm) = 12 Then
            sNum = CLng(Right$(nm, 1))
            If sNum >= 0 And sNum <= maxS Then Set gDHeroShp(sNum) = shp
        End If
    Next shp
    gShpCachedD = True
    On Error GoTo 0
End Sub

Private Sub EnsureGoalsShapeCache(ByVal ws As Worksheet)
    If gShpCachedG Then Exit Sub
    On Error Resume Next
    Dim maxS As Long
    maxS = GetMaxStage()
    Dim shp As Shape, nm As String, sNum As Long
    For Each shp In ws.Shapes
        nm = shp.Name
        If Left$(nm, 11) = "SPR_GHERO_S" And Len(nm) = 12 Then
            sNum = CLng(Right$(nm, 1))
            If sNum >= 0 And sNum <= maxS Then Set gGHeroShp(sNum) = shp
        End If
    Next shp
    gShpCachedG = True
    On Error GoTo 0
End Sub

Private Sub SyncCached1D(ByRef arr() As Shape, ByRef cachedStage As Long, ByVal newStage As Long)
    If cachedStage = newStage Then Exit Sub
    On Error Resume Next
    Dim maxS As Long, maxSlot As Long, hideSlot As Long
    maxS = GetMaxStage()
    maxSlot = maxS + 1
    hideSlot = maxSlot + 1
    If cachedStage >= 1 And cachedStage <= hideSlot Then
        If cachedStage <= maxSlot Then
            If Not arr(cachedStage - 1) Is Nothing Then arr(cachedStage - 1).Visible = MSO_FALSE
        End If
        If newStage >= 1 And newStage <= maxSlot Then
            If Not arr(newStage - 1) Is Nothing Then arr(newStage - 1).Visible = MSO_TRUE
        End If
    Else
        Dim k As Long
        For k = 0 To maxS
            If Not arr(k) Is Nothing Then
                arr(k).Visible = IIf(k = newStage - 1, MSO_TRUE, MSO_FALSE)
            End If
        Next k
    End If
    cachedStage = newStage
    On Error GoTo 0
End Sub

Private Sub SyncCachedDay(ByVal dayIdx As Long, ByVal newStage As Long)
    Dim oldStage As Long
    oldStage = gLastDayStage(dayIdx)
    If oldStage = newStage Then Exit Sub
    On Error Resume Next
    Dim maxS As Long, maxSlot As Long, hideSlot As Long
    maxS = GetMaxStage()
    maxSlot = maxS + 1
    hideSlot = maxSlot + 1
    If oldStage >= 1 And oldStage <= hideSlot Then
        If oldStage <= maxSlot Then
            If Not gDayShp(dayIdx, oldStage - 1) Is Nothing Then gDayShp(dayIdx, oldStage - 1).Visible = MSO_FALSE
        End If
        If newStage >= 1 And newStage <= maxSlot Then
            If Not gDayShp(dayIdx, newStage - 1) Is Nothing Then gDayShp(dayIdx, newStage - 1).Visible = MSO_TRUE
        End If
    Else
        Dim k As Long
        For k = 0 To maxS
            If Not gDayShp(dayIdx, k) Is Nothing Then
                gDayShp(dayIdx, k).Visible = IIf(k = newStage - 1, MSO_TRUE, MSO_FALSE)
            End If
        Next k
    End If
    gLastDayStage(dayIdx) = newStage
    On Error GoTo 0
End Sub

Private Sub SyncCachedAMonth(ByVal mIdx As Long, ByVal newStage As Long)
    Dim oldStage As Long
    oldStage = gLastAMonth(mIdx)
    If oldStage = newStage Then Exit Sub
    On Error Resume Next
    Dim maxS As Long, maxSlot As Long, hideSlot As Long
    maxS = GetMaxStage()
    maxSlot = maxS + 1
    hideSlot = maxSlot + 1
    If oldStage >= 1 And oldStage <= hideSlot Then
        If oldStage <= maxSlot Then
            If Not gAMonthShp(mIdx, oldStage - 1) Is Nothing Then gAMonthShp(mIdx, oldStage - 1).Visible = MSO_FALSE
        End If
        If newStage >= 1 And newStage <= maxSlot Then
            If Not gAMonthShp(mIdx, newStage - 1) Is Nothing Then gAMonthShp(mIdx, newStage - 1).Visible = MSO_TRUE
        End If
    Else
        Dim k As Long
        For k = 0 To maxS
            If Not gAMonthShp(mIdx, k) Is Nothing Then
                gAMonthShp(mIdx, k).Visible = IIf(k = newStage - 1, MSO_TRUE, MSO_FALSE)
            End If
        Next k
    End If
    gLastAMonth(mIdx) = newStage
    On Error GoTo 0
End Sub

Private Sub ResetSpriteCaches()
    Dim i As Long
    For i = 1 To 31
        gLastDayStage(i) = 0
    Next i
    gLastMHero = 0
    gLastDHero = 0
    gLastGHero = 0
    gLastAHero = 0
    gLastBHero = 0
    For i = 1 To 12
        gLastAMonth(i) = 0
    Next i
    gShpCachedM = False
    gShpCachedA = False
    gShpCachedD = False
    gShpCachedG = False
End Sub

Private Sub InitSpriteCachesFromCalc()
    On Error Resume Next
    Dim wsCalc As Worksheet
    Set wsCalc = ThisWorkbook.Worksheets(CALC_SHEET)
    Dim dayArr As Variant
    dayArr = wsCalc.Range("B15:AF15").Value2
    Dim d As Long
    For d = 1 To 31
        gLastDayStage(d) = StageVal(dayArr(1, d), True)
    Next d
    gLastMHero = StageVal(wsCalc.Range("C14").Value2, False)
    gLastDHero = StageVal(wsCalc.Range("AN16").Value2, False)
    gLastGHero = StageVal(wsCalc.Range("AN7").Value2, False)
    gLastAHero = StageVal(wsCalc.Range("AN8").Value2, False)
    gLastBHero = StageVal(wsCalc.Range("AN9").Value2, False)
    Dim annArr As Variant
    annArr = wsCalc.Range("AW2:AW13").Value2
    Dim m As Long
    For m = 1 To 12
        gLastAMonth(m) = StageVal(annArr(m, 1), False)
    Next m
    gShpCachedM = False
    gShpCachedA = False
    gShpCachedD = False
    gShpCachedG = False
    Dim wsTr As Worksheet
    Set wsTr = GetAnchorSheet("ANCHOR_TRACKER")
    If Not wsTr Is Nothing Then EnsureMonthlyShapeCache wsTr
    On Error GoTo 0
End Sub

Public Sub SyncAllMonthlySprites(ByVal ws As Worksheet, ByVal wsCalc As Worksheet)
    EnsureMonthlyShapeCache ws
    Dim stages As Variant
    stages = wsCalc.Range("B15:AF15").Value2
    Dim d As Long, st As Long
    For d = 1 To 31
        st = StageVal(stages(1, d), True)
        If st <> gLastDayStage(d) Then
            SyncCachedDay d, st
        End If
    Next d
    Dim hSt As Long
    hSt = StageVal(wsCalc.Range("C14").Value2, False)
    If hSt <> gLastMHero Then
        SyncCached1D gMHeroShp, gLastMHero, hSt
    End If
End Sub

Private Sub SyncSingleDayAndHero(ByVal ws As Worksheet, ByVal wsCalc As Worksheet, ByVal dayIdx As Long)
    Dim st As Long, hSt As Long
    Dim needDay As Boolean, needHero As Boolean
    needDay = False
    If dayIdx >= 1 And dayIdx <= 31 Then
        st = StageVal(wsCalc.Cells(15, dayIdx + 1).Value2, True)
        If st <> gLastDayStage(dayIdx) Then needDay = True
    End If
    hSt = StageVal(wsCalc.Range("C14").Value2, False)
    needHero = (hSt <> gLastMHero)
    If Not needDay And Not needHero Then Exit Sub

    EnsureMonthlyShapeCache ws
    ' Direct 2-shape diff flip without full-sheet ScreenUpdating flush -> ~2ms!
    If needDay Then SyncCachedDay dayIdx, st
    If needHero Then SyncCached1D gMHeroShp, gLastMHero, hSt
End Sub

Public Sub SyncDailyTaskSprite(ByVal ws As Worksheet, ByVal wsCalc As Worksheet)
    Dim st As Long
    st = StageVal(wsCalc.Range("AN16").Value2, False)
    If st <> gLastDHero Then
        EnsureDailyShapeCache ws
        SyncCached1D gDHeroShp, gLastDHero, st
    End If
End Sub

Public Sub SyncGoalsSprite(ByVal ws As Worksheet, ByVal wsCalc As Worksheet)
    Dim st As Long
    st = StageVal(wsCalc.Range("AN7").Value2, False)
    If st <> gLastGHero Then
        EnsureGoalsShapeCache ws
        SyncCached1D gGHeroShp, gLastGHero, st
    End If
End Sub

Public Sub SyncAnnualSprites(ByVal ws As Worksheet, ByVal wsCalc As Worksheet)
    EnsureAnnualShapeCache ws
    Dim aSt As Long, bSt As Long
    aSt = StageVal(wsCalc.Range("AN8").Value2, False)
    If aSt <> gLastAHero Then
        SyncCached1D gAHeroShp, gLastAHero, aSt
    End If
    bSt = StageVal(wsCalc.Range("AN9").Value2, False)
    If bSt <> gLastBHero Then
        SyncCached1D gBHeroShp, gLastBHero, bSt
    End If
    Dim mStages As Variant
    mStages = wsCalc.Range("AW2:AW13").Value2
    Dim m As Long, st As Long
    For m = 1 To 12
        st = StageVal(mStages(m, 1), False)
        If st <> gLastAMonth(m) Then
            SyncCachedAMonth m, st
        End If
    Next m
End Sub

' =============================================================================
'  BULK `.Value2` DATABASE WRITERS + LAZY-FLUSH DIRTY FLAG FLUSHERS
' =============================================================================
Private Sub SaveMonthBlock(ByVal wsDb As Worksheet, ByVal saveKey As String, _
                           ByVal namesArr As Variant, ByVal goalsArr As Variant, ByVal gridArr As Variant)
    EnsureDbIndexes wsDb
    Dim rawBlock(1 To N_HABITS, 1 To 35) As Variant
    Dim r As Long, d As Long

    For r = 1 To N_HABITS
        rawBlock(r, 1) = saveKey
        rawBlock(r, 2) = r
        rawBlock(r, 3) = namesArr(r, 1)
        rawBlock(r, 4) = goalsArr(r, 1)
        For d = 1 To 31
            rawBlock(r, 4 + d) = gridArr(r, d)
        Next d
    Next r

    Dim dstRow As Long
    dstRow = ColLookup(gMonthIndex, saveKey)
    If dstRow = 0 Then
        dstRow = gMonthNextRow
        gMonthNextRow = gMonthNextRow + N_HABITS
        ColPut gMonthIndex, saveKey, dstRow
    End If
    wsDb.Cells(dstRow, 1).Resize(N_HABITS, 1).NumberFormat = "@"
    wsDb.Cells(dstRow, 1).Resize(N_HABITS, 35).Value2 = rawBlock

    Dim parts() As String
    parts = Split(saveKey, "-")
    If UBound(parts) < 1 Then Exit Sub
    Dim yr As Long, mo As Long, dimDays As Long
    yr = CLng(Val(parts(0)))
    mo = CLng(Val(parts(1)))
    If yr < 2000 Or mo < 1 Or mo > 12 Then Exit Sub
    dimDays = Day(DateSerial(yr, mo + 1, 0))

    Dim activeCount As Long, totalDone As Long, totalGoal As Long
    Dim grownDays As Long, perfectDays As Long, bestStreak As Long
    Dim thrGrown As Double
    thrGrown = GetGrownThreshold()

    Dim isAct(1 To N_HABITS) As Boolean
    Dim curRun As Long, maxRun As Long, gVal As Double

    For r = 1 To N_HABITS
        If Len(Trim$(CStr(namesArr(r, 1)))) > 0 Then
            isAct(r) = True
            activeCount = activeCount + 1
            gVal = Val(CStr(goalsArr(r, 1)))
            If gVal <= 0 Then gVal = dimDays
            totalGoal = totalGoal + CLng(gVal)
            curRun = 0
            maxRun = 0
            For d = 1 To dimDays
                If gridArr(r, d) = True Then
                    totalDone = totalDone + 1
                    curRun = curRun + 1
                    If curRun > maxRun Then maxRun = curRun
                Else
                    curRun = 0
                End If
            Next d
            If maxRun > bestStreak Then bestStreak = maxRun
        End If
    Next r

    If activeCount > 0 Then
        Dim dayDone As Long, dayPct As Double
        For d = 1 To dimDays
            dayDone = 0
            For r = 1 To N_HABITS
                If isAct(r) And gridArr(r, d) = True Then dayDone = dayDone + 1
            Next r
            dayPct = CDbl(dayDone) / CDbl(activeCount)
            If dayPct >= thrGrown - 0.0001 Then grownDays = grownDays + 1
            If dayPct >= 0.999 Then perfectDays = perfectDays + 1
        Next d
    End If

    Dim overallPct As Double
    If totalGoal > 0 Then
        overallPct = CDbl(totalDone) / CDbl(totalGoal)
        If overallPct > 1# Then overallPct = 1#
    End If

    Dim sumRow(1 To 1, 1 To 9) As Variant
    sumRow(1, 1) = saveKey
    sumRow(1, 2) = yr
    sumRow(1, 3) = mo
    sumRow(1, 4) = totalDone
    sumRow(1, 5) = totalGoal
    sumRow(1, 6) = overallPct
    sumRow(1, 7) = grownDays
    sumRow(1, 8) = perfectDays
    sumRow(1, 9) = bestStreak

    Dim sRow As Long
    sRow = ColLookup(gMonthSumIndex, saveKey)
    If sRow = 0 Then
        sRow = gMonthSumNextRow
        gMonthSumNextRow = gMonthSumNextRow + 1
        ColPut gMonthSumIndex, saveKey, sRow
    End If
    wsDb.Cells(sRow, 37).NumberFormat = "@"
    wsDb.Cells(sRow, 37).Resize(1, 9).Value2 = sumRow
End Sub

Private Sub SaveGoalsBlock(ByVal wsDb As Worksheet, ByVal saveYr As Long, ByVal curYG As Variant)
    EnsureDbIndexes wsDb
    Dim ygBlock(1 To N_GOALS, 1 To 7) As Variant
    Dim r As Long, gDone As Long, gTot As Long

    For r = 1 To N_GOALS
        ygBlock(r, 1) = saveYr
        ygBlock(r, 2) = r
        ygBlock(r, 3) = IsCellChecked(curYG(r, 1))
        ygBlock(r, 4) = curYG(r, 2)
        ygBlock(r, 5) = curYG(r, 3)
        ygBlock(r, 6) = curYG(r, 4)
        ygBlock(r, 7) = curYG(r, 5)
        If Len(Trim$(CStr(curYG(r, 2)))) > 0 Then
            gTot = gTot + 1
            If IsCellChecked(curYG(r, 1)) Then gDone = gDone + 1
        End If
    Next r

    Dim yKey As String
    yKey = CStr(saveYr)
    Dim dstYGRow As Long
    dstYGRow = ColLookup(gGoalsIndex, yKey)
    If dstYGRow = 0 Then
        dstYGRow = gGoalsNextRow
        gGoalsNextRow = gGoalsNextRow + N_GOALS
        ColPut gGoalsIndex, yKey, dstYGRow
    End If
    wsDb.Cells(dstYGRow, 47).Resize(N_GOALS, 7).Value2 = ygBlock

    Dim ygSum(1 To 1, 1 To 3) As Variant
    ygSum(1, 1) = saveYr
    ygSum(1, 2) = gDone
    ygSum(1, 3) = gTot
    Dim sYGRow As Long
    sYGRow = ColLookup(gGoalsSumIndex, yKey)
    If sYGRow = 0 Then
        sYGRow = gGoalsSumNextRow
        gGoalsSumNextRow = gGoalsSumNextRow + 1
        ColPut gGoalsSumIndex, yKey, sYGRow
    End If
    wsDb.Cells(sYGRow, 55).Resize(1, 3).Value2 = ygSum
End Sub

Private Sub SaveDailyBlock(ByVal wsDb As Worksheet, ByVal saveKey As String, _
                           ByVal curTasks As Variant, ByVal curNote As Variant)
    EnsureDbIndexes wsDb
    Dim dtBlock(1 To N_TASKS, 1 To 8) As Variant
    Dim r As Long
    For r = 1 To N_TASKS
        dtBlock(r, 1) = saveKey
        dtBlock(r, 2) = r
        dtBlock(r, 3) = IsCellChecked(curTasks(r, 1))
        dtBlock(r, 4) = curTasks(r, 2)
        dtBlock(r, 5) = curTasks(r, 3)
        dtBlock(r, 6) = curTasks(r, 4)
        dtBlock(r, 7) = curTasks(r, 5)
        If r = 1 Then
            dtBlock(r, 8) = curNote
        Else
            dtBlock(r, 8) = ""
        End If
    Next r

    Dim dstRow As Long
    dstRow = ColLookup(gDailyIndex, saveKey)
    If dstRow = 0 Then
        dstRow = gDailyNextRow
        gDailyNextRow = gDailyNextRow + N_TASKS
        ColPut gDailyIndex, saveKey, dstRow
    End If
    wsDb.Cells(dstRow, 59).Resize(N_TASKS, 1).NumberFormat = "@"
    wsDb.Cells(dstRow, 59).Resize(N_TASKS, 8).Value2 = dtBlock
End Sub

Public Sub MarkMonthlyDirty()
    gDirtyMonthly = True
End Sub

Public Sub HandleTrackerMetaEdit(ByVal ws As Worksheet)
    On Error GoTo SafeExit
    gDirtyMonthly = True
    RecordTrackerMetaUndo ws
    Application.ScreenUpdating = False
    SyncAllMonthlySprites ws, GetCalcSheet()
SafeExit:
    Application.ScreenUpdating = True
    ArmCtrlZUndo
End Sub

Public Sub MarkDailyDirty()
    gDirtyDaily = True
End Sub

Public Sub HandleDailyMetaEdit(ByVal ws As Worksheet)
    On Error GoTo SafeExit
    gDirtyDaily = True
    RecordDailyUndo ws
    Application.ScreenUpdating = False
    SyncDailyTaskSprite ws, GetCalcSheet()
SafeExit:
    Application.ScreenUpdating = True
    ArmCtrlZUndo
End Sub

Public Sub MarkGoalsDirty()
    gDirtyGoals = True
End Sub

Public Sub HandleGoalsMetaEdit(ByVal ws As Worksheet)
    On Error GoTo SafeExit
    gDirtyGoals = True
    RecordGoalsUndo ws
    Application.ScreenUpdating = False
    SyncGoalsSprite ws, GetCalcSheet()
SafeExit:
    Application.ScreenUpdating = True
    ArmCtrlZUndo
End Sub

Public Sub FlushAllDirty()
    If Not gDirtyMonthly And Not gDirtyDaily And Not gDirtyGoals Then Exit Sub
    On Error GoTo SafeExit
    Dim wsCalc As Worksheet, wsDb As Worksheet
    Set wsCalc = ThisWorkbook.Worksheets(CALC_SHEET)
    Set wsDb = ThisWorkbook.Worksheets(DB_SHEET)
    EnsureDbIndexes wsDb

    Dim prevEv As Boolean, prevCalc As XlCalculation
    prevEv = Application.EnableEvents
    prevCalc = Application.Calculation
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    If gDirtyMonthly Then
        Dim wsTr As Worksheet
        Set wsTr = GetAnchorSheet("ANCHOR_TRACKER")
        If Not wsTr Is Nothing Then
            Dim mKey As String
            mKey = KeyToString(wsCalc.Range("AN2").Value2)
            If Len(mKey) = 7 Then
                Dim curNames As Variant, curGoals As Variant, curGrid As Variant
                curNames = wsTr.Range("B17:B36").Value2
                curGoals = wsTr.Range("AI17:AI36").Value2
                curGrid = wsTr.Range("C17:AG36").Value2
                Dim saveGrid(1 To N_HABITS, 1 To 31) As Boolean
                Dim r As Long, d As Long
                For r = 1 To N_HABITS
                    For d = 1 To 31
                        saveGrid(r, d) = IsCellChecked(curGrid(r, d))
                    Next d
                Next r
                SaveMonthBlock wsDb, mKey, curNames, curGoals, saveGrid
            End If
        End If
        gDirtyMonthly = False
    End If

    If gDirtyGoals Then
        Dim wsYg As Worksheet
        Set wsYg = GetAnchorSheet("ANCHOR_GOALS")
        If Not wsYg Is Nothing Then
            Dim gYr As Long
            gYr = CLng(Val(wsCalc.Range("AN3").Value2))
            If gYr >= 2000 And gYr <= 2100 Then
                SaveGoalsBlock wsDb, gYr, wsYg.Range("B6:F25").Value2
            End If
        End If
        gDirtyGoals = False
    End If

    If gDirtyDaily Then
        Dim wsDt As Worksheet
        Set wsDt = GetAnchorSheet("ANCHOR_DAILYTASKS")
        If Not wsDt Is Nothing Then
            Dim dKey As String
            dKey = KeyToString(wsCalc.Range("AN12").Value2)
            If Len(dKey) = 10 Then
                SaveDailyBlock wsDb, dKey, wsDt.Range("B9:F28").Value2, wsDt.Range("B31").Value2
            End If
        End If
        gDirtyDaily = False
    End If

SafeExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEv
End Sub

' =============================================================================
'  PUBLIC: SHEET PROTECTION (UserInterfaceOnly:=True) & REAL CTRL+Z UNDO ENGINE
' =============================================================================
Public Sub ProtectVisibleSheets()
    On Error Resume Next
    Dim anchors As Variant, idx As Long, ws As Worksheet
    anchors = Array("ANCHOR_GUIDE", "ANCHOR_TRACKER", "ANCHOR_DAILYTASKS", "ANCHOR_GOALS", "ANCHOR_ANNUAL")
    For idx = LBound(anchors) To UBound(anchors)
        Set ws = GetAnchorSheet(CStr(anchors(idx)))
        If Not ws Is Nothing Then
            ws.Protect Password:="", DrawingObjects:=False, Contents:=True, _
                       Scenarios:=False, UserInterfaceOnly:=True, AllowFormattingCells:=False
        End If
    Next idx
    On Error GoTo 0
End Sub

Private Sub CaptureTrackerSnapshot(ByVal ws As Worksheet)
    On Error Resume Next
    If ws Is Nothing Then Exit Sub
    gSnapTrKey = KeyToString(GetCalcSheet().Range("AN2").Value2)
    gSnapTrGrid = ws.Range("C17:AG36").Value2
    gSnapTrNames = ws.Range("B17:B36").Value2
    gSnapTrGoals = ws.Range("AI17:AI36").Value2
    gSnapTrReady = True
    On Error GoTo 0
End Sub

Private Sub CaptureDailySnapshot(ByVal ws As Worksheet)
    On Error Resume Next
    If ws Is Nothing Then Exit Sub
    gSnapDtKey = KeyToString(GetCalcSheet().Range("AN12").Value2)
    gSnapDtBlock = ws.Range("B9:F28").Value2
    gSnapDtNote = ws.Range("B31").Value2
    gSnapDtReady = True
    On Error GoTo 0
End Sub

Private Sub CaptureGoalsSnapshot(ByVal ws As Worksheet)
    On Error Resume Next
    If ws Is Nothing Then Exit Sub
    gSnapYgYear = CLng(Val(GetCalcSheet().Range("AN3").Value2))
    gSnapYgBlock = ws.Range("B6:F25").Value2
    gSnapYgReady = True
    On Error GoTo 0
End Sub

Private Sub CaptureAllSnapshots()
    CaptureTrackerSnapshot GetAnchorSheet("ANCHOR_TRACKER")
    CaptureDailySnapshot GetAnchorSheet("ANCHOR_DAILYTASKS")
    CaptureGoalsSnapshot GetAnchorSheet("ANCHOR_GOALS")
    gUndoReady = False
End Sub

Private Sub RecordTrackerTickUndo(ByVal ws As Worksheet, ByVal Target As Range)
    On Error Resume Next
    Dim curKey As String
    curKey = KeyToString(GetCalcSheet().Range("AN2").Value2)
    If Not gSnapTrReady Or gSnapTrKey <> curKey Then
        CaptureTrackerSnapshot ws
        Exit Sub
    End If

    If Target.Cells.CountLarge = 1 Then
        Dim rIdx As Long, cIdx As Long
        rIdx = Target.Row - 16
        cIdx = Target.Column - 2
        If rIdx >= 1 And rIdx <= N_HABITS And cIdx >= 1 And cIdx <= 31 Then
            gUndoKind = 1
            gUndoKey = curKey
            gUndoSingleCell = True
            gUndoRow = Target.Row
            gUndoCol = Target.Column
            gUndoOldVal = gSnapTrGrid(rIdx, cIdx)
            gSnapTrGrid(rIdx, cIdx) = Target.Value2
            gUndoReady = True
        End If
    Else
        gUndoKind = 1
        gUndoKey = curKey
        gUndoSingleCell = False
        gUndoGrid = gSnapTrGrid
        gSnapTrGrid = ws.Range("C17:AG36").Value2
        gUndoReady = True
    End If
    On Error GoTo 0
End Sub

Private Sub RecordTrackerMetaUndo(ByVal ws As Worksheet)
    On Error Resume Next
    Dim curKey As String
    curKey = KeyToString(GetCalcSheet().Range("AN2").Value2)
    If Not gSnapTrReady Or gSnapTrKey <> curKey Then
        CaptureTrackerSnapshot ws
        Exit Sub
    End If
    gUndoKind = 2
    gUndoKey = curKey
    gUndoNames = gSnapTrNames
    gUndoGoals = gSnapTrGoals
    gSnapTrNames = ws.Range("B17:B36").Value2
    gSnapTrGoals = ws.Range("AI17:AI36").Value2
    gUndoReady = True
    On Error GoTo 0
End Sub

Private Sub RecordDailyUndo(ByVal ws As Worksheet)
    On Error Resume Next
    Dim curKey As String
    curKey = KeyToString(GetCalcSheet().Range("AN12").Value2)
    If Not gSnapDtReady Or gSnapDtKey <> curKey Then
        CaptureDailySnapshot ws
        Exit Sub
    End If
    gUndoKind = 3
    gUndoKey = curKey
    gUndoBlock = gSnapDtBlock
    gUndoNote = gSnapDtNote
    gSnapDtBlock = ws.Range("B9:F28").Value2
    gSnapDtNote = ws.Range("B31").Value2
    gUndoReady = True
    On Error GoTo 0
End Sub

Private Sub RecordGoalsUndo(ByVal ws As Worksheet)
    On Error Resume Next
    Dim curYr As Long
    curYr = CLng(Val(GetCalcSheet().Range("AN3").Value2))
    If Not gSnapYgReady Or gSnapYgYear <> curYr Then
        CaptureGoalsSnapshot ws
        Exit Sub
    End If
    gUndoKind = 4
    gUndoKey = CStr(curYr)
    gUndoBlock = gSnapYgBlock
    gSnapYgBlock = ws.Range("B6:F25").Value2
    gUndoReady = True
    On Error GoTo 0
End Sub

Private Sub ArmCtrlZUndo()
    If Not gUndoReady Then Exit Sub
    On Error Resume Next
    Application.OnUndo "Hoan tac thay doi (Undo)", "UndoLastHabitEdit"
    On Error GoTo 0
End Sub

Public Sub UndoLastHabitEdit()
    Dim wsActive As Worksheet
    On Error Resume Next
    Set wsActive = ActiveSheet
    On Error GoTo SafeExit

    If Not gUndoReady Then
        If Not wsActive Is Nothing Then ShowToast wsActive, GetFxMsg(25)
        Exit Sub
    End If

    Dim wsCalc As Worksheet
    Set wsCalc = GetCalcSheet()

    Dim prevAnim As Boolean
    On Error Resume Next
    prevAnim = Application.EnableAnimations
    Application.EnableAnimations = False
    On Error GoTo SafeExit
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim wsT As Worksheet
    Dim didUndo As Boolean
    didUndo = False

    Select Case gUndoKind
        Case 1
            Set wsT = GetAnchorSheet("ANCHOR_TRACKER")
            If Not wsT Is Nothing Then
                If KeyToString(wsCalc.Range("AN2").Value2) = gUndoKey Then
                    If gUndoSingleCell Then
                        Dim curSingle As Variant
                        curSingle = wsT.Cells(gUndoRow, gUndoCol).Value2
                        wsT.Cells(gUndoRow, gUndoCol).Value2 = gUndoOldVal
                        gSnapTrGrid(gUndoRow - 16, gUndoCol - 2) = gUndoOldVal
                        gUndoOldVal = curSingle
                    Else
                        Dim curG As Variant
                        curG = wsT.Range("C17:AG36").Value2
                        wsT.Range("C17:AG36").Value2 = gUndoGrid
                        gSnapTrGrid = gUndoGrid
                        gUndoGrid = curG
                    End If
                    gDirtyMonthly = True
                    Application.Calculation = xlCalculationAutomatic
                    SyncAllMonthlySprites wsT, wsCalc
                    didUndo = True
                End If
            End If

        Case 2
            Set wsT = GetAnchorSheet("ANCHOR_TRACKER")
            If Not wsT Is Nothing Then
                If KeyToString(wsCalc.Range("AN2").Value2) = gUndoKey Then
                    Dim curN As Variant, curGo As Variant
                    curN = wsT.Range("B17:B36").Value2
                    curGo = wsT.Range("AI17:AI36").Value2
                    wsT.Range("B17:B36").Value2 = gUndoNames
                    wsT.Range("AI17:AI36").Value2 = gUndoGoals
                    gSnapTrNames = gUndoNames
                    gSnapTrGoals = gUndoGoals
                    gUndoNames = curN
                    gUndoGoals = curGo
                    gDirtyMonthly = True
                    Application.Calculation = xlCalculationAutomatic
                    SyncAllMonthlySprites wsT, wsCalc
                    didUndo = True
                End If
            End If

        Case 3
            Set wsT = GetAnchorSheet("ANCHOR_DAILYTASKS")
            If Not wsT Is Nothing Then
                If KeyToString(wsCalc.Range("AN12").Value2) = gUndoKey Then
                    Dim curDtB As Variant, curDtN As Variant
                    curDtB = wsT.Range("B9:F28").Value2
                    curDtN = wsT.Range("B31").Value2
                    wsT.Range("B9:F28").Value2 = gUndoBlock
                    wsT.Range("B31").Value2 = gUndoNote
                    gSnapDtBlock = gUndoBlock
                    gSnapDtNote = gUndoNote
                    gUndoBlock = curDtB
                    gUndoNote = curDtN
                    gDirtyDaily = True
                    Application.Calculation = xlCalculationAutomatic
                    SyncDailyTaskSprite wsT, wsCalc
                    didUndo = True
                End If
            End If

        Case 4
            Set wsT = GetAnchorSheet("ANCHOR_GOALS")
            If Not wsT Is Nothing Then
                If CStr(CLng(Val(wsCalc.Range("AN3").Value2))) = gUndoKey Then
                    Dim curYgB As Variant
                    curYgB = wsT.Range("B6:F25").Value2
                    wsT.Range("B6:F25").Value2 = gUndoBlock
                    gSnapYgBlock = gUndoBlock
                    gUndoBlock = curYgB
                    gDirtyGoals = True
                    Application.Calculation = xlCalculationAutomatic
                    SyncGoalsSprite wsT, wsCalc
                    didUndo = True
                End If
            End If
    End Select

    If Application.Calculation <> xlCalculationAutomatic Then
        Application.Calculation = xlCalculationAutomatic
    End If

    If didUndo Then
        If IsFXEnabled() And Not wsT Is Nothing Then
            ShowToast wsT, GetFxMsg(24)
        End If
    ElseIf Not wsActive Is Nothing Then
        ShowToast wsActive, GetFxMsg(25)
    End If

SafeExit:
    If Application.Calculation <> xlCalculationAutomatic Then Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    On Error Resume Next
    Application.EnableAnimations = prevAnim
    On Error GoTo 0
    Application.ScreenUpdating = True
    If didUndo Then ArmCtrlZUndo
End Sub

' =============================================================================
'  PUBLIC: LIFECYCLE & O(1) CLEANUP (CALLED BY ThisWorkbook)
' =============================================================================
Public Sub InitWorkbookFastMode()
    On Error Resume Next
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ws.DisplayPageBreaks = False
    Next ws
    CleanupAllFX
    gDirtyMonthly = False
    gDirtyDaily = False
    gDirtyGoals = False
    gDbIndexed = False
    EnsureDbIndexes ThisWorkbook.Worksheets(DB_SHEET)
    InitSpriteCachesFromCalc
    ProtectVisibleSheets
    CaptureAllSnapshots

    Dim wsAnn As Worksheet
    Set wsAnn = GetAnchorSheet("ANCHOR_ANNUAL")
    If Not wsAnn Is Nothing Then
        If ActiveSheet Is Nothing Then
            wsAnn.EnableCalculation = False
        ElseIf ActiveSheet.Name <> wsAnn.Name Then
            wsAnn.EnableCalculation = False
        End If
    End If
    Application.Calculation = xlCalculationAutomatic
    On Error GoTo 0
End Sub

Public Sub CleanupParticles(ByVal ws As Worksheet)
    On Error Resume Next
    Dim idx As Long, nm As String
    For idx = ws.Shapes.Count To 1 Step -1
        nm = ws.Shapes(idx).Name
        If Left$(nm, 12) = "FX_PARTICLE_" Or Left$(nm, 7) = "FX_HOL_" Then
            ws.Shapes(idx).Delete
        End If
    Next idx
    On Error GoTo 0
End Sub

Private Function GetHolidayMode() As String
    On Error Resume Next
    GetHolidayMode = UCase$(Trim$(CStr(GetCalcSheet().Range("BA27").Value2)))
    On Error GoTo 0
End Function

Private Function GetHolidaySub() As String
    On Error Resume Next
    GetHolidaySub = UCase$(Trim$(CStr(GetCalcSheet().Range("BA28").Value2)))
    On Error GoTo 0
End Function

Private Function GetCalcSheet() As Worksheet
    If gWsCalc Is Nothing Then Set gWsCalc = ThisWorkbook.Worksheets(CALC_SHEET)
    Set GetCalcSheet = gWsCalc
End Function

Private Function GetDbSheet() As Worksheet
    If gWsDb Is Nothing Then Set gWsDb = ThisWorkbook.Worksheets(DB_SHEET)
    Set GetDbSheet = gWsDb
End Function

Public Sub CleanupToasts()
    On Error Resume Next
    If gToastScheduled Then
        Application.OnTime EarliestTime:=gToastDueTime, Procedure:="DismissToast", Schedule:=False
        gToastScheduled = False
    End If
    Dim tShp As Shape
    If Not gToastShp Is Nothing Then
        Set tShp = gToastShp
    ElseIf Len(gToastSheetName) > 0 Then
        Set tShp = ThisWorkbook.Worksheets(gToastSheetName).Shapes("FX_TOAST")
    End If
    If Not tShp Is Nothing Then
        If tShp.Visible = MSO_TRUE Then
            Dim baseL As Single
            baseL = tShp.Left
            tShp.Left = Application.Max(2!, baseL - 10!)
            WaitSec 0.018
            tShp.Visible = MSO_FALSE
            tShp.Left = baseL
        End If
    End If
    On Error GoTo 0
End Sub

Public Sub CleanupAllFX()
    On Error Resume Next
    If gToastScheduled Then
        Application.OnTime EarliestTime:=gToastDueTime, Procedure:="DismissToast", Schedule:=False
        gToastScheduled = False
    End If
    Set gToastShp = Nothing
    gToastSheetName = ""
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ws.Shapes("FX_TOAST").Delete
        CleanupParticles ws
    Next ws
    Dim wsAnn As Worksheet
    Set wsAnn = GetAnchorSheet("ANCHOR_ANNUAL")
    If Not wsAnn Is Nothing Then wsAnn.EnableCalculation = True
    On Error GoTo 0
End Sub

Public Sub DismissToast()
    CleanupToasts
End Sub

' =============================================================================
'  EFFECT 1: HERO MASCOT CELEBRATION BOUNCE (EXACT RESTORE GUARANTEED!)
' =============================================================================
Public Sub PlayHeroBounce(ByVal ws As Worksheet, ByVal shapeName As String)
    If Not IsFXEnabled() Then Exit Sub
    Dim shp As Shape
    On Error Resume Next
    Set shp = ws.Shapes(shapeName)
    On Error GoTo 0
    If shp Is Nothing Then Exit Sub

    Dim origL As Single, origT As Single, origW As Single, origH As Single
    Dim cx As Single, cy As Single
    origL = shp.Left
    origT = shp.Top
    origW = shp.Width
    origH = shp.Height
    cx = origL + origW / 2!
    cy = origT + origH / 2!

    On Error GoTo RestoreHero
    Application.ScreenUpdating = True

    Dim frames As Variant
    frames = Array(1#, 1.15, 0.95, 1.07, 0.99, 1#)
    Dim i As Long, sc As Double, nw As Single
    For i = LBound(frames) To UBound(frames)
        sc = CDbl(frames(i))
        nw = CSng(origW * sc)
        shp.Width = nw
        shp.Left = cx - shp.Width / 2!
        shp.Top = cy - shp.Height / 2!
        WaitSec 0.042
    Next i

RestoreHero:
    On Error Resume Next
    shp.Width = origW
    shp.Height = origH
    shp.Left = origL
    shp.Top = origT
    On Error GoTo 0
End Sub

' =============================================================================
'  EFFECT 2: FLOATING PASTEL SPARKLE / HEART / STAR BURST (ZERO ORPHANS!)
' =============================================================================
Public Sub PlaySparkleBurst(ByVal ws As Worksheet, ByVal anchorShapeName As String)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws

    Dim cx As Single, cy As Single
    Dim anchorShp As Shape
    On Error Resume Next
    Set anchorShp = ws.Shapes(anchorShapeName)
    On Error GoTo 0
    If Not anchorShp Is Nothing Then
        cx = anchorShp.Left + anchorShp.Width / 2!
        cy = anchorShp.Top + anchorShp.Height / 2!
    Else
        cx = ws.Range("AG9").Left
        cy = ws.Range("AG9").Top
    End If

    Dim c1 As Long, c2 As Long, c3 As Long, c4 As Long, c5 As Long
    c1 = GetThemeRgb(2, RGB(232, 106, 146))
    c2 = GetThemeRgb(3, RGB(140, 60, 90))
    c3 = GetThemeRgb(5, RGB(244, 165, 194))
    c4 = RGB(251, 191, 36)
    c5 = RGB(244, 114, 182)
    Dim palette As Variant
    palette = Array(c1, c4, c3, c5, c2, c4, c1, c5, c3, c4)
    Dim kinds As Variant
    kinds = Array(MSO_STAR_4, MSO_STAR_5, MSO_HEART, MSO_STAR_4, MSO_STAR_5, _
                  MSO_HEART, MSO_STAR_4, MSO_STAR_5, MSO_HEART, MSO_STAR_4)

    Dim pShp(1 To 10) As Shape
    Dim vx(1 To 10) As Single
    Dim vy(1 To 10) As Single
    Dim sz(1 To 10) As Single
    Dim k As Long, ang As Double, spd As Single

    On Error GoTo WipeParticles
    Application.ScreenUpdating = True
    For k = 1 To 10
        ang = (k - 1) * (6.2831853 / 10#) - 0.3
        spd = 2.8! + (k Mod 3) * 1.1!
        vx(k) = CSng(Cos(ang) * spd)
        vy(k) = CSng(Sin(ang) * spd - 1.8)
        sz(k) = 10! + (k Mod 3) * 3!
        Set pShp(k) = ws.Shapes.AddShape(CLng(kinds(k - 1)), cx - sz(k) / 2!, cy - sz(k) / 2!, sz(k), sz(k))
        pShp(k).Name = "FX_PARTICLE_" & CStr(k)
        pShp(k).Fill.Solid
        pShp(k).Fill.ForeColor.RGB = CLng(palette(k - 1))
        pShp(k).Line.Visible = MSO_FALSE
    Next k

    Dim f As Long, shrink As Single
    For f = 1 To 10
        shrink = 1! - (CSng(f) * 0.065!)
        For k = 1 To 10
            pShp(k).Left = pShp(k).Left + vx(k)
            pShp(k).Top = pShp(k).Top + vy(k)
            pShp(k).Width = sz(k) * shrink
            pShp(k).Height = sz(k) * shrink
        Next k
        WaitSec 0.04
    Next f

WipeParticles:
    CleanupParticles ws
End Sub

' =============================================================================
'  HOLIDAY EXCLUSIVE FINALES (#81-#95 ONLY — 100% PURE ASCII, ZERO ORPHANS!)
' =============================================================================
Private Sub GetViewportBounds(ByVal ws As Worksheet, ByRef vL As Single, ByRef vT As Single, _
                              ByRef vW As Single, ByRef vH As Single)
    On Error Resume Next
    Dim vr As Range
    Set vr = ActiveWindow.VisibleRange
    If Not vr Is Nothing Then
        vL = vr.Left
        vT = vr.Top
        vW = vr.Width
        vH = vr.Height
    End If
    On Error GoTo 0
    If vW < 260! Then
        vL = 16!
        vT = 16!
        vW = 780!
        vH = 440!
    End If
End Sub

Public Sub PlayChristmasMagicFinale(ByVal ws As Worksheet, ByVal anchorShapeName As String)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws

    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH

    Dim cx As Single, cy As Single
    Dim anchorShp As Shape
    On Error Resume Next
    Set anchorShp = ws.Shapes(anchorShapeName)
    On Error GoTo 0
    If Not anchorShp Is Nothing Then
        cx = anchorShp.Left + anchorShp.Width / 2!
        cy = anchorShp.Top + anchorShp.Height / 2!
    Else
        cx = vL + vW * 0.5!
        cy = vT + vH * 0.35!
    End If

    ' Capture DECOR_* shapes for gentle shimmer pulse & guaranteed exact restore
    Dim dShp(1 To 6) As Shape
    Dim dL(1 To 6) As Single, dT(1 To 6) As Single, dW(1 To 6) As Single, dH(1 To 6) As Single
    Dim dCnt As Long, sh As Shape
    dCnt = 0
    On Error Resume Next
    For Each sh In ws.Shapes
        If Left$(sh.Name, 6) = "DECOR_" And dCnt < 6 Then
            dCnt = dCnt + 1
            Set dShp(dCnt) = sh
            dL(dCnt) = sh.Left
            dT(dCnt) = sh.Top
            dW(dCnt) = sh.Width
            dH(dCnt) = sh.Height
        End If
    Next sh
    On Error GoTo WipeXmas

    ' 1. Multi-layer wavy falling snowflakes (18 shapes across viewport)
    Const N_SNOW As Long = 18
    Dim snShp(1 To N_SNOW) As Shape
    Dim snX0(1 To N_SNOW) As Single, snY(1 To N_SNOW) As Single
    Dim snSpd(1 To N_SNOW) As Single, snAmp(1 To N_SNOW) As Single
    Dim snPh(1 To N_SNOW) As Double
    Dim k As Long, szS As Single, sKind As Long

    ' 2. Radiant golden star & pastel bauble burst around Hero (12 shapes)
    Const N_BURST As Long = 12
    Dim bShp(1 To N_BURST) As Shape
    Dim bVx(1 To N_BURST) As Single, bVy(1 To N_BURST) As Single, bSz(1 To N_BURST) As Single
    Dim bPal As Variant
    bPal = Array(RGB(251, 191, 36), RGB(225, 29, 72), RGB(52, 211, 153), RGB(254, 240, 138), _
                 RGB(244, 114, 182), RGB(147, 197, 253))
    Dim sPal As Variant
    sPal = Array(RGB(255, 255, 255), RGB(219, 234, 254), RGB(186, 230, 253))

    Application.ScreenUpdating = False
    For k = 1 To N_SNOW
        snX0(k) = vL + 18! + (vW - 36!) * (CSng((k * 37) Mod 97) / 97!)
        snY(k) = vT + 4! + (vH * 0.42!) * (CSng((k * 23) Mod 53) / 53!)
        snSpd(k) = 5.5! + CSng(k Mod 4) * 2.4!
        snAmp(k) = 6! + CSng(k Mod 3) * 5.5!
        snPh(k) = CDbl(k) * 0.72#
        szS = 6! + CSng(k Mod 4) * 2.2!
        sKind = IIf((k Mod 2) = 0, MSO_STAR_4, MSO_OVAL)
        Set snShp(k) = ws.Shapes.AddShape(sKind, snX0(k), snY(k), szS, szS)
        snShp(k).Name = "FX_HOL_SN_" & CStr(k)
        snShp(k).Fill.Solid
        snShp(k).Fill.ForeColor.RGB = CLng(sPal(k Mod 3))
        snShp(k).Line.Visible = MSO_TRUE
        snShp(k).Line.ForeColor.RGB = RGB(147, 197, 253)
        snShp(k).Line.Weight = 0.6
    Next k

    Dim ang As Double, spd As Single, bk As Long
    For k = 1 To N_BURST
        ang = (k - 1) * (6.2831853# / CDbl(N_BURST)) + 0.2#
        spd = 2.6! + CSng(k Mod 3) * 1.15!
        bVx(k) = CSng(Cos(ang) * spd)
        bVy(k) = CSng(Sin(ang) * spd - 0.9#)
        bSz(k) = 8.5! + CSng(k Mod 3) * 2.8!
        If (k Mod 3) = 0 Then
            bk = MSO_OVAL
        ElseIf (k Mod 2) = 0 Then
            bk = MSO_STAR_5
        Else
            bk = MSO_STAR_4
        End If
        Set bShp(k) = ws.Shapes.AddShape(bk, cx - bSz(k) / 2!, cy - bSz(k) / 2!, bSz(k), bSz(k))
        bShp(k).Name = "FX_HOL_ST_" & CStr(k)
        bShp(k).Fill.Solid
        bShp(k).Fill.ForeColor.RGB = CLng(bPal((k - 1) Mod 6))
        bShp(k).Line.Visible = MSO_FALSE
    Next k
    Application.ScreenUpdating = True

    Dim f As Long, bSc As Single, pSc As Single, j As Long
    For f = 1 To 34
        For k = 1 To N_SNOW
            snY(k) = snY(k) + snSpd(k)
            If snY(k) > vT + vH - 18! Then snY(k) = vT + 4!
            snShp(k).Top = snY(k)
            snShp(k).Left = snX0(k) + CSng(Sin(snPh(k) + CDbl(f) * 0.34#) * CDbl(snAmp(k)))
        Next k
        bSc = CSng(1# - (CDbl(f) / 38#))
        If bSc < 0.15! Then bSc = 0.15!
        For k = 1 To N_BURST
            bShp(k).Left = bShp(k).Left + bVx(k) * (1! - CSng(f) * 0.015!)
            bShp(k).Top = bShp(k).Top + bVy(k) + CSng(f) * 0.08!
            bShp(k).Width = bSz(k) * bSc
            bShp(k).Height = bSz(k) * bSc
        Next k
        If dCnt > 0 And (f Mod 2 = 0) Then
            pSc = 1! + CSng(0.045# * Abs(Sin(CDbl(f) * 0.35#)))
            For j = 1 To dCnt
                dShp(j).Width = dW(j) * pSc
                dShp(j).Height = dH(j) * pSc
                dShp(j).Left = dL(j) - (dShp(j).Width - dW(j)) / 2!
                dShp(j).Top = dT(j) - (dShp(j).Height - dH(j)) / 2!
            Next j
        End If
        WaitSec 0.055
    Next f

WipeXmas:
    On Error Resume Next
    For j = 1 To dCnt
        dShp(j).Left = dL(j)
        dShp(j).Top = dT(j)
        dShp(j).Width = dW(j)
        dShp(j).Height = dH(j)
    Next j
    CleanupParticles ws
    On Error GoTo 0
End Sub

Public Sub PlayNewYearFireworksFinale(ByVal ws As Worksheet, ByVal anchorShapeName As String)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws

    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH

    Dim cx As Single, cy As Single
    Dim anchorShp As Shape
    On Error Resume Next
    Set anchorShp = ws.Shapes(anchorShapeName)
    On Error GoTo 0
    If Not anchorShp Is Nothing Then
        cx = anchorShp.Left + anchorShp.Width / 2!
        cy = anchorShp.Top + anchorShp.Height / 2!
    Else
        cx = vL + vW * 0.5!
        cy = vT + vH * 0.35!
    End If

    Dim subMode As String
    subMode = GetHolidaySub()

    On Error GoTo WipeNY
    ' 1. 3 Staggered Multi-Color Fireworks Bursts (3 x 10 = 30 sparks)
    Const N_WAVES As Long = 3
    Const N_RAYS As Long = 10
    Const N_FW As Long = 30
    Dim fwShp(1 To N_FW) As Shape
    Dim fwX(1 To N_FW) As Single, fwY(1 To N_FW) As Single
    Dim fwVx(1 To N_FW) As Single, fwVy(1 To N_FW) As Single
    Dim fwStart(1 To N_FW) As Long, fwSz(1 To N_FW) As Single
    Dim wCx(1 To 3) As Single, wCy(1 To 3) As Single, wStart(1 To 3) As Long
    wCx(1) = vL + vW * 0.24!: wCy(1) = vT + vH * 0.24!: wStart(1) = 1
    wCx(2) = vL + vW * 0.74!: wCy(2) = vT + vH * 0.22!: wStart(2) = 10
    wCx(3) = cx:              wCy(3) = Application.Max(vT + 48!, cy - 12!): wStart(3) = 20

    Dim fwPal As Variant
    fwPal = Array(RGB(239, 68, 68), RGB(251, 191, 36), RGB(244, 114, 182), _
                  RGB(167, 139, 250), RGB(56, 189, 248))

    ' 2. 14 Diagonal Drifting Blossom Petals (Golden Apricot or Pink Sakura)
    Const N_PET As Long = 14
    Dim ptShp(1 To N_PET) As Shape
    Dim ptX(1 To N_PET) As Single, ptY(1 To N_PET) As Single
    Dim ptVx(1 To N_PET) As Single, ptVy(1 To N_PET) As Single
    Dim ptPh(1 To N_PET) As Double
    Dim ptPal As Variant
    If subMode = "SAKURA" Then
        ptPal = Array(RGB(249, 168, 212), RGB(251, 207, 232), RGB(244, 114, 182))
    Else
        ptPal = Array(RGB(250, 204, 21), RGB(253, 224, 71), RGB(251, 191, 36))
    End If

    ' 3. 8 Shimmering Golden Coins / Glints around Hero
    Const N_GL As Long = 8
    Dim glShp(1 To N_GL) As Shape
    Dim glSz(1 To N_GL) As Single

    Application.ScreenUpdating = False
    Dim w As Long, r As Long, idx As Long, ang As Double, spd As Single
    idx = 0
    For w = 1 To N_WAVES
        For r = 1 To N_RAYS
            idx = idx + 1
            ang = (r - 1) * (6.2831853# / CDbl(N_RAYS)) + CDbl(w) * 0.25#
            spd = 3.2! + CSng(r Mod 3) * 1.4!
            fwX(idx) = wCx(w)
            fwY(idx) = wCy(w)
            fwVx(idx) = CSng(Cos(ang) * spd)
            fwVy(idx) = CSng(Sin(ang) * spd)
            fwStart(idx) = wStart(w)
            fwSz(idx) = 7.5! + CSng(r Mod 3) * 2.5!
            Set fwShp(idx) = ws.Shapes.AddShape(IIf(r Mod 2 = 0, MSO_STAR_5, MSO_STAR_4), fwX(idx), fwY(idx), fwSz(idx), fwSz(idx))
            fwShp(idx).Name = "FX_HOL_FW_" & CStr(idx)
            fwShp(idx).Fill.Solid
            fwShp(idx).Fill.ForeColor.RGB = CLng(fwPal((r + w) Mod 5))
            fwShp(idx).Line.Visible = MSO_FALSE
            fwShp(idx).Visible = MSO_FALSE
        Next r
    Next w

    Dim k As Long
    For k = 1 To N_PET
        ptX(k) = vL + (vW * 0.85!) * (CSng((k * 41) Mod 89) / 89!)
        ptY(k) = vT + 4! + (vH * 0.38!) * (CSng((k * 19) Mod 47) / 47!)
        ptVx(k) = 2.6! + CSng(k Mod 3) * 1.1!
        ptVy(k) = 5.0! + CSng(k Mod 4) * 1.8!
        ptPh(k) = CDbl(k) * 0.8#
        Set ptShp(k) = ws.Shapes.AddShape(MSO_OVAL, ptX(k), ptY(k), 10!, 6.5!)
        ptShp(k).Name = "FX_HOL_PT_" & CStr(k)
        ptShp(k).Fill.Solid
        ptShp(k).Fill.ForeColor.RGB = CLng(ptPal(k Mod 3))
        ptShp(k).Line.Visible = MSO_FALSE
    Next k

    For k = 1 To N_GL
        ang = (k - 1) * (6.2831853# / CDbl(N_GL))
        glSz(k) = 8! + CSng(k Mod 2) * 3!
        Set glShp(k) = ws.Shapes.AddShape(IIf(k Mod 2 = 0, MSO_OVAL, MSO_DIAMOND), _
            cx + CSng(Cos(ang) * 44#) - glSz(k) / 2!, cy + CSng(Sin(ang) * 44#) - glSz(k) / 2!, glSz(k), glSz(k))
        glShp(k).Name = "FX_HOL_GL_" & CStr(k)
        glShp(k).Fill.Solid
        glShp(k).Fill.ForeColor.RGB = RGB(251, 191, 36)
        glShp(k).Line.Visible = MSO_TRUE
        glShp(k).Line.ForeColor.RGB = RGB(180, 83, 9)
        glShp(k).Line.Weight = 0.75
    Next k
    Application.ScreenUpdating = True

    Dim f As Long, age As Long, sc As Single
    For f = 1 To 38
        For idx = 1 To N_FW
            age = f - fwStart(idx)
            If age = 0 Then
                fwShp(idx).Visible = MSO_TRUE
            End If
            If age >= 0 And age <= 16 Then
                fwX(idx) = fwX(idx) + fwVx(idx) * (1! - CSng(age) * 0.035!)
                fwY(idx) = fwY(idx) + fwVy(idx) * (1! - CSng(age) * 0.035!) + CSng(age) * 0.24!
                sc = CSng(1.15# - (CDbl(age) / 18#))
                If sc < 0.18! Then sc = 0.18!
                fwShp(idx).Left = fwX(idx)
                fwShp(idx).Top = fwY(idx)
                fwShp(idx).Width = fwSz(idx) * sc
                fwShp(idx).Height = fwSz(idx) * sc
            ElseIf age = 17 Then
                fwShp(idx).Visible = MSO_FALSE
            End If
        Next idx

        For k = 1 To N_PET
            ptX(k) = ptX(k) + ptVx(k) + CSng(Sin(ptPh(k) + CDbl(f) * 0.35#) * 2.4#)
            ptY(k) = ptY(k) + ptVy(k)
            If ptY(k) > vT + vH - 18! Then
                ptY(k) = vT + 6!
                ptX(k) = vL + 20! + CSng((k * 53) Mod 300)
            End If
            If ptX(k) > vL + vW - 18! Then ptX(k) = vL + 16!
            ptShp(k).Left = ptX(k)
            ptShp(k).Top = ptY(k)
            ptShp(k).Rotation = CSng((f * 18 + k * 25) Mod 360)
        Next k

        For k = 1 To N_GL
            sc = CSng(0.55# + 0.55# * Abs(Sin(CDbl(f) * 0.42# + CDbl(k))))
            glShp(k).Width = glSz(k) * sc
            glShp(k).Height = glSz(k) * sc
        Next k

        WaitSec 0.058
    Next f

WipeNY:
    CleanupParticles ws
End Sub

Public Sub PlayShotaFlashFinale(ByVal ws As Worksheet, ByVal anchorShapeName As String)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws

    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH

    Dim anchorShp As Shape
    Dim origL As Single, origT As Single, origW As Single, origH As Single
    Dim hasAnchor As Boolean
    hasAnchor = False
    On Error Resume Next
    Set anchorShp = ws.Shapes(anchorShapeName)
    If Not anchorShp Is Nothing Then
        origL = anchorShp.Left
        origT = anchorShp.Top
        origW = anchorShp.Width
        origH = anchorShp.Height
        hasAnchor = True
    End If
    On Error GoTo WipeShota

    Const N_STARS As Long = 14
    Const N_RAYS As Long = 4
    Dim stShp(1 To N_STARS) As Shape
    Dim stX(1 To N_STARS) As Single, stY(1 To N_STARS) As Single, stSz(1 To N_STARS) As Single
    Dim rayShp(1 To N_RAYS) As Shape
    Dim fPal As Variant
    fPal = Array(RGB(245, 158, 11), RGB(254, 240, 138), RGB(255, 255, 255), RGB(225, 29, 72))

    Dim k As Long, sk As Long, rx As Single, ry As Single, rw As Single
    Application.ScreenUpdating = False
    For k = 1 To N_STARS
        stX(k) = vL + 22! + (vW - 48!) * (CSng((k * 43 + 17) Mod 97) / 97!)
        stY(k) = vT + 18! + (vH - 72!) * (CSng((k * 29 + 11) Mod 89) / 89!)
        stSz(k) = 11! + CSng(k Mod 4) * 5!
        sk = IIf((k Mod 2) = 0, MSO_STAR_4, MSO_STAR_5)
        Set stShp(k) = ws.Shapes.AddShape(sk, stX(k), stY(k), stSz(k), stSz(k))
        stShp(k).Name = "FX_HOL_SH_" & CStr(k)
        stShp(k).Fill.Solid
        stShp(k).Fill.ForeColor.RGB = CLng(fPal((k - 1) Mod 4))
        stShp(k).Line.Visible = MSO_TRUE
        stShp(k).Line.ForeColor.RGB = RGB(245, 158, 11)
        stShp(k).Line.Weight = 0.75
    Next k

    For k = 1 To N_RAYS
        rx = vL + 20! + CSng(k Mod 2) * (vW * 0.42!)
        ry = vT + 36! + CSng(k - 1) * (vH * 0.18!)
        rw = 65! + CSng(k Mod 3) * 35!
        Set rayShp(k) = ws.Shapes.AddShape(MSO_ROUNDED_RECT, rx, ry, rw, 3.5!)
        rayShp(k).Name = "FX_HOL_RY_" & CStr(k)
        rayShp(k).Fill.Solid
        rayShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(255, 255, 255), RGB(254, 240, 138))
        rayShp(k).Line.Visible = MSO_TRUE
        rayShp(k).Line.ForeColor.RGB = RGB(245, 158, 11)
        rayShp(k).Line.Weight = 0.6
    Next k
    Application.ScreenUpdating = True

    Dim f As Long, sc As Single, dx As Single, dy As Single, curSz As Single
    For f = 1 To 18
        If hasAnchor Then
            dx = IIf((f Mod 2) = 0, 4.5!, -4.5!) * (1! - CSng(f) / 22!)
            dy = IIf((f Mod 3) = 0, -4!, 1.5!) * (1! - CSng(f) / 22!)
            sc = 1! + 0.1! * CSng(Abs(Sin(CDbl(f) * 0.65#)))
            anchorShp.Width = origW * sc
            anchorShp.Height = origH * sc
            anchorShp.Left = origL - (anchorShp.Width - origW) / 2! + dx
            anchorShp.Top = origT - (anchorShp.Height - origH) / 2! + dy
        End If
        For k = 1 To N_STARS
            sc = 0.55! + 0.75! * CSng(Abs(Sin(CDbl(f + k) * 0.65#)))
            curSz = stSz(k) * sc
            stShp(k).Width = curSz
            stShp(k).Height = curSz
            stShp(k).Left = stX(k) - (curSz - stSz(k)) / 2!
            stShp(k).Top = stY(k) - (curSz - stSz(k)) / 2!
        Next k
        For k = 1 To N_RAYS
            rayShp(k).Left = rayShp(k).Left + IIf((k Mod 2) = 0, 11!, -11!)
            rayShp(k).Visible = IIf(((f + k) Mod 2) = 0, MSO_TRUE, MSO_FALSE)
        Next k
        DoEvents
        WaitSec 0.045
    Next f

WipeShota:
    On Error Resume Next
    If hasAnchor Then
        anchorShp.Left = origL
        anchorShp.Top = origT
        anchorShp.Width = origW
        anchorShp.Height = origH
    End If
    CleanupParticles ws
    On Error GoTo 0
End Sub

' =============================================================================
'  CHIIKAWA GRAND FINALE v5.0 (#102-#110): 9 COMPLETELY UNIQUE VBA ENGINES!
'  100% Pure ASCII, ~2.0-3.0s DoEvents, 0 Orphan Shapes, Exact Hero Restore!
' =============================================================================
Private Sub CaptureHeroGeom(ByVal ws As Worksheet, ByVal anchorName As String, _
                            ByRef shp As Shape, ByRef oL As Single, ByRef oT As Single, _
                            ByRef oW As Single, ByRef oH As Single, ByRef ok As Boolean)
    ok = False
    On Error Resume Next
    Set shp = ws.Shapes(anchorName)
    If Not shp Is Nothing Then
        oL = shp.Left: oT = shp.Top: oW = shp.Width: oH = shp.Height
        ok = True
    End If
    On Error GoTo 0
End Sub

Private Sub RestoreHeroGeom(ByVal shp As Shape, ByVal oL As Single, ByVal oT As Single, _
                            ByVal oW As Single, ByVal oH As Single, ByVal ok As Boolean)
    If Not ok Then Exit Sub
    On Error Resume Next
    shp.Left = oL: shp.Top = oT: shp.Width = oW: shp.Height = oH
    On Error GoTo 0
End Sub

' --- #102 Chiikawa Cloud Dreamland: Bubble & Cloud Ascent ---
Public Sub PlayChii102BubbleCloud(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo Wipe102

    Const N_BUB As Long = 16
    Dim bShp(1 To N_BUB) As Shape
    Dim bX(1 To N_BUB) As Single, bY(1 To N_BUB) As Single, bSpd(1 To N_BUB) As Single, bPh(1 To N_BUB) As Double
    Dim pal As Variant
    pal = Array(RGB(186, 230, 253), RGB(251, 207, 232), RGB(255, 255, 255), RGB(147, 197, 253))
    Dim k As Long, sz As Single, f As Long

    Application.ScreenUpdating = False
    For k = 1 To N_BUB
        bX(k) = vL + 24! + (vW - 48!) * (CSng((k * 41) Mod 97) / 97!)
        bY(k) = vT + vH - 22! - (vH * 0.35!) * (CSng((k * 19) Mod 43) / 43!)
        bSpd(k) = 5.5! + CSng(k Mod 4) * 2.1!
        bPh(k) = CDbl(k) * 0.65#
        sz = 10! + CSng(k Mod 4) * 4.5!
        Set bShp(k) = ws.Shapes.AddShape(MSO_OVAL, bX(k), bY(k), sz * IIf((k Mod 3) = 0, 1.55!, 1!), sz)
        bShp(k).Name = "FX_HOL_CL_" & CStr(k)
        bShp(k).Fill.Solid
        bShp(k).Fill.ForeColor.RGB = CLng(pal((k - 1) Mod 4))
        bShp(k).Line.Visible = MSO_TRUE
        bShp(k).Line.ForeColor.RGB = RGB(125, 211, 252)
        bShp(k).Line.Weight = 0.8
    Next k
    If isAch Then
        Dim halo As Shape
        Set halo = ws.Shapes.AddShape(MSO_OVAL, vL + vW * 0.35!, vT + vH * 0.2!, vW * 0.3!, vH * 0.45!)
        halo.Name = "FX_HOL_HALO"
        halo.Fill.Visible = MSO_FALSE
        halo.Line.Visible = MSO_TRUE
        halo.Line.ForeColor.RGB = RGB(186, 230, 253)
        halo.Line.Weight = 3.5
    End If
    Application.ScreenUpdating = True

    For f = 1 To 24
        For k = 1 To N_BUB
            bY(k) = bY(k) - bSpd(k)
            If bY(k) < vT + 6! Then bY(k) = vT + vH - 20!
            bShp(k).Top = bY(k)
            bShp(k).Left = bX(k) + CSng(Sin(bPh(k) + CDbl(f) * 0.3#) * 10#)
        Next k
        If hasH Then hShp.Top = oT + CSng(Sin(CDbl(f) * 0.45#) * 5.5#)
        DoEvents
        WaitSec 0.04
    Next f
Wipe102:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #103 Hachiware Starry Midnight: 45-Deg Meteor Shower & Glowing Gold Melody ---
Public Sub PlayChii103MeteorMelody(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo Wipe103

    Const N_MET As Long = 10
    Const N_STAR As Long = 10
    Dim mShp(1 To N_MET) As Shape, mX(1 To N_MET) As Single, mY(1 To N_MET) As Single, mSpd(1 To N_MET) As Single
    Dim sShp(1 To N_STAR) As Shape
    Dim k As Long, f As Long, sz As Single

    Application.ScreenUpdating = False
    For k = 1 To N_MET
        mX(k) = vL + 10! + (vW * 0.72!) * (CSng((k * 31) Mod 83) / 83!)
        mY(k) = vT + 6! + (vH * 0.35!) * (CSng((k * 17) Mod 41) / 41!)
        mSpd(k) = 13! + CSng(k Mod 3) * 4!
        Set mShp(k) = ws.Shapes.AddShape(MSO_ROUNDED_RECT, mX(k), mY(k), 34! + CSng(k Mod 3) * 12!, 3.2!)
        mShp(k).Name = "FX_HOL_MT_" & CStr(k)
        mShp(k).Rotation = 45
        mShp(k).Fill.Solid
        mShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(250, 204, 21), RGB(56, 189, 248))
        mShp(k).Line.Visible = MSO_FALSE
    Next k
    For k = 1 To N_STAR
        sz = 9! + CSng(k Mod 3) * 3.5!
        Set sShp(k) = ws.Shapes.AddShape(IIf((k Mod 2) = 0, MSO_STAR_4, MSO_STAR_5), _
            vL + 26! + (vW - 52!) * (CSng((k * 53) Mod 97) / 97!), _
            vT + 18! + (vH - 64!) * (CSng((k * 29) Mod 71) / 71!), sz, sz)
        sShp(k).Name = "FX_HOL_NS_" & CStr(k)
        sShp(k).Fill.Solid
        sShp(k).Fill.ForeColor.RGB = IIf((k Mod 3) = 0, RGB(56, 189, 248), RGB(250, 204, 21))
        sShp(k).Line.Visible = MSO_FALSE
    Next k
    Application.ScreenUpdating = True

    For f = 1 To 24
        For k = 1 To N_MET
            mX(k) = mX(k) + mSpd(k)
            mY(k) = mY(k) + mSpd(k)
            If mX(k) > vL + vW - 24! Or mY(k) > vT + vH - 24! Then
                mX(k) = vL + 12! + (vW * 0.55!) * (CSng(((k + f) * 23) Mod 67) / 67!)
                mY(k) = vT + 6!
            End If
            mShp(k).Left = mX(k): mShp(k).Top = mY(k)
        Next k
        For k = 1 To N_STAR
            sShp(k).Top = sShp(k).Top - 1.4!
            If isAch Then sShp(k).Visible = IIf(((f + k) Mod 2) = 0, MSO_TRUE, MSO_FALSE)
        Next k
        If hasH Then hShp.Top = oT + CSng(Sin(CDbl(f) * 0.5#) * 4!)
        DoEvents
        WaitSec 0.04
    Next f
Wipe103:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #104 Usagi Yaha Pop-Art Arcade: Comic Burst + Gravity Physics Bounce ---
Public Sub PlayChii104YahaPopArt(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo Wipe104

    Const N_POP As Long = 14
    Dim pShp(1 To N_POP) As Shape
    Dim pX(1 To N_POP) As Single, pY(1 To N_POP) As Single, pVx(1 To N_POP) As Single, pVy(1 To N_POP) As Single
    Dim pal As Variant
    pal = Array(RGB(254, 240, 138), RGB(251, 146, 60), RGB(225, 29, 72), RGB(255, 255, 255))
    Dim k As Long, f As Long, floorY As Single, sz As Single
    floorY = vT + vH - 36!

    Application.ScreenUpdating = False
    For k = 1 To N_POP
        pX(k) = vL + vW * 0.5! + CSng((k - 7) * 26!)
        pY(k) = vT + 20! + CSng((k Mod 4) * 18!)
        pVx(k) = CSng((k - 7) * 1.8!)
        pVy(k) = -3! - CSng(k Mod 4) * 2.5!
        sz = 12! + CSng(k Mod 3) * 4!
        Set pShp(k) = ws.Shapes.AddShape(IIf((k Mod 2) = 0, MSO_STAR_5, MSO_ROUNDED_RECT), pX(k), pY(k), sz, sz)
        pShp(k).Name = "FX_HOL_YH_" & CStr(k)
        pShp(k).Fill.Solid
        pShp(k).Fill.ForeColor.RGB = CLng(pal((k - 1) Mod 4))
        pShp(k).Line.Visible = MSO_TRUE
        pShp(k).Line.ForeColor.RGB = RGB(69, 26, 3)
        pShp(k).Line.Weight = 1.4
    Next k
    Dim burst As Shape
    Set burst = ws.Shapes.AddShape(MSO_STAR_5, vL + vW * 0.42!, vT + vH * 0.25!, 120!, 72!)
    burst.Name = "FX_HOL_YAHA"
    burst.Fill.Solid
    burst.Fill.ForeColor.RGB = RGB(254, 240, 138)
    burst.Line.ForeColor.RGB = RGB(69, 26, 3)
    burst.Line.Weight = 2#
    burst.TextFrame2.TextRange.Text = IIf(isAch, "UNLOCK! YAHA!", "YAHA!!")
    burst.TextFrame2.TextRange.Font.Bold = MSO_TRUE
    burst.TextFrame2.TextRange.Font.Size = 14
    burst.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(225, 29, 72)
    Application.ScreenUpdating = True

    Dim sc As Single
    For f = 1 To 24
        For k = 1 To N_POP
            pVy(k) = pVy(k) + 2.4!
            pX(k) = pX(k) + pVx(k)
            pY(k) = pY(k) + pVy(k)
            If pY(k) > floorY Then
                pY(k) = floorY
                pVy(k) = -Abs(pVy(k)) * 0.72!
            End If
            pShp(k).Left = pX(k): pShp(k).Top = pY(k)
        Next k
        If hasH Then
            sc = 1! + 0.14! * CSng(Abs(Sin(CDbl(f) * 0.85#)))
            hShp.Width = oW * sc: hShp.Height = oH * sc
            hShp.Left = oL - (hShp.Width - oW) / 2!
            hShp.Top = oT - (hShp.Height - oH) / 2! - CSng(Abs(Sin(CDbl(f) * 0.85#)) * 9!)
        End If
        burst.Rotation = IIf((f Mod 2) = 0, 6, -6)
        DoEvents
        WaitSec 0.04
    Next f
Wipe104:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #105 Momonga Velvet Berry Y2K: Expanding Lavender Spiral Vortex ---
Public Sub PlayChii105LavenderVortex(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim cx As Single, cy As Single
    cx = vL + vW * 0.5!: cy = vT + vH * 0.45!
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo Wipe105

    Const N_VTX As Long = 16
    Dim vShp(1 To N_VTX) As Shape
    Dim pal As Variant
    pal = Array(RGB(237, 233, 254), RGB(244, 114, 182), RGB(91, 33, 182), RGB(226, 232, 240))
    Dim k As Long, f As Long, sz As Single, ang As Double, rad As Single

    Application.ScreenUpdating = False
    For k = 1 To N_VTX
        sz = 10! + CSng(k Mod 4) * 3.5!
        Set vShp(k) = ws.Shapes.AddShape(IIf((k Mod 2) = 0, MSO_STAR_4, MSO_HEART), cx, cy, sz, sz)
        vShp(k).Name = "FX_HOL_VX_" & CStr(k)
        vShp(k).Fill.Solid
        vShp(k).Fill.ForeColor.RGB = CLng(pal((k - 1) Mod 4))
        vShp(k).Line.Visible = MSO_TRUE
        vShp(k).Line.ForeColor.RGB = RGB(255, 255, 255)
        vShp(k).Line.Weight = 0.75
    Next k
    Application.ScreenUpdating = True

    For f = 1 To 24
        rad = 18! + CSng(f) * IIf(isAch, 11!, 9.5!)
        For k = 1 To N_VTX
            ang = CDbl(k) * (6.2831853# / CDbl(N_VTX)) + CDbl(f) * 0.32#
            vShp(k).Left = cx + CSng(Cos(ang) * rad * 1.45!)
            vShp(k).Top = cy + CSng(Sin(ang) * rad * 0.78!)
            vShp(k).Rotation = (f * 15 + k * 20) Mod 360
        Next k
        If hasH Then hShp.Top = oT + CSng(Sin(CDbl(f) * 0.55#) * 5!)
        DoEvents
        WaitSec 0.04
    Next f
Wipe105:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #106 Kurimanju Golden Sunset: Swaying Lanterns + Embers & Autumn Leaves ---
Public Sub PlayChii106SunsetLantern(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo Wipe106

    Const N_LAN As Long = 6
    Const N_LEAF As Long = 12
    Dim lShp(1 To N_LAN) As Shape, lX0(1 To N_LAN) As Single
    Dim lfShp(1 To N_LEAF) As Shape, lfX(1 To N_LEAF) As Single, lfY(1 To N_LEAF) As Single
    Dim k As Long, f As Long, isLeft As Boolean

    Application.ScreenUpdating = False
    For k = 1 To N_LAN
        isLeft = (k <= 3)
        lX0(k) = IIf(isLeft, vL + 14! + CSng((k - 1) * 28!), vL + vW - 44! - CSng((k - 4) * 28!))
        Set lShp(k) = ws.Shapes.AddShape(MSO_OVAL, lX0(k), vT + 14! + CSng((k Mod 3) * 44!), 22!, 28!)
        lShp(k).Name = "FX_HOL_LN_" & CStr(k)
        lShp(k).Fill.Solid
        lShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(234, 88, 12), RGB(217, 119, 6))
        lShp(k).Line.Visible = MSO_TRUE
        lShp(k).Line.ForeColor.RGB = RGB(254, 240, 138)
        lShp(k).Line.Weight = 1.5
    Next k
    For k = 1 To N_LEAF
        lfX(k) = vL + 18! + (vW * 0.35!) * (CSng((k * 23) Mod 47) / 47!)
        lfY(k) = vT + 20! + (vH - 70!) * (CSng((k * 37) Mod 73) / 73!)
        Set lfShp(k) = ws.Shapes.AddShape(IIf((k Mod 2) = 0, MSO_STAR_4, MSO_OVAL), lfX(k), lfY(k), 10!, 7!)
        lfShp(k).Name = "FX_HOL_LF_" & CStr(k)
        lfShp(k).Fill.Solid
        lfShp(k).Fill.ForeColor.RGB = IIf((k Mod 3) = 0, RGB(251, 191, 36), RGB(234, 88, 12))
        lfShp(k).Line.Visible = MSO_FALSE
    Next k
    Application.ScreenUpdating = True

    For f = 1 To 24
        For k = 1 To N_LAN
            lShp(k).Left = lX0(k) + CSng(Sin(CDbl(f) * 0.35# + CDbl(k)) * 6!)
            If isAch Then lShp(k).Fill.ForeColor.RGB = IIf(((f + k) Mod 2) = 0, RGB(254, 240, 138), RGB(234, 88, 12))
        Next k
        For k = 1 To N_LEAF
            lfX(k) = lfX(k) + 12! + CSng(k Mod 4) * 3!
            lfY(k) = lfY(k) + CSng(Sin(CDbl(f + k) * 0.45#) * 3.5!)
            If lfX(k) > vL + vW - 20! Then lfX(k) = vL + 14!
            lfShp(k).Left = lfX(k): lfShp(k).Top = lfY(k)
        Next k
        If hasH Then hShp.Top = oT + CSng(Sin(CDbl(f) * 0.35#) * 3.5!)
        DoEvents
        WaitSec 0.042
    Next f
Wipe106:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #107 Rakko Royal Chronicle: Diagonal Golden Blade Slash + Royal Medals ---
Public Sub PlayChii107RoyalBlade(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo Wipe107

    Dim slash As Shape
    Const N_MED As Long = 14
    Dim mdShp(1 To N_MED) As Shape, mdY(1 To N_MED) As Single
    Dim k As Long, f As Long, sz As Single

    Application.ScreenUpdating = False
    Set slash = ws.Shapes.AddShape(MSO_ROUNDED_RECT, vL + 10!, vT + vH * 0.45!, vW * 0.65!, 8!)
    slash.Name = "FX_HOL_BLADE"
    slash.Rotation = 335
    slash.Fill.Solid
    slash.Fill.ForeColor.RGB = RGB(254, 240, 138)
    slash.Line.Visible = MSO_TRUE
    slash.Line.ForeColor.RGB = RGB(180, 83, 9)
    slash.Line.Weight = 2#

    For k = 1 To N_MED
        mdY(k) = vT + 10! + (vH * 0.4!) * (CSng((k * 19) Mod 43) / 43!)
        sz = 11! + CSng(k Mod 3) * 3!
        Set mdShp(k) = ws.Shapes.AddShape(IIf((k Mod 2) = 0, MSO_OVAL, MSO_STAR_5), _
            vL + 24! + (vW - 48!) * (CSng((k * 47) Mod 97) / 97!), mdY(k), sz, sz)
        mdShp(k).Name = "FX_HOL_MD_" & CStr(k)
        mdShp(k).Fill.Solid
        mdShp(k).Fill.ForeColor.RGB = IIf((k Mod 3) = 0, RGB(6, 95, 70), RGB(217, 119, 6))
        mdShp(k).Line.Visible = MSO_TRUE
        mdShp(k).Line.ForeColor.RGB = RGB(254, 240, 138)
        mdShp(k).Line.Weight = 1.2
    Next k
    If isAch Then
        Dim shld As Shape
        Set shld = ws.Shapes.AddShape(MSO_ROUNDED_RECT, vL + vW * 0.42!, vT + vH * 0.25!, 92!, 92!)
        shld.Name = "FX_HOL_SHIELD"
        shld.Fill.Visible = MSO_FALSE
        shld.Line.Visible = MSO_TRUE
        shld.Line.ForeColor.RGB = RGB(217, 119, 6)
        shld.Line.Weight = 4#
    End If
    Application.ScreenUpdating = True

    For f = 1 To 22
        If f <= 8 Then
            slash.Left = vL + CSng(f - 1) * (vW * 0.08!)
            slash.Top = vT + vH * 0.62! - CSng(f) * (vH * 0.05!)
        Else
            slash.Visible = MSO_FALSE
        End If
        For k = 1 To N_MED
            mdY(k) = mdY(k) + 4.5! + CSng(k Mod 3) * 1.5!
            If mdY(k) > vT + vH - 22! Then mdY(k) = vT + 10!
            mdShp(k).Top = mdY(k)
        Next k
        If hasH And f <= 10 Then hShp.Left = oL + IIf((f Mod 2) = 0, 3.5!, -3.5!)
        DoEvents
        WaitSec 0.042
    Next f
Wipe107:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #108 Shisa Okinawa Beach: Pastel Ocean Wave Pulse & Tropical Drift ---
Public Sub PlayChii108OceanWave(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo Wipe108

    Const N_WV As Long = 16
    Dim wShp(1 To N_WV) As Shape, wX(1 To N_WV) As Single, wY0(1 To N_WV) As Single
    Dim pal As Variant
    pal = Array(RGB(20, 184, 166), RGB(153, 246, 228), RGB(251, 113, 133), RGB(255, 255, 255))
    Dim k As Long, f As Long, sz As Single

    Application.ScreenUpdating = False
    For k = 1 To N_WV
        wX(k) = vL + 16! + (vW - 32!) * (CSng(k - 1) / CDbl(N_WV))
        wY0(k) = vT + vH * IIf((k Mod 2) = 0, 0.38!, 0.64!)
        sz = IIf((k Mod 3) = 0, 13!, 9!)
        Set wShp(k) = ws.Shapes.AddShape(IIf((k Mod 3) = 0, MSO_STAR_5, MSO_OVAL), wX(k), wY0(k), sz * 1.4!, sz)
        wShp(k).Name = "FX_HOL_OC_" & CStr(k)
        wShp(k).Fill.Solid
        wShp(k).Fill.ForeColor.RGB = CLng(pal((k - 1) Mod 4))
        wShp(k).Line.Visible = MSO_FALSE
    Next k
    Application.ScreenUpdating = True

    For f = 1 To 24
        For k = 1 To N_WV
            wX(k) = wX(k) + 10!
            If wX(k) > vL + vW - 22! Then wX(k) = vL + 14!
            wShp(k).Left = wX(k)
            wShp(k).Top = wY0(k) + CSng(Sin(CDbl(f) * 0.45# + CDbl(k) * 0.65#) * IIf(isAch, 26!, 18!))
        Next k
        If hasH Then hShp.Top = oT + CSng(Sin(CDbl(f) * 0.5#) * 5!)
        DoEvents
        WaitSec 0.04
    Next f
Wipe108:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #109 Kani Vintage Manga Studio: Radial Speedlines + Pink Ribbons + COMPLETE! Stamp ---
Public Sub PlayChii109MangaSpeedlines(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo Wipe109

    Const N_LINE As Long = 10
    Const N_RIB As Long = 10
    Dim lnShp(1 To N_LINE) As Shape
    Dim rbShp(1 To N_RIB) As Shape, rbX(1 To N_RIB) As Single, rbY(1 To N_RIB) As Single
    Dim k As Long, f As Long

    Application.ScreenUpdating = False
    For k = 1 To N_LINE
        Set lnShp(k) = ws.Shapes.AddShape(MSO_ROUNDED_RECT, _
            vL + IIf((k Mod 2) = 0, 14!, vW - 92!), vT + 18! + CSng((k - 1) * (vH * 0.08!)), 78!, 2.6!)
        lnShp(k).Name = "FX_HOL_SP_" & CStr(k)
        lnShp(k).Rotation = IIf((k Mod 2) = 0, 14, 346)
        lnShp(k).Fill.Solid
        lnShp(k).Fill.ForeColor.RGB = IIf((k Mod 3) = 0, RGB(251, 113, 133), RGB(24, 24, 27))
        lnShp(k).Line.Visible = MSO_FALSE
    Next k
    For k = 1 To N_RIB
        rbX(k) = vL + 26! + (vW - 52!) * (CSng((k * 43) Mod 97) / 97!)
        rbY(k) = vT + 8! + (vH * 0.35!) * (CSng((k * 17) Mod 41) / 41!)
        Set rbShp(k) = ws.Shapes.AddShape(IIf((k Mod 2) = 0, MSO_HEART, MSO_STAR_4), rbX(k), rbY(k), 11!, 11!)
        rbShp(k).Name = "FX_HOL_RB_" & CStr(k)
        rbShp(k).Fill.Solid
        rbShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(251, 113, 133), RGB(24, 24, 27))
        rbShp(k).Line.Visible = MSO_FALSE
    Next k
    Dim stmp As Shape
    Set stmp = ws.Shapes.AddShape(MSO_ROUNDED_RECT, vL + vW * 0.36!, vT + vH * 0.32!, 150!, 44!)
    stmp.Name = "FX_HOL_STAMP"
    stmp.Rotation = 352
    stmp.Fill.Solid
    stmp.Fill.ForeColor.RGB = RGB(255, 255, 255)
    stmp.Line.ForeColor.RGB = RGB(225, 29, 72)
    stmp.Line.Weight = 2.6
    stmp.TextFrame2.TextRange.Text = IIf(isAch, "CHAPTER COMPLETE!", "COMPLETE!")
    stmp.TextFrame2.TextRange.Font.Bold = MSO_TRUE
    stmp.TextFrame2.TextRange.Font.Size = 13
    stmp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(225, 29, 72)
    Application.ScreenUpdating = True

    For f = 1 To 22
        For k = 1 To N_LINE
            lnShp(k).Visible = IIf(((f + k) Mod 2) = 0, MSO_TRUE, MSO_FALSE)
        Next k
        For k = 1 To N_RIB
            rbX(k) = rbX(k) + 4!
            rbY(k) = rbY(k) + 7!
            If rbY(k) > vT + vH - 22! Then rbY(k) = vT + 10!
            rbShp(k).Left = rbX(k): rbShp(k).Top = rbY(k)
        Next k
        If hasH Then hShp.Top = oT + CSng(Sin(CDbl(f) * 0.7#) * 4!)
        DoEvents
        WaitSec 0.042
    Next f
Wipe109:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #110 Chiikawa All-Stars Grand Finale: Spotlights + 3-Wave Rainbow Fireworks + VBA Multi-Frame Dance! ---
Public Sub PlayChii110GrandFinale(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo Wipe110

    ' Check if pre-mounted 6 GIF dance frames (SPR_DANCE_0..5) exist on this sheet!
    Dim dShp(0 To 5) As Shape, hasDance As Boolean, di As Long
    hasDance = True
    On Error Resume Next
    For di = 0 To 5
        Set dShp(di) = ws.Shapes("SPR_DANCE_" & CStr(di))
        If dShp(di) Is Nothing Then hasDance = False
    Next di
    On Error GoTo Wipe110

    Const N_CONF As Long = 20
    Dim cShp(1 To N_CONF) As Shape, cX(1 To N_CONF) As Single, cY(1 To N_CONF) As Single, cVx(1 To N_CONF) As Single, cVy(1 To N_CONF) As Single
    Dim pal As Variant
    pal = Array(RGB(236, 72, 153), RGB(56, 189, 248), RGB(250, 204, 21), RGB(168, 85, 247), RGB(16, 185, 129))
    Dim spL As Shape, spR As Shape
    Dim k As Long, f As Long, wave As Long, wx As Single, wy As Single, ang As Double, spd As Single

    Application.ScreenUpdating = False
    ' Dual carnival spotlights from top-left & top-right corners
    Set spL = ws.Shapes.AddShape(MSO_ROUNDED_RECT, vL + 12!, vT + 6!, 18!, vH * 0.72!)
    spL.Name = "FX_HOL_SPL": spL.Rotation = 330
    spL.Fill.Solid: spL.Fill.ForeColor.RGB = RGB(254, 240, 138): spL.Fill.Transparency = 0.65
    spL.Line.Visible = MSO_FALSE
    Set spR = ws.Shapes.AddShape(MSO_ROUNDED_RECT, vL + vW - 34!, vT + 6!, 18!, vH * 0.72!)
    spR.Name = "FX_HOL_SPR": spR.Rotation = 30
    spR.Fill.Solid: spR.Fill.ForeColor.RGB = RGB(244, 114, 182): spR.Fill.Transparency = 0.65
    spR.Line.Visible = MSO_FALSE

    For k = 1 To N_CONF
        Set cShp(k) = ws.Shapes.AddShape(IIf((k Mod 2) = 0, MSO_STAR_5, MSO_ROUNDED_RECT), vL + vW * 0.5!, vT + vH * 0.35!, 10!, 10!)
        cShp(k).Name = "FX_HOL_CF_" & CStr(k)
        cShp(k).Fill.Solid
        cShp(k).Fill.ForeColor.RGB = CLng(pal((k - 1) Mod 5))
        cShp(k).Line.Visible = MSO_FALSE
    Next k
    If hasDance And hasH Then hShp.Visible = MSO_FALSE
    Application.ScreenUpdating = True

    ' 3 successive rainbow firework waves + live 6-frame Hero Dance!
    For wave = 1 To 3
        wx = vL + vW * IIf(wave = 1, 0.28!, IIf(wave = 2, 0.72!, 0.5!))
        wy = vT + vH * IIf(wave = 3, 0.28!, 0.38!)
        For k = 1 To N_CONF
            ang = CDbl(k) * (6.2831853# / CDbl(N_CONF)) + CDbl(wave) * 0.35#
            spd = 5.5! + CSng(k Mod 4) * 2.8!
            cX(k) = wx: cY(k) = wy
            cVx(k) = CSng(Cos(ang) * spd * 1.35!)
            cVy(k) = CSng(Sin(ang) * spd - 2.5!)
        Next k
        For f = 1 To 9
            spL.Rotation = 324 + (f Mod 4) * 4
            spR.Rotation = 36 - (f Mod 4) * 4
            For k = 1 To N_CONF
                cVy(k) = cVy(k) + 0.9!
                cX(k) = cX(k) + cVx(k): cY(k) = cY(k) + cVy(k)
                cShp(k).Left = cX(k): cShp(k).Top = cY(k)
            Next k
            If hasDance Then
                Dim curD As Long
                curD = ((wave - 1) * 9 + f) Mod 6
                For di = 0 To 5
                    dShp(di).Visible = IIf(di = curD, MSO_TRUE, MSO_FALSE)
                Next di
            ElseIf hasH Then
                hShp.Top = oT + CSng(Sin(CDbl(f) * 0.9#) * 6!)
            End If
            DoEvents
            WaitSec 0.042
        Next f
    Next wave

Wipe110:
    On Error Resume Next
    If hasDance Then
        For di = 0 To 5
            dShp(di).Visible = MSO_FALSE
        Next di
        If hasH Then hShp.Visible = MSO_TRUE
    End If
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
    On Error GoTo 0
End Sub

Public Sub PlayChiikawaFinaleByMode(ByVal ws As Worksheet, ByVal anchorName As String, ByVal modeTag As String, Optional ByVal isAch As Boolean = False)
    Select Case modeTag
        Case "CHII_102": PlayChii102BubbleCloud ws, anchorName, isAch
        Case "CHII_103": PlayChii103MeteorMelody ws, anchorName, isAch
        Case "CHII_104": PlayChii104YahaPopArt ws, anchorName, isAch
        Case "CHII_105": PlayChii105LavenderVortex ws, anchorName, isAch
        Case "CHII_106": PlayChii106SunsetLantern ws, anchorName, isAch
        Case "CHII_107": PlayChii107RoyalBlade ws, anchorName, isAch
        Case "CHII_108": PlayChii108OceanWave ws, anchorName, isAch
        Case "CHII_109": PlayChii109MangaSpeedlines ws, anchorName, isAch
        Case "CHII_110": PlayChii110GrandFinale ws, anchorName, isAch
    End Select
End Sub

' =============================================================================
'  v5.1 FINAL: 10 COMPLETELY UNIQUE POKEMON EVOLUTION VBA ENGINES (#111-#120)
'  Pure ASCII VBA, smooth DoEvents (~2.4s), 100% CleanupParticles guarantee!
' =============================================================================

' --- #111 Pikachu Electric Pokedex: Thunderbolt Surge (Zigzag Bolts + Orbiting Sparks) ---
Public Sub PlayPkm111ThunderboltSurge(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo WipeP111

    Const N_BOLT As Long = 8
    Const N_SPK As Long = 12
    Dim bShp(1 To N_BOLT) As Shape, sShp(1 To N_SPK) As Shape
    Dim cx As Single, cy As Single, k As Long, f As Long, ang As Double, rad As Double
    cx = IIf(hasH, oL + oW / 2!, vL + vW * 0.5!)
    cy = IIf(hasH, oT + oH / 2!, vT + vH * 0.45!)

    Application.ScreenUpdating = False
    For k = 1 To N_BOLT
        Set bShp(k) = ws.Shapes.AddShape(MSO_LIGHTNING, _
            vL + 28! + (vW - 80!) * (CSng((k * 37) Mod 89) / 89!), _
            vT + 14! + (vH * 0.55!) * (CSng((k * 23) Mod 59) / 59!), 20! + CSng(k Mod 3) * 6!, 32! + CSng(k Mod 2) * 10!)
        bShp(k).Name = "FX_HOL_PB_" & CStr(k)
        bShp(k).Fill.Solid
        bShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(250, 204, 21), RGB(254, 240, 138))
        bShp(k).Line.ForeColor.RGB = RGB(220, 38, 38)
        bShp(k).Line.Weight = 1.25
    Next k
    For k = 1 To N_SPK
        Set sShp(k) = ws.Shapes.AddShape(MSO_STAR_4, cx, cy, 11!, 11!)
        sShp(k).Name = "FX_HOL_PS_" & CStr(k)
        sShp(k).Fill.Solid
        sShp(k).Fill.ForeColor.RGB = IIf((k Mod 3) = 0, RGB(255, 255, 255), RGB(250, 204, 21))
        sShp(k).Line.Visible = MSO_FALSE
    Next k
    Application.ScreenUpdating = True

    For f = 1 To 22
        For k = 1 To N_BOLT
            bShp(k).Visible = IIf(((f + k) Mod 2) = 0, MSO_TRUE, MSO_FALSE)
            bShp(k).Rotation = CSng(((f * 15 + k * 25) Mod 40) - 20)
        Next k
        For k = 1 To N_SPK
            ang = CDbl(k) * 0.5236# + CDbl(f) * 0.32#
            rad = 26# + CDbl(f) * 3.8# + CDbl(k Mod 3) * 10#
            sShp(k).Left = cx + CSng(Cos(ang) * rad) - 5.5!
            sShp(k).Top = cy + CSng(Sin(ang) * rad) - 5.5!
        Next k
        If hasH Then hShp.Left = oL + CSng(Sin(CDbl(f) * 1.6#) * 4.5!)
        DoEvents
        WaitSec 0.045
    Next f
WipeP111:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #112 Charmander Volcano Forge: Blaze Inferno Burst (Rising Embers + Swirling Fire Ring) ---
Public Sub PlayPkm112BlazeInferno(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo WipeP112

    Const N_EMB As Long = 14
    Const N_VTX As Long = 10
    Dim eShp(1 To N_EMB) As Shape, eX(1 To N_EMB) As Single, eY(1 To N_EMB) As Single, eSpd(1 To N_EMB) As Single
    Dim vShp(1 To N_VTX) As Shape
    Dim cx As Single, cy As Single, k As Long, f As Long, ang As Double, rad As Double
    cx = IIf(hasH, oL + oW / 2!, vL + vW * 0.5!)
    cy = IIf(hasH, oT + oH / 2!, vT + vH * 0.5!)

    Application.ScreenUpdating = False
    For k = 1 To N_EMB
        eX(k) = vL + 20! + (vW - 40!) * (CSng((k * 43) Mod 97) / 97!)
        eY(k) = vT + vH - 18! - CSng((k * 19) Mod 120)
        eSpd(k) = 6.5! + CSng(k Mod 4) * 2.5!
        Set eShp(k) = ws.Shapes.AddShape(MSO_DIAMOND, eX(k), eY(k), 10! + CSng(k Mod 3) * 3!, 15! + CSng(k Mod 3) * 4!)
        eShp(k).Name = "FX_HOL_FE_" & CStr(k)
        eShp(k).Fill.Solid
        If (k Mod 3) = 0 Then
            eShp(k).Fill.ForeColor.RGB = RGB(254, 240, 138)
        ElseIf (k Mod 3) = 1 Then
            eShp(k).Fill.ForeColor.RGB = RGB(234, 88, 12)
        Else
            eShp(k).Fill.ForeColor.RGB = RGB(185, 28, 28)
        End If
        eShp(k).Line.Visible = MSO_FALSE
    Next k
    For k = 1 To N_VTX
        Set vShp(k) = ws.Shapes.AddShape(MSO_STAR_5, cx, cy, 13!, 13!)
        vShp(k).Name = "FX_HOL_FV_" & CStr(k)
        vShp(k).Fill.Solid
        vShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(249, 115, 22), RGB(250, 204, 21))
        vShp(k).Line.Visible = MSO_FALSE
    Next k
    Application.ScreenUpdating = True

    For f = 1 To 24
        For k = 1 To N_EMB
            eY(k) = eY(k) - eSpd(k)
            If eY(k) < vT + 6! Then eY(k) = vT + vH - 18!
            eShp(k).Top = eY(k)
            eShp(k).Left = eX(k) + CSng(Sin(CDbl(f) * 0.45# + CDbl(k)) * 8#)
        Next k
        For k = 1 To N_VTX
            ang = CDbl(k) * 0.6283# + CDbl(f) * 0.28#
            rad = 22# + CDbl(f) * 2.8#
            vShp(k).Left = cx + CSng(Cos(ang) * rad) - 6.5!
            vShp(k).Top = cy + CSng(Sin(ang) * rad * 0.72#) - 6.5!
        Next k
        If hasH Then hShp.Top = oT - CSng(Abs(Sin(CDbl(f) * 0.4#)) * 7!)
        DoEvents
        WaitSec 0.042
    Next f
WipeP112:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #113 Bulbasaur Botanical Dex: Solar Petal Storm (Slanted Sunbeams + Diagonal Leaf & Pink Petal Rain) ---
Public Sub PlayPkm113SolarPetalStorm(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo WipeP113

    Const N_BEAM As Long = 4
    Const N_PET As Long = 16
    Dim bm(1 To N_BEAM) As Shape
    Dim pShp(1 To N_PET) As Shape, pX(1 To N_PET) As Single, pY(1 To N_PET) As Single
    Dim k As Long, f As Long

    Application.ScreenUpdating = False
    For k = 1 To N_BEAM
        Set bm(k) = ws.Shapes.AddShape(MSO_ROUNDED_RECT, vL + 40! + CSng(k - 1) * (vW * 0.22!), vT + 4!, 18!, vH * 0.78!)
        bm(k).Name = "FX_HOL_SB_" & CStr(k)
        bm(k).Rotation = 26
        bm(k).Fill.Solid
        bm(k).Fill.ForeColor.RGB = RGB(254, 240, 138)
        bm(k).Fill.Transparency = 0.74
        bm(k).Line.Visible = MSO_FALSE
    Next k
    For k = 1 To N_PET
        pX(k) = vL + (vW * 0.85!) * (CSng((k * 47) Mod 97) / 97!)
        pY(k) = vT + 6! + (vH * 0.4!) * (CSng((k * 19) Mod 43) / 43!)
        Set pShp(k) = ws.Shapes.AddShape(IIf((k Mod 2) = 0, MSO_OVAL, MSO_DIAMOND), pX(k), pY(k), 14!, 8.5!)
        pShp(k).Name = "FX_HOL_PT_" & CStr(k)
        pShp(k).Fill.Solid
        pShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(236, 72, 153), RGB(21, 128, 61))
        pShp(k).Line.Visible = MSO_FALSE
    Next k
    Application.ScreenUpdating = True

    For f = 1 To 24
        For k = 1 To N_BEAM
            bm(k).Fill.Transparency = 0.68 + 0.14 * Abs(Sin(CDbl(f) * 0.35# + CDbl(k)))
        Next k
        For k = 1 To N_PET
            pX(k) = pX(k) + 7.5!
            pY(k) = pY(k) + 6.5! + CSng(k Mod 3) * 1.5!
            If pX(k) > vL + vW - 20! Or pY(k) > vT + vH - 20! Then
                pX(k) = vL + 10! + (vW * 0.65!) * (CSng(((k + f) * 29) Mod 83) / 83!)
                pY(k) = vT + 6!
            End If
            pShp(k).Left = pX(k): pShp(k).Top = pY(k)
            pShp(k).Rotation = CSng((f * 14 + k * 23) Mod 360)
        Next k
        If hasH Then hShp.Top = oT + CSng(Sin(CDbl(f) * 0.45#) * 5!)
        DoEvents
        WaitSec 0.042
    Next f
WipeP113:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #114 Squirtle Hydro Tide: Hydro Cannon Splash (Dual Converging Water Jets + Expanding Ripples) ---
Public Sub PlayPkm114HydroCannonSplash(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo WipeP114

    Const N_JET As Long = 10
    Const N_RIP As Long = 3
    Dim jShp(1 To N_JET) As Shape, rShp(1 To N_RIP) As Shape
    Dim cx As Single, cy As Single, k As Long, f As Long, prog As Single, sz As Single
    cx = IIf(hasH, oL + oW / 2!, vL + vW * 0.5!)
    cy = IIf(hasH, oT + oH / 2!, vT + vH * 0.5!)

    Application.ScreenUpdating = False
    For k = 1 To N_RIP
        Set rShp(k) = ws.Shapes.AddShape(MSO_OVAL, cx - 12!, cy - 12!, 24!, 24!)
        rShp(k).Name = "FX_HOL_HR_" & CStr(k)
        rShp(k).Fill.Visible = MSO_FALSE
        rShp(k).Line.Visible = MSO_TRUE
        rShp(k).Line.ForeColor.RGB = IIf(k = 2, RGB(14, 165, 233), RGB(3, 105, 161))
        rShp(k).Line.Weight = 2.5
    Next k
    For k = 1 To N_JET
        Set jShp(k) = ws.Shapes.AddShape(MSO_OVAL, cx, cy, 14!, 14!)
        jShp(k).Name = "FX_HOL_HJ_" & CStr(k)
        jShp(k).Fill.Solid
        jShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(125, 211, 252), RGB(2, 132, 199))
        jShp(k).Line.ForeColor.RGB = RGB(255, 255, 255)
        jShp(k).Line.Weight = 1!
    Next k
    Application.ScreenUpdating = True

    For f = 1 To 24
        For k = 1 To N_RIP
            sz = 24! + CSng(((f * 10 + k * 28) Mod 140))
            rShp(k).Width = sz: rShp(k).Height = sz
            rShp(k).Left = cx - sz / 2!: rShp(k).Top = cy - sz / 2!
        Next k
        For k = 1 To N_JET
            prog = CSng((f + (k Mod 5) * 3) Mod 24) / 23!
            If (k Mod 2) = 0 Then
                ' Left-top jet converging into center then splashing outward
                jShp(k).Left = vL + 16! + (cx - vL - 16!) * prog + CSng(Sin(CDbl(k + f)) * 10#)
                jShp(k).Top = vT + 16! + (cy - vT - 16!) * prog
            Else
                ' Right-top jet converging into center
                jShp(k).Left = (vL + vW - 28!) - ((vL + vW - 28!) - cx) * prog + CSng(Cos(CDbl(k + f)) * 10#)
                jShp(k).Top = vT + 16! + (cy - vT - 16!) * prog
            End If
        Next k
        If hasH Then hShp.Top = oT + CSng(Sin(CDbl(f) * 0.55#) * 5.5!)
        DoEvents
        WaitSec 0.042
    Next f
WipeP114:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #115 Gengar Shadow Night (Dark Mode): Shadow Ball & Drifting Phantom Mist ---
Public Sub PlayPkm115ShadowBallMist(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo WipeP115

    Const N_MIST As Long = 8
    Const N_ORB As Long = 10
    Dim mShp(1 To N_MIST) As Shape, mX(1 To N_MIST) As Single, mY(1 To N_MIST) As Single
    Dim oShp(1 To N_ORB) As Shape, core As Shape
    Dim cx As Single, cy As Single, k As Long, f As Long, ang As Double, rad As Double, cSz As Single
    cx = IIf(hasH, oL + oW / 2!, vL + vW * 0.5!)
    cy = IIf(hasH, oT + oH / 2!, vT + vH * 0.5!)

    Application.ScreenUpdating = False
    For k = 1 To N_MIST
        mX(k) = vL + 10! + (vW * 0.8!) * (CSng((k * 37) Mod 89) / 89!)
        mY(k) = vT + 22! + (vH - 60!) * (CSng((k * 23) Mod 61) / 61!)
        Set mShp(k) = ws.Shapes.AddShape(MSO_CLOUD, mX(k), mY(k), 48! + CSng(k Mod 3) * 16!, 28!)
        mShp(k).Name = "FX_HOL_GM_" & CStr(k)
        mShp(k).Fill.Solid
        mShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(168, 85, 247), RGB(109, 40, 217))
        mShp(k).Fill.Transparency = 0.52
        mShp(k).Line.Visible = MSO_FALSE
    Next k
    Set core = ws.Shapes.AddShape(MSO_OVAL, cx - 18!, cy - 18!, 36!, 36!)
    core.Name = "FX_HOL_GB_0"
    core.Fill.Solid
    core.Fill.ForeColor.RGB = RGB(126, 34, 206)
    core.Fill.Transparency = 0.25
    core.Line.ForeColor.RGB = RGB(244, 63, 94)
    core.Line.Weight = 2.5
    For k = 1 To N_ORB
        Set oShp(k) = ws.Shapes.AddShape(MSO_STAR_4, cx, cy, 12!, 12!)
        oShp(k).Name = "FX_HOL_GO_" & CStr(k)
        oShp(k).Fill.Solid
        oShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(244, 63, 94), RGB(216, 180, 254))
        oShp(k).Line.Visible = MSO_FALSE
    Next k
    Application.ScreenUpdating = True

    For f = 1 To 24
        For k = 1 To N_MIST
            mX(k) = mX(k) + CSng(IIf((k Mod 2) = 0, 5.5!, -5.5!))
            If mX(k) > vL + vW - 30! Then mX(k) = vL + 10!
            If mX(k) < vL + 4! Then mX(k) = vL + vW - 56!
            mShp(k).Left = mX(k)
            mShp(k).Top = mY(k) + CSng(Sin(CDbl(f) * 0.3# + CDbl(k)) * 6#)
        Next k
        cSz = 26! + CSng(Abs(Sin(CDbl(f) * 0.45#)) * 34!)
        core.Width = cSz: core.Height = cSz
        core.Left = cx - cSz / 2!: core.Top = cy - cSz / 2!
        For k = 1 To N_ORB
            ang = CDbl(k) * 0.6283# - CDbl(f) * 0.22#
            rad = 18# + CDbl(f) * 4.5#
            oShp(k).Left = cx + CSng(Cos(ang) * rad) - 6!
            oShp(k).Top = cy + CSng(Sin(ang) * rad) - 6!
        Next k
        If hasH Then hShp.Top = oT + CSng(Sin(CDbl(f) * 0.5#) * 6!)
        DoEvents
        WaitSec 0.044
    Next f
WipeP115:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #116 Azumarill Bubble Fairy: Rising Aqua-Pink Bubbles Popping Into Twinkling Fairy Stars ---
Public Sub PlayPkm116AquaFairyBubbles(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo WipeP116

    Const N_BUB As Long = 14
    Dim bShp(1 To N_BUB) As Shape, sShp(1 To N_BUB) As Shape
    Dim bX(1 To N_BUB) As Single, bY(1 To N_BUB) As Single, bSpd(1 To N_BUB) As Single
    Dim k As Long, f As Long, sz As Single

    Application.ScreenUpdating = False
    For k = 1 To N_BUB
        bX(k) = vL + 22! + (vW - 50!) * (CSng((k * 41) Mod 89) / 89!)
        bY(k) = vT + vH - 20! - CSng((k * 23) Mod 120)
        bSpd(k) = 5.5! + CSng(k Mod 3) * 2.4!
        sz = 14! + CSng(k Mod 4) * 5!
        Set bShp(k) = ws.Shapes.AddShape(MSO_OVAL, bX(k), bY(k), sz, sz)
        bShp(k).Name = "FX_HOL_AB_" & CStr(k)
        bShp(k).Fill.Solid
        bShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(56, 189, 248), RGB(244, 114, 182))
        bShp(k).Fill.Transparency = 0.35
        bShp(k).Line.ForeColor.RGB = RGB(255, 255, 255)
        bShp(k).Line.Weight = 1.25

        Set sShp(k) = ws.Shapes.AddShape(MSO_STAR_5, bX(k), bY(k), 13!, 13!)
        sShp(k).Name = "FX_HOL_AS_" & CStr(k)
        sShp(k).Fill.Solid
        sShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(254, 240, 138), RGB(244, 114, 182))
        sShp(k).Line.Visible = MSO_FALSE
        sShp(k).Visible = MSO_FALSE
    Next k
    Application.ScreenUpdating = True

    For f = 1 To 24
        For k = 1 To N_BUB
            bY(k) = bY(k) - bSpd(k)
            If bY(k) < vT + 55! Then
                bShp(k).Visible = MSO_FALSE
                sShp(k).Left = bShp(k).Left
                sShp(k).Top = bY(k)
                sShp(k).Visible = MSO_TRUE
                If bY(k) < vT + 14! Then
                    bY(k) = vT + vH - 22!
                    bShp(k).Visible = MSO_TRUE
                    sShp(k).Visible = MSO_FALSE
                End If
            Else
                bShp(k).Top = bY(k)
                bShp(k).Left = bX(k) + CSng(Sin(CDbl(f) * 0.35# + CDbl(k)) * 10#)
            End If
        Next k
        If hasH Then hShp.Top = oT + CSng(Sin(CDbl(f) * 0.5#) * 5.5!)
        DoEvents
        WaitSec 0.042
    Next f
WipeP116:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #117 Blissey Center Wellness: Soft-Boiled Healing Aura (Expanding Pink-Gold Rings + Floating Hearts & Crosses) ---
Public Sub PlayPkm117SoftBoiledAura(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo WipeP117

    Const N_RING As Long = 3
    Const N_HEAL As Long = 14
    Dim rShp(1 To N_RING) As Shape
    Dim pShp(1 To N_HEAL) As Shape, pX(1 To N_HEAL) As Single, pY(1 To N_HEAL) As Single
    Dim cx As Single, cy As Single, k As Long, f As Long, sz As Single
    cx = IIf(hasH, oL + oW / 2!, vL + vW * 0.5!)
    cy = IIf(hasH, oT + oH / 2!, vT + vH * 0.5!)

    Application.ScreenUpdating = False
    For k = 1 To N_RING
        Set rShp(k) = ws.Shapes.AddShape(MSO_OVAL, cx - 15!, cy - 15!, 30!, 30!)
        rShp(k).Name = "FX_HOL_WR_" & CStr(k)
        rShp(k).Fill.Visible = MSO_FALSE
        rShp(k).Line.Visible = MSO_TRUE
        rShp(k).Line.ForeColor.RGB = IIf(k = 2, RGB(251, 191, 36), RGB(244, 114, 182))
        rShp(k).Line.Weight = 2.5
    Next k
    For k = 1 To N_HEAL
        pX(k) = vL + 24! + (vW - 50!) * (CSng((k * 53) Mod 97) / 97!)
        pY(k) = vT + vH - 22! - CSng((k * 29) Mod 140)
        Set pShp(k) = ws.Shapes.AddShape(IIf((k Mod 2) = 0, MSO_HEART, MSO_CROSS), pX(k), pY(k), 14!, 14!)
        pShp(k).Name = "FX_HOL_WH_" & CStr(k)
        pShp(k).Fill.Solid
        pShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(251, 113, 133), RGB(249, 168, 212))
        pShp(k).Line.Visible = MSO_FALSE
    Next k
    Application.ScreenUpdating = True

    For f = 1 To 24
        For k = 1 To N_RING
            sz = 28! + CSng(((f * 9 + k * 36) Mod 150))
            rShp(k).Width = sz: rShp(k).Height = sz
            rShp(k).Left = cx - sz / 2!: rShp(k).Top = cy - sz / 2!
        Next k
        For k = 1 To N_HEAL
            pY(k) = pY(k) - 4.8!
            If pY(k) < vT + 10! Then pY(k) = vT + vH - 22!
            pShp(k).Top = pY(k)
            pShp(k).Left = pX(k) + CSng(Sin(CDbl(f) * 0.3# + CDbl(k)) * 7#)
        Next k
        If hasH Then hShp.Top = oT + CSng(Sin(CDbl(f) * 0.4#) * 4.5!)
        DoEvents
        WaitSec 0.044
    Next f
WipeP117:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #118 Aggron Steel Blueprint: Iron Tail Shockwave (Silver Diagonal Slash + Cyan-White Welding Sparks) ---
Public Sub PlayPkm118IronTailShockwave(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo WipeP118

    Const N_SPK As Long = 14
    Dim slash As Shape, sShp(1 To N_SPK) As Shape
    Dim sVX(1 To N_SPK) As Single, sVY(1 To N_SPK) As Single
    Dim cx As Single, cy As Single, k As Long, f As Long, ang As Double
    cx = IIf(hasH, oL + oW / 2!, vL + vW * 0.5!)
    cy = IIf(hasH, oT + oH / 2!, vT + vH * 0.5!)

    Application.ScreenUpdating = False
    Set slash = ws.Shapes.AddShape(MSO_ROUNDED_RECT, vL + 10!, vT + 20!, 96!, 10!)
    slash.Name = "FX_HOL_IS_0"
    slash.Rotation = 32
    slash.Fill.Solid
    slash.Fill.ForeColor.RGB = RGB(226, 232, 240)
    slash.Line.ForeColor.RGB = RGB(56, 189, 248)
    slash.Line.Weight = 2!

    For k = 1 To N_SPK
        ang = CDbl(k) * (6.28318# / CDbl(N_SPK))
        sVX(k) = CSng(Cos(ang) * (5.5# + CDbl(k Mod 3) * 2.5#))
        sVY(k) = CSng(Sin(ang) * (5.5# + CDbl(k Mod 3) * 2.5#))
        Set sShp(k) = ws.Shapes.AddShape(IIf((k Mod 2) = 0, MSO_HEXAGON, MSO_STAR_4), cx, cy, 11!, 11!)
        sShp(k).Name = "FX_HOL_IW_" & CStr(k)
        sShp(k).Fill.Solid
        sShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(56, 189, 248), RGB(248, 250, 252))
        sShp(k).Line.ForeColor.RGB = RGB(71, 85, 105)
        sShp(k).Line.Weight = 0.75
    Next k
    Application.ScreenUpdating = True

    For f = 1 To 22
        slash.Left = vL + 10! + (vW - 110!) * (CSng(f) / 22!)
        slash.Top = vT + 14! + (vH * 0.62!) * (CSng(f) / 22!)
        For k = 1 To N_SPK
            sShp(k).Left = cx + sVX(k) * CSng(f) - 5.5!
            sShp(k).Top = cy + sVY(k) * CSng(f) + 0.14! * CSng(f * f) - 5.5!
        Next k
        If hasH Then hShp.Left = oL + CSng(Sin(CDbl(f) * 1.4#) * 4!)
        DoEvents
        WaitSec 0.042
    Next f
WipeP118:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #119 Swampert Hoenn Lagoon: Muddy Surf Surge (Rolling Turquoise Wave + Orange & Aqua Splash Droplets) ---
Public Sub PlayPkm119MuddySurfSurge(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo WipeP119

    Const N_WAVE As Long = 8
    Const N_DROP As Long = 12
    Dim wShp(1 To N_WAVE) As Shape
    Dim dShp(1 To N_DROP) As Shape, dX(1 To N_DROP) As Single, dY(1 To N_DROP) As Single, dVY(1 To N_DROP) As Single
    Dim k As Long, f As Long

    Application.ScreenUpdating = False
    For k = 1 To N_WAVE
        Set wShp(k) = ws.Shapes.AddShape(MSO_OVAL, vL + CSng(k - 1) * (vW / CSng(N_WAVE)), vT + vH - 42!, (vW / CSng(N_WAVE)) + 16!, 28!)
        wShp(k).Name = "FX_HOL_MW_" & CStr(k)
        wShp(k).Fill.Solid
        wShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(2, 132, 199), RGB(14, 165, 233))
        wShp(k).Fill.Transparency = 0.28
        wShp(k).Line.Visible = MSO_FALSE
    Next k
    For k = 1 To N_DROP
        dX(k) = vL + 28! + (vW - 56!) * (CSng((k * 37) Mod 89) / 89!)
        dY(k) = vT + vH - 36!
        dVY(k) = -11! - CSng(k Mod 4) * 2.5!
        Set dShp(k) = ws.Shapes.AddShape(MSO_OVAL, dX(k), dY(k), 12!, 14!)
        dShp(k).Name = "FX_HOL_MD_" & CStr(k)
        dShp(k).Fill.Solid
        dShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, RGB(249, 115, 22), RGB(56, 189, 248))
        dShp(k).Line.Visible = MSO_FALSE
    Next k
    Application.ScreenUpdating = True

    For f = 1 To 24
        For k = 1 To N_WAVE
            wShp(k).Top = (vT + vH - 44!) + CSng(Sin(CDbl(f) * 0.55# + CDbl(k) * 0.85#) * 11#)
        Next k
        For k = 1 To N_DROP
            dY(k) = dY(k) + dVY(k)
            dVY(k) = dVY(k) + 1.15!
            If dY(k) > vT + vH - 20! Then
                dY(k) = vT + vH - 36!
                dVY(k) = -10! - CSng((k + f) Mod 4) * 2.5!
            End If
            dShp(k).Top = dY(k)
            dShp(k).Left = dX(k) + CSng(Sin(CDbl(f) * 0.4# + CDbl(k)) * 8#)
        Next k
        If hasH Then hShp.Top = oT + CSng(Sin(CDbl(f) * 0.55#) * 5.5!)
        DoEvents
        WaitSec 0.042
    Next f
WipeP119:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

' --- #120 Serperior Unova Royalty (BOSS #120): Leaf Storm Coronation (Emerald Vortex + Gold Ribbons + Leaf Crown 120!) ---
Public Sub PlayPkm120LeafStormCoronation(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    CleanupParticles ws
    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH
    On Error GoTo WipeP120

    Const N_LEAF As Long = 16
    Const N_GOLD As Long = 8
    Dim lShp(1 To N_LEAF) As Shape, gShp(1 To N_GOLD) As Shape, crown As Shape
    Dim cx As Single, cy As Single, k As Long, f As Long, ang As Double, rad As Double
    cx = IIf(hasH, oL + oW / 2!, vL + vW * 0.5!)
    cy = IIf(hasH, oT + oH / 2!, vT + vH * 0.5!)

    Application.ScreenUpdating = False
    For k = 1 To N_LEAF
        Set lShp(k) = ws.Shapes.AddShape(MSO_DIAMOND, cx, cy, 16!, 9!)
        lShp(k).Name = "FX_HOL_SL_" & CStr(k)
        lShp(k).Fill.Solid
        lShp(k).Fill.ForeColor.RGB = IIf((k Mod 3) = 0, RGB(16, 185, 129), RGB(4, 120, 87))
        lShp(k).Line.ForeColor.RGB = RGB(254, 240, 138)
        lShp(k).Line.Weight = 0.75
    Next k
    For k = 1 To N_GOLD
        Set gShp(k) = ws.Shapes.AddShape(MSO_STAR_5, cx, cy, 14!, 14!)
        gShp(k).Name = "FX_HOL_SG_" & CStr(k)
        gShp(k).Fill.Solid
        gShp(k).Fill.ForeColor.RGB = IIf((k Mod 4) = 0, RGB(190, 18, 60), RGB(217, 119, 6))
        gShp(k).Line.ForeColor.RGB = RGB(254, 240, 138)
        gShp(k).Line.Weight = 1!
    Next k
    Set crown = ws.Shapes.AddShape(MSO_ROUNDED_RECT, cx - 58!, IIf(hasH, oT - 26!, cy - 52!), 116!, 22!)
    crown.Name = "FX_HOL_SC_120"
    crown.Fill.Solid
    crown.Fill.ForeColor.RGB = RGB(4, 120, 87)
    crown.Line.ForeColor.RGB = RGB(245, 158, 11)
    crown.Line.Weight = 2!
    crown.TextFrame2.TextRange.Text = "CROWN 120!"
    crown.TextFrame2.TextRange.Font.Bold = MSO_TRUE
    crown.TextFrame2.TextRange.Font.Size = 10
    crown.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(254, 240, 138)
    crown.TextFrame2.VerticalAnchor = 3
    crown.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    Application.ScreenUpdating = True

    For f = 1 To 26
        For k = 1 To N_LEAF
            ang = CDbl(k) * 0.3927# + CDbl(f) * 0.28#
            rad = 24# + CDbl(f) * 4.2# + CDbl(k Mod 4) * 9#
            lShp(k).Left = cx + CSng(Cos(ang) * rad) - 8!
            lShp(k).Top = cy + CSng(Sin(ang) * rad * 0.78#) - 4.5!
            lShp(k).Rotation = CSng((f * 18 + k * 22) Mod 360)
        Next k
        For k = 1 To N_GOLD
            ang = CDbl(k) * 0.7854# - CDbl(f) * 0.24#
            rad = 36# + CDbl(Sin(CDbl(f) * 0.25#)) * 38# + CDbl(k Mod 2) * 18#
            gShp(k).Left = cx + CSng(Cos(ang) * rad) - 7!
            gShp(k).Top = cy + CSng(Sin(ang) * rad) - 7!
        Next k
        crown.Top = IIf(hasH, oT - 26!, cy - 52!) + CSng(Sin(CDbl(f) * 0.45#) * 4!)
        If hasH Then hShp.Top = oT - CSng(Abs(Sin(CDbl(f) * 0.38#)) * 6!)
        DoEvents
        WaitSec 0.042
    Next f
WipeP120:
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
End Sub

Public Sub PlayPokemonFinalByMode(ByVal ws As Worksheet, ByVal anchorName As String, ByVal modeTag As String, Optional ByVal isAch As Boolean = False)
    Select Case modeTag
        Case "PKM_111": PlayPkm111ThunderboltSurge ws, anchorName, isAch
        Case "PKM_112": PlayPkm112BlazeInferno ws, anchorName, isAch
        Case "PKM_113": PlayPkm113SolarPetalStorm ws, anchorName, isAch
        Case "PKM_114": PlayPkm114HydroCannonSplash ws, anchorName, isAch
        Case "PKM_115": PlayPkm115ShadowBallMist ws, anchorName, isAch
        Case "PKM_116": PlayPkm116AquaFairyBubbles ws, anchorName, isAch
        Case "PKM_117": PlayPkm117SoftBoiledAura ws, anchorName, isAch
        Case "PKM_118": PlayPkm118IronTailShockwave ws, anchorName, isAch
        Case "PKM_119": PlayPkm119MuddySurfSurge ws, anchorName, isAch
        Case "PKM_120": PlayPkm120LeafStormCoronation ws, anchorName, isAch
    End Select
End Sub

Public Sub BtnAnnualMilestoneFX()
    On Error GoTo SafeExit
    If Not IsFXEnabled() Then Exit Sub
    Dim wsAnn As Worksheet
    Set wsAnn = GetAnchorSheet("ANCHOR_ANNUAL")
    If wsAnn Is Nothing Then Set wsAnn = ActiveSheet
    Dim hMode As String
    hMode = GetHolidayMode()
    Dim msg As String
    msg = GetFxMsg(29)
    If Len(msg) = 0 Then msg = GetFxMsg(22)
    ShowToast wsAnn, msg
    If Left$(hMode, 5) = "CHII_" Then
        PlayChiikawaFinaleByMode wsAnn, "SPR_AHERO_S5", hMode, True
    ElseIf Left$(hMode, 4) = "PKM_" Then
        PlayPokemonFinalByMode wsAnn, "SPR_AHERO_S5", hMode, True
    Else
        PlaySparkleBurst wsAnn, "SPR_AHERO_S5"
    End If
SafeExit:
End Sub

Public Sub PlayCelebrationEffect(ByVal ws As Worksheet, ByVal anchorShapeName As String, _
                                 ByVal defaultMsgRow As Long, Optional ByVal isDemo As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    Dim hMode As String
    hMode = GetHolidayMode()
    Dim toastMsg As String
    If hMode = "XMAS" Then
        toastMsg = GetFxMsg(IIf(isDemo, 30, 29))
        If Len(toastMsg) = 0 Then toastMsg = GetFxMsg(defaultMsgRow)
        ShowToast ws, toastMsg
        PlayHeroBounce ws, anchorShapeName
        PlayChristmasMagicFinale ws, anchorShapeName
    ElseIf hMode = "NEWYEAR" Then
        toastMsg = GetFxMsg(IIf(isDemo, 30, 29))
        If Len(toastMsg) = 0 Then toastMsg = GetFxMsg(defaultMsgRow)
        ShowToast ws, toastMsg
        PlayHeroBounce ws, anchorShapeName
        PlayNewYearFireworksFinale ws, anchorShapeName
    ElseIf hMode = "SHOTA" Then
        toastMsg = GetFxMsg(IIf(isDemo, 30, 29))
        If Len(toastMsg) = 0 Then toastMsg = GetFxMsg(defaultMsgRow)
        ShowToast ws, toastMsg
        PlayShotaFlashFinale ws, anchorShapeName
    ElseIf Left$(hMode, 5) = "CHII_" Then
        toastMsg = GetFxMsg(IIf(isDemo, 30, 29))
        If Len(toastMsg) = 0 Then toastMsg = GetFxMsg(defaultMsgRow)
        ShowToast ws, toastMsg
        PlayChiikawaFinaleByMode ws, anchorShapeName, hMode, False
    ElseIf Left$(hMode, 4) = "PKM_" Then
        toastMsg = GetFxMsg(IIf(isDemo, 30, 29))
        If Len(toastMsg) = 0 Then toastMsg = GetFxMsg(defaultMsgRow)
        ShowToast ws, toastMsg
        PlayPokemonFinalByMode ws, anchorShapeName, hMode, False
    Else
        PlayHeroBounce ws, anchorShapeName
        PlaySparkleBurst ws, anchorShapeName
        ShowToast ws, GetFxMsg(defaultMsgRow)
    End If
End Sub

' =============================================================================
'  EFFECT 3: SLEEK NON-BLOCKING FLOATING TOAST BANNER (O(1) AUTO-DISMISS 2s)
' =============================================================================
Public Sub ShowToast(ByVal ws As Worksheet, ByVal msgText As String)
    If Len(Trim$(msgText)) = 0 Then Exit Sub
    On Error GoTo SafeExit

    If gToastScheduled Then
        On Error Resume Next
        Application.OnTime EarliestTime:=gToastDueTime, Procedure:="DismissToast", Schedule:=False
        gToastScheduled = False
        On Error GoTo SafeExit
    End If

    Dim tLeft As Single, tTop As Single, tW As Single, tH As Single
    If Len(msgText) > 68 Then
        tW = 512!
        tH = 42!
    ElseIf Len(msgText) > 58 Then
        tW = 468!
        tH = 40!
    ElseIf Len(msgText) > 52 Then
        tW = 410!
        tH = 38!
    Else
        tW = 320!
        tH = 34!
    End If

    ' Position cleanly at the BOTTOM-LEFT of ActiveWindow.VisibleRange (right above sheet tabs!)
    On Error Resume Next
    Dim visR As Range
    Set visR = ActiveWindow.VisibleRange
    If Not visR Is Nothing Then
        tLeft = visR.Left + 14!
        tTop = visR.Top + visR.Height - tH - 18!
    Else
        tLeft = 14!
        tTop = ws.Range("A20").Top
    End If
    If tLeft < 10! Then tLeft = 10!
    If tTop < 10! Then tTop = 10!
    On Error GoTo SafeExit

    Dim toast As Shape
    If gToastSheetName = ws.Name And Not gToastShp Is Nothing Then
        On Error Resume Next
        Dim testNm As String
        testNm = gToastShp.Name
        If Err.Number = 0 Then Set toast = gToastShp
        Err.Clear
        On Error GoTo SafeExit
    End If

    If Not toast Is Nothing Then
        ' Ultra-fast O(1) toast reuse repositioned to current bottom-left viewport
        toast.Width = tW
        toast.Height = tH
        toast.TextFrame2.TextRange.Text = msgText
        toast.Top = tTop
        toast.Left = Application.Max(2!, tLeft - 14!)
        toast.Visible = MSO_TRUE
    Else
        If Len(gToastSheetName) > 0 And gToastSheetName <> ws.Name Then
            On Error Resume Next
            ThisWorkbook.Worksheets(gToastSheetName).Shapes("FX_TOAST").Visible = MSO_FALSE
            On Error GoTo SafeExit
        End If
        On Error Resume Next
        ws.Shapes("FX_TOAST").Delete
        On Error GoTo SafeExit

        Set toast = ws.Shapes.AddShape(MSO_ROUNDED_RECT, Application.Max(2!, tLeft - 14!), tTop, tW, tH)
        toast.Name = "FX_TOAST"
        toast.Adjustments(1) = 0.4
        toast.Fill.Solid
        toast.Fill.ForeColor.RGB = GetThemeRgb(3, RGB(110, 60, 80))
        toast.Line.Visible = MSO_TRUE
        toast.Line.ForeColor.RGB = GetThemeRgb(4, RGB(250, 235, 240))
        toast.Line.Weight = 1.25

        With toast.TextFrame2
            .WordWrap = MSO_TRUE
            .VerticalAnchor = 3
            .MarginLeft = 10
            .MarginRight = 10
            .MarginTop = 3
            .MarginBottom = 3
            With .TextRange
                .Text = msgText
                .ParagraphFormat.Alignment = 2
                With .Font
                    .Name = "Segoe UI"
                    .Size = 9.5
                    .Bold = MSO_TRUE
                    .Fill.ForeColor.RGB = RGB(255, 255, 255)
                End With
            End With
        End With
        Set gToastShp = toast
        gToastSheetName = ws.Name
    End If

    ' Gentle 3-step slide-in from bottom-left edge (<45ms total, non-blocking!)
    On Error Resume Next
    Application.ScreenUpdating = True
    toast.Left = Application.Max(2!, tLeft - 8!)
    WaitSec 0.015
    toast.Left = Application.Max(2!, tLeft - 3!)
    WaitSec 0.015
    toast.Left = tLeft
    On Error GoTo SafeExit

    gToastDueTime = Now + TimeSerial(0, 0, 2)
    gToastScheduled = True
    Application.OnTime EarliestTime:=gToastDueTime, Procedure:="DismissToast", Schedule:=True
SafeExit:
End Sub

' =============================================================================
'  PUBLIC: ULTRA-FAST SINGLE-TICK HANDLERS (ZERO _Database WRITES, < 40ms!)
' =============================================================================
Public Sub HandleTrackerTick(ByVal ws As Worksheet, ByVal Target As Range)
    On Error GoTo SafeExit
    gDirtyMonthly = True
    RecordTrackerTickUndo ws, Target

    Dim wsCalc As Worksheet
    Set wsCalc = GetCalcSheet()

    If Target.Cells.CountLarge = 1 Then
        ' Zero-repaint fast-path: only toggles ScreenUpdating if a stage actually changed!
        SyncSingleDayAndHero ws, wsCalc, Target.Column - 2
    Else
        Application.ScreenUpdating = False
        SyncAllMonthlySprites ws, wsCalc
        Application.ScreenUpdating = True
        GoTo SafeExit
    End If

    If Not IsCellChecked(Target.Value2) Then GoTo SafeExit
    If Not IsFXEnabled() Then GoTo SafeExit

    Dim dayPct As Variant
    dayPct = ws.Cells(12, Target.Column).Value2
    Dim hitPerfect As Boolean
    hitPerfect = (IsNumeric(dayPct) And Val(CStr(dayPct)) >= 0.999)

    Dim curBest As Long, prevCel As Long, hitStreak As Long
    curBest = CLng(Val(wsCalc.Range("C11").Value2))
    prevCel = CLng(Val(wsCalc.Range("BA6").Value2))
    hitStreak = 0
    If (curBest = 7 Or curBest = 14 Or curBest = 21 Or curBest = 30) And curBest > prevCel Then
        hitStreak = curBest
        Application.EnableEvents = False
        wsCalc.Range("BA6").Value2 = curBest
        Application.EnableEvents = True
    End If

    Dim heroShpName As String
    heroShpName = GetSlotShapeName("SPR_MHERO_S", gLastMHero)
    If hitPerfect Then
        PlayCelebrationEffect ws, heroShpName, 8, False
    ElseIf hitStreak > 0 Then
        PlayHeroBounce ws, heroShpName
        PlaySparkleBurst ws, heroShpName
        Select Case hitStreak
            Case 7:  ShowToast ws, GetFxMsg(9)
            Case 14: ShowToast ws, GetFxMsg(10)
            Case 21: ShowToast ws, GetFxMsg(11)
            Case 30: ShowToast ws, GetFxMsg(12)
        End Select
    End If
SafeExit:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    ArmCtrlZUndo
End Sub

Public Sub HandleDailyTaskTick(ByVal ws As Worksheet, ByVal Target As Range)
    On Error GoTo SafeExit
    gDirtyDaily = True
    RecordDailyUndo ws

    Dim wsCalc As Worksheet
    Set wsCalc = GetCalcSheet()

    Application.ScreenUpdating = False
    SyncDailyTaskSprite ws, wsCalc
    Application.ScreenUpdating = True

    If Target.Cells.CountLarge <> 1 Then GoTo SafeExit
    If Not IsFXEnabled() Then GoTo SafeExit
    If Not IsCellChecked(Target.Value2) Then GoTo SafeExit

    Dim dtPct As Variant, dtTot As Variant
    dtPct = wsCalc.Range("AN15").Value2
    dtTot = wsCalc.Range("AN14").Value2
    If IsNumeric(dtPct) And IsNumeric(dtTot) Then
        If CLng(dtTot) > 0 And CDbl(dtPct) >= 0.999 Then
            Dim heroShpName As String
            heroShpName = GetSlotShapeName("SPR_DHERO_S", gLastDHero)
            PlayCelebrationEffect ws, heroShpName, 14, False
        End If
    End If
SafeExit:
    Application.ScreenUpdating = True
    ArmCtrlZUndo
End Sub

Public Sub HandleYearlyGoalTick(ByVal ws As Worksheet, ByVal Target As Range)
    On Error GoTo SafeExit
    gDirtyGoals = True
    RecordGoalsUndo ws

    Dim wsCalc As Worksheet
    Set wsCalc = GetCalcSheet()

    Application.ScreenUpdating = False
    SyncGoalsSprite ws, wsCalc
    Application.ScreenUpdating = True

    If Target.Cells.CountLarge <> 1 Then GoTo SafeExit
    If Not IsFXEnabled() Then GoTo SafeExit
    If Not IsCellChecked(Target.Value2) Then GoTo SafeExit

    Dim hitAll As Boolean, ygPct As Variant
    ygPct = wsCalc.Range("AN6").Value2
    hitAll = (IsNumeric(ygPct) And Val(CStr(ygPct)) >= 0.999)

    Dim heroShpName As String
    heroShpName = GetSlotShapeName("SPR_GHERO_S", gLastGHero)
    If hitAll Then
        PlayCelebrationEffect ws, heroShpName, 15, False
    Else
        PlayHeroBounce ws, heroShpName
        ShowToast ws, GetFxMsg(15)
    End If
SafeExit:
    Application.ScreenUpdating = True
    ArmCtrlZUndo
End Sub

' =============================================================================
'  PUBLIC: DEFERRED ANNUAL RECALC, LAZY-FLUSH SYNC & HALL SPOTLIGHT
' =============================================================================
Public Sub HandleSheetActivate(ByVal Sh As Object)
    On Error GoTo SafeExit
    If Not TypeOf Sh Is Worksheet Then Exit Sub
    Dim ws As Worksheet
    Set ws = Sh
    ws.DisplayPageBreaks = False

    Dim wsAnn As Worksheet
    Set wsAnn = GetAnchorSheet("ANCHOR_ANNUAL")
    If wsAnn Is Nothing Then Exit Sub

    If ws.Name <> wsAnn.Name Then
        wsAnn.EnableCalculation = False
        Exit Sub
    End If

    Dim prevCalc As XlCalculation, prevAnim As Boolean
    prevCalc = Application.Calculation
    On Error Resume Next
    prevAnim = Application.EnableAnimations
    Application.EnableAnimations = False
    On Error GoTo SafeExit
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ' Flush any lazy-dirty edits from Monthly / Daily / Goals before refreshing Annual Hall!
    FlushAllDirty

    wsAnn.EnableCalculation = True
    Application.Calculation = prevCalc
    SyncAnnualSprites wsAnn, ThisWorkbook.Worksheets(CALC_SHEET)

    Application.EnableEvents = True
    On Error Resume Next
    Application.EnableAnimations = prevAnim
    On Error GoTo SafeExit
    Application.ScreenUpdating = True

    If IsFXEnabled() Then
        Dim unlockedCnt As Long
        unlockedCnt = CLng(Application.WorksheetFunction.CountIf(wsAnn.Range("H35:H42"), ">=1"))
        If unlockedCnt > 0 Then
            PlayHeroBounce wsAnn, GetSlotShapeName("SPR_AHERO_S", gLastAHero)
        End If
    End If
    Exit Sub

SafeExit:
    Application.EnableEvents = True
    On Error Resume Next
    Application.EnableAnimations = prevAnim
    On Error GoTo 0
    Application.ScreenUpdating = True
End Sub

Public Sub HandleAnnualYearSwitch(ByVal ws As Worksheet)
    On Error GoTo SafeExit
    Dim prevCalc As XlCalculation, prevAnim As Boolean
    prevCalc = Application.Calculation
    On Error Resume Next
    prevAnim = Application.EnableAnimations
    Application.EnableAnimations = False
    On Error GoTo SafeExit
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ws.EnableCalculation = True
    Application.Calculation = prevCalc
    SyncAnnualSprites ws, ThisWorkbook.Worksheets(CALC_SHEET)

SafeExit:
    Application.EnableEvents = True
    On Error Resume Next
    Application.EnableAnimations = prevAnim
    On Error GoTo 0
    Application.ScreenUpdating = True
End Sub

' =============================================================================
'  EFFECT 4: QUICK-ACTION PASTEL PILL BUTTON MACROS (100% PURE ASCII!)
' =============================================================================
Private Sub StepMonthBy(ByVal delta As Long)
    Dim ws As Worksheet
    Set ws = GetAnchorSheet("ANCHOR_TRACKER")
    If ws Is Nothing Then Exit Sub

    Dim curM As Long, curY As Long
    curM = MonthNameToNum(CStr(ws.Range("B3").Value2))
    curY = CLng(Val(ws.Range("B5").Value2))
    If curM = 0 Then curM = 10
    If curY < 2024 Or curY > 2040 Then curY = 2026

    curM = curM + delta
    If curM > 12 Then
        curM = 1
        curY = curY + 1
    ElseIf curM < 1 Then
        curM = 12
        curY = curY - 1
    End If
    If curY < 2024 Then curY = 2024
    If curY > 2040 Then curY = 2040

    Dim prevCalc As XlCalculation
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    ws.Range("B3").Value2 = NumToMonthName(curM)
    ws.Range("B5").Value2 = curY
    HandleMonthlySwitch ws
    If Application.Calculation <> prevCalc Then Application.Calculation = prevCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

Public Sub BtnPrevMonth()
    StepMonthBy -1
End Sub

Public Sub BtnNextMonth()
    StepMonthBy 1
End Sub

Public Sub BtnToggleFX()
    On Error GoTo SafeExit
    Dim wsCalc As Worksheet, wsTr As Worksheet
    Set wsCalc = GetCalcSheet()
    Set wsTr = GetAnchorSheet("ANCHOR_TRACKER")

    Dim newState As Boolean
    gFXCached = False
    newState = Not IsFXEnabled()
    wsCalc.Range("BA1").Value2 = newState
    gFXVal = newState
    gFXCached = True

    If Not wsTr Is Nothing Then
        Dim btn As Shape
        On Error Resume Next
        Set btn = wsTr.Shapes("BTN_FX_TOGGLE")
        On Error GoTo SafeExit
        If Not btn Is Nothing Then
            If newState Then
                btn.TextFrame2.TextRange.Text = GetFxMsg(17)
                btn.Fill.ForeColor.RGB = GetThemeRgb(2, RGB(232, 106, 146))
                btn.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            Else
                btn.TextFrame2.TextRange.Text = GetFxMsg(18)
                btn.Fill.ForeColor.RGB = RGB(229, 231, 235)
                btn.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(75, 85, 99)
            End If
        End If
        If newState Then
            ShowToast wsTr, GetFxMsg(19)
        Else
            ShowToast wsTr, GetFxMsg(20)
        End If
    End If
SafeExit:
End Sub

Private Sub SetDailyTasksDate(ByVal targetDate As Date)
    Dim ws As Worksheet
    Set ws = GetAnchorSheet("ANCHOR_DAILYTASKS")
    If ws Is Nothing Then Exit Sub

    Dim y As Long, m As Long, d As Long
    y = Year(targetDate)
    m = Month(targetDate)
    d = Day(targetDate)
    If y < 2024 Then y = 2024
    If y > 2040 Then y = 2040

    Dim prevCalc As XlCalculation
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    ws.Range("D5").Value2 = d
    ws.Range("E5").Value2 = NumToMonthName(m)
    ws.Range("F5").Value2 = y
    HandleDailyTasksSwitch ws
    If Application.Calculation <> prevCalc Then Application.Calculation = prevCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

Public Sub BtnPrevDay()
    Dim ws As Worksheet
    Set ws = GetAnchorSheet("ANCHOR_DAILYTASKS")
    If ws Is Nothing Then Exit Sub
    Dim curD As Long, curM As Long, curY As Long
    curD = CLng(Val(ws.Range("D5").Value2))
    curM = MonthNameToNum(CStr(ws.Range("E5").Value2))
    curY = CLng(Val(ws.Range("F5").Value2))
    If curM = 0 Or curD < 1 Or curY < 2000 Then Exit Sub
    SetDailyTasksDate DateAdd("d", -1, DateSerial(curY, curM, curD))
End Sub

Public Sub BtnNextDay()
    Dim ws As Worksheet
    Set ws = GetAnchorSheet("ANCHOR_DAILYTASKS")
    If ws Is Nothing Then Exit Sub
    Dim curD As Long, curM As Long, curY As Long
    curD = CLng(Val(ws.Range("D5").Value2))
    curM = MonthNameToNum(CStr(ws.Range("E5").Value2))
    curY = CLng(Val(ws.Range("F5").Value2))
    If curM = 0 Or curD < 1 Or curY < 2000 Then Exit Sub
    SetDailyTasksDate DateAdd("d", 1, DateSerial(curY, curM, curD))
End Sub

Public Sub BtnToday()
    SetDailyTasksDate Date
End Sub

Public Sub BtnDemoFX()
    On Error GoTo SafeExit
    Dim wsG As Worksheet
    Set wsG = GetAnchorSheet("ANCHOR_GUIDE")
    If wsG Is Nothing Then Set wsG = ActiveSheet
    Dim prevFX As Boolean
    prevFX = IsFXEnabled()
    GetCalcSheet().Range("BA1").Value2 = True
    gFXVal = True
    gFXCached = True
    Dim demoShp As String
    demoShp = "Guide_Stage" & CStr(GetMaxStage())
    PlayCelebrationEffect wsG, demoShp, 16, True
    GetCalcSheet().Range("BA1").Value2 = prevFX
    gFXVal = prevFX
SafeExit:
End Sub

' =============================================================================
'  1-CLICK CUSTOM `_Assets` SPRITE SYNC MACRO (`SyncSpritesFromAssets`)
'  Allows users who replace custom PNGs in `_Assets!B2:B7` (or B2:B8) to refresh
'  ALL native pre-placed sprite stacks across all 5 visible tabs in 1 click!
' =============================================================================
Private Sub ReplaceSheetSpritesFromAssets(ByVal ws As Worksheet, ByRef assetShp() As Shape)
    Dim maxS As Long
    maxS = GetMaxStage()
    Dim targets() As String
    Dim tStage() As Long
    Dim tL() As Single, tT() As Single, tW() As Single, tH() As Single
    Dim tVis() As Long
    Dim cnt As Long
    cnt = 0

    Dim shp As Shape, nm As String, stChar As String, stIdx As Long
    For Each shp In ws.Shapes
        nm = shp.Name
        stIdx = -1
        If Left$(nm, 4) = "SPR_" And InStr(nm, "_S") > 0 Then
            stChar = Right$(nm, 1)
            If stChar >= "0" And stChar <= CStr(maxS) Then stIdx = CLng(stChar)
        ElseIf Left$(nm, 11) = "Guide_Stage" Then
            stChar = Right$(nm, 1)
            If stChar >= "0" And stChar <= CStr(maxS) Then stIdx = CLng(stChar)
        End If
        If stIdx >= 0 And stIdx <= maxS Then
            If Not assetShp(stIdx) Is Nothing Then
                cnt = cnt + 1
                ReDim Preserve targets(1 To cnt)
                ReDim Preserve tStage(1 To cnt)
                ReDim Preserve tL(1 To cnt)
                ReDim Preserve tT(1 To cnt)
                ReDim Preserve tW(1 To cnt)
                ReDim Preserve tH(1 To cnt)
                ReDim Preserve tVis(1 To cnt)
                targets(cnt) = nm
                tStage(cnt) = stIdx
                tL(cnt) = shp.Left
                tT(cnt) = shp.Top
                tW(cnt) = shp.Width
                tH(cnt) = shp.Height
                tVis(cnt) = shp.Visible
            End If
        End If
    Next shp

    If cnt = 0 Then Exit Sub

    Dim prevVis As XlSheetVisibility
    prevVis = ws.Visible
    ws.Visible = xlSheetVisible
    On Error Resume Next
    ws.Unprotect ""
    On Error GoTo 0
    ws.Activate

    Dim i As Long, k As Long
    Dim newShp As Shape
    For k = 0 To maxS
        If Not assetShp(k) Is Nothing Then
            assetShp(k).Copy
            For i = 1 To cnt
                If tStage(i) = k Then
                    ws.Paste
                    Set newShp = ws.Shapes(ws.Shapes.Count)
                    newShp.Line.Visible = MSO_FALSE
                    newShp.LockAspectRatio = MSO_TRUE
                    newShp.Width = tW(i)
                    If newShp.Height > tH(i) Then newShp.Height = tH(i)
                    newShp.Left = tL(i) + (tW(i) - newShp.Width) / 2!
                    newShp.Top = tT(i) + (tH(i) - newShp.Height) / 2!
                    newShp.Placement = xlMoveAndSize
                    newShp.Visible = tVis(i)
                    On Error Resume Next
                    ws.Shapes(targets(i)).Delete
                    On Error GoTo 0
                    newShp.Name = targets(i)
                End If
            Next i
        End If
    Next k
    Application.CutCopyMode = False
    ws.Visible = prevVis
End Sub

Public Sub SyncSpritesFromAssets()
    On Error GoTo Cleanup
    Dim wsAssets As Worksheet
    Set wsAssets = ThisWorkbook.Worksheets(ASSETS_SHEET)
    Dim maxS As Long
    maxS = GetMaxStage()

    Dim prevCalc As XlCalculation, prevAnim As Boolean, prevActive As Worksheet
    Set prevActive = ActiveSheet
    prevCalc = Application.Calculation
    On Error Resume Next
    prevAnim = Application.EnableAnimations
    Application.EnableAnimations = False
    On Error GoTo Cleanup
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim prevAssVis As XlSheetVisibility
    prevAssVis = wsAssets.Visible
    wsAssets.Visible = xlSheetVisible

    ' Locate user shapes in `_Assets!B2:B(2+maxS)` (stage 0..maxS)
    Dim assetShp(0 To 7) As Shape
    Dim shp As Shape, rr As Long
    For Each shp In wsAssets.Shapes
        If Left$(shp.Name, 4) <> "BTN_" Then
            rr = shp.TopLeftCell.Row
            If rr >= 2 And rr <= (2 + maxS) And shp.TopLeftCell.Column <= 3 Then
                Set assetShp(rr - 2) = shp
            End If
        End If
    Next shp

    Dim anchors As Variant, idx As Long, wsT As Worksheet
    anchors = Array("ANCHOR_GUIDE", "ANCHOR_TRACKER", "ANCHOR_DAILYTASKS", "ANCHOR_GOALS", "ANCHOR_ANNUAL")
    For idx = LBound(anchors) To UBound(anchors)
        Set wsT = GetAnchorSheet(CStr(anchors(idx)))
        If Not wsT Is Nothing Then
            ReplaceSheetSpritesFromAssets wsT, assetShp
        End If
    Next idx

    wsAssets.Visible = prevAssVis
    If Not prevActive Is Nothing Then
        If prevActive.Visible = xlSheetVisible Then prevActive.Activate
    End If

    ResetSpriteCaches
    Dim wsCalc As Worksheet
    Set wsCalc = ThisWorkbook.Worksheets(CALC_SHEET)
    Set wsT = GetAnchorSheet("ANCHOR_TRACKER")
    If Not wsT Is Nothing Then SyncAllMonthlySprites wsT, wsCalc
    Set wsT = GetAnchorSheet("ANCHOR_DAILYTASKS")
    If Not wsT Is Nothing Then SyncDailyTaskSprite wsT, wsCalc
    Set wsT = GetAnchorSheet("ANCHOR_GOALS")
    If Not wsT Is Nothing Then SyncGoalsSprite wsT, wsCalc
    Set wsT = GetAnchorSheet("ANCHOR_ANNUAL")
    If Not wsT Is Nothing Then SyncAnnualSprites wsT, wsCalc

Cleanup:
    ProtectVisibleSheets
    Application.Calculation = prevCalc
    Application.EnableEvents = True
    On Error Resume Next
    Application.EnableAnimations = prevAnim
    On Error GoTo 0
    Application.ScreenUpdating = True
    If Not ActiveSheet Is Nothing Then
        ShowToast ActiveSheet, GetFxMsg(23)
    End If
End Sub

' =============================================================================
'  PUBLIC: MONTHLY SWITCH (B3 Month / B5 Year -> SUB-150ms O(1) TURBO SWAP!)
' =============================================================================
Public Sub HandleMonthlySwitch(ByVal ws As Worksheet)
    Dim prevCalc As XlCalculation, prevAnim As Boolean
    Dim didSwitch As Boolean
    didSwitch = False

    On Error GoTo Cleanup
    prevCalc = Application.Calculation
    On Error Resume Next
    prevAnim = Application.EnableAnimations
    Application.EnableAnimations = False
    On Error GoTo Cleanup
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    ws.DisplayPageBreaks = False

    Dim wsCalc As Worksheet, wsDb As Worksheet
    Set wsCalc = ThisWorkbook.Worksheets(CALC_SHEET)
    Set wsDb = ThisWorkbook.Worksheets(DB_SHEET)

    Dim newM As Long, newY As Long
    newM = MonthNameToNum(CStr(ws.Range("B3").Value2))
    newY = CLng(Val(ws.Range("B5").Value2))
    If newM = 0 Or newY < 2000 Or newY > 2100 Then GoTo Cleanup

    Dim newKey As String, lastKey As String
    newKey = Format$(newY, "0000") & "-" & Format$(newM, "00")
    lastKey = KeyToString(wsCalc.Range("AN2").Value2)
    If lastKey = newKey Then GoTo Cleanup

    EnsureDbIndexes wsDb

    Dim curNames As Variant, curGoals As Variant, curGrid As Variant
    curNames = ws.Range("B17:B36").Value2
    curGoals = ws.Range("AI17:AI36").Value2
    curGrid = ws.Range("C17:AG36").Value2

    Dim r As Long, d As Long
    If Len(lastKey) = 7 Then
        If gDirtyMonthly Or ColLookup(gMonthIndex, lastKey) = 0 Then
            Dim saveGrid(1 To N_HABITS, 1 To 31) As Boolean
            For r = 1 To N_HABITS
                For d = 1 To 31
                    saveGrid(r, d) = IsCellChecked(curGrid(r, d))
                Next d
            Next r
            SaveMonthBlock wsDb, lastKey, curNames, curGoals, saveGrid
        End If
        gDirtyMonthly = False
    End If

    Dim srcRow As Long
    srcRow = ColLookup(gMonthIndex, newKey)
    Dim loadGrid(1 To N_HABITS, 1 To 31) As Variant
    Dim gridChanged As Boolean
    gridChanged = False

    If srcRow > 0 Then
        Dim srcBlock As Variant
        srcBlock = wsDb.Cells(srcRow, 1).Resize(N_HABITS, 35).Value2
        Dim loadNames(1 To N_HABITS, 1 To 1) As Variant
        Dim loadGoals(1 To N_HABITS, 1 To 1) As Variant
        Dim hasAnyName As Boolean, namesDiff As Boolean, goalsDiff As Boolean
        hasAnyName = False: namesDiff = False: goalsDiff = False

        For r = 1 To N_HABITS
            loadNames(r, 1) = srcBlock(r, 3)
            loadGoals(r, 1) = srcBlock(r, 4)
            If Len(Trim$(CStr(srcBlock(r, 3)))) > 0 Then hasAnyName = True
            If CStr(curNames(r, 1)) <> CStr(loadNames(r, 1)) Then namesDiff = True
            If CStr(curGoals(r, 1)) <> CStr(loadGoals(r, 1)) Then goalsDiff = True
            For d = 1 To 31
                If r <= N_FORM_ROWS Then
                    loadGrid(r, d) = IsCellChecked(srcBlock(r, 4 + d))
                    If IsCellChecked(curGrid(r, d)) <> CBool(loadGrid(r, d)) Then gridChanged = True
                Else
                    If IsCellChecked(srcBlock(r, 4 + d)) Then
                        loadGrid(r, d) = ChrW$(10003)
                    Else
                        loadGrid(r, d) = ""
                    End If
                    If CStr(curGrid(r, d)) <> CStr(loadGrid(r, d)) Then gridChanged = True
                End If
            Next d
        Next r

        If hasAnyName And namesDiff Then ws.Range("B17:B36").Value2 = loadNames
        If hasAnyName And goalsDiff Then ws.Range("AI17:AI36").Value2 = loadGoals
        If gridChanged Then ws.Range("C17:AG36").Value2 = loadGrid
    Else
        For r = 1 To N_HABITS
            For d = 1 To 31
                If r <= N_FORM_ROWS Then
                    loadGrid(r, d) = False
                    If IsCellChecked(curGrid(r, d)) Then gridChanged = True
                Else
                    loadGrid(r, d) = ""
                    If Len(CStr(curGrid(r, d))) > 0 Then gridChanged = True
                End If
            Next d
        Next r
        If gridChanged Then ws.Range("C17:AG36").Value2 = loadGrid
    End If

    wsCalc.Range("AN2").NumberFormat = "@"
    wsCalc.Range("AN2").Value2 = newKey
    wsCalc.Range("BA6").Value2 = 0

    ' Single native incremental calc while ScreenUpdating = False -> then O(1) sprite diff!
    Application.Calculation = xlCalculationAutomatic
    SyncAllMonthlySprites ws, wsCalc
    CaptureTrackerSnapshot ws
    gUndoReady = False

    didSwitch = True
    If IsFXEnabled() Then
        ShowToast ws, GetFxMsg(13)
    End If

Cleanup:
    If Application.Calculation <> xlCalculationAutomatic Then Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    On Error Resume Next
    Application.EnableAnimations = prevAnim
    On Error GoTo 0
    Application.ScreenUpdating = True
End Sub

' =============================================================================
'  PUBLIC: YEARLY GOALS SWITCH (I2 Year -> SUB-150ms O(1) TURBO SWAP!)
' =============================================================================
Public Sub HandleYearlyGoalsSwitch(ByVal ws As Worksheet)
    Dim prevCalc As XlCalculation, prevAnim As Boolean

    On Error GoTo Cleanup
    prevCalc = Application.Calculation
    On Error Resume Next
    prevAnim = Application.EnableAnimations
    Application.EnableAnimations = False
    On Error GoTo Cleanup
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    ws.DisplayPageBreaks = False

    Dim wsCalc As Worksheet, wsDb As Worksheet
    Set wsCalc = ThisWorkbook.Worksheets(CALC_SHEET)
    Set wsDb = ThisWorkbook.Worksheets(DB_SHEET)

    Dim oldYr As Long, newYr As Long
    oldYr = CLng(Val(wsCalc.Range("AN3").Value2))
    newYr = CLng(Val(ws.Range("I2").Value2))
    If newYr < 2000 Or newYr > 2100 Or oldYr = newYr Then GoTo Cleanup

    EnsureDbIndexes wsDb

    If oldYr >= 2000 Then
        If gDirtyGoals Or ColLookup(gGoalsIndex, CStr(oldYr)) = 0 Then
            SaveGoalsBlock wsDb, oldYr, ws.Range("B6:F25").Value2
        End If
        gDirtyGoals = False
    End If

    Dim srcYGRow As Long
    srcYGRow = ColLookup(gGoalsIndex, CStr(newYr))
    Dim loadYG(1 To N_GOALS, 1 To 5) As Variant
    Dim i As Long
    If srcYGRow > 0 Then
        Dim srcYG As Variant
        srcYG = wsDb.Cells(srcYGRow, 47).Resize(N_GOALS, 7).Value2
        For i = 1 To N_GOALS
            loadYG(i, 1) = IsCellChecked(srcYG(i, 3))
            loadYG(i, 2) = srcYG(i, 4)
            loadYG(i, 3) = srcYG(i, 5)
            loadYG(i, 4) = srcYG(i, 6)
            loadYG(i, 5) = srcYG(i, 7)
        Next i
    Else
        For i = 1 To N_GOALS
            loadYG(i, 1) = False
            loadYG(i, 2) = ""
            loadYG(i, 3) = ""
            loadYG(i, 4) = ""
            loadYG(i, 5) = ""
        Next i
    End If
    ws.Range("B6:F25").Value2 = loadYG
    wsCalc.Range("AN3").Value2 = newYr

    Application.Calculation = xlCalculationAutomatic
    SyncGoalsSprite ws, wsCalc
    CaptureGoalsSnapshot ws
    gUndoReady = False

Cleanup:
    If Application.Calculation <> xlCalculationAutomatic Then Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    On Error Resume Next
    Application.EnableAnimations = prevAnim
    On Error GoTo 0
    Application.ScreenUpdating = True
End Sub

' =============================================================================
'  PUBLIC: DAILY TASKS DATE SWITCH (D5:F5 -> SUB-150ms O(1) TURBO SWAP!)
' =============================================================================
Public Sub HandleDailyTasksSwitch(ByVal ws As Worksheet)
    Dim prevCalc As XlCalculation, prevAnim As Boolean
    Dim didDateSwitch As Boolean
    didDateSwitch = False

    On Error GoTo Cleanup
    prevCalc = Application.Calculation
    On Error Resume Next
    prevAnim = Application.EnableAnimations
    Application.EnableAnimations = False
    On Error GoTo Cleanup
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    ws.DisplayPageBreaks = False

    Dim wsCalc As Worksheet, wsDb As Worksheet
    Set wsCalc = ThisWorkbook.Worksheets(CALC_SHEET)
    Set wsDb = ThisWorkbook.Worksheets(DB_SHEET)

    Dim newDay As Long, newMonth As Long, newYear As Long
    newDay = CLng(Val(ws.Range("D5").Value2))
    newMonth = MonthNameToNum(CStr(ws.Range("E5").Value2))
    newYear = CLng(Val(ws.Range("F5").Value2))
    If newDay < 1 Or newMonth = 0 Or newYear < 2000 Or newYear > 2100 Then GoTo Cleanup

    Dim maxDay As Long
    maxDay = Day(DateSerial(newYear, newMonth + 1, 0))
    If newDay > maxDay Then
        newDay = maxDay
        ws.Range("D5").Value2 = newDay
    End If

    Dim newKey As String, lastKey As String
    newKey = Format$(newYear, "0000") & "-" & Format$(newMonth, "00") & "-" & Format$(newDay, "00")
    lastKey = KeyToString(wsCalc.Range("AN12").Value2)
    If lastKey = newKey Then GoTo Cleanup

    EnsureDbIndexes wsDb

    If Len(lastKey) = 10 Then
        If gDirtyDaily Or ColLookup(gDailyIndex, lastKey) = 0 Then
            SaveDailyBlock wsDb, lastKey, ws.Range("B9:F28").Value2, ws.Range("B31").Value2
        End If
        gDirtyDaily = False
    End If

    Dim srcRow As Long
    srcRow = ColLookup(gDailyIndex, newKey)
    Dim loadTasks(1 To N_TASKS, 1 To 5) As Variant
    Dim loadNote As Variant
    Dim i As Long
    If srcRow > 0 Then
        Dim srcArr As Variant
        srcArr = wsDb.Cells(srcRow, 59).Resize(N_TASKS, 8).Value2
        For i = 1 To N_TASKS
            loadTasks(i, 1) = IsCellChecked(srcArr(i, 3))
            loadTasks(i, 2) = srcArr(i, 4)
            loadTasks(i, 3) = srcArr(i, 5)
            loadTasks(i, 4) = srcArr(i, 6)
            loadTasks(i, 5) = srcArr(i, 7)
        Next i
        loadNote = srcArr(1, 8)
    Else
        For i = 1 To N_TASKS
            loadTasks(i, 1) = False
            loadTasks(i, 2) = ""
            loadTasks(i, 3) = ""
            loadTasks(i, 4) = ""
            loadTasks(i, 5) = ""
        Next i
        loadNote = ""
    End If

    ws.Range("B9:F28").Value2 = loadTasks
    ws.Range("B31").Value2 = loadNote
    wsCalc.Range("AN12").NumberFormat = "@"
    wsCalc.Range("AN12").Value2 = newKey

    Application.Calculation = xlCalculationAutomatic
    SyncDailyTaskSprite ws, wsCalc
    CaptureDailySnapshot ws
    gUndoReady = False

    didDateSwitch = True
    If IsFXEnabled() Then
        ShowToast ws, GetFxMsg(21)
    End If

Cleanup:
    If Application.Calculation <> xlCalculationAutomatic Then Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    On Error Resume Next
    Application.EnableAnimations = prevAnim
    On Error GoTo 0
    Application.ScreenUpdating = True
End Sub
