Attribute VB_Name = "modFocusClock"
Option Explicit

' =============================================================================
'  modFocusClock -- Version 2 Editorial Habit & Focus Studio Engine
'  ---------------------------------------------------------------------------
'  - 100% PURE ASCII VBA (all Vietnamese captions live in hidden _Calc!E8:E16).
'  - 64-bit PtrSafe Win32 APIs (mciSendStringA for MP3/WAV + QPC/Sleep for
'    silky 60 FPS subtle mascot motion) with 32-bit & macOS fallback.
'  - Non-blocking Application.OnTime countdown timer (15p / 25p / 50p).
'  - Subtle Mascot micro-motion (5pt EaseOutBack lift & exact 100% restore;
'    ZERO particles, ZERO fireworks, ZERO toasts, ZERO layout drift!).
'  - Top Pill Navigation + Zen Mode + guaranteed SafeCloseCleanup on close.
' =============================================================================

#If Mac Then
    ' macOS uses native VBA Timer + Beep fallback
#ElseIf VBA7 Then
    Private Declare PtrSafe Function mciSendStringA Lib "winmm.dll" ( _
        ByVal lpstrCommand As String, _
        ByVal lpstrReturnString As String, _
        ByVal uReturnLength As Long, _
        ByVal hwndCallback As LongPtr) As Long
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
    Private Declare PtrSafe Sub WinSleep Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Function mciSendStringA Lib "winmm.dll" ( _
        ByVal lpstrCommand As String, _
        ByVal lpstrReturnString As String, _
        ByVal uReturnLength As Long, _
        ByVal hwndCallback As Long) As Long
    Private Declare Function GetTickCount Lib "kernel32" () As Long
    Private Declare Sub WinSleep Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
#End If

Private Const CALC_SH As String = "_Calc"
Private Const PI_VAL As Double = 3.14159265358979

' ---- Focus Timer State ----
Private gTotalSec As Long
Private gRemSec As Long
Private gTimerActive As Boolean
Private gNextTick As Double
Private gNextProc As String

' ---- Audio (MCI) State ----
Private gAudioLoaded As Boolean
Private gAudioPlaying As Boolean
Private gAudioPaused As Boolean
Private gAudioTrackName As String

' ---- Subtle Motion & Zen State ----
Private gPerfFreq As Double
Private gPerfInit As Boolean
Private gAnimatingMascot As Boolean
Private gZenActive As Boolean

' ---- Audit Telemetry ----
Public gLastMascotAnimOk As Boolean
Public gLastMascotDelta As Double

' =============================================================================
'  1. HELPERS (PURE-ASCII ANCHORS, CAPTIONS, WIN32 TIMING, EASING)
' =============================================================================
Private Function GetCalc() As Worksheet
    On Error Resume Next
    Set GetCalc = ThisWorkbook.Worksheets(CALC_SH)
    On Error GoTo 0
End Function

Private Function GetAnchorSheet(ByVal anchorName As String) As Worksheet
    On Error Resume Next
    Set GetAnchorSheet = ThisWorkbook.Names(anchorName).RefersToRange.Worksheet
    On Error GoTo 0
End Function

Private Function GetCaption(ByVal rowIdx As Long, ByVal fallbackTxt As String) As String
    On Error Resume Next
    Dim wsC As Worksheet, v As Variant
    Set wsC = GetCalc()
    If Not wsC Is Nothing Then v = wsC.Cells(rowIdx, 5).Value2
    If Len(CStr(v)) > 0 Then
        GetCaption = CStr(v)
    Else
        GetCaption = fallbackTxt
    End If
    On Error GoTo 0
End Function

Private Sub EnsureWritable(ByVal ws As Worksheet)
    On Error Resume Next
    If ws.ProtectContents Then
        ws.Protect Password:="", DrawingObjects:=False, Contents:=True, _
                   Scenarios:=False, UserInterfaceOnly:=True, AllowFormattingCells:=False
    End If
    On Error GoTo 0
End Sub

Private Function NowSec() As Double
    On Error GoTo FallbackT
#If Mac Then
    NowSec = CDbl(Timer)
    Exit Function
#ElseIf VBA7 Then
    Dim f As Currency, c As Currency
    If Not gPerfInit Then
        If QueryPerformanceFrequency(f) <> 0 And f > 0 Then
            gPerfFreq = CDbl(f)
        Else
            gPerfFreq = 0#
        End If
        gPerfInit = True
    End If
    If gPerfFreq > 0# Then
        QueryPerformanceCounter c
        NowSec = CDbl(c) / gPerfFreq
        Exit Function
    End If
#Else
    NowSec = CDbl(GetTickCount()) / 1000#
    Exit Function
#End If
FallbackT:
    NowSec = CDbl(Timer)
End Function

Private Sub SleepMs(ByVal ms As Long)
    If ms < 1 Then ms = 1
    If ms > 40 Then ms = 40
#If Mac Then
    Dim tEnd As Double
    tEnd = Timer + (CDbl(ms) / 1000#)
    Do While Timer < tEnd
        DoEvents
    Loop
#Else
    On Error Resume Next
    WinSleep ms
    DoEvents
    On Error GoTo 0
#End If
End Sub

Public Function EaseOutBack(ByVal t As Double) As Double
    Const C1 As Double = 1.70158
    Const C3 As Double = 2.70158
    Dim u As Double
    If t <= 0# Then
        u = -1#
    ElseIf t >= 1# Then
        u = 0#
    Else
        u = t - 1#
    End If
    EaseOutBack = 1# + C3 * (u * u * u) + C1 * (u * u)
End Function

Private Function FormatMMSS(ByVal totalSeconds As Long) As String
    If totalSeconds < 0 Then totalSeconds = 0
    Dim mins As Long, secs As Long
    mins = totalSeconds \ 60
    secs = totalSeconds Mod 60
    FormatMMSS = Format$(mins, "00") & ":" & Format$(secs, "00")
End Function

Private Sub InitTimerDefaults()
    If gTotalSec <= 0 Then
        gTotalSec = 25 * 60
        gRemSec = gTotalSec
    End If
End Sub

Private Sub UpdateClockDisplay(ByVal statusRow As Long, ByVal fallbackStatus As String)
    On Error GoTo SafeExit
    Dim ws As Worksheet
    Set ws = GetAnchorSheet("ANCHOR_V2_STUDIO")
    If ws Is Nothing Then Exit Sub
    EnsureWritable ws
    Dim prevEv As Boolean
    prevEv = Application.EnableEvents
    Application.EnableEvents = False
    ws.Range("C5").NumberFormat = "@"
    ws.Range("C5").Value2 = FormatMMSS(gRemSec)
    ws.Range("C9").Value2 = GetCaption(statusRow, fallbackStatus)
    Application.EnableEvents = prevEv
SafeExit:
    Application.EnableEvents = True
End Sub

Private Sub ScheduleNextTick()
    On Error Resume Next
    If gNextTick > 0# And Len(gNextProc) > 0 Then
        Application.OnTime EarliestTime:=gNextTick, Procedure:=gNextProc, Schedule:=False
    End If
    gNextProc = "'" & ThisWorkbook.Name & "'!modFocusClock.OnFocusTick"
    gNextTick = Now + TimeSerial(0, 0, 1)
    gTimerActive = True
    Application.OnTime EarliestTime:=gNextTick, Procedure:=gNextProc, Schedule:=True
    On Error GoTo 0
End Sub

Public Sub StopFocusTimer()
    gTimerActive = False
    On Error Resume Next
    If gNextTick > 0# And Len(gNextProc) > 0 Then
        Application.OnTime EarliestTime:=gNextTick, Procedure:=gNextProc, Schedule:=False
    End If
    On Error GoTo 0
    gNextTick = 0#
    gNextProc = ""
End Sub

' =============================================================================
'  2. NON-BLOCKING FOCUS COUNTDOWN TIMER (15p / 25p / 50p)
' =============================================================================
Private Sub SetTimerMinutes(ByVal mins As Long)
    StopFocusTimer
    gTotalSec = mins * 60
    gRemSec = gTotalSec
    UpdateClockDisplay 8, "Ready"
End Sub

Public Sub SetTimer15()
    SetTimerMinutes 15
End Sub

Public Sub SetTimer25()
    SetTimerMinutes 25
End Sub

Public Sub SetTimer50()
    SetTimerMinutes 50
End Sub

Public Sub StartTimer()
    On Error GoTo SafeExit
    InitTimerDefaults
    If gRemSec <= 0 Then gRemSec = gTotalSec
    gTimerActive = True
    UpdateClockDisplay 9, "Focusing..."
    ScheduleNextTick
SafeExit:
End Sub

Public Sub PauseTimer()
    On Error GoTo SafeExit
    InitTimerDefaults
    StopFocusTimer
    UpdateClockDisplay 10, "Paused"
SafeExit:
End Sub

Public Sub ResetTimer()
    On Error GoTo SafeExit
    InitTimerDefaults
    StopFocusTimer
    gRemSec = gTotalSec
    UpdateClockDisplay 8, "Ready"
SafeExit:
End Sub

Public Sub OnFocusTick()
    If Not gTimerActive Then Exit Sub
    On Error GoTo SafeExit

    If gRemSec > 0 Then
        gRemSec = gRemSec - 1
    End If

    If gRemSec <= 0 Then
        gRemSec = 0
        StopFocusTimer
        UpdateClockDisplay 11, "Focus Complete"

        ' Increment Focus Session & Minutes counters in _Calc!C20:C21
        Dim wsC As Worksheet
        Set wsC = GetCalc()
        If Not wsC Is Nothing Then
            Dim prevEv As Boolean
            prevEv = Application.EnableEvents
            Application.EnableEvents = False
            wsC.Range("C20").Value2 = CLng(Val(wsC.Range("C20").Value2)) + 1
            wsC.Range("C21").Value2 = CLng(Val(wsC.Range("C21").Value2)) + (gTotalSec \ 60)
            Application.EnableEvents = prevEv
        End If

        PlaySoftChime
        AnimateMascotSubtle
        Exit Sub
    End If

    UpdateClockDisplay 9, "Focusing..."
    ScheduleNextTick
SafeExit:
End Sub

Public Sub TimerTick()
    OnFocusTick
End Sub

Public Function GetTimerDisplayText() As String
    InitTimerDefaults
    GetTimerDisplayText = FormatMMSS(gRemSec)
End Function

Public Function IsTimerRunning() As Boolean
    IsTimerRunning = gTimerActive
End Function

' =============================================================================
'  3. NATIVE WIN32 MCI AUDIO PLAYER (.MP3 / .WAV + SOFT_CHIME.WAV)
' =============================================================================
Private Sub MciExec(ByVal cmd As String)
#If Mac Then
    ' No MCI on macOS
#Else
    On Error Resume Next
    Dim retBuf As String
    retBuf = Space$(128)
    mciSendStringA cmd, retBuf, Len(retBuf), 0
    On Error GoTo 0
#End If
End Sub

Private Function FindChimePath() As String
    On Error Resume Next
    Dim baseDir As String, cand As String
    baseDir = ThisWorkbook.Path
    If Len(baseDir) = 0 Then Exit Function

    cand = baseDir & "\soft_chime.wav"
    If Len(Dir$(cand)) > 0 Then FindChimePath = cand: Exit Function

    cand = baseDir & "\audio\soft_chime.wav"
    If Len(Dir$(cand)) > 0 Then FindChimePath = cand: Exit Function

    cand = baseDir & "\..\audio\soft_chime.wav"
    If Len(Dir$(cand)) > 0 Then FindChimePath = cand: Exit Function
    On Error GoTo 0
End Function

Public Sub PlaySoftChime()
    On Error Resume Next
    Dim p As String
    p = FindChimePath()
#If Mac Then
    Beep
#Else
    If Len(p) > 0 Then
        MciExec "close v2chime"
        MciExec "open """ & p & """ type waveaudio alias v2chime"
        MciExec "play v2chime from 0"
    Else
        Beep
    End If
#End If
    On Error GoTo 0
End Sub

Private Sub UpdateAudioLabel(ByVal rowIdx As Long, ByVal trackName As String)
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = GetAnchorSheet("ANCHOR_V2_STUDIO")
    If ws Is Nothing Then Exit Sub
    EnsureWritable ws
    Dim prevEv As Boolean
    prevEv = Application.EnableEvents
    Application.EnableEvents = False
    If Len(trackName) > 0 Then
        ws.Range("J11").Value2 = GetCaption(rowIdx, "Audio: ") & trackName
    Else
        ws.Range("J11").Value2 = GetCaption(12, "Audio: No file selected")
    End If
    Application.EnableEvents = prevEv
    On Error GoTo 0
End Sub

Public Sub PickAndPlayMusic()
    On Error GoTo SafeExit
#If Mac Then
    Beep
    Exit Sub
#Else
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.Title = "Select Focus Music (.mp3 / .wav)"
    fd.AllowMultiSelect = False
    fd.Filters.Clear
    fd.Filters.Add "Audio Files", "*.mp3;*.wav;*.m4a"
    If fd.Show <> -1 Then Exit Sub

    Dim fPath As String, slashPos As Long
    fPath = fd.SelectedItems(1)
    slashPos = InStrRev(fPath, "\")
    If slashPos > 0 Then
        gAudioTrackName = Mid$(fPath, slashPos + 1)
    Else
        gAudioTrackName = fPath
    End If
    If Len(gAudioTrackName) > 34 Then
        gAudioTrackName = Left$(gAudioTrackName, 31) & "..."
    End If

    MciExec "stop v2bgm"
    MciExec "close v2bgm"
    MciExec "open """ & fPath & """ type mpegvideo alias v2bgm"
    MciExec "play v2bgm repeat"
    gAudioLoaded = True
    gAudioPlaying = True
    gAudioPaused = False
    UpdateAudioLabel 13, gAudioTrackName
#End If
SafeExit:
End Sub

Public Sub ToggleMusicPause()
    On Error GoTo SafeExit
    If Not gAudioLoaded Then
        PickAndPlayMusic
        Exit Sub
    End If
    If gAudioPlaying And Not gAudioPaused Then
        MciExec "pause v2bgm"
        gAudioPaused = True
        UpdateAudioLabel 14, gAudioTrackName
    Else
        MciExec "resume v2bgm"
        gAudioPaused = False
        gAudioPlaying = True
        UpdateAudioLabel 13, gAudioTrackName
    End If
SafeExit:
End Sub

Public Sub StopAllAudioSafe()
    On Error Resume Next
    MciExec "stop v2bgm"
    MciExec "close v2bgm"
    MciExec "stop v2chime"
    MciExec "close v2chime"
    gAudioLoaded = False
    gAudioPlaying = False
    gAudioPaused = False
    gAudioTrackName = ""
    On Error GoTo 0
End Sub

' =============================================================================
'  4. SUBTLE MASCOT MICRO-ANIMATION (5pt EaseOutBack LIFT, ZERO PARTICLES!)
' =============================================================================
Public Function IsSubtleMotionEnabled() As Boolean
    On Error Resume Next
    Dim wsC As Worksheet
    Set wsC = GetCalc()
    If wsC Is Nothing Then
        IsSubtleMotionEnabled = True
    ElseIf VarType(wsC.Range("E1").Value2) = vbBoolean Then
        IsSubtleMotionEnabled = CBool(wsC.Range("E1").Value2)
    Else
        IsSubtleMotionEnabled = True
    End If
    On Error GoTo 0
End Function

Public Sub ToggleSubtleMotion()
    On Error GoTo SafeExit
    Dim wsC As Worksheet, wsS As Worksheet
    Set wsC = GetCalc()
    Set wsS = GetAnchorSheet("ANCHOR_V2_STUDIO")
    If wsC Is Nothing Then Exit Sub

    Dim newVal As Boolean
    newVal = Not IsSubtleMotionEnabled()
    wsC.Range("E1").Value2 = newVal

    If Not wsS Is Nothing Then
        On Error Resume Next
        Dim btn As Shape
        Set btn = wsS.Shapes("BTN_MOTION_TOGGLE")
        If Not btn Is Nothing Then
            EnsureWritable wsS
            btn.TextFrame2.TextRange.Text = GetCaption(IIf(newVal, 15, 16), IIf(newVal, "Mascot Motion: ON", "Mascot Motion: OFF"))
        End If
        On Error GoTo 0
    End If
SafeExit:
End Sub

Public Sub AnimateMascotSubtle()
    If gAnimatingMascot Then Exit Sub
    If Not IsSubtleMotionEnabled() Then Exit Sub

    Dim ws As Worksheet
    Set ws = GetAnchorSheet("ANCHOR_V2_STUDIO")
    If ws Is Nothing Then Exit Sub

    ' Find the currently visible Hero Mascot shape (`SPR_MHERO_S0..S5`)
    Dim hShp As Shape, k As Long, cand As Shape
    On Error Resume Next
    For k = 5 To 0 Step -1
        Set cand = Nothing
        Set cand = ws.Shapes("SPR_MHERO_S" & CStr(k))
        If Not cand Is Nothing Then
            If cand.Visible <> 0 Then
                Set hShp = cand
                Exit For
            End If
        End If
    Next k
    If hShp Is Nothing Then Set hShp = ws.Shapes("SPR_MHERO_S5")
    On Error GoTo 0
    If hShp Is Nothing Then Exit Sub

    gAnimatingMascot = True
    gLastMascotAnimOk = False
    EnsureWritable ws

    Dim oL As Single, oT As Single, oW As Single, oH As Single
    oL = hShp.Left
    oT = hShp.Top
    oW = hShp.Width
    oH = hShp.Height

    On Error GoTo RestoreExact
    Application.ScreenUpdating = True

    ' Smooth ~0.55s gentle 5pt vertical lift with EaseOutBack & soft return (0 shapes created!)
    Dim totalDur As Double, stepMs As Long
    If Application.Visible Then
        totalDur = 0.55#
        stepMs = 15
    Else
        totalDur = 0.16#
        stepMs = 12
    End If

    Dim t0 As Double, el As Double, u As Double, liftAmt As Double
    t0 = NowSec()
    Do
        el = NowSec() - t0
        If el < 0# Then el = 0#
        u = el / totalDur
        If u > 1# Then u = 1#

        If u <= 0.45# Then
            liftAmt = EaseOutBack(u / 0.45#)
            If liftAmt > 1.12# Then liftAmt = 1.12#
        Else
            liftAmt = (1# - ((u - 0.45#) / 0.55#))
            liftAmt = liftAmt * liftAmt
        End If

        hShp.Top = oT - CSng(5# * liftAmt)
        hShp.Left = oL
        If u >= 1# Then Exit Do
        SleepMs stepMs
    Loop

RestoreExact:
    On Error Resume Next
    hShp.Left = oL
    hShp.Top = oT
    hShp.Width = oW
    hShp.Height = oH
    gLastMascotDelta = Abs(CDbl(hShp.Top) - CDbl(oT)) + Abs(CDbl(hShp.Left) - CDbl(oL)) + _
                       Abs(CDbl(hShp.Width) - CDbl(oW)) + Abs(CDbl(hShp.Height) - CDbl(oH))
    gLastMascotAnimOk = (gLastMascotDelta < 0.01#)
    gAnimatingMascot = False
    On Error GoTo 0
End Sub

' =============================================================================
'  5. TOP NAVIGATION BAR & ZEN MODE (SAFE RESTORE IN Workbook_BeforeClose!)
' =============================================================================
Private Sub GoAnchor(ByVal nm As String)
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = GetAnchorSheet(nm)
    If Not ws Is Nothing Then
        ws.Visible = xlSheetVisible
        ws.Activate
    End If
    On Error GoTo 0
End Sub

Public Sub NavGuide()
    GoAnchor "ANCHOR_V2_GUIDE"
End Sub

Public Sub NavStudio()
    GoAnchor "ANCHOR_V2_STUDIO"
End Sub

Public Sub NavTasks()
    GoAnchor "ANCHOR_V2_TASKS"
End Sub

Public Sub NavGoals()
    GoAnchor "ANCHOR_V2_GOALS"
End Sub

Public Sub NavHeatmap()
    GoAnchor "ANCHOR_V2_HEATMAP"
End Sub

Public Function IsZenModeActive() As Boolean
    If gZenActive Then
        IsZenModeActive = True
        Exit Function
    End If
    On Error Resume Next
    Dim wsC As Worksheet
    Set wsC = GetCalc()
    If Not wsC Is Nothing Then
        If VarType(wsC.Range("E2").Value2) = vbBoolean Then
            IsZenModeActive = CBool(wsC.Range("E2").Value2)
        End If
    End If
    On Error GoTo 0
End Function

Public Sub ToggleZenMode()
    On Error GoTo SafeExit
    Dim wsC As Worksheet
    Set wsC = GetCalc()
    If Not IsZenModeActive() Then
        On Error Resume Next
        If Application.Visible Then Application.DisplayFullScreen = True
        If Not ActiveWindow Is Nothing Then
            ActiveWindow.DisplayHeadings = False
            ActiveWindow.DisplayGridlines = False
            ActiveWindow.DisplayWorkbookTabs = False
        End If
        On Error GoTo SafeExit
        gZenActive = True
        If Not wsC Is Nothing Then wsC.Range("E2").Value2 = True
    Else
        RestoreZenUISafe
    End If
SafeExit:
End Sub

Public Sub RestoreZenUISafe()
    On Error Resume Next
    Application.DisplayFullScreen = False
    Application.DisplayFormulaBar = True
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.DisplayHeadings = True
        ActiveWindow.DisplayWorkbookTabs = True
    End If
    gZenActive = False
    Dim wsC As Worksheet
    Set wsC = GetCalc()
    If Not wsC Is Nothing Then wsC.Range("E2").Value2 = False
    On Error GoTo 0
End Sub

Public Sub SafeCloseCleanup()
    On Error Resume Next
    StopFocusTimer
    StopAllAudioSafe
    RestoreZenUISafe
    On Error GoTo 0
End Sub
