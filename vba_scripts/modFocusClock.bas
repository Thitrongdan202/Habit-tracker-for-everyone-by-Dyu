Attribute VB_Name = "modFocusClock"
Option Explicit

' =============================================================================
'  modFocusClock -- Version 2 Editorial Habit & Focus Studio Engine
'  ---------------------------------------------------------------------------
'  - 100% PURE ASCII VBA (all Vietnamese captions live in hidden _Calc!E8:E20).
'  - Bulletproof Audio Engine (64-bit PtrSafe mciSendStringA + PlaySoundA
'    fallback): quotes EVERY path with Chr(34) so spaces like
'    `D:\Habit tracker 2\...` work 100%, auto-discovers `cozy_focus_loop.wav`
'    across 4 locations, supports custom .mp3/.wav picker, and cleanly closes
'    all audio in Workbook_BeforeClose.
'  - Strict OnTime cleanup standard: gNextTick / gNextProc / gTimerActive,
'    StopFocusTimer called FIRST in Workbook_BeforeClose, OnFocusTick checks
'    `If Not gTimerActive Then Exit Sub`.
'  - Subtle Mascot micro-motion (5pt EaseOutBack lift & exact 0.00pt restore).
' =============================================================================

#If Mac Then
    ' macOS uses native VBA Timer + Beep fallback
#ElseIf VBA7 Then
    Private Declare PtrSafe Function mciSendStringA Lib "winmm.dll" ( _
        ByVal lpstrCommand As String, _
        ByVal lpstrReturnString As String, _
        ByVal uReturnLength As Long, _
        ByVal hwndCallback As LongPtr) As Long
    Private Declare PtrSafe Function PlaySoundA Lib "winmm.dll" ( _
        ByVal pszSound As String, _
        ByVal hmod As LongPtr, _
        ByVal fdwSound As Long) As Long
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
    Private Declare PtrSafe Sub WinSleep Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Function mciSendStringA Lib "winmm.dll" ( _
        ByVal lpstrCommand As String, _
        ByVal lpstrReturnString As String, _
        ByVal uReturnLength As Long, _
        ByVal hwndCallback As Long) As Long
    Private Declare Function PlaySoundA Lib "winmm.dll" ( _
        ByVal pszSound As String, _
        ByVal hmod As Long, _
        ByVal fdwSound As Long) As Long
    Private Declare Function GetTickCount Lib "kernel32" () As Long
    Private Declare Sub WinSleep Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
#End If

Private Const CALC_SH As String = "_Calc"
Private Const SND_ASYNC As Long = &H1
Private Const SND_NODEFAULT As Long = &H2
Private Const SND_LOOP As Long = &H8
Private Const SND_FILENAME As Long = &H20000

' ---- Strict Focus Timer State ----
Private gTotalSec As Long
Private gRemSec As Long
Private gTimerActive As Boolean
Private gNextTick As Double
Private gNextProc As String

' ---- Audio (MCI + PlaySoundA Fallback) State ----
Private gAudioLoaded As Boolean
Private gAudioPlaying As Boolean
Private gAudioPaused As Boolean
Private gAudioUsingPlaySound As Boolean
Private gAudioTrackName As String
Private gAudioFilePath As String
Private gCustomMusicPath As String
Private gCustomTrackName As String
Private gTrackIndex As Long

' ---- Subtle Motion & Zen State ----
Private gPerfFreq As Double
Private gPerfInit As Boolean
Private gAnimatingMascot As Boolean
Private gZenActive As Boolean

' ---- Audit Telemetry ----
Public gLastMascotAnimOk As Boolean
Public gLastMascotDelta As Double
Public gLastAudioRc As Long
Public gLastAudioPath As String
Public gLastAudioBackend As String

' =============================================================================
'  1. HELPERS (ANCHORS, CAPTIONS, PATHS, WIN32 TIMING, EASING)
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
    If Not wsC Is Nothing Then v = wsC.Cells(rowIdx, 54).Value2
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

Private Function ParentDir(ByVal folderPath As String) As String
    Dim s As String, p As Long
    s = folderPath
    Do While Len(s) > 3 And Right$(s, 1) = "\"
        s = Left$(s, Len(s) - 1)
    Loop
    p = InStrRev(s, "\")
    If p > 1 Then
        ParentDir = Left$(s, p - 1)
    Else
        ParentDir = ""
    End If
End Function

Private Function FileExistsSafe(ByVal fullPath As String) As Boolean
    On Error Resume Next
    If Len(fullPath) = 0 Then Exit Function
    FileExistsSafe = (Len(Dir$(fullPath, vbNormal)) > 0)
    On Error GoTo 0
End Function

Private Function FindAudioAsset(ByVal fileName As String) As String
    On Error Resume Next
    Dim baseDir As String, up1 As String, up2 As String, cand As String
    baseDir = ThisWorkbook.Path
    If Len(baseDir) = 0 Then Exit Function

    ' 1) Same folder as workbook
    cand = baseDir & "\" & fileName
    If FileExistsSafe(cand) Then FindAudioAsset = cand: Exit Function

    ' 2) Direct subfolder \audio\
    cand = baseDir & "\audio\" & fileName
    If FileExistsSafe(cand) Then FindAudioAsset = cand: Exit Function

    ' 3) Parent folder \audio\ (e.g. templates_v2\pro_macro -> templates_v2\audio\)
    up1 = ParentDir(baseDir)
    If Len(up1) > 0 Then
        cand = up1 & "\audio\" & fileName
        If FileExistsSafe(cand) Then FindAudioAsset = cand: Exit Function
    End If

    ' 4) \assets\audio\ (relative to workbook or repo root)
    cand = baseDir & "\assets\audio\" & fileName
    If FileExistsSafe(cand) Then FindAudioAsset = cand: Exit Function

    If Len(up1) > 0 Then
        cand = up1 & "\assets\audio\" & fileName
        If FileExistsSafe(cand) Then FindAudioAsset = cand: Exit Function
        up2 = ParentDir(up1)
        If Len(up2) > 0 Then
            cand = up2 & "\assets\audio\" & fileName
            If FileExistsSafe(cand) Then FindAudioAsset = cand: Exit Function
            cand = up2 & "\templates_v2\audio\" & fileName
            If FileExistsSafe(cand) Then FindAudioAsset = cand: Exit Function
        End If
    End If
    On Error GoTo 0
End Function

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
    FormatMMSS = Format$(mins, "00") & " : " & Format$(secs, "00")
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
    ws.Range("B9").NumberFormat = "@"
    ws.Range("B9").Value2 = FormatMMSS(gRemSec)
    ws.Range("B12").Value2 = GetCaption(statusRow, fallbackStatus)
    Application.EnableEvents = prevEv
SafeExit:
    Application.EnableEvents = True
End Sub

' =============================================================================
'  2. STRICT ONTIME FOCUS COUNTDOWN TIMER (15p / 25p / 50p)
' =============================================================================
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
'  3. BULLETPROOF AUDIO ENGINE (MCI WITH Chr(34) QUOTES + PlaySoundA FALLBACK)
' =============================================================================
Private Function MciExec(ByVal cmd As String) As Long
#If Mac Then
    MciExec = -1
#Else
    On Error Resume Next
    Dim retBuf As String
    retBuf = Space$(256)
    MciExec = mciSendStringA(cmd, retBuf, Len(retBuf), 0)
    On Error GoTo 0
#End If
End Function

Public Sub UpdateMusicButtonUI(ByVal isPlayingNow As Boolean)
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = GetAnchorSheet("ANCHOR_V2_STUDIO")
    If ws Is Nothing Then Exit Sub
    EnsureWritable ws

    Dim icoP As Shape, icoS As Shape, btn As Shape
    Set icoP = ws.Shapes("icoMusicPlay")
    Set icoS = ws.Shapes("icoMusicPause")
    Set btn = ws.Shapes("BTN_MUSIC_PLAY")

    If Not icoP Is Nothing Then
        icoP.Visible = IIf(isPlayingNow, 0, -1)
    End If
    If Not icoS Is Nothing Then
        icoS.Visible = IIf(isPlayingNow, -1, 0)
    End If
    If Not btn Is Nothing Then
        btn.TextFrame2.WordWrap = 0
        btn.TextFrame2.VerticalAnchor = 3
        btn.TextFrame2.MarginLeft = 29
        btn.TextFrame2.MarginRight = 6
        btn.TextFrame2.MarginTop = 1
        btn.TextFrame2.MarginBottom = 1
        btn.TextFrame2.TextRange.Text = GetCaption(IIf(isPlayingNow, 18, 17), IIf(isPlayingNow, "Pause", "Play"))
        btn.TextFrame2.TextRange.ParagraphFormat.Alignment = 1
        btn.TextFrame2.TextRange.Font.Name = "Segoe UI"
        btn.TextFrame2.TextRange.Font.Size = 8.6
        btn.TextFrame2.TextRange.Font.Bold = -1
        btn.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
    End If
    On Error GoTo 0
End Sub

Private Sub UpdateMusicCardUI(ByVal trackTitle As String, ByVal statusText As String, ByVal isPlayingNow As Boolean)
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = GetAnchorSheet("ANCHOR_V2_STUDIO")
    If ws Is Nothing Then Exit Sub
    EnsureWritable ws
    Dim prevEv As Boolean
    prevEv = Application.EnableEvents
    Application.EnableEvents = False
    If Len(trackTitle) > 0 Then
        ws.Range("C4").Value2 = trackTitle
    End If
    ws.Range("C5").Value2 = statusText
    UpdateMusicButtonUI isPlayingNow
    Application.EnableEvents = prevEv
    On Error GoTo 0
End Sub

Public Sub PlaySoftChime()
    On Error Resume Next
    Dim p As String, rc As Long
    p = FindAudioAsset("soft_chime.wav")
#If Mac Then
    Beep
#Else
    If Len(p) > 0 Then
        MciExec "stop v2chime"
        MciExec "close v2chime"
        rc = MciExec("open " & Chr$(34) & p & Chr$(34) & " type waveaudio alias v2chime")
        If rc = 0 Then
            rc = MciExec("play v2chime from 0")
        End If
        If rc <> 0 Then
            PlaySoundA p, 0&, SND_FILENAME Or SND_ASYNC Or SND_NODEFAULT
        End If
    Else
        Beep
    End If
#End If
    On Error GoTo 0
End Sub

Private Function PlayAudioFileNow(ByVal filePath As String, ByVal trackLabel As String) As Long
    gLastAudioPath = filePath
    gLastAudioBackend = ""
    If Len(filePath) = 0 Or Not FileExistsSafe(filePath) Then
        gLastAudioRc = -1
        gAudioLoaded = False
        gAudioPlaying = False
        gAudioPaused = False
        UpdateMusicCardUI "Cozy Focus Loop", GetCaption(19, "Missing audio file - click Choose MP3"), False
        PlayAudioFileNow = -1
        Exit Function
    End If

#If Mac Then
    Beep
    gLastAudioRc = 0
    gAudioLoaded = True
    gAudioPlaying = True
    gAudioPaused = False
    gAudioTrackName = trackLabel
    gAudioFilePath = filePath
    gLastAudioBackend = "MAC"
    UpdateMusicCardUI trackLabel, GetCaption(13, "Playing: ") & trackLabel, True
    PlayAudioFileNow = 0
    Exit Function
#Else
    ' Stop any previous playback cleanly first
    MciExec "stop bgm"
    MciExec "close bgm"
    PlaySoundA vbNullString, 0&, 0&
    gAudioUsingPlaySound = False

    Dim cmd As String, rc As Long
    cmd = "open " & Chr$(34) & filePath & Chr$(34) & " type mpegvideo alias bgm"
    rc = MciExec(cmd)
    If rc = 0 Then
        rc = MciExec("play bgm repeat")
    End If

    If rc = 0 Then
        gAudioLoaded = True
        gAudioPlaying = True
        gAudioPaused = False
        gAudioUsingPlaySound = False
        gAudioTrackName = trackLabel
        gAudioFilePath = filePath
        gLastAudioRc = 0
        gLastAudioBackend = "MCI"
        UpdateMusicCardUI trackLabel, GetCaption(13, "Playing: ") & trackLabel, True
        PlayAudioFileNow = 0
        Exit Function
    End If

    ' Fallback for .wav on systems where mpegvideo MCI codec is unavailable
    If LCase$(Right$(filePath, 4)) = ".wav" Then
        Dim psOk As Long
        psOk = PlaySoundA(filePath, 0&, SND_FILENAME Or SND_ASYNC Or SND_LOOP Or SND_NODEFAULT)
        If psOk <> 0 Then
            gAudioLoaded = True
            gAudioPlaying = True
            gAudioPaused = False
            gAudioUsingPlaySound = True
            gAudioTrackName = trackLabel
            gAudioFilePath = filePath
            gLastAudioRc = 0
            gLastAudioBackend = "PLAYSOUND"
            UpdateMusicCardUI trackLabel, GetCaption(13, "Playing: ") & trackLabel, True
            PlayAudioFileNow = 0
            Exit Function
        End If
    End If

    gLastAudioRc = rc
    gAudioLoaded = False
    gAudioPlaying = False
    gAudioPaused = False
    UpdateMusicCardUI trackLabel, GetCaption(19, "Audio error - click Choose MP3"), False
    PlayAudioFileNow = rc
#End If
End Function

Public Function ToggleFocusMusic() As Long
    On Error GoTo SafeErr
    Dim rc As Long

    ' 1) If currently playing -> Pause / Stop cleanly
    If gAudioPlaying And Not gAudioPaused Then
#If Mac Then
        gAudioPaused = True
        gAudioPlaying = False
#Else
        If gAudioUsingPlaySound Then
            PlaySoundA vbNullString, 0&, 0&
            gAudioPlaying = False
            gAudioPaused = True
        Else
            rc = MciExec("pause bgm")
            gAudioPaused = True
            gAudioPlaying = False
        End If
#End If
        gLastAudioRc = 0
        UpdateMusicCardUI gAudioTrackName, GetCaption(14, "Paused"), False
        ToggleFocusMusic = 0
        Exit Function
    End If

    ' 2) If paused -> Resume cleanly
    If gAudioLoaded And gAudioPaused Then
#If Mac Then
        gAudioPaused = False
        gAudioPlaying = True
        rc = 0
#Else
        If gAudioUsingPlaySound Then
            rc = PlayAudioFileNow(gAudioFilePath, gAudioTrackName)
            ToggleFocusMusic = rc
            Exit Function
        Else
            rc = MciExec("resume bgm")
            If rc <> 0 Then
                rc = PlayAudioFileNow(gAudioFilePath, gAudioTrackName)
                ToggleFocusMusic = rc
                Exit Function
            End If
            gAudioPaused = False
            gAudioPlaying = True
        End If
#End If
        gLastAudioRc = rc
        UpdateMusicCardUI gAudioTrackName, GetCaption(13, "Playing: ") & gAudioTrackName, True
        ToggleFocusMusic = rc
        Exit Function
    End If

    ' 3) Not loaded yet -> Auto-play custom file (if picked) or built-in cozy_focus_loop.wav!
    Dim tgtPath As String, tgtName As String
    If gTrackIndex = 1 And Len(gCustomMusicPath) > 0 And FileExistsSafe(gCustomMusicPath) Then
        tgtPath = gCustomMusicPath
        tgtName = gCustomTrackName
    Else
        gTrackIndex = 0
        tgtPath = FindAudioAsset("cozy_focus_loop.wav")
        tgtName = "Cozy Focus Loop"
    End If
    ToggleFocusMusic = PlayAudioFileNow(tgtPath, tgtName)
    Exit Function
SafeErr:
    gLastAudioRc = -99
    ToggleFocusMusic = -99
End Function

Public Sub ToggleMusicPause()
    ToggleFocusMusic
End Sub

Public Sub PrevFocusTrack()
    On Error Resume Next
    If gTrackIndex = 1 And FileExistsSafe(FindAudioAsset("cozy_focus_loop.wav")) Then
        gTrackIndex = 0
        PlayAudioFileNow FindAudioAsset("cozy_focus_loop.wav"), "Cozy Focus Loop"
    Else
        ' Restart current track smoothly from beginning
        Dim p As String, nm As String
        p = IIf(Len(gAudioFilePath) > 0, gAudioFilePath, FindAudioAsset("cozy_focus_loop.wav"))
        nm = IIf(Len(gAudioTrackName) > 0, gAudioTrackName, "Cozy Focus Loop")
        PlayAudioFileNow p, nm
    End If
    On Error GoTo 0
End Sub

Public Sub NextFocusTrack()
    On Error Resume Next
    If gTrackIndex = 0 And Len(gCustomMusicPath) > 0 And FileExistsSafe(gCustomMusicPath) Then
        gTrackIndex = 1
        PlayAudioFileNow gCustomMusicPath, gCustomTrackName
    Else
        gTrackIndex = 0
        PlayAudioFileNow FindAudioAsset("cozy_focus_loop.wav"), "Cozy Focus Loop"
    End If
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
    fd.Filters.Add "Audio Files (*.mp3; *.wav; *.m4a)", "*.mp3;*.wav;*.m4a"
    If fd.Show <> -1 Then Exit Sub

    Dim fPath As String, slashPos As Long, trk As String
    fPath = fd.SelectedItems(1)
    slashPos = InStrRev(fPath, "\")
    If slashPos > 0 Then
        trk = Mid$(fPath, slashPos + 1)
    Else
        trk = fPath
    End If
    If Len(trk) > 30 Then
        trk = Left$(trk, 27) & "..."
    End If

    gCustomMusicPath = fPath
    gCustomTrackName = trk
    gTrackIndex = 1
    PlayAudioFileNow fPath, trk
#End If
SafeExit:
End Sub

Public Sub StopAllAudioSafe()
    On Error Resume Next
#If Mac Then
    ' Nothing to close
#Else
    MciExec "stop bgm"
    MciExec "close bgm"
    MciExec "stop v2chime"
    MciExec "close v2chime"
    PlaySoundA vbNullString, 0&, 0&
#End If
    gAudioLoaded = False
    gAudioPlaying = False
    gAudioPaused = False
    gAudioUsingPlaySound = False
    UpdateMusicButtonUI False
    On Error GoTo 0
End Sub

Public Function GetLastAudioRc() As Long
    GetLastAudioRc = gLastAudioRc
End Function

Public Function GetLastAudioPath() As String
    GetLastAudioPath = gLastAudioPath
End Function

Public Function GetLastAudioBackend() As String
    GetLastAudioBackend = gLastAudioBackend
End Function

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
            btn.TextFrame2.TextRange.Text = GetCaption(IIf(newVal, 15, 16), IIf(newVal, "Motion: ON", "Motion: OFF"))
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
