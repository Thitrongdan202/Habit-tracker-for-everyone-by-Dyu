Attribute VB_Name = "modMotionEngine"
Option Explicit

' =============================================================================
'  modMotionEngine -- Habit Tracker v6.0 Next-Gen 60 FPS Easing Motion & App UI
'  ---------------------------------------------------------------------------
'  - 100% PURE ASCII VBA (ZERO Vietnamese/Emoji string literals in code!).
'  - High-precision Win32 QueryPerformanceCounter (64-bit PtrSafe VBA7) +
'    GetTickCount (32-bit) + Mac Timer fallback.
'  - Robert Penner Easing curves: EaseOutCubic, EaseOutBack, EaseInOutSine.
'  - Top App Pill Navigation Bar macros (NavGoGuide..NavGoAnnual) +
'    Zen App Mode toggle with guaranteed Workbook_BeforeClose UI restoration.
'  - 10 bespoke 60 FPS choreographies (V6_121..V6_130) using embedded Microsoft
'    Fluent UI Emoji 3D PNGs (FXSRC_1..4.Duplicate -- ZERO Clipboard touch!),
'    expanding shockwave rings, Hero EaseOutBack spring bounce & Slide-in Toast!
' =============================================================================

#If Mac Then
    ' macOS uses native VBA Timer
#ElseIf VBA7 Then
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
    Private Declare PtrSafe Sub WinSleep Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Function GetTickCount Lib "kernel32" () As Long
    Private Declare Sub WinSleep Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
#End If

Private Const CALC_SHEET As String = "_Calc"
Private Const MSO_ROUNDED_RECT As Long = 5
Private Const MSO_OVAL As Long = 9
Private Const MSO_FALSE As Long = 0
Private Const MSO_TRUE As Long = -1
Private Const PI_VAL As Double = 3.14159265358979

' ---- High-Precision Timer Cache ----
Private gPerfFreq As Double
Private gPerfInit As Boolean

' ---- Zen App Mode State (ALWAYS restored safely by RestoreExcelUISafe!) ----
Private gZenActive As Boolean
Private gZenSavedChrome As Boolean
Private gOrigFormulaBar As Boolean
Private gOrigHeadings As Boolean
Private gOrigTabs As Boolean

' ---- Motion Engine Re-entrancy Guard & Audit Telemetry ----
Private gV6Running As Boolean
Public gV6LastFxCount As Long
Public gV6LastMode As String
Public gV6LastToastText As String

' =============================================================================
'  1. HIGH-PRECISION TIMING & ROBERT PENNER EASING CURVES
' =============================================================================
Public Function NowSec() As Double
    On Error GoTo FallbackTimer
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
FallbackTimer:
    NowSec = CDbl(Timer)
End Function

Private Sub FrameSleepMs(ByVal ms As Long)
    If ms < 1 Then ms = 1
    If ms > 50 Then ms = 50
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

Private Function Clamp01(ByVal t As Double) As Double
    If t <= 0# Then
        Clamp01 = 0#
    ElseIf t >= 1# Then
        Clamp01 = 1#
    Else
        Clamp01 = t
    End If
End Function

Public Function EaseOutCubic(ByVal t As Double) As Double
    Dim u As Double
    u = 1# - Clamp01(t)
    EaseOutCubic = 1# - (u * u * u)
End Function

Public Function EaseOutBack(ByVal t As Double) As Double
    Const C1 As Double = 1.70158
    Const C3 As Double = 2.70158
    Dim u As Double
    u = Clamp01(t) - 1#
    EaseOutBack = 1# + C3 * (u * u * u) + C1 * (u * u)
End Function

Public Function EaseInOutSine(ByVal t As Double) As Double
    EaseInOutSine = -(Cos(PI_VAL * Clamp01(t)) - 1#) / 2#
End Function

' =============================================================================
'  2. INTERNAL HELPERS (ANCHORS, COLORS, VIEWPORT, PROTECTION)
' =============================================================================
Private Function GetCalcSheetV6() As Worksheet
    On Error Resume Next
    Set GetCalcSheetV6 = ThisWorkbook.Worksheets(CALC_SHEET)
    On Error GoTo 0
End Function

Private Function GetAnchorSheetV6(ByVal anchorName As String) As Worksheet
    On Error Resume Next
    Set GetAnchorSheetV6 = ThisWorkbook.Names(anchorName).RefersToRange.Worksheet
    On Error GoTo 0
End Function

Private Function IsFXEnabledV6() As Boolean
    On Error Resume Next
    Dim wsC As Worksheet
    Set wsC = GetCalcSheetV6()
    If wsC Is Nothing Then
        IsFXEnabledV6 = True
    Else
        IsFXEnabledV6 = CBool(wsC.Range("BA1").Value2)
    End If
    On Error GoTo 0
End Function

Private Function HexToRgbV6(ByVal hexStr As String, ByVal fallbackRgb As Long) As Long
    On Error GoTo FailHex
    Dim s As String
    s = Trim$(hexStr)
    If Left$(s, 1) = "#" Then s = Mid$(s, 2)
    If Len(s) <> 6 Then GoTo FailHex
    HexToRgbV6 = RGB(CLng("&H" & Mid$(s, 1, 2)), CLng("&H" & Mid$(s, 3, 2)), CLng("&H" & Mid$(s, 5, 2)))
    Exit Function
FailHex:
    HexToRgbV6 = fallbackRgb
End Function

Private Function GetThemeRgbV6(ByVal baRow As Long, ByVal fallbackRgb As Long) As Long
    On Error Resume Next
    Dim wsC As Worksheet, v As Variant
    Set wsC = GetCalcSheetV6()
    If Not wsC Is Nothing Then v = wsC.Cells(baRow, 53).Value2
    GetThemeRgbV6 = HexToRgbV6(CStr(v), fallbackRgb)
    On Error GoTo 0
End Function

Private Sub EnsureWritableV6(ByVal ws As Worksheet)
    On Error Resume Next
    If ws.ProtectContents Then
        ws.Protect Password:="", DrawingObjects:=False, Contents:=True, _
                   Scenarios:=False, UserInterfaceOnly:=True, AllowFormattingCells:=False
    End If
    On Error GoTo 0
End Sub

Private Sub GetViewportV6(ByVal ws As Worksheet, ByRef vL As Single, ByRef vT As Single, _
                          ByRef vW As Single, ByRef vH As Single)
    vL = 0!: vT = 0!: vW = 0!: vH = 0!
    On Error Resume Next
    If Not ActiveWindow Is Nothing Then
        Dim vr As Range
        Set vr = ActiveWindow.VisibleRange
        If Not vr Is Nothing Then
            vL = vr.Left
            vT = vr.Top
            vW = vr.Width
            vH = vr.Height
        End If
    End If
    On Error GoTo 0
    If vW < 260! Or vH < 180! Then
        vL = 18!
        vT = 42!
        vW = 820!
        vH = 460!
    End If
End Sub

' =============================================================================
'  3. TOP APP PILL NAVIGATION BAR MACROS (5 VISIBLE SHEETS, ZERO HARDCODED NAMES)
' =============================================================================
Private Sub ActivateAnchorTab(ByVal anchorName As String)
    On Error GoTo SafeExit
    Dim ws As Worksheet
    Set ws = GetAnchorSheetV6(anchorName)
    If Not ws Is Nothing Then
        ws.Visible = xlSheetVisible
        ws.Activate
    End If
SafeExit:
End Sub

Public Sub NavGoGuide()
    ActivateAnchorTab "ANCHOR_GUIDE"
End Sub

Public Sub NavGoTracker()
    ActivateAnchorTab "ANCHOR_TRACKER"
End Sub

Public Sub NavGoDaily()
    ActivateAnchorTab "ANCHOR_DAILYTASKS"
End Sub

Public Sub NavGoGoals()
    ActivateAnchorTab "ANCHOR_GOALS"
End Sub

Public Sub NavGoAnnual()
    ActivateAnchorTab "ANCHOR_ANNUAL"
End Sub

' =============================================================================
'  4. ZEN APP MODE (TOGGLE CLEAN APP CHROME + GUARANTEED RESTORE ON CLOSE!)
' =============================================================================
Public Function IsZenModeActive() As Boolean
    If gZenActive Then
        IsZenModeActive = True
        Exit Function
    End If
    On Error Resume Next
    Dim wsC As Worksheet
    Set wsC = GetCalcSheetV6()
    If Not wsC Is Nothing Then
        If VarType(wsC.Range("BA31").Value2) = vbBoolean Then
            IsZenModeActive = CBool(wsC.Range("BA31").Value2)
        End If
    End If
    On Error GoTo 0
End Function

Private Sub SyncZenButtonVisuals(ByVal zenOn As Boolean)
    Dim anchors As Variant
    anchors = Array("ANCHOR_GUIDE", "ANCHOR_TRACKER", "ANCHOR_DAILYTASKS", "ANCHOR_GOALS", "ANCHOR_ANNUAL")
    Dim priRgb As Long, dkRgb As Long, sftRgb As Long, inkRgb As Long
    priRgb = GetThemeRgbV6(2, RGB(180, 90, 70))
    dkRgb = GetThemeRgbV6(3, RGB(120, 55, 45))
    sftRgb = GetThemeRgbV6(4, RGB(245, 238, 232))
    inkRgb = RGB(255, 255, 255)

    Dim i As Long, ws As Worksheet, shp As Shape
    For i = LBound(anchors) To UBound(anchors)
        Set ws = GetAnchorSheetV6(CStr(anchors(i)))
        If Not ws Is Nothing Then
            On Error Resume Next
            Set shp = Nothing
            Set shp = ws.Shapes("BTN_ZEN_MODE")
            If Not shp Is Nothing Then
                EnsureWritableV6 ws
                If zenOn Then
                    shp.TextFrame2.TextRange.Text = "   Exit Zen"
                    shp.Fill.ForeColor.RGB = dkRgb
                    shp.Line.ForeColor.RGB = priRgb
                    shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = inkRgb
                Else
                    shp.TextFrame2.TextRange.Text = "   App Mode (Zen)"
                    shp.Fill.ForeColor.RGB = sftRgb
                    shp.Line.ForeColor.RGB = priRgb
                    shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = dkRgb
                End If
            End If
            On Error GoTo 0
        End If
    Next i
End Sub

Public Sub ToggleZenAppMode()
    On Error GoTo SafeExit
    Dim currentlyZen As Boolean
    currentlyZen = IsZenModeActive()

    Dim wsC As Worksheet
    Set wsC = GetCalcSheetV6()

    If Not currentlyZen Then
        If Not gZenSavedChrome Then
            gOrigFormulaBar = Application.DisplayFormulaBar
            On Error Resume Next
            If Not ActiveWindow Is Nothing Then
                gOrigHeadings = ActiveWindow.DisplayHeadings
                gOrigTabs = ActiveWindow.DisplayWorkbookTabs
            Else
                gOrigHeadings = True
                gOrigTabs = True
            End If
            On Error GoTo SafeExit
            gZenSavedChrome = True
        End If

        ' Use Excel's native DisplayFullScreen (hides Ribbon + Formula Bar cleanly and ALWAYS
        ' restores cleanly on Workbook_BeforeClose & Workbook_Deactivate without polluting user's other workbooks!)
        On Error Resume Next
        If Application.Visible Then
            Application.DisplayFullScreen = True
        End If
        If Not ActiveWindow Is Nothing Then
            ActiveWindow.DisplayHeadings = False
            ActiveWindow.DisplayGridlines = False
            ActiveWindow.DisplayWorkbookTabs = False
        End If
        On Error GoTo SafeExit

        gZenActive = True
        If Not wsC Is Nothing Then wsC.Range("BA31").Value2 = True
        SyncZenButtonVisuals True
    Else
        RestoreExcelUISafe
    End If
SafeExit:
End Sub

Public Sub RestoreExcelUISafe()
    On Error Resume Next
    Application.DisplayFullScreen = False
    Application.DisplayFormulaBar = True
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.DisplayHeadings = True
        ActiveWindow.DisplayWorkbookTabs = True
    End If

    gZenActive = False
    gZenSavedChrome = False

    Dim wsC As Worksheet
    Set wsC = GetCalcSheetV6()
    If Not wsC Is Nothing Then wsC.Range("BA31").Value2 = False
    SyncZenButtonVisuals False
    CleanupV6AllSheets
    On Error GoTo 0
End Sub

' =============================================================================
'  5. CLEANUP & TELEMETRY HELPERS (GUARANTEED 0 ORPHANS!)
' =============================================================================
Public Sub CleanupV6Particles(ByVal ws As Worksheet)
    On Error Resume Next
    EnsureWritableV6 ws
    Dim i As Long, nm As String
    For i = ws.Shapes.Count To 1 Step -1
        nm = ws.Shapes(i).Name
        If Left$(nm, 6) = "FX_V6_" Then
            ws.Shapes(i).Delete
        End If
    Next i
    On Error GoTo 0
End Sub

Public Sub CleanupV6AllSheets()
    On Error Resume Next
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        CleanupV6Particles ws
    Next ws
    On Error GoTo 0
End Sub

Public Function GetV6LastFxCount() As Long
    GetV6LastFxCount = gV6LastFxCount
End Function

Public Function GetV6LastMode() As String
    GetV6LastMode = gV6LastMode
End Function

Public Function GetV6LastToastText() As String
    GetV6LastToastText = gV6LastToastText
End Function

' =============================================================================
'  6. 60 FPS EASING MOTION ENGINE (10 BESPOKE CHOREOGRAPHIES: V6_121..V6_130)
' =============================================================================
Private Function DuplicateFxSpriteV6(ByVal ws As Worksheet, ByVal srcIdx As Long, _
                                     ByVal nm As String, ByVal x As Single, _
                                     ByVal y As Single, ByVal sz As Single, _
                                     ByVal fallbackRgb As Long) As Shape
    Dim srcShp As Shape, dupShp As Shape
    On Error Resume Next
    Set srcShp = ws.Shapes("FXSRC_" & CStr(srcIdx))
    If srcShp Is Nothing Then Set srcShp = ws.Shapes("FXSRC_1")
    On Error GoTo 0

    If Not srcShp Is Nothing Then
        Set dupShp = srcShp.Duplicate
        dupShp.Name = nm
        dupShp.LockAspectRatio = MSO_TRUE
        dupShp.Width = sz
        dupShp.Height = sz
        dupShp.Left = x - sz / 2!
        dupShp.Top = y - sz / 2!
        dupShp.Visible = MSO_TRUE
    Else
        Set dupShp = ws.Shapes.AddShape(MSO_OVAL, x - sz / 2!, y - sz / 2!, sz, sz)
        dupShp.Name = nm
        dupShp.Fill.Solid
        dupShp.Fill.ForeColor.RGB = fallbackRgb
        dupShp.Line.Visible = MSO_FALSE
    End If
    gV6LastFxCount = gV6LastFxCount + 1
    Set DuplicateFxSpriteV6 = dupShp
End Function

Private Function SpawnShockRingV6(ByVal ws As Worksheet, ByVal nm As String, _
                                  ByVal cx As Single, ByVal cy As Single, _
                                  ByVal initSz As Single, ByVal ringRgb As Long, _
                                  ByVal lineWt As Single) As Shape
    Dim rShp As Shape
    Set rShp = ws.Shapes.AddShape(MSO_OVAL, cx - initSz / 2!, cy - initSz / 2!, initSz, initSz)
    rShp.Name = nm
    rShp.Fill.Visible = MSO_FALSE
    rShp.Line.Visible = MSO_TRUE
    rShp.Line.ForeColor.RGB = ringRgb
    rShp.Line.Weight = lineWt
    gV6LastFxCount = gV6LastFxCount + 1
    Set SpawnShockRingV6 = rShp
End Function

Private Function SpawnSlideToastV6(ByVal ws As Worksheet, ByVal msgText As String, _
                                   ByVal vL As Single, ByVal vT As Single, _
                                   ByVal vW As Single, ByVal vH As Single, _
                                   ByVal bgRgb As Long, ByVal borderRgb As Long, _
                                   ByVal fgRgb As Long, ByRef targetTop As Single, _
                                   ByRef startTop As Single) As Shape
    Dim tW As Single, tH As Single, tL As Single
    If Len(msgText) > 64 Then
        tW = 500!
        tH = 42!
    ElseIf Len(msgText) > 50 Then
        tW = 430!
        tH = 40!
    Else
        tW = 350!
        tH = 38!
    End If
    If tW > vW - 36! And vW > 260! Then tW = vW - 36!
    tL = vL + 22!
    If tL < 16! Then tL = 16!
    targetTop = vT + vH - tH - 18!
    If targetTop < 48! Then targetTop = 48!
    startTop = targetTop + tH + 26!

    Dim toast As Shape
    Set toast = ws.Shapes.AddShape(MSO_ROUNDED_RECT, tL, startTop, tW, tH)
    toast.Name = "FX_V6_TOAST"
    On Error Resume Next
    toast.Adjustments(1) = 0.42
    toast.Fill.Solid
    toast.Fill.ForeColor.RGB = bgRgb
    toast.Line.Visible = MSO_TRUE
    toast.Line.ForeColor.RGB = borderRgb
    toast.Line.Weight = 1.5
    With toast.Shadow
        .Type = 21
        .Visible = MSO_TRUE
        .Blur = 10
        .OffsetX = 0
        .OffsetY = 4
        .Transparency = 0.65
    End With
    With toast.TextFrame2
        .WordWrap = MSO_TRUE
        .VerticalAnchor = 3
        .MarginLeft = 14
        .MarginRight = 14
        .MarginTop = 4
        .MarginBottom = 4
        With .TextRange
            .Text = msgText
            .ParagraphFormat.Alignment = 2
            With .Font
                .Name = "Segoe UI"
                .Size = 9.8
                .Bold = MSO_TRUE
                .Fill.ForeColor.RGB = fgRgb
            End With
        End With
    End With
    On Error GoTo 0
    gV6LastFxCount = gV6LastFxCount + 1
    Set SpawnSlideToastV6 = toast
End Function

Public Sub PlayV6MotionFX(ByVal sheetName As String, ByVal anchorShapeName As String, _
                          ByVal modeTag As String, ByVal toastMsg As String, _
                          Optional ByVal isAch As Boolean = False)
    If gV6Running Then Exit Sub
    If Not IsFXEnabledV6() Then Exit Sub

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    If ws Is Nothing Then Set ws = ActiveSheet
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub

    gV6Running = True
    gV6LastFxCount = 0
    gV6LastMode = modeTag
    gV6LastToastText = toastMsg

    EnsureWritableV6 ws
    CleanupV6Particles ws

    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportV6 ws, vL, vT, vW, vH

    ' Capture Hero geometry for EaseOutBack spring bounce & exact guaranteed restore
    Dim hShp As Shape, hasH As Boolean
    Dim oL As Single, oT As Single, oW As Single, oH As Single
    hasH = False
    On Error Resume Next
    If Len(anchorShapeName) > 0 Then Set hShp = ws.Shapes(anchorShapeName)
    If Not hShp Is Nothing Then
        oL = hShp.Left: oT = hShp.Top: oW = hShp.Width: oH = hShp.Height
        hasH = True
    End If
    On Error GoTo 0

    Dim cx As Single, cy As Single
    If hasH And (oL + oW / 2! >= vL) And (oL + oW / 2! <= vL + vW) And (oT + oH / 2! >= vT) And (oT + oH / 2! <= vT + vH) Then
        cx = oL + oW / 2!
        cy = oT + oH / 2!
    Else
        cx = vL + vW * 0.54!
        cy = vT + vH * 0.42!
    End If

    ' Theme colors for rings & Slide-in Toast
    Dim ringRgb As Long, toastBg As Long, toastBrd As Long, toastFg As Long
    Select Case modeTag
        Case "V6_121": ringRgb = RGB(224, 122, 60):  toastBg = RGB(143, 62, 34):   toastBrd = RGB(246, 211, 180): toastFg = RGB(255, 255, 255)
        Case "V6_122": ringRgb = RGB(38, 166, 166):  toastBg = RGB(15, 118, 110):  toastBrd = RGB(180, 238, 232): toastFg = RGB(255, 255, 255)
        Case "V6_123": ringRgb = RGB(217, 138, 43):  toastBg = RGB(146, 84, 16):   toastBrd = RGB(253, 230, 170): toastFg = RGB(255, 255, 255)
        Case "V6_124": ringRgb = RGB(56, 138, 210):  toastBg = RGB(29, 78, 137):   toastBrd = RGB(191, 219, 254): toastFg = RGB(255, 255, 255)
        Case "V6_125": ringRgb = RGB(236, 98, 148):  toastBg = RGB(157, 36, 86):   toastBrd = RGB(251, 207, 232): toastFg = RGB(255, 255, 255)
        Case "V6_126": ringRgb = RGB(74, 152, 86):   toastBg = RGB(39, 103, 56):   toastBrd = RGB(187, 247, 208): toastFg = RGB(255, 255, 255)
        Case "V6_127": ringRgb = RGB(245, 208, 110): toastBg = RGB(37, 37, 68):    toastBrd = RGB(245, 208, 110): toastFg = RGB(248, 250, 252)
        Case "V6_128": ringRgb = RGB(45, 182, 180):  toastBg = RGB(19, 98, 112):   toastBrd = RGB(165, 243, 252): toastFg = RGB(255, 255, 255)
        Case "V6_129": ringRgb = RGB(225, 72, 105):  toastBg = RGB(159, 28, 60):   toastBrd = RGB(254, 205, 211): toastFg = RGB(255, 255, 255)
        Case "V6_130": ringRgb = RGB(139, 92, 246):  toastBg = RGB(88, 52, 158):   toastBrd = RGB(221, 214, 254): toastFg = RGB(255, 255, 255)
        Case Else:     ringRgb = GetThemeRgbV6(2, RGB(180, 90, 70)): toastBg = GetThemeRgbV6(3, RGB(110, 55, 45)): toastBrd = RGB(255, 255, 255): toastFg = RGB(255, 255, 255)
    End Select

    On Error GoTo WipeV6

    Const N_PART As Long = 18
    Dim pShp(1 To N_PART) As Shape
    Dim x0(1 To N_PART) As Single, y0(1 To N_PART) As Single
    Dim x1(1 To N_PART) As Single, y1(1 To N_PART) As Single
    Dim pSz(1 To N_PART) As Single, pPh(1 To N_PART) As Double
    Dim pDelay(1 To N_PART) As Double
    Dim ring1 As Shape, ring2 As Shape, toastShp As Shape
    Dim toastTgtTop As Single, toastStartTop As Single
    Dim k As Long, ang As Double, rad As Single, spanX As Single, spanY As Single

    Application.ScreenUpdating = False

    ' 1. Spawn 2 concentric expanding shockwave rings
    Set ring1 = SpawnShockRingV6(ws, "FX_V6_RING_1", cx, cy, 24!, ringRgb, 2.5!)
    Set ring2 = SpawnShockRingV6(ws, "FX_V6_RING_2", cx, cy, 14!, toastBrd, 1.6!)

    ' 2. Spawn 18 Fluent UI Emoji 3D PNG sprites with per-animal choreography trajectories!
    For k = 1 To N_PART
        pSz(k) = 20! + CSng(k Mod 4) * 4.5!
        pPh(k) = CDbl(k) * 0.68#
        pDelay(k) = CDbl(k Mod 5) * 0.045#
        ang = (CDbl(k - 1) / CDbl(N_PART)) * (2# * PI_VAL) + 0.18#

        Select Case modeTag
            Case "V6_121"
                ' Red Panda: Diagonal autumn maple-leaf wind drift + teacup sparkle
                x0(k) = vL + 24! + (vW * 0.72!) * (CSng((k * 37) Mod 97) / 97!)
                y0(k) = vT + 14! + (vH * 0.25!) * (CSng((k * 19) Mod 47) / 47!)
                x1(k) = x0(k) + 125! + CSng(k Mod 4) * 32!
                y1(k) = y0(k) + vH * (0.48! + CSng(k Mod 3) * 0.11!)
            Case "V6_122"
                ' Sea Otter: Buoyant pearl bubbles & seashells ascending with gentle sway
                x0(k) = vL + 36! + (vW - 72!) * (CSng((k * 43) Mod 89) / 89!)
                y0(k) = vT + vH - 36! - CSng(k Mod 4) * 28!
                x1(k) = x0(k) + CSng(Sin(pPh(k))) * 44!
                y1(k) = vT + 34! + CSng(k Mod 5) * 26!
            Case "V6_123"
                ' Quokka: Joyful bakery radial pop with parabolic bounce
                rad = 95! + CSng(k Mod 4) * 44!
                x0(k) = cx
                y0(k) = cy
                x1(k) = cx + CSng(Cos(ang)) * rad * 1.35!
                y1(k) = cy + CSng(Sin(ang)) * rad * 0.85! - 36!
            Case "V6_124"
                ' Shima Enaga: Serene multi-depth winter snowfall drift
                x0(k) = vL + 20! + (vW - 40!) * (CSng((k * 53) Mod 101) / 101!)
                y0(k) = vT + 12! + CSng(k Mod 4) * 22!
                x1(k) = x0(k) - 34! + CSng(k Mod 3) * 28!
                y1(k) = vT + vH - 44! - CSng(k Mod 4) * 20!
            Case "V6_125"
                ' Axolotl: Expanding logarithmic sakura pond spiral vortex
                rad = 105! + CSng(k Mod 4) * 42!
                x0(k) = cx + CSng(Cos(ang)) * 18!
                y0(k) = cy + CSng(Sin(ang)) * 14!
                x1(k) = cx + CSng(Cos(ang + 1.9#)) * rad * 1.4!
                y1(k) = cy + CSng(Sin(ang + 1.9#)) * rad * 0.92!
            Case "V6_126"
                ' Shiba Inu: Rising matcha steam & spinning lucky clovers around Hero
                x0(k) = cx + (CSng((k Mod 9) - 4) * 46!)
                y0(k) = cy + 65! + CSng(k Mod 3) * 22!
                x1(k) = x0(k) + CSng(Sin(pPh(k) * 1.3#)) * 55!
                y1(k) = cy - 135! - CSng(k Mod 4) * 28!
            Case "V6_127"
                ' Fennec Fox (Dark Cozy): Crisp 45-degree desert meteor shower!
                x0(k) = vL + vW * 0.18! + (vW * 0.78!) * (CSng((k * 41) Mod 97) / 97!)
                y0(k) = vT + 10! + (vH * 0.34!) * (CSng((k * 23) Mod 59) / 59!)
                x1(k) = x0(k) - 185! - CSng(k Mod 4) * 35!
                y1(k) = y0(k) + 175! + CSng(k Mod 3) * 32!
            Case "V6_128"
                ' Harp Seal: Sweeping aurora ribbon sine wave across viewport
                x0(k) = vL + 22! + CSng(k Mod 5) * 36!
                y0(k) = vT + vH * (0.24! + CSng(k Mod 6) * 0.08!)
                x1(k) = vL + vW - 44! - CSng(k Mod 4) * 32!
                y1(k) = y0(k) + CSng(Sin(pPh(k))) * 68!
            Case "V6_129"
                ' Lop Bunny: Twin strawberry picnic fountains launching left & right
                x0(k) = IIf((k Mod 2) = 0, cx - 36!, cx + 36!)
                y0(k) = cy + 36!
                spanX = (68! + CSng(k Mod 5) * 36!) * IIf((k Mod 2) = 0, -1!, 1!)
                spanY = -(110! + CSng(k Mod 4) * 32!)
                x1(k) = x0(k) + spanX
                y1(k) = y0(k) + spanY
            Case Else
                ' Koala (V6_130) & default: Grand 2-wave cloud bloom + radial celebration!
                rad = IIf((k Mod 2) = 0, 120! + CSng(k Mod 4) * 36!, 76! + CSng(k Mod 3) * 30!)
                x0(k) = cx
                y0(k) = cy
                x1(k) = cx + CSng(Cos(ang)) * rad * 1.45!
                y1(k) = cy + CSng(Sin(ang)) * rad * 0.95!
        End Select

        Set pShp(k) = DuplicateFxSpriteV6(ws, ((k - 1) Mod 4) + 1, "FX_V6_P" & CStr(k), x0(k), y0(k), pSz(k), ringRgb)
    Next k

    ' 3. Spawn sleek Slide-in Toast (starts tucked below bottom-left of VisibleRange)
    If Len(Trim$(toastMsg)) > 0 Then
        Set toastShp = SpawnSlideToastV6(ws, toastMsg, vL, vT, vW, vH, toastBg, toastBrd, toastFg, toastTgtTop, toastStartTop)
    End If

    ' Sync telemetry to modHabitState so unified audit assertions see exact count & toast!
    On Error Resume Next
    modHabitState.gLastFxCount = gV6LastFxCount
    modHabitState.gLastFxMode = modeTag
    modHabitState.gLastToastText = toastMsg
    On Error GoTo WipeV6

    Application.ScreenUpdating = True

    ' 4. 60 FPS Easing Animation Loop (2.40s smooth desktop motion when visible; 0.35s headless audit)
    Dim totalDur As Double, frameStepMs As Long
    If Application.Visible Then
        totalDur = IIf(isAch, 2.55#, 2.38#)
        frameStepMs = 16
    Else
        totalDur = 0.36#
        frameStepMs = 12
    End If

    Dim tStart As Double, elapsed As Double, u As Double, eCubic As Double, eBack As Double
    Dim r1Sz As Single, r2Sz As Single, px As Single, py As Single, curSz As Single
    Dim pu As Double, pe As Double, sway As Single, arcLift As Single
    Dim hScale As Single, tu As Double

    tStart = NowSec()
    Do
        elapsed = NowSec() - tStart
        If elapsed < 0# Then elapsed = 0#
        u = Clamp01(elapsed / totalDur)
        eCubic = EaseOutCubic(u)

        ' A. Hero EaseOutBack spring bounce in first 36% of celebration!
        If hasH Then
            If u <= 0.36# Then
                eBack = EaseOutBack(u / 0.36#)
                hScale = 1! + CSng(Sin(PI_VAL * Clamp01(u / 0.36#)) * 0.16# * eBack)
                hShp.Width = oW * hScale
                hShp.Height = oH * hScale
                hShp.Left = oL + (oW - hShp.Width) / 2!
                hShp.Top = oT + (oH - hShp.Height) / 2!
            Else
                hShp.Width = oW: hShp.Height = oH: hShp.Left = oL: hShp.Top = oT
            End If
        End If

        ' B. Expanding EaseOutCubic Shockwave Rings
        r1Sz = 24! + CSng(EaseOutCubic(Clamp01(u * 1.45#))) * 220!
        ring1.Width = r1Sz: ring1.Height = r1Sz
        ring1.Left = cx - r1Sz / 2!: ring1.Top = cy - r1Sz / 2!
        If u > 0.72# Then ring1.Visible = MSO_FALSE

        r2Sz = 14! + CSng(EaseOutCubic(Clamp01((u - 0.12#) * 1.55#))) * 190!
        ring2.Width = r2Sz: ring2.Height = r2Sz
        ring2.Left = cx - r2Sz / 2!: ring2.Top = cy - r2Sz / 2!
        If u < 0.12# Or u > 0.84# Then
            ring2.Visible = MSO_FALSE
        Else
            ring2.Visible = MSO_TRUE
        End If

        ' C. 18 Fluent UI Emoji 3D Particles driven by Robert Penner Easing
        For k = 1 To N_PART
            pu = Clamp01((u - pDelay(k)) / (1# - pDelay(k)))
            If modeTag = "V6_123" Or modeTag = "V6_129" Then
                pe = EaseOutBack(pu)
                arcLift = -CSng(Sin(PI_VAL * pu) * 34#)
                px = x0(k) + (x1(k) - x0(k)) * CSng(EaseOutCubic(pu))
                py = y0(k) + (y1(k) - y0(k)) * CSng(pe) + arcLift
            ElseIf modeTag = "V6_125" Then
                pe = EaseOutCubic(pu)
                sway = CSng(Sin(pu * 5.2# + pPh(k)) * 18#)
                px = x0(k) + (x1(k) - x0(k)) * CSng(pe) + sway
                py = y0(k) + (y1(k) - y0(k)) * CSng(pe) + CSng(Cos(pu * 5.2# + pPh(k)) * 14#)
            Else
                pe = EaseOutCubic(pu)
                sway = CSng(Sin(pu * 6.28# + pPh(k)) * 16#)
                px = x0(k) + (x1(k) - x0(k)) * CSng(pe) + sway
                py = y0(k) + (y1(k) - y0(k)) * CSng(pe)
            End If

            ' Pop-in on entry + crisp shrink-out in final 18%
            If pu < 0.15# Then
                curSz = pSz(k) * CSng(0.35# + 0.65# * EaseOutBack(pu / 0.15#))
            ElseIf pu > 0.82# Then
                curSz = pSz(k) * CSng(1# - ((pu - 0.82#) / 0.18#) * 0.72#)
            Else
                curSz = pSz(k)
            End If
            If curSz < 4! Then curSz = 4!
            pShp(k).Width = curSz
            pShp(k).Height = curSz
            pShp(k).Left = px - curSz / 2!
            pShp(k).Top = py - curSz / 2!
        Next k

        ' D. Slide-in Toast (EaseOutCubic slide UP 0..14%, hold 14..85%, EaseOutCubic slide DOWN 85..100%)
        If Not toastShp Is Nothing Then
            If u <= 0.15# Then
                tu = EaseOutCubic(u / 0.15#)
                toastShp.Top = toastStartTop + (toastTgtTop - toastStartTop) * CSng(tu)
            ElseIf u >= 0.85# Then
                tu = EaseOutCubic((u - 0.85#) / 0.15#)
                toastShp.Top = toastTgtTop + (toastStartTop - toastTgtTop) * CSng(tu)
            Else
                toastShp.Top = toastTgtTop
            End If
        End If

        If u >= 1# Then Exit Do
        FrameSleepMs frameStepMs
    Loop

WipeV6:
    On Error Resume Next
    If hasH And Not hShp Is Nothing Then
        hShp.Width = oW
        hShp.Height = oH
        hShp.Left = oL
        hShp.Top = oT
    End If
    CleanupV6Particles ws
    Application.ScreenUpdating = True
    gV6Running = False
    On Error GoTo 0
End Sub
