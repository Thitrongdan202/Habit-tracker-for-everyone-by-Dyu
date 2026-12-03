"""
patch_vba_v50_fx.py — Upgrade vba_scripts/modHabitState.bas to v5.0 Rich PNG FX Engine:
  - Fixes MSO_STAR_4 = 91 (was 187, which threw runtime error 5 & killed #103, #111, #118!)
  - Adds public telemetry getters (GetLastFxCount, GetLastToastText, GetLastFxMode)
  - Adds Zero-Clipboard PNG FX Sprite Spawner (`FXSRC_1..4` via Shape.Duplicate)
  - Adds Expanding Luminous Shockwave Ring + Accent Slash/Lightning/Speedline/Meteor Trails
  - Upgrades ALL 19 templates (#102-#120) with 19 distinct choreographies clamped inside VisibleRange
  - Hardens HandleDailyTaskTick & ShowToast (UserInterfaceOnly + live recalc fallback)
  - 100% Pure ASCII VBA!
"""
from __future__ import annotations

from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
BAS = ROOT / "vba_scripts" / "modHabitState.bas"

V50_ENGINE_VBA = r'''
' =============================================================================
'  v5.0 COMPLETE: RICH OPEN-API PNG FX ENGINE FOR ALL 19 THEMES (#102-#120)
'  - Zero Clipboard overwrite (uses hidden FXSRC_1..4 Shape.Duplicate!)
'  - Expanding Shockwave Ring + Theme Accent Beams + Hero Bounce + 19 Choreographies
'  - Strict ActiveWindow.VisibleRange clamping + 100% CleanupParticles guarantee
' =============================================================================
Public Function GetLastFxCount() As Long
    GetLastFxCount = gLastFxCount
End Function

Public Function GetLastToastText() As String
    GetLastToastText = gLastToastText
End Function

Public Function GetLastFxMode() As String
    GetLastFxMode = gLastFxMode
End Function

Private Sub EnsureSheetMacroWritable(ByVal ws As Worksheet)
    On Error Resume Next
    If ws.ProtectContents Then
        ws.Protect Password:="", UserInterfaceOnly:=True, _
                   AllowFormattingCells:=True, AllowFormattingRows:=True, AllowFormattingColumns:=True
    End If
    On Error GoTo 0
End Sub

Private Function ClampSng(ByVal v As Single, ByVal lo As Single, ByVal hi As Single) As Single
    If hi < lo Then
        ClampSng = lo
    ElseIf v < lo Then
        ClampSng = lo
    ElseIf v > hi Then
        ClampSng = hi
    Else
        ClampSng = v
    End If
End Function

Private Function SpawnPngFx(ByVal ws As Worksheet, ByVal slotIdx As Long, ByVal nm As String, _
                            ByVal x As Single, ByVal y As Single, ByVal sz As Single, _
                            ByVal vL As Single, ByVal vT As Single, ByVal vW As Single, ByVal vH As Single, _
                            ByVal fbRgb As Long) As Shape
    Dim src As Shape, shp As Shape
    Dim cx As Single, cy As Single
    cx = ClampSng(x, vL + 6!, vL + vW - sz - 6!)
    cy = ClampSng(y, vT + 6!, vT + vH - sz - 6!)

    On Error Resume Next
    Set src = ws.Shapes("FXSRC_" & CStr(((slotIdx - 1) Mod 4) + 1))
    If Not src Is Nothing Then
        Set shp = src.Duplicate
    End If
    On Error GoTo 0

    If Not shp Is Nothing Then
        shp.Name = nm
        shp.LockAspectRatio = MSO_TRUE
        shp.Width = sz
        shp.Height = sz
        shp.Left = cx
        shp.Top = cy
        shp.Visible = MSO_TRUE
        On Error Resume Next
        shp.ZOrder 0
        On Error GoTo 0
    Else
        ' Graceful fallback to guaranteed-valid Office AutoShape (MSO_STAR_5 = 92)
        Set shp = ws.Shapes.AddShape(MSO_STAR_5, cx, cy, sz, sz)
        shp.Name = nm
        shp.Fill.Solid
        shp.Fill.ForeColor.RGB = fbRgb
        shp.Line.Visible = MSO_TRUE
        shp.Line.ForeColor.RGB = RGB(255, 255, 255)
        shp.Line.Weight = 1!
    End If
    gLastFxCount = gLastFxCount + 1
    Set SpawnPngFx = shp
End Function

Private Function SpawnShockRing(ByVal ws As Worksheet, ByVal nm As String, _
                                ByVal cx As Single, ByVal cy As Single, ByVal initSz As Single, _
                                ByVal ringRgb As Long, ByVal lineWt As Single) As Shape
    Dim rShp As Shape
    Set rShp = ws.Shapes.AddShape(MSO_OVAL, cx - initSz / 2!, cy - initSz / 2!, initSz, initSz)
    rShp.Name = nm
    rShp.Fill.Visible = MSO_FALSE
    rShp.Line.Visible = MSO_TRUE
    rShp.Line.ForeColor.RGB = ringRgb
    rShp.Line.Weight = lineWt
    gLastFxCount = gLastFxCount + 1
    Set SpawnShockRing = rShp
End Function

Private Sub PlayRichV50Engine(ByVal ws As Worksheet, ByVal anchorName As String, _
                              ByVal modeTag As String, Optional ByVal isAch As Boolean = False)
    If Not IsFXEnabled() Then Exit Sub
    EnsureSheetMacroWritable ws
    CleanupParticles ws
    gLastFxCount = 0
    gLastFxMode = modeTag

    Dim vL As Single, vT As Single, vW As Single, vH As Single
    GetViewportBounds ws, vL, vT, vW, vH
    Dim hShp As Shape, oL As Single, oT As Single, oW As Single, oH As Single, hasH As Boolean
    CaptureHeroGeom ws, anchorName, hShp, oL, oT, oW, oH, hasH

    ' Center origin: Hero if inside visible viewport, otherwise viewport center
    Dim cx As Single, cy As Single
    If hasH And (oL + oW / 2! >= vL) And (oL + oW / 2! <= vL + vW) And (oT + oH / 2! >= vT) And (oT + oH / 2! <= vT + vH) Then
        cx = oL + oW / 2!
        cy = oT + oH / 2!
    Else
        cx = vL + vW * 0.52!
        cy = vT + vH * 0.44!
    End If

    ' Theme visual palette (Ring color, Accent beam color, Dark Mode flag)
    Dim ringRgb As Long, accRgb As Long, isDark As Boolean
    Select Case modeTag
        Case "CHII_102": ringRgb = RGB(125, 211, 252): accRgb = RGB(251, 207, 232): isDark = False
        Case "CHII_103": ringRgb = RGB(56, 189, 248):  accRgb = RGB(250, 204, 21):  isDark = True
        Case "CHII_104": ringRgb = RGB(251, 146, 60):  accRgb = RGB(225, 29, 72):   isDark = False
        Case "CHII_105": ringRgb = RGB(192, 132, 252): accRgb = RGB(244, 114, 182): isDark = False
        Case "CHII_106": ringRgb = RGB(245, 158, 11):  accRgb = RGB(234, 88, 12):   isDark = False
        Case "CHII_107": ringRgb = RGB(234, 179, 8):   accRgb = RGB(56, 189, 248):  isDark = False
        Case "CHII_108": ringRgb = RGB(14, 165, 233):  accRgb = RGB(244, 114, 182): isDark = False
        Case "CHII_109": ringRgb = RGB(244, 114, 182): accRgb = RGB(251, 113, 133): isDark = False
        Case "CHII_110": ringRgb = RGB(250, 204, 21):  accRgb = RGB(236, 72, 153):  isDark = False
        Case "PKM_111":  ringRgb = RGB(250, 204, 21):  accRgb = RGB(220, 38, 38):   isDark = False
        Case "PKM_112":  ringRgb = RGB(249, 115, 22):  accRgb = RGB(239, 68, 68):   isDark = False
        Case "PKM_113":  ringRgb = RGB(34, 197, 94):   accRgb = RGB(236, 72, 153):  isDark = False
        Case "PKM_114":  ringRgb = RGB(14, 165, 233):  accRgb = RGB(56, 189, 248):  isDark = False
        Case "PKM_115":  ringRgb = RGB(192, 132, 252): accRgb = RGB(244, 63, 94):   isDark = True
        Case "PKM_116":  ringRgb = RGB(56, 189, 248):  accRgb = RGB(244, 114, 182): isDark = False
        Case "PKM_117":  ringRgb = RGB(244, 114, 182): accRgb = RGB(250, 204, 21):  isDark = False
        Case "PKM_118":  ringRgb = RGB(56, 189, 248):  accRgb = RGB(226, 232, 240): isDark = False
        Case "PKM_119":  ringRgb = RGB(2, 132, 199):   accRgb = RGB(249, 115, 22):  isDark = False
        Case "PKM_120":  ringRgb = RGB(217, 119, 6):   accRgb = RGB(16, 185, 129):  isDark = False
        Case Else:       ringRgb = RGB(250, 204, 21):  accRgb = RGB(56, 189, 248):  isDark = False
    End Select

    On Error GoTo WipeV50

    Const N_PNG As Long = 16
    Dim pShp(1 To N_PNG) As Shape
    Dim pX(1 To N_PNG) As Single, pY(1 To N_PNG) As Single
    Dim pVx(1 To N_PNG) As Single, pVy(1 To N_PNG) As Single
    Dim pSz(1 To N_PNG) As Single, pPh(1 To N_PNG) As Double
    Dim ring1 As Shape, ring2 As Shape
    Dim accShp(1 To 6) As Shape, accCnt As Long
    Dim dShp(0 To 5) As Shape, hasDance As Boolean, di As Long
    Dim k As Long, f As Long, ang As Double, rad As Double, rSz As Single
    Dim nx As Single, ny As Single, floorY As Single
    floorY = vT + vH - 38!
    accCnt = 0
    hasDance = False

    Application.ScreenUpdating = False

    ' 1) Expanding Luminous Shockwave Ring(s)
    Set ring1 = SpawnShockRing(ws, "FX_HOL_R1", cx, cy, 30!, ringRgb, IIf(isDark, 4!, 3.25!))
    If modeTag = "PKM_117" Or modeTag = "PKM_115" Or modeTag = "PKM_120" Or modeTag = "CHII_110" Or isAch Then
        Set ring2 = SpawnShockRing(ws, "FX_HOL_R2", cx, cy, 18!, accRgb, 2.75!)
    End If

    ' 2) Signature Accent Shapes (Slash / Lightning Bolts / Meteor Trails / Speedlines)
    If modeTag = "PKM_111" Then
        accCnt = 6
        For k = 1 To accCnt
            Set accShp(k) = ws.Shapes.AddShape(MSO_LIGHTNING, _
                ClampSng(vL + 24! + (vW - 80!) * (CSng((k * 37) Mod 89) / 89!), vL + 10!, vL + vW - 44!), _
                ClampSng(vT + 14! + (vH * 0.55!) * (CSng((k * 23) Mod 59) / 59!), vT + 10!, vT + vH - 48!), _
                22! + CSng(k Mod 3) * 5!, 34! + CSng(k Mod 2) * 8!)
            accShp(k).Name = "FX_HOL_AC_" & CStr(k)
            accShp(k).Fill.Solid: accShp(k).Fill.ForeColor.RGB = RGB(254, 240, 138)
            accShp(k).Line.ForeColor.RGB = RGB(220, 38, 38): accShp(k).Line.Weight = 1.25
            gLastFxCount = gLastFxCount + 1
        Next k
    ElseIf modeTag = "CHII_103" Or modeTag = "CHII_109" Then
        accCnt = 6
        For k = 1 To accCnt
            Set accShp(k) = ws.Shapes.AddShape(MSO_ROUNDED_RECT, _
                vL + 14! + (vW * 0.65!) * (CSng((k * 31) Mod 83) / 83!), _
                vT + 10! + (vH * 0.45!) * (CSng((k * 19) Mod 47) / 47!), _
                46! + CSng(k Mod 3) * 14!, 4!)
            accShp(k).Name = "FX_HOL_AC_" & CStr(k)
            accShp(k).Rotation = IIf(modeTag = "CHII_103", 45, -35)
            accShp(k).Fill.Solid
            accShp(k).Fill.ForeColor.RGB = IIf((k Mod 2) = 0, accRgb, ringRgb)
            accShp(k).Line.Visible = MSO_FALSE
            gLastFxCount = gLastFxCount + 1
        Next k
    ElseIf modeTag = "CHII_107" Or modeTag = "PKM_118" Then
        accCnt = 2
        For k = 1 To accCnt
            Set accShp(k) = ws.Shapes.AddShape(MSO_ROUNDED_RECT, vL + 16!, vT + 20! + CSng(k - 1) * 32!, 118!, 9!)
            accShp(k).Name = "FX_HOL_AC_" & CStr(k)
            accShp(k).Rotation = IIf(k = 1, 28, -28)
            accShp(k).Fill.Solid
            accShp(k).Fill.ForeColor.RGB = IIf(k = 1, RGB(248, 250, 252), ringRgb)
            accShp(k).Line.ForeColor.RGB = accRgb: accShp(k).Line.Weight = 1.75
            gLastFxCount = gLastFxCount + 1
        Next k
    End If

    ' 3) Spawn 16 Rich Open-API PNG FX Sprites (Zero-Clipboard Shape.Duplicate!)
    For k = 1 To N_PNG
        pSz(k) = 22! + CSng(k Mod 4) * 3.5!
        pPh(k) = CDbl(k) * 0.62#
        ang = CDbl(k) * (6.28318# / CDbl(N_PNG))

        Select Case modeTag
            Case "CHII_102", "PKM_116", "PKM_117"
                ' Rising bubbles / clouds / healing hearts from lower viewport
                pX(k) = vL + 22! + (vW - 56!) * (CSng((k * 41) Mod 97) / 97!)
                pY(k) = vT + vH - 32! - (vH * 0.35!) * (CSng((k * 19) Mod 43) / 43!)
                pVx(k) = 0!: pVy(k) = -(7.5! + CSng(k Mod 4) * 2.2!)
            Case "CHII_103"
                ' 45-degree diagonal meteor melody shower across Dark Mode sky
                pX(k) = vL + 14! + (vW * 0.72!) * (CSng((k * 37) Mod 89) / 89!)
                pY(k) = vT + 10! + (vH * 0.42!) * (CSng((k * 23) Mod 53) / 53!)
                pVx(k) = 11! + CSng(k Mod 3) * 3!: pVy(k) = 8.5! + CSng(k Mod 3) * 2.5!
            Case "CHII_104", "CHII_110"
                ' Arcade pop-art gravity bounce / 3-tier grand celebration fountain
                pX(k) = cx + CSng((k - 8) * 18!)
                pY(k) = cy - 10! - CSng((k Mod 4) * 14!)
                pVx(k) = CSng(Cos(ang) * (7# + CDbl(k Mod 4) * 2.5#))
                pVy(k) = -(9! + CSng(k Mod 4) * 3.2!)
            Case "CHII_106"
                ' Autumn maple leaves & lanterns drifting horizontally left -> right
                pX(k) = vL + 12! + (vW * 0.45!) * (CSng((k * 29) Mod 71) / 71!)
                pY(k) = vT + 20! + (vH - 72!) * (CSng((k * 43) Mod 89) / 89!)
                pVx(k) = 9.5! + CSng(k Mod 4) * 2.5!: pVy(k) = 1.5!
            Case "CHII_108", "PKM_114", "PKM_119"
                ' Ocean wave / Hydro Cannon twin jets / Hoenn Lagoon splash
                If (k Mod 2) = 0 Then
                    pX(k) = vL + 18! + CSng((k Mod 5) * 18!)
                    pVx(k) = 10.5! + CSng(k Mod 3) * 2.4!
                Else
                    pX(k) = vL + vW - 46! - CSng((k Mod 5) * 18!)
                    pVx(k) = -(10.5! + CSng(k Mod 3) * 2.4!)
                End If
                pY(k) = vT + vH * 0.58! + CSng((k Mod 4) * 14!)
                pVy(k) = -(4.5! + CSng(k Mod 3) * 2!)
            Case "CHII_105", "PKM_111", "PKM_112", "PKM_115", "PKM_120"
                ' Orbiting vortex / Thunderbolt / Fire Spiral / Phantom Mist / Leaf Storm Helix
                pX(k) = cx + CSng(Cos(ang) * 32#)
                pY(k) = cy + CSng(Sin(ang) * 32#)
                pVx(k) = CSng(Cos(ang)): pVy(k) = CSng(Sin(ang))
            Case Else
                ' Radial explosion (#107 Royal Blade, #109 Manga, #113 Solar Petal, #118 Iron Tail)
                pX(k) = cx
                pY(k) = cy
                pVx(k) = CSng(Cos(ang) * (7.5# + CDbl(k Mod 4) * 2.6#))
                pVy(k) = CSng(Sin(ang) * (7.5# + CDbl(k Mod 4) * 2.6#))
        End Select

        Set pShp(k) = SpawnPngFx(ws, k, "FX_HOL_P_" & CStr(k), pX(k), pY(k), pSz(k), vL, vT, vW, vH, ringRgb)
    Next k

    ' Optional multi-stage Hero dance for #110 Grand Finale
    If modeTag = "CHII_110" And hasH And Left$(anchorName, 9) = "SPR_MHERO" Then
        On Error Resume Next
        For di = 0 To 5
            Set dShp(di) = ws.Shapes("SPR_MHERO_S" & CStr(di))
        Next di
        If Not dShp(0) Is Nothing And Not dShp(5) Is Nothing Then hasDance = True
        On Error GoTo WipeV50
    End If

    Application.ScreenUpdating = True

    ' 4) Smooth 26-frame choreography (~2.4s total, responsive DoEvents!)
    For f = 1 To 26
        ' Expand luminous shockwave ring(s) cleanly inside viewport
        rSz = 30! + CSng(f) * 11.5!
        ring1.Width = rSz: ring1.Height = rSz
        ring1.Left = ClampSng(cx - rSz / 2!, vL + 4!, vL + vW - rSz - 4!)
        ring1.Top = ClampSng(cy - rSz / 2!, vT + 4!, vT + vH - rSz - 4!)
        ring1.Visible = IIf(f <= 20, MSO_TRUE, MSO_FALSE)
        If Not ring2 Is Nothing Then
            rSz = 18! + CSng(f) * 8.2!
            ring2.Width = rSz: ring2.Height = rSz
            ring2.Left = ClampSng(cx - rSz / 2!, vL + 4!, vL + vW - rSz - 4!)
            ring2.Top = ClampSng(cy - rSz / 2!, vT + 4!, vT + vH - rSz - 4!)
            ring2.Visible = IIf(f <= 22, MSO_TRUE, MSO_FALSE)
        End If

        ' Animate signature accent shapes
        If accCnt > 0 Then
            For k = 1 To accCnt
                If modeTag = "PKM_111" Then
                    accShp(k).Visible = IIf(((f + k) Mod 2) = 0, MSO_TRUE, MSO_FALSE)
                    accShp(k).Rotation = CSng(((f * 17 + k * 29) Mod 40) - 20)
                ElseIf modeTag = "CHII_107" Or modeTag = "PKM_118" Then
                    accShp(k).Left = ClampSng(vL + 12! + (vW - 140!) * (CSng(f) / 26!), vL + 8!, vL + vW - 124!)
                    accShp(k).Top = ClampSng(vT + 14! + (vH * 0.55!) * (CSng(f) / 26!) + CSng(k - 1) * 28!, vT + 8!, vT + vH - 22!)
                Else
                    nx = accShp(k).Left + 14!
                    ny = accShp(k).Top + IIf(modeTag = "CHII_103", 12!, -9!)
                    If nx > vL + vW - 54! Or ny > vT + vH - 20! Or ny < vT + 8! Then
                        nx = vL + 14! + (vW * 0.45!) * (CSng(((k + f) * 23) Mod 67) / 67!)
                        ny = IIf(modeTag = "CHII_103", vT + 10!, vT + vH - 36!)
                    End If
                    accShp(k).Left = nx: accShp(k).Top = ny
                End If
            Next k
        End If

        ' Animate 16 PNG FX sprites per theme physics
        For k = 1 To N_PNG
            Select Case modeTag
                Case "CHII_102", "PKM_116", "PKM_117"
                    pY(k) = pY(k) + pVy(k)
                    If pY(k) < vT + 10! Then pY(k) = vT + vH - 36!
                    nx = pX(k) + CSng(Sin(CDbl(f) * 0.42# + pPh(k)) * 18#)
                    ny = pY(k)
                Case "CHII_103"
                    pX(k) = pX(k) + pVx(k): pY(k) = pY(k) + pVy(k)
                    If pX(k) > vL + vW - 34! Or pY(k) > vT + vH - 34! Then
                        pX(k) = vL + 12! + (vW * 0.55!) * (CSng(((k + f) * 29) Mod 73) / 73!)
                        pY(k) = vT + 8!
                    End If
                    nx = pX(k): ny = pY(k)
                Case "CHII_104", "CHII_110"
                    pVy(k) = pVy(k) + 1.15!
                    pX(k) = pX(k) + pVx(k): pY(k) = pY(k) + pVy(k)
                    If pY(k) > floorY Then
                        pY(k) = floorY: pVy(k) = -Abs(pVy(k)) * 0.65!
                    End If
                    nx = pX(k): ny = pY(k)
                Case "CHII_106"
                    pX(k) = pX(k) + pVx(k)
                    If pX(k) > vL + vW - 36! Then pX(k) = vL + 12!
                    nx = pX(k)
                    ny = pY(k) + CSng(Sin(CDbl(f) * 0.35# + pPh(k)) * 22#)
                Case "CHII_108", "PKM_114", "PKM_119"
                    pX(k) = pX(k) + pVx(k)
                    pVy(k) = pVy(k) + 0.38!
                    pY(k) = pY(k) + pVy(k)
                    nx = pX(k)
                    ny = pY(k) + CSng(Sin(CDbl(f) * 0.45# + pPh(k)) * 16#)
                Case "CHII_105", "PKM_111", "PKM_112", "PKM_115", "PKM_120"
                    ang = CDbl(k) * (6.28318# / CDbl(N_PNG)) + CDbl(f) * IIf(modeTag = "PKM_111", 0.36#, 0.28#)
                    rad = 28# + CDbl(f) * 5.8# + CDbl(k Mod 3) * 14#
                    nx = cx + CSng(Cos(ang) * rad) - pSz(k) / 2!
                    If modeTag = "PKM_112" Or modeTag = "PKM_120" Then
                        ny = cy + CSng(Sin(ang) * rad * 0.65#) - CSng(f) * 4.2! - pSz(k) / 2!
                    Else
                        ny = cy + CSng(Sin(ang) * rad * 0.78#) - pSz(k) / 2!
                    End If
                Case Else
                    pX(k) = pX(k) + pVx(k)
                    pY(k) = pY(k) + pVy(k) + IIf(modeTag = "PKM_118", 0.32! * CSng(f), 0!)
                    nx = pX(k): ny = pY(k)
            End Select

            pShp(k).Left = ClampSng(nx, vL + 6!, vL + vW - pSz(k) - 6!)
            pShp(k).Top = ClampSng(ny, vT + 6!, vT + vH - pSz(k) - 6!)
            pShp(k).Rotation = CSng(((f * 14 + k * 23) Mod 44) - 22)
        Next k

        ' Hero celebratory bounce / wiggle
        If hasDance Then
            For di = 0 To 5
                dShp(di).Visible = IIf(di = ((f - 1) Mod 6), MSO_TRUE, MSO_FALSE)
            Next di
        ElseIf hasH Then
            If modeTag = "PKM_111" Or modeTag = "PKM_118" Or modeTag = "CHII_107" Then
                hShp.Left = oL + CSng(Sin(CDbl(f) * 1.5#) * 5!)
                hShp.Top = oT - CSng(Abs(Sin(CDbl(f) * 0.55#)) * 6!)
            Else
                hShp.Top = oT - CSng(Abs(Sin(CDbl(f) * 0.52#)) * 8.5!)
            End If
        End If

        DoEvents
        WaitSec 0.045
    Next f

WipeV50:
    On Error Resume Next
    If hasDance Then
        For di = 0 To 5
            dShp(di).Visible = MSO_FALSE
        Next di
        If hasH Then hShp.Visible = MSO_TRUE
    End If
    RestoreHeroGeom hShp, oL, oT, oW, oH, hasH
    CleanupParticles ws
    Application.ScreenUpdating = True
    On Error GoTo 0
End Sub

Public Sub PlayChii102BubbleCloud(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "CHII_102", isAch
End Sub
Public Sub PlayChii103MeteorMelody(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "CHII_103", isAch
End Sub
Public Sub PlayChii104YahaPopArt(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "CHII_104", isAch
End Sub
Public Sub PlayChii105LavenderVortex(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "CHII_105", isAch
End Sub
Public Sub PlayChii106SunsetLantern(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "CHII_106", isAch
End Sub
Public Sub PlayChii107RoyalBlade(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "CHII_107", isAch
End Sub
Public Sub PlayChii108OceanWave(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "CHII_108", isAch
End Sub
Public Sub PlayChii109MangaSpeedlines(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "CHII_109", isAch
End Sub
Public Sub PlayChii110GrandFinale(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "CHII_110", isAch
End Sub

Public Sub PlayChiikawaFinaleByMode(ByVal ws As Worksheet, ByVal anchorName As String, ByVal modeTag As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, modeTag, isAch
End Sub

Public Sub PlayPkm111ThunderboltSurge(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "PKM_111", isAch
End Sub
Public Sub PlayPkm112BlazeInferno(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "PKM_112", isAch
End Sub
Public Sub PlayPkm113SolarPetalStorm(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "PKM_113", isAch
End Sub
Public Sub PlayPkm114HydroCannonSplash(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "PKM_114", isAch
End Sub
Public Sub PlayPkm115ShadowBallMist(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "PKM_115", isAch
End Sub
Public Sub PlayPkm116AquaFairyBubbles(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "PKM_116", isAch
End Sub
Public Sub PlayPkm117SoftBoiledAura(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "PKM_117", isAch
End Sub
Public Sub PlayPkm118IronTailShockwave(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "PKM_118", isAch
End Sub
Public Sub PlayPkm119MuddySurfSurge(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "PKM_119", isAch
End Sub
Public Sub PlayPkm120LeafStormCoronation(ByVal ws As Worksheet, ByVal anchorName As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, "PKM_120", isAch
End Sub

Public Sub PlayPokemonFinalByMode(ByVal ws As Worksheet, ByVal anchorName As String, ByVal modeTag As String, Optional ByVal isAch As Boolean = False)
    PlayRichV50Engine ws, anchorName, modeTag, isAch
End Sub
'''


def main():
    txt = BAS.read_text(encoding="utf-8")
    # 1) Fix MSO_STAR_4 = 187 -> 91 (CRITICAL FIX!)
    assert "Private Const MSO_STAR_4 As Long = 187" in txt, "MSO_STAR_4 not found!"
    txt = txt.replace(
        "Private Const MSO_STAR_4 As Long = 187",
        "Private Const MSO_STAR_4 As Long = 91",
        1,
    )

    # 2) Add telemetry globals right after gFXVal
    if "Public gLastFxCount As Long" not in txt:
        txt = txt.replace(
            "Private gFXVal As Boolean",
            "Private gFXVal As Boolean\nPublic gLastFxCount As Long\nPublic gLastToastText As String\nPublic gLastFxMode As String",
            1,
        )

    # 3) Replace old PlayChii102 .. PlayPokemonFinalByMode block with V50_ENGINE_VBA
    start_marker = "' --- #102 Chiikawa Cloud Dreamland: Bubble & Cloud Ascent ---"
    end_marker = "Public Sub BtnAnnualMilestoneFX()"
    i0 = txt.index(start_marker)
    i1 = txt.index(end_marker)
    txt = txt[:i0] + V50_ENGINE_VBA.lstrip("\n") + "\n" + txt[i1:]

    # 4) Record gLastToastText & ensure macro-writable sheet inside ShowToast
    if "gLastToastText = msgText" not in txt:
        txt = txt.replace(
            "Public Sub ShowToast(ByVal ws As Worksheet, ByVal msgText As String)\n    If Len(Trim$(msgText)) = 0 Then Exit Sub\n    On Error GoTo SafeExit",
            "Public Sub ShowToast(ByVal ws As Worksheet, ByVal msgText As String)\n    If Len(Trim$(msgText)) = 0 Then Exit Sub\n    gLastToastText = msgText\n    EnsureSheetMacroWritable ws\n    On Error GoTo SafeExit",
            1,
        )

    # 5) Harden HandleDailyTaskTick to always recalc _Calc and verify 100% completion reliably!
    old_dt = """    Dim dtPct As Variant, dtTot As Variant
    dtPct = wsCalc.Range("AN15").Value2
    dtTot = wsCalc.Range("AN14").Value2
    If IsNumeric(dtPct) And IsNumeric(dtTot) Then
        If CLng(dtTot) > 0 And CDbl(dtPct) >= 0.999 Then
            Dim heroShpName As String
            heroShpName = GetSlotShapeName("SPR_DHERO_S", gLastDHero)
            PlayCelebrationEffect ws, heroShpName, 14, False
        End If
    End If"""
    new_dt = """    On Error Resume Next
    wsCalc.Calculate
    On Error GoTo SafeExit
    Dim dtPct As Variant, dtTot As Variant
    dtPct = wsCalc.Range("AN15").Value2
    dtTot = wsCalc.Range("AN14").Value2
    Dim hitDailyAll As Boolean
    hitDailyAll = False
    If IsNumeric(dtPct) And IsNumeric(dtTot) Then
        If CLng(dtTot) > 0 And CDbl(dtPct) >= 0.999 Then hitDailyAll = True
    End If
    ' Fallback direct scan of Daily Task rows (B12:C31) in case _Calc was deferred
    If Not hitDailyAll Then
        Dim rScan As Long, cTot As Long, cDone As Long
        cTot = 0: cDone = 0
        For rScan = 12 To 31
            If Len(Trim$(CStr(ws.Cells(rScan, 3).Value2))) > 0 Then
                cTot = cTot + 1
                If IsCellChecked(ws.Cells(rScan, 2).Value2) Then cDone = cDone + 1
            End If
        Next rScan
        If cTot > 0 And cDone >= cTot Then hitDailyAll = True
    End If
    If hitDailyAll Then
        Dim heroShpName As String
        heroShpName = GetSlotShapeName("SPR_DHERO_S", gLastDHero)
        PlayCelebrationEffect ws, heroShpName, 14, False
    End If"""
    if old_dt in txt:
        txt = txt.replace(old_dt, new_dt, 1)
    else:
        raise RuntimeError("Could not find HandleDailyTaskTick block to harden!")

    # Normalize any em-dash in comments & verify 100% pure ASCII!
    txt = txt.replace("\u2014", "--").replace("\u2013", "-")
    non_ascii = [(i + 1, ch) for i, line in enumerate(txt.splitlines()) for ch in line if ord(ch) > 127]
    if non_ascii:
        raise RuntimeError(f"Non-ASCII chars in modHabitState.bas: {non_ascii[:10]}")

    BAS.write_text(txt, encoding="utf-8", newline="\r\n")
    print(f"✓ Upgraded {BAS.name}: {len(txt.splitlines())} lines, 100% pure ASCII, MSO_STAR_4=91, 19 PNG FX engines ready!")


if __name__ == "__main__":
    main()
