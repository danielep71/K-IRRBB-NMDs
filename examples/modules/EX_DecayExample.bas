Attribute VB_Name = "EX_DecayExample"
'==============================================================================
' EX_DecayExample
'------------------------------------------------------------------------------
' PURPOSE
'   Example of the supported decay API (IRRBB_Decay only): reads the settings
'   and the synthetic series of the DecayExample sheet, fits the decay model,
'   applies the REG-1 overlay, scores the test window, computes the censoring
'   sensitivity (MODEL_CONTRACTS.md, decision 11) and writes the results.
'
' NOT PRODUCTION
'   The production workflow derives segment balances from the account panel
'   (DATA_CONTRACT.md). The template's series is the synthetic series of the
'   reference case DEC-E2E-01 with the censored last balances of DEC-CENS-01,
'   so a run with the template's settings reproduces those two cases.
'
' WORKBOOK CONTRACT
'   The sheet is reached only through its defined names (DecayExample_*,
'   docs/WORKBOOK_CONTRACT.md); no other sheet or name is read or written.
'
' FAILURE POLICY
'   The status reads RUNNING and every result area is cleared before the run;
'   COMPLETE is set last. On failure the results stay cleared and the status
'   is FAILED, with the primary error and any cleanup error in the run
'   information.
'==============================================================================
Option Explicit

Private Const NM_STATUS As String = "DecayExample_Status"
Private Const NM_SETTINGS As String = "DecayExample_Settings"
Private Const NM_INFO As String = "DecayExample_Info"
Private Const NM_FIT As String = "DecayExample_Fit"
Private Const NM_OVERLAY As String = "DecayExample_Overlay"
Private Const NM_SENSITIVITY As String = "DecayExample_Sensitivity"
Private Const NM_DATA As String = "DecayExample_Data"
Private Const NM_PROFILE As String = "DecayExample_Profile"

' Rows of DecayExample_Settings.
Private Const SET_SEGMENT As Long = 1
Private Const SET_CURRENCY As Long = 2
Private Const SET_EST_START As Long = 3
Private Const SET_EST_END As Long = 4
Private Const SET_TEST_END As Long = 5
Private Const SET_CONFIDENCE As Long = 6
Private Const SET_CUTOFF As Long = 7
Private Const SET_BREAK As Long = 8
Private Const SET_MAX_H As Long = 9

' Rows of DecayExample_Info.
Private Const INFO_FINISHED As Long = 1
Private Const INFO_MODEL As Long = 2
Private Const INFO_LABEL As Long = 3
Private Const INFO_LIMITATION As Long = 4
Private Const INFO_PRIMARY As Long = 5
Private Const INFO_CLEANUP As Long = 6

Private Const EX_ERR As Long = -2147220480   ' vbObjectError + 1024
Private Const ST_RUNNING As String = "RUNNING - previous results withdrawn"
Private Const ST_COMPLETE As String = "COMPLETE - DECAY EXAMPLE RUN"


Public Sub RunDecayExample()
    Dim primary As String, cleanup As String, settings As Variant, data As Variant, breaks As Variant
    Dim dates() As Date, bal() As Double, cen() As Double, n As Long, i As Long, h As Long
    Dim segment As String, currencyCode As String, estStart As Date, estEnd As Date, testEnd As Date
    Dim confidence As Double, cutoff As Long, maxH As Long
    Dim fit() As Double, mpa() As Double, runoff() As Double, median() As Double, kappa() As Double
    Dim resid() As Double, diag() As Double, ov() As Double, ovInfo() As Double, ovLabel As String
    Dim pairs() As Double, exceed() As Double, sm() As Double, sens() As Double, mpaAdj() As Double
    Dim block() As Variant

    On Error GoTo Fail
    NamedArea(NM_STATUS).Value = ST_RUNNING
    ClearOutputs

    ' Settings.
    settings = NamedArea(NM_SETTINGS).Value
    segment = CStr(settings(SET_SEGMENT, 1))
    currencyCode = CStr(settings(SET_CURRENCY, 1))
    estStart = SettingDate(settings, SET_EST_START, "Estimation start")
    estEnd = SettingDate(settings, SET_EST_END, "Estimation end")
    testEnd = SettingDate(settings, SET_TEST_END, "Test window end")
    confidence = SettingNumber(settings, SET_CONFIDENCE, "Confidence")
    cutoff = CLng(SettingNumber(settings, SET_CUTOFF, "Cutoff"))
    maxH = CLng(SettingNumber(settings, SET_MAX_H, "Backtest horizons"))
    If IsEmpty(settings(SET_BREAK, 1)) Then
        breaks = Empty
    Else
        breaks = Array(SettingDate(settings, SET_BREAK, "Declared break"))
    End If

    ' Series: from the first row down to the first empty month end.
    data = NamedArea(NM_DATA).Value
    n = 0
    Do While n < UBound(data, 1)
        If IsEmpty(data(n + 1, 1)) Then Exit Do
        n = n + 1
    Loop
    If n < 2 Then Err.Raise EX_ERR, "EX_DecayExample.RunDecayExample", "The series holds fewer than two month ends."
    ReDim dates(1 To n)
    ReDim bal(1 To n)
    ReDim cen(1 To n)
    For i = 1 To n
        If VarType(data(i, 1)) <> vbDate Then
            Err.Raise EX_ERR + 1, "EX_DecayExample.RunDecayExample", "Series row " & i & _
                      ": the month end is not a date."
        End If
        dates(i) = data(i, 1)
        bal(i) = SeriesNumber(data(i, 2), i, "balance", False)
        cen(i) = SeriesNumber(data(i, 3), i, "censored last balance", True)
    Next i

    IRRBB_DecayFit segment, currencyCode, dates, bal, estStart, estEnd, breaks, confidence, cutoff, fit, mpa, _
                   runoff, median, kappa, resid, diag
    IRRBB_DecayOverlay segment, mpa, ov, ovInfo, ovLabel
    IRRBB_DecayBacktest dates, bal, fit, testEnd, maxH, pairs, exceed, sm
    IRRBB_DecayCensoringSensitivity segment, currencyCode, dates, bal, cen, estStart, estEnd, breaks, confidence, _
                                    cutoff, sens, mpaAdj

    ' One value per label of the template.
    ReDim block(1 To 16, 1 To 1)
    block(1, 1) = fit(IRRBB_DF_MU_HAT)
    block(2, 1) = fit(IRRBB_DF_MU_STAR)
    block(3, 1) = fit(IRRBB_DF_SIGMA)
    block(4, 1) = fit(IRRBB_DF_Z)
    block(5, 1) = fit(IRRBB_DF_N)
    block(6, 1) = fit(IRRBB_DF_K)
    If fit(IRRBB_DF_K) > 0 Then block(7, 1) = kappa(1) Else block(7, 1) = "-"
    block(8, 1) = fit(IRRBB_DF_B0)
    block(9, 1) = fit(IRRBB_DF_CORE)
    block(10, 1) = fit(IRRBB_DF_NONCORE_SHARE)
    block(11, 1) = fit(IRRBB_DF_MEANLIFE)
    block(12, 1) = fit(IRRBB_DF_CORE_MEANLIFE)
    block(13, 1) = diag(IRRBB_DD_LB_P)
    block(14, 1) = diag(IRRBB_DD_JB_P)
    block(15, 1) = diag(IRRBB_DD_EMP_Q)
    block(16, 1) = diag(IRRBB_DD_NORM_Q)
    NamedArea(NM_FIT).Value = block

    ReDim block(1 To 12, 1 To 1)
    block(1, 1) = ovInfo(IRRBB_OV_CORE_SHARE_FIT)
    block(2, 1) = ovInfo(IRRBB_OV_CORE_SHARE_CAP)
    block(3, 1) = ovInfo(IRRBB_OV_CORE_SHARE)
    block(4, 1) = ovInfo(IRRBB_OV_MAT_CAP)
    block(5, 1) = ovInfo(IRRBB_OV_CORE_MEANLIFE_IN)
    block(6, 1) = ovInfo(IRRBB_OV_CUTOFF)
    block(7, 1) = ovInfo(IRRBB_OV_CORE_MEANLIFE)
    block(8, 1) = sm(IRRBB_BT_ORIGINS)
    block(9, 1) = sm(IRRBB_BT_PAIRS)
    block(10, 1) = sm(IRRBB_BT_EXCEED)
    block(11, 1) = sm(IRRBB_BT_RATE)
    block(12, 1) = sm(IRRBB_BT_TAIL)
    NamedArea(NM_OVERLAY).Value = block

    ReDim block(1 To 10, 1 To 1)
    block(1, 1) = sens(IRRBB_DS_MU_HAT)
    block(2, 1) = sens(IRRBB_DS_MU_STAR)
    block(3, 1) = sens(IRRBB_DS_SIGMA)
    block(4, 1) = sens(IRRBB_DS_B0)
    block(5, 1) = sens(IRRBB_DS_CORE)
    block(6, 1) = sens(IRRBB_DS_NONCORE_SHARE)
    block(7, 1) = sens(IRRBB_DS_MEANLIFE)
    block(8, 1) = sens(IRRBB_DS_CORE_MEANLIFE)
    block(9, 1) = sens(IRRBB_DS_CENSORED_TOTAL)
    block(10, 1) = sens(IRRBB_DS_CENSORED_MONTHS)
    NamedArea(NM_SENSITIVITY).Value = block

    ReDim block(1 To UBound(mpa) + 1, 1 To 6)
    For h = 0 To UBound(mpa)
        block(h + 1, 1) = h
        block(h + 1, 2) = mpa(h)
        block(h + 1, 3) = median(h)
        If h > 0 Then block(h + 1, 4) = runoff(h)
        block(h + 1, 5) = ov(h)
        block(h + 1, 6) = mpaAdj(h)
    Next h
    NamedArea(NM_PROFILE).Resize(UBound(mpa) + 1, 6).Value = block

    NamedArea(NM_INFO).Cells(INFO_FINISHED, 1).Value = Now
    NamedArea(NM_INFO).Cells(INFO_MODEL, 1).Value = IRRBB_DecayVersion()
    NamedArea(NM_INFO).Cells(INFO_LABEL, 1).Value = ovLabel
    NamedArea(NM_INFO).Cells(INFO_LIMITATION, 1).Value = "Decay results have no rate input: rate scenarios do not " & _
                                                    "reach this profile."
    NamedArea(NM_STATUS).Value = ST_COMPLETE
    Exit Sub

Fail:
    primary = "Primary error " & Err.Number & ": " & Err.Description & " [" & Err.Source & "]"
    ' Resume ends the handler, so an error while cleaning up is trapped too.
    Resume ReportPrimary
ReportPrimary:
    On Error GoTo CleanupFail
    ClearOutputs
    NamedArea(NM_INFO).Cells(INFO_PRIMARY, 1).Value = primary
    NamedArea(NM_STATUS).Value = "FAILED"
    Exit Sub
CleanupFail:
    cleanup = "Cleanup error " & Err.Number & ": " & Err.Description & " [" & Err.Source & "]"
    Resume ReportBoth
ReportBoth:
    On Error Resume Next
    NamedArea(NM_INFO).Cells(INFO_PRIMARY, 1).Value = primary
    NamedArea(NM_INFO).Cells(INFO_CLEANUP, 1).Value = cleanup
    NamedArea(NM_STATUS).Value = "FAILED"
End Sub


Public Sub ClearDecayExample()
    ClearOutputs
    NamedArea(NM_STATUS).Value = "NOT RUN"
End Sub


Private Sub ClearOutputs()
    NamedArea(NM_INFO).ClearContents
    NamedArea(NM_FIT).ClearContents
    NamedArea(NM_OVERLAY).ClearContents
    NamedArea(NM_SENSITIVITY).ClearContents
    NamedArea(NM_PROFILE).ClearContents
End Sub


Private Function NamedArea(ByVal definedName As String) As Range
    Set NamedArea = ThisWorkbook.Names(definedName).RefersToRange
End Function


Private Function SettingDate(ByRef settings As Variant, ByVal row As Long, ByVal label As String) As Date
    If VarType(settings(row, 1)) <> vbDate Then
        Err.Raise EX_ERR + 2, "EX_DecayExample.RunDecayExample", label & " must be a date."
    End If
    SettingDate = settings(row, 1)
End Function


Private Function SettingNumber(ByRef settings As Variant, ByVal row As Long, ByVal label As String) As Double
    Select Case VarType(settings(row, 1))
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency
            SettingNumber = settings(row, 1)
        Case Else
            Err.Raise EX_ERR + 3, "EX_DecayExample.RunDecayExample", label & " must be a number."
    End Select
End Function


' A series value: a number; an empty cell is 0 only where emptyIsZero.
Private Function SeriesNumber(ByVal raw As Variant, ByVal row As Long, ByVal label As String, _
                              ByVal emptyIsZero As Boolean) As Double
    If IsEmpty(raw) And emptyIsZero Then Exit Function
    Select Case VarType(raw)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency
            SeriesNumber = raw
        Case Else
            Err.Raise EX_ERR + 4, "EX_DecayExample.RunDecayExample", "Series row " & row & ": the " & label & _
                      " is not a number."
    End Select
End Function
