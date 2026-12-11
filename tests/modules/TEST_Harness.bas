Attribute VB_Name = "TEST_Harness"
'==============================================================================
' TEST_Harness  (in-Excel regression runner, issue #8)
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every case registered in docs/methodology/TEST_CASES.md that has a VBA
'   implementation, with deterministic case IDs and assertion counts, and lists
'   every other registered case as NOT RUN. A failure is never shown as PASS.
'   The registry below mirrors the register in order; tools/test_vba_harness.py
'   fails if they differ. Case modules are reached through DispatchCase.
'
' OUTCOMES
'   PASS     every assertion of the case passed (and at least one ran)
'   FAIL     at least one assertion failed, or the case made no assertion
'   ERROR    the case raised an unexpected error (recorded as an assertion)
'   NOT RUN  registered, but no VBA implementation in this build
'
' STALE RESULTS AND ERRORS
'   Previous results are withdrawn before the run (status RUNNING). If the run
'   itself fails, the primary error and any cleanup error are both kept in the
'   status block (Checks_Info) with status FAILED. TEST_RunTestsWithWriteFault
'   exercises that path by making every results write fail.
'
' SHOWING THAT A RUN CAN FAIL
'   TEST_RunTestsWithInjectedFailures runs every case as RunTests does, adds one
'   failing assertion to HARN-OUT-01 and raises an unexpected error at the end of
'   DATA-CODES-01: the run must end COMPLETE - FAILURES with those two cases FAIL
'   and ERROR, and a following RunTests must withdraw them. Nothing else changes.
'
' OUTPUT
'   Sheet Checks, reached only through the defined names of
'   docs/WORKBOOK_CONTRACT.md: status (Checks_Status), run information
'   (Checks_Info), case table (Checks_Cases), assertion table
'   (Checks_Assertions); the build stamp is read from Readme_SourceCommit.
'   Tolerances follow TEST_CASES.md: abs |x - r| <= eps,
'   rel |x - r| <= eps * max(1, |r|), exact x = r.
'==============================================================================
Option Explicit

' Raised by a case module asked for a case it does not implement:
' vbObjectError + 1000, written as a literal because LibreOffice, the early
' warning proxy, does not compile the constant expression.
Public Const TEST_ERR_NO_CASE As Long = -2147220504

' Defined names of docs/WORKBOOK_CONTRACT.md; rows of Checks_Info in order.
Private Const NM_STATUS As String = "Checks_Status"
Private Const NM_INFO As String = "Checks_Info"
Private Const NM_CASES As String = "Checks_Cases"
Private Const NM_ASSERTIONS As String = "Checks_Assertions"
Private Const NM_SOURCE_COMMIT As String = "Readme_SourceCommit"
Private Const CUT_NOTE As String = " (a table is cut at its last row)"
Private Const INFO_STARTED As Long = 1
Private Const INFO_FINISHED As Long = 2
Private Const INFO_COMMIT As Long = 3
Private Const INFO_HOST As Long = 4
Private Const INFO_CASES As Long = 5
Private Const INFO_ASSERTIONS As Long = 6
Private Const INFO_PRIMARY As Long = 7
Private Const INFO_CLEANUP As Long = 8
' vbObjectError + 1001, a literal for the same reason as TEST_ERR_NO_CASE.
Private Const ERR_INJECTED_WRITE As Long = -2147220503
' vbObjectError + 1002, a literal for the same reason.
Private Const ERR_INJECTED_CASE As Long = -2147220502
Private Const INJECT_FAIL_CASE As String = "HARN-OUT-01"
Private Const INJECT_ERROR_CASE As String = "DATA-CODES-01"

Private mCaseId() As String
Private mCaseOutcome() As String
Private mCaseNote() As String
Private mCaseAsserts() As Long
Private mCasePassed() As Long
Private mCaseCount As Long
Private mCurrent As Long

Private mRows() As Variant
Private mRowCount As Long
Private mStarted As Date
Private mInjectWriteFault As Boolean
Private mInjectFailures As Boolean


'==============================================================================
' Entry point
'==============================================================================
Public Sub RunTests()
    Dim primary As String, cleanup As String, ids As Variant, i As Long
    On Error GoTo Fail
    mStarted = Now
    MarkStale
    ResetState

    ids = Registry()
    For i = LBound(ids) To UBound(ids)
        RunOne CStr(ids(i)(0)), CBool(ids(i)(1)), CStr(ids(i)(2))
    Next i
    WriteResults ""
    Exit Sub

Fail:
    ' Resume clears the error first: an error raised while a handler is still
    ' active is not trapped in this procedure and would escape with the status
    ' left at RUNNING and neither error recorded.
    primary = "Primary error " & Err.Number & ": " & Err.Description & " [" & Err.Source & "]"
    Resume ReportPrimary
ReportPrimary:
    On Error GoTo CleanupFail
    WriteResults primary
    Exit Sub
CleanupFail:
    cleanup = "Cleanup error " & Err.Number & ": " & Err.Description & " [" & Err.Source & "]"
    Resume ReportBoth
ReportBoth:
    On Error Resume Next
    NamedRange(NM_STATUS).Value = "FAILED"
    Info INFO_PRIMARY, primary
    Info INFO_CLEANUP, cleanup
    Debug.Print primary
    Debug.Print cleanup
End Sub


'------------------------------------------------------------------------------
' TEST_RunTestsWithWriteFault: run the harness with every results write failing,
' to show that the primary and the cleanup error are both reported and that no
' earlier result is left looking current. Leaves status FAILED.
'------------------------------------------------------------------------------
Public Sub TEST_RunTestsWithWriteFault()
    mInjectWriteFault = True
    On Error GoTo Done          ' RunTests reports its own errors; this only resets the flag
    RunTests
Done:
    mInjectWriteFault = False
End Sub


'------------------------------------------------------------------------------
' TEST_RunTestsWithInjectedFailures: run the harness with one failing assertion
' added to HARN-OUT-01 and an unexpected error raised in DATA-CODES-01, to show
' that a failure is reported as FAIL or ERROR and never as PASS. Leaves status
' COMPLETE - FAILURES; run RunTests afterwards to restore current results.
'------------------------------------------------------------------------------
Public Sub TEST_RunTestsWithInjectedFailures()
    mInjectFailures = True
    On Error GoTo Done          ' RunTests reports its own errors; this only resets the flag
    RunTests
Done:
    mInjectFailures = False
End Sub


'------------------------------------------------------------------------------
' Registry: (case ID, has VBA implementation, note). Order is the register's.
'------------------------------------------------------------------------------
Private Function Registry() As Variant
    ' Built as a Collection so the list never needs more than 24 line continuations.
    Dim c As New Collection, out() As Variant, i As Long
    Const DECAY_ONLY As String = "Decay model only; rate and stable parts not built"
    c.Add Array("HARN-OUT-01", True, "")
    c.Add Array("WB-LAYOUT-01", True, "")
    c.Add Array("DATA-VALID-01", True, "")
    c.Add Array("DATA-INVALID-01", True, "")
    c.Add Array("DATA-PIT-01", True, "")
    c.Add Array("DATA-PIT-02", True, "")
    c.Add Array("DATA-IMPORT-01", True, "")
    c.Add Array("DATA-RECON-01", True, "")
    c.Add Array("DATA-SHA-01", True, "")
    c.Add Array("DATA-PARSE-01", True, "")
    c.Add Array("DATA-PARSE-02", True, "")
    c.Add Array("DATA-CODES-01", True, "")
    c.Add Array("RATE-OLS-01", False, "Rate model not built")
    c.Add Array("RATE-ADF-01", False, "Rate model not built")
    c.Add Array("RATE-EG-01", False, "Rate model not built")
    c.Add Array("RATE-ECM-01", False, "Rate model not built")
    c.Add Array("RATE-ASYM-01", False, "Rate model not built")
    c.Add Array("RATE-HAC-01", False, "Rate model not built")
    c.Add Array("RATE-CONS-01", False, "Rate model not built")
    c.Add Array("RATE-SIM-01", False, "Rate model not built")
    c.Add Array("STAB-CASH-01", False, "Stable-amount model not built")
    c.Add Array("STAB-LOGIT-01", False, "Stable-amount model not built")
    c.Add Array("STAB-ROBUST-01", False, "Stable-amount model not built")
    c.Add Array("STAB-SEP-01", False, "Stable-amount model not built")
    c.Add Array("STAB-CONV-01", False, "Stable-amount model not built")
    c.Add Array("STAB-LEAK-01", False, "Stable-amount model not built")
    c.Add Array("DEC-LOG-01", True, "")
    c.Add Array("DEC-MPA-01", True, "")
    c.Add Array("DEC-PROF-01", True, "")
    c.Add Array("DEC-LIFE-01", True, "")
    c.Add Array("DEC-CAP-01", True, "")
    c.Add Array("DEC-E2E-01", True, "")
    c.Add Array("DEC-ERR-01", True, "")
    c.Add Array("DEC-CENS-01", True, "")
    c.Add Array("OOS-FREEZE-01", True, DECAY_ONLY)
    c.Add Array("OOS-LEAK-01", True, DECAY_ONLY)
    c.Add Array("OOS-SCORE-01", True, "Decay exceedance rate only; bias, MAE and RMSE not built")
    ReDim out(0 To c.Count - 1)
    For i = 1 To c.Count
        out(i - 1) = c(i)
    Next i
    Registry = out
End Function


Private Sub RunOne(ByVal caseId As String, ByVal built As Boolean, ByVal note As String)
    Dim errored As Boolean
    mCaseCount = mCaseCount + 1
    If mCaseCount > UBound(mCaseId) Then
        GrowCases
    End If
    mCurrent = mCaseCount
    mCaseId(mCurrent) = caseId
    mCaseNote(mCurrent) = note
    If built Then
        On Error GoTo CaseErr
        DispatchCase caseId
        If mInjectFailures Then InjectFailure caseId
        On Error GoTo 0
    End If

Finish:
    mCaseOutcome(mCurrent) = TEST_CaseOutcome(built, errored, mCaseAsserts(mCurrent), mCasePassed(mCurrent))
    If built And Not errored And mCaseAsserts(mCurrent) = 0 Then
        mCaseNote(mCurrent) = Trim$(note & " No assertion was executed.")
    End If
    Exit Sub

CaseErr:
    AddRow caseId, "Unexpected error " & Err.Number & ": " & Err.Description & " [" & Err.Source & "]", _
           Empty, Empty, Empty, "", "ERROR"
    mCaseAsserts(mCurrent) = mCaseAsserts(mCurrent) + 1
    errored = True
    Resume Finish
End Sub


' The deliberate failures of TEST_RunTestsWithInjectedFailures, after the case's
' own assertions; the case note says they were injected.
Private Sub InjectFailure(ByVal caseId As String)
    If caseId = INJECT_FAIL_CASE Then
        mCaseNote(mCurrent) = Trim$(mCaseNote(mCurrent) & " Failing assertion injected.")
        TEST_AssertTrue caseId, "injected failing assertion (TEST_RunTestsWithInjectedFailures)", False
    ElseIf caseId = INJECT_ERROR_CASE Then
        mCaseNote(mCurrent) = Trim$(mCaseNote(mCurrent) & " Unexpected error injected.")
        Err.Raise ERR_INJECTED_CASE, "TEST_Harness.InjectFailure", "Injected unexpected error"
    End If
End Sub


'------------------------------------------------------------------------------
' DispatchCase: route a built case to the module that implements it.
'------------------------------------------------------------------------------
Private Sub DispatchCase(ByVal caseId As String)
    Select Case caseId
        Case "HARN-OUT-01", "DATA-PARSE-01", "DATA-PARSE-02", "DATA-CODES-01"
            TEST_CoreCases.TEST_RunCoreCase caseId
        Case "WB-LAYOUT-01"
            TEST_WorkbookCases.TEST_RunWorkbookCase caseId
        Case "DATA-VALID-01", "DATA-INVALID-01", "DATA-PIT-01", "DATA-PIT-02"
            TEST_DataCases.TEST_RunDataCase caseId
        Case "DATA-IMPORT-01", "DATA-RECON-01"
            TEST_ImportCases.TEST_RunImportCase caseId
        Case "DATA-SHA-01"
            TEST_HashCases.TEST_RunHashCase caseId
        Case "DEC-LOG-01", "DEC-MPA-01", "DEC-PROF-01", "DEC-LIFE-01", "DEC-CAP-01", "DEC-E2E-01"
            TEST_DecayCases.TEST_RunDecayCase caseId
        Case "DEC-ERR-01", "DEC-CENS-01", "OOS-FREEZE-01", "OOS-LEAK-01", "OOS-SCORE-01"
            TEST_DecayCases.TEST_RunDecayCase caseId
        Case Else
            Err.Raise TEST_ERR_NO_CASE, "TEST_Harness.DispatchCase", "No VBA implementation for " & caseId & "."
    End Select
End Sub


'==============================================================================
' Outcome and tolerance rules (pure; tested by HARN-OUT-01)
'==============================================================================

'------------------------------------------------------------------------------
' TEST_CaseOutcome: NOT RUN if the case is not built; ERROR if it raised an
' unexpected error; FAIL if it made no assertion or any assertion failed;
' PASS only if every one of at least one assertion passed.
'------------------------------------------------------------------------------
Public Function TEST_CaseOutcome(ByVal built As Boolean, ByVal errored As Boolean, _
                                 ByVal asserts As Long, ByVal passed As Long) As String
    If Not built Then
        TEST_CaseOutcome = "NOT RUN"
    ElseIf errored Then
        TEST_CaseOutcome = "ERROR"
    ElseIf asserts = 0 Then
        TEST_CaseOutcome = "FAIL"
    ElseIf passed = asserts Then
        TEST_CaseOutcome = "PASS"
    Else
        TEST_CaseOutcome = "FAIL"
    End If
End Function


'------------------------------------------------------------------------------
' TEST_WithinTolerance (TEST_CASES.md): abs |x - r| <= eps;
' rel |x - r| <= eps * max(1, |r|); exact x = r. Any other kind is False.
'------------------------------------------------------------------------------
Public Function TEST_RowsToWrite(ByVal rows As Long, ByVal areaRows As Long) As Long
    ' The rows of a table written into a named area of areaRows rows: all of
    ' them, or the area's rows when the table is longer (it is then cut).
    If rows > areaRows Then
        TEST_RowsToWrite = areaRows
    Else
        TEST_RowsToWrite = rows
    End If
End Function


Public Function TEST_WithinTolerance(ByVal actual As Double, ByVal expected As Double, _
                                     ByVal kind As String, ByVal eps As Double) As Boolean
    Dim diff As Double
    diff = Abs(actual - expected)
    Select Case kind
        Case "abs"
            TEST_WithinTolerance = (diff <= eps)
        Case "rel"
            If Abs(expected) > 1 Then
                TEST_WithinTolerance = (diff <= eps * Abs(expected))
            Else
                TEST_WithinTolerance = (diff <= eps)
            End If
        Case "exact"
            TEST_WithinTolerance = (actual = expected)
        Case Else
            TEST_WithinTolerance = False
    End Select
End Function


'==============================================================================
' Assertions (called by TEST_* case modules)
'==============================================================================
Public Sub TEST_AssertNear(ByVal caseId As String, ByVal label As String, ByVal actual As Double, _
                           ByVal expected As Double, ByVal kind As String, ByVal eps As Double)
    Dim ok As Boolean
    ok = TEST_WithinTolerance(actual, expected, kind, eps)
    If kind <> "abs" And kind <> "rel" And kind <> "exact" Then
        label = label & " (unknown tolerance kind '" & kind & "')"
    End If
    Record caseId, label, expected, actual, Abs(actual - expected), kind & " " & Format$(eps, "0.0E+00"), ok
End Sub


Public Sub TEST_AssertText(ByVal caseId As String, ByVal label As String, ByVal actual As String, _
                           ByVal expected As String)
    Record caseId, label, expected, actual, Empty, "exact", actual = expected
End Sub


Public Sub TEST_AssertTrue(ByVal caseId As String, ByVal label As String, ByVal condition As Boolean)
    Record caseId, label, True, condition, Empty, "exact", condition
End Sub


Public Sub TEST_AssertError(ByVal caseId As String, ByVal label As String, ByVal actualNumber As Long, _
                            ByVal expectedNumber As Long)
    Record caseId, label, expectedNumber, actualNumber, Empty, "error number", actualNumber = expectedNumber
End Sub


Private Sub Record(ByVal caseId As String, ByVal label As String, ByVal expected As Variant, _
                   ByVal actual As Variant, ByVal diff As Variant, ByVal tolText As String, ByVal ok As Boolean)
    If mCurrent < 1 Then Exit Sub
    If caseId <> mCaseId(mCurrent) Then
        label = label & " (asserted for " & caseId & " while running " & mCaseId(mCurrent) & ")"
        ok = False
    End If
    mCaseAsserts(mCurrent) = mCaseAsserts(mCurrent) + 1
    If ok Then mCasePassed(mCurrent) = mCasePassed(mCurrent) + 1
    If ok Then
        AddRow caseId, label, expected, actual, diff, tolText, "PASS"
    Else
        AddRow caseId, label, expected, actual, diff, tolText, "FAIL"
    End If
End Sub


'==============================================================================
' State and output
'==============================================================================
Private Sub ResetState()
    ReDim mCaseId(1 To 64)
    ReDim mCaseOutcome(1 To 64)
    ReDim mCaseNote(1 To 64)
    ReDim mCaseAsserts(1 To 64)
    ReDim mCasePassed(1 To 64)
    mCaseCount = 0
    mCurrent = 0
    ReDim mRows(1 To 7, 1 To 1024)
    mRowCount = 0
End Sub


Private Sub GrowCases()
    Dim n As Long
    n = 2 * UBound(mCaseId)
    ReDim Preserve mCaseId(1 To n)
    ReDim Preserve mCaseOutcome(1 To n)
    ReDim Preserve mCaseNote(1 To n)
    ReDim Preserve mCaseAsserts(1 To n)
    ReDim Preserve mCasePassed(1 To n)
End Sub


Private Sub AddRow(ByVal caseId As String, ByVal label As String, ByVal expected As Variant, _
                   ByVal actual As Variant, ByVal diff As Variant, ByVal tolText As String, ByVal outcome As String)
    mRowCount = mRowCount + 1
    If mRowCount > UBound(mRows, 2) Then
        ReDim Preserve mRows(1 To 7, 1 To 2 * UBound(mRows, 2))
    End If
    mRows(1, mRowCount) = caseId
    mRows(2, mRowCount) = label
    mRows(3, mRowCount) = expected
    mRows(4, mRowCount) = actual
    mRows(5, mRowCount) = diff
    mRows(6, mRowCount) = tolText
    mRows(7, mRowCount) = outcome
End Sub


Private Sub MarkStale()
    NamedRange(NM_CASES).ClearContents
    NamedRange(NM_ASSERTIONS).ClearContents
    NamedRange(NM_INFO).ClearContents
    NamedRange(NM_STATUS).Value = "RUNNING - previous results withdrawn"
    Info INFO_STARTED, mStarted
End Sub


Private Sub WriteResults(ByVal primary As String)
    Dim i As Long, j As Long, n As Long, block() As Variant, cut As Boolean
    Dim nPass As Long, nFail As Long, nErr As Long, nNot As Long, aPass As Long, aTotal As Long
    If mInjectWriteFault Then
        Err.Raise ERR_INJECTED_WRITE, "TEST_Harness.WriteResults", "Injected results write fault"
    End If

    ' A table longer than its named area is cut at the area's last row and the
    ' cut is stated in the status (WORKBOOK_CONTRACT.md); the counts cover all.
    If mCaseCount > 0 Then
        n = TEST_RowsToWrite(mCaseCount, NamedRange(NM_CASES).Rows.Count)
        cut = (n < mCaseCount)
        ReDim block(1 To n, 1 To 6)
        For i = 1 To mCaseCount
            If i <= n Then
                block(i, 1) = mCaseId(i)
                block(i, 2) = mCaseOutcome(i)
                block(i, 3) = mCaseAsserts(i)
                block(i, 4) = mCasePassed(i)
                block(i, 5) = mCaseAsserts(i) - mCasePassed(i)
                block(i, 6) = mCaseNote(i)
            End If
            Select Case mCaseOutcome(i)
                Case "PASS": nPass = nPass + 1
                Case "FAIL": nFail = nFail + 1
                Case "ERROR": nErr = nErr + 1
                Case Else: nNot = nNot + 1
            End Select
            aPass = aPass + mCasePassed(i)
            aTotal = aTotal + mCaseAsserts(i)
        Next i
        NamedRange(NM_CASES).Resize(n, 6).Value = block
    End If
    If mRowCount > 0 Then
        n = TEST_RowsToWrite(mRowCount, NamedRange(NM_ASSERTIONS).Rows.Count)
        cut = cut Or (n < mRowCount)
        ReDim block(1 To n, 1 To 7)
        For i = 1 To n
            For j = 1 To 7
                block(i, j) = mRows(j, i)
            Next j
        Next i
        NamedRange(NM_ASSERTIONS).Resize(n, 7).Value = block
    End If

    If Len(primary) > 0 Then
        NamedRange(NM_STATUS).Value = "FAILED"
    ElseIf nFail + nErr > 0 Then
        NamedRange(NM_STATUS).Value = "COMPLETE - FAILURES" & IIf(cut, CUT_NOTE, "")
    Else
        NamedRange(NM_STATUS).Value = "COMPLETE - ALL EXECUTED CASES PASSED" & IIf(cut, CUT_NOTE, "")
    End If
    Info INFO_STARTED, mStarted
    Info INFO_FINISHED, Now
    Info INFO_COMMIT, SourceCommit()
    Info INFO_HOST, HostText()
    Info INFO_CASES, nPass & " PASS, " & nFail & " FAIL, " & nErr & " ERROR, " & nNot & " NOT RUN (of " & _
                     mCaseCount & " registered)"
    Info INFO_ASSERTIONS, aPass & " of " & aTotal & " assertions passed"
    Info INFO_PRIMARY, primary
End Sub


Private Sub Info(ByVal item As Long, ByVal value As Variant)
    NamedRange(NM_INFO).Cells(item, 1).Value = value
End Sub


Private Function NamedRange(ByVal definedName As String) As Range
    Set NamedRange = ThisWorkbook.Names(definedName).RefersToRange
End Function


Private Function SourceCommit() As String
    SourceCommit = "unknown"
    On Error GoTo Done
    SourceCommit = CStr(NamedRange(NM_SOURCE_COMMIT).Value)
Done:
End Function


Private Function HostText() As String
    HostText = "unknown"
    On Error Resume Next
    HostText = Application.Name & " " & Application.Version & " (build " & Application.Build & "), " & _
               Application.OperatingSystem
End Function


'------------------------------------------------------------------------------
' TEST_Summary: "cases passed / executed" of the last run, for automation.
'------------------------------------------------------------------------------
Public Function TEST_Summary() As String
    Dim i As Long, nPass As Long, nRun As Long
    For i = 1 To mCaseCount
        If mCaseOutcome(i) <> "NOT RUN" Then nRun = nRun + 1
        If mCaseOutcome(i) = "PASS" Then nPass = nPass + 1
    Next i
    TEST_Summary = nPass & "/" & nRun
End Function
