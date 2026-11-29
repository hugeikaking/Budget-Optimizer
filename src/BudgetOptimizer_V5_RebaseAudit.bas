Attribute VB_Name = "BudgetOptimizer_V5_RebaseAudit"
Option Explicit

' V5 / multicycle budget baseline AUDIT ONLY.
' Does not modify Budget_Data, Edit_Plan, Budget_Overview, or Budget_Trial.
' Does not accept/clear any old edits. Emits Rebase_Audit for human review.
' Compare each active Edit_Plan parameter to the latest source at each
' applicable month. Compare Overview Set QTY model-month plan separately.
'
' Status semantics for an edit parameter:
' ALL_CURRENT: every applicable source cell already equals the proposed edit
' NONE_CURRENT: none equals; old edit would still overwrite the new baseline
' PART_CURRENT: some equals and some does not
' NO_MONTH: requested month range does not intersect rolling source window
' INVALID: H40/row/month/source input conflict, treated as blocking
'
' Note: matching the new source value does not PROVE it was uploaded by user.
' This review is intentionally conservative.

Private Const RA_OUT As String = "Rebase_Audit"
Private Const RA_SRC As String = "Budget_Data"
Private Const RA_PLAN As String = "Edit_Plan"
Private Const RA_OV As String = "Budget_Overview"
Private Const RA_FIRST_MONTH As Long = 24
Private Const RA_NMONTHS As Long = 20

Public Sub AuditBudgetV5NewBaseline()
    Dim src As Worksheet, pl As Worksheet, ov As Worksheet, report As Worksheet
    Dim months(0 To RA_NMONTHS - 1) As Long, headerRow As Long
    Dim lastSrc As Long, lastPlan As Long, lastModels As Long
    Dim r As Long, k As Long, m As Long, outputRow As Long, sourceRow As Long
    Dim fromMonth As Long, toMonth As Long, targetMonth As Long
    Dim key As String, actualKey As String, model As String, expectedH40 As String
    Dim param As Variant, raw As Variant, srcVal As Variant, newVal As Variant
    Dim matched As Long, unequal As Long, errors As Long, scanned As Long
    Dim firstIssue As String, lastValue As Variant, effective As Long
    Dim firstMatch As String, firstMismatch As String
    Dim previousEvents As Boolean, previousScreen As Boolean
    Dim errorNumber As Long, errorText As String, stage As String
    Dim modelRows As Object, sourceModels As Object, modelByRow As Object
    Dim monthIndex As Long, planCount As Long, modelCount As Long
    Dim hasPlan As Boolean, status As String, detail As String

    previousEvents = Application.EnableEvents
    previousScreen = Application.ScreenUpdating
    On Error GoTo Failed
    Set src = ThisWorkbook.Worksheets(RA_SRC)
    Set pl = ThisWorkbook.Worksheets(RA_PLAN)
    Set ov = ThisWorkbook.Worksheets(RA_OV)
    lastSrc = src.Cells(src.Rows.Count, 19).End(xlUp).Row
    If lastSrc < 8 Then Err.Raise vbObjectError + 831, , "Budget_Data contains no budget rows."

    stage = "Locate rolling month headers"
    RAReadMonths src, months, headerRow
    stage = "Prepare audit report"
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    On Error Resume Next
    Set report = ThisWorkbook.Worksheets(RA_OUT)
    On Error GoTo Failed
    If report Is Nothing Then
        Set report = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        report.Name = RA_OUT
    End If
    report.Cells.Clear
    report.Range("A1").Value2 = "REBASE AUDIT - READ ONLY / NO CHANGES APPLIED"
    report.Range("A2").Value2 = "Generated"
    report.Range("B2").Value2 = Now
    report.Range("B2").NumberFormat = "yyyy-mm-dd hh:mm:ss"
    report.Range("A3").Value2 = "Source"
    report.Range("B3").Value2 = "Budget_Data (latest imported download)"
    report.Range("A4").Value2 = "Interpretation"
    report.Range("B4").Value2 = "ALL_CURRENT does not prove historical upload. No edits are removed."
    report.Range("A6:L6").Value = Array("Type", "Plan row / Overview row", "Source row", _
        "Model key", "H40", "Parameter", "From month", "To month", _
        "Months matched", "Months different", "Status", "Example / review note")
    report.Range("A1:L1").Font.Bold = True
    report.Range("A6:L6").Font.Bold = True
    report.Range("A6:L6").Interior.Color = RGB(41, 67, 97)
    report.Range("A6:L6").Font.Color = RGB(255, 255, 255)
    outputRow = 7

    Set sourceModels = CreateObject("Scripting.Dictionary")
    sourceModels.CompareMode = vbTextCompare
    Set modelByRow = CreateObject("Scripting.Dictionary")
    modelByRow.CompareMode = vbTextCompare
    model = vbNullString
    For r = headerRow + 1 To lastSrc
        If Not IsError(src.Cells(r, 2).Value2) Then
            If Len(Trim$(CStr(src.Cells(r, 2).Value2))) > 0 Then
                model = Trim$(CStr(src.Cells(r, 2).Value2))
            End If
        End If
        If Len(model) > 0 And RAIsDataRow(src, r) Then
            modelByRow(CStr(r)) = model
            If Not sourceModels.Exists(model) Then
                sourceModels.Add model, r
            End If
        End If
    Next r

    ' Exact active Edit_Plan input value vs latest source for applicable months.
    stage = "Audit active Edit_Plan inputs"
    lastPlan = pl.Cells(pl.Rows.Count, 2).End(xlUp).Row
    For r = 2 To lastPlan
        If UCase$(Trim$(CStr(pl.Cells(r, 1).Value2))) = "Y" Then
            planCount = planCount + 1
            sourceRow = CLng(Val(pl.Cells(r, 2).Value2))
            fromMonth = RAMonth(pl.Cells(r, 3).Value2)
            toMonth = RAMonth(pl.Cells(r, 4).Value2)
            expectedH40 = RAKey(pl.Cells(r, 9).Value2)
            actualKey = vbNullString
            model = vbNullString
            detail = vbNullString
            If sourceRow >= headerRow + 1 And sourceRow <= lastSrc Then
                actualKey = RAKey(src.Cells(sourceRow, 19).Value2)
                If modelByRow.Exists(CStr(sourceRow)) Then model = modelByRow(CStr(sourceRow))
            End If

            For k = 1 To 4
                raw = pl.Cells(r, k + 4).Value2
                If Not IsError(raw) Then
                    If Len(Trim$(CStr(raw))) = 0 Then GoTo NextParameter
                End If
                matched = 0: unequal = 0: errors = 0: effective = 0
                firstMismatch = vbNullString: firstMatch = vbNullString
                detail = vbNullString
                If sourceRow < headerRow + 1 Or sourceRow > lastSrc Or _
                    Not modelByRow.Exists(CStr(sourceRow)) Then
                    status = "INVALID"
                    detail = "Source row missing or not a numeric H40 budget row."
                ElseIf Len(expectedH40) > 0 And StrComp(expectedH40, actualKey, vbTextCompare) <> 0 Then
                    status = "INVALID"
                    detail = "Expected H40 differs from source current H40."
                ElseIf fromMonth = 0 Or toMonth = 0 Or fromMonth > toMonth Then
                    status = "INVALID"
                    detail = "Invalid Edit_Plan from/to month."
                ElseIf IsError(raw) Or Not IsNumeric(raw) Then
                    status = "INVALID"
                    detail = "Invalid proposed numeric value."
                Else
                    For m = 0 To RA_NMONTHS - 1
                        targetMonth = months(m)
                        If targetMonth >= fromMonth And targetMonth <= toMonth Then
                            effective = effective + 1
                            srcVal = src.Cells(sourceRow, RAInputCol(k) + m).Value2
                            If IsError(srcVal) Then
                                errors = errors + 1
                                detail = "Source value contains Excel error."
                            ElseIf RAEqual(srcVal, raw) Then
                                matched = matched + 1
                                If Len(firstMatch) = 0 Then firstMatch = CStr(targetMonth)
                            Else
                                unequal = unequal + 1
                                If Len(firstMismatch) = 0 Then firstMismatch = _
                                    CStr(targetMonth) & " current=" & CStr(srcVal) & _
                                    ", planned=" & CStr(raw)
                            End If
                        End If
                    Next m
                    status = RAStatus(effective, matched, unequal, errors)
                    If Len(detail) = 0 Then detail = firstMismatch
                    If Len(detail) = 0 Then detail = "Matching example: " & firstMatch
                End If
                report.Cells(outputRow, 1).Value2 = "EDIT"
                report.Cells(outputRow, 2).Value2 = r
                report.Cells(outputRow, 3).Value2 = sourceRow
                report.Cells(outputRow, 4).Value2 = model
                report.Cells(outputRow, 5).Value2 = actualKey
                report.Cells(outputRow, 6).Value2 = RAParamName(k)
                report.Cells(outputRow, 7).Value2 = pl.Cells(r, 3).Value2
                report.Cells(outputRow, 8).Value2 = pl.Cells(r, 4).Value2
                report.Cells(outputRow, 9).Value2 = matched
                report.Cells(outputRow, 10).Value2 = unequal
                report.Cells(outputRow, 11).Value2 = status
                report.Cells(outputRow, 12).Value2 = detail
                outputRow = outputRow + 1
NextParameter:
            Next k
        End If
    Next r

    ' Model-level Set QTY is deduplicated by B-column machine code, not H40.
    ' Source Set QTY may be repeated across H40 rows. Audit EVERY row in the
    ' model, not just the first row, to surface inconsistent uploaded values.
    stage = "Audit model-level Set QTY"
    lastModels = ov.Cells(ov.Rows.Count, 19).End(xlUp).Row
    If lastModels >= 40 Then
        For r = 40 To lastModels
            model = RAKey(ov.Cells(r, 19).Value2)
            If Len(model) > 0 Then
                modelCount = modelCount + 1
                For k = 0 To 11
                    raw = ov.Cells(r, 5 + k).Value2
                    If Not IsError(raw) Then
                        If Len(Trim$(CStr(raw))) = 0 Then GoTo NextSetMonth
                    End If
                    matched = 0: unequal = 0: errors = 0: effective = 0
                    firstMismatch = vbNullString
                    status = vbNullString
                    detail = vbNullString
                    If IsError(raw) Or Not IsNumeric(raw) Then
                        status = "INVALID": detail = "Invalid Overview monthly quantity."
                    ElseIf Not sourceModels.Exists(model) Then
                        status = "INVALID": detail = "Model not found in current Budget_Data."
                    Else
                        ' Header month in Overview E39:P39 is the authoritative
                        ' corresponding month; no assumption about shifting year.
                        targetMonth = RAMonth(ov.Cells(39, 5 + k).Value2)
                        monthIndex = -1
                        For m = 0 To RA_NMONTHS - 1
                            If months(m) = targetMonth Then monthIndex = m: Exit For
                        Next m
                        If monthIndex = -1 Then
                            status = "NO_MONTH"
                            detail = "Overview month missing in current source rolling window."
                        Else
                            For m = headerRow + 1 To lastSrc
                                If modelByRow.Exists(CStr(m)) Then
                                    If StrComp(CStr(modelByRow(CStr(m))), model, vbTextCompare) = 0 Then
                                        effective = effective + 1
                                        srcVal = src.Cells(m, RA_FIRST_MONTH + monthIndex).Value2
                                        If IsError(srcVal) Or Not IsNumeric(srcVal) Then
                                            errors = errors + 1
                                        ElseIf RAEqual(srcVal, raw) Then
                                            matched = matched + 1
                                        Else
                                            unequal = unequal + 1
                                            If Len(firstMismatch) = 0 Then firstMismatch = _
                                                "Source row " & m & ": current=" & CStr(srcVal) & _
                                                ", planned=" & CStr(raw)
                                        End If
                                    End If
                                End If
                            Next m
                            status = RAStatus(effective, matched, unequal, errors)
                            detail = firstMismatch
                            If effective = 0 Then status = "INVALID": detail = "No numeric source rows for model."
                        End If
                    End If

                    report.Cells(outputRow, 1).Value2 = "SET_QTY"
                    report.Cells(outputRow, 2).Value2 = r
                    If sourceModels.Exists(model) Then
                        report.Cells(outputRow, 3).Value2 = CLng(sourceModels(model))
                    Else
                        report.Cells(outputRow, 3).Value2 = 0
                    End If
                    report.Cells(outputRow, 4).Value2 = model
                    report.Cells(outputRow, 5).Value2 = "(all H40s)"
                    report.Cells(outputRow, 6).Value2 = "Set QTY"
                    report.Cells(outputRow, 7).Value2 = ov.Cells(39, 5 + k).Value2
                    report.Cells(outputRow, 8).Value2 = ov.Cells(39, 5 + k).Value2
                    report.Cells(outputRow, 9).Value2 = matched
                    report.Cells(outputRow, 10).Value2 = unequal
                    report.Cells(outputRow, 11).Value2 = status
                    report.Cells(outputRow, 12).Value2 = detail
                    outputRow = outputRow + 1
NextSetMonth:
                Next k
            End If
        Next r
    End If

    stage = "Format report"
    report.Columns("A").ColumnWidth = 13
    report.Columns("B:C").ColumnWidth = 19
    report.Columns("D:F").ColumnWidth = 19
    report.Columns("G:H").ColumnWidth = 16
    report.Columns("I:J").ColumnWidth = 17
    report.Columns("K").ColumnWidth = 18
    report.Columns("L").ColumnWidth = 70
    report.Range("A6:L" & Application.Max(7, outputRow - 1)).AutoFilter
    report.Rows("1:6").RowHeight = 25
    report.Activate
    report.Range("A1").Select

    Application.EnableEvents = previousEvents
    Application.ScreenUpdating = previousScreen
    MsgBox "Rebase audit completed." & vbCrLf & _
           "Active Edit_Plan rows: " & planCount & vbCrLf & _
           "Overview model rows: " & modelCount & vbCrLf & _
           "Review Rebase_Audit status and example notes." & vbCrLf & _
           "NO changes were applied to current budget or edits.", vbInformation
    Exit Sub

Failed:
    errorNumber = Err.Number: errorText = Err.Description
    Application.EnableEvents = previousEvents
    Application.ScreenUpdating = previousScreen
    MsgBox "Rebase audit failed during " & stage & " (" & errorNumber & "): " & errorText & vbCrLf & _
           "Source, Edit_Plan, Overview and Trial were not modified.", vbExclamation
End Sub

Private Function RAInputCol(ByVal idx As Long) As Long
    Select Case idx
        Case 1: RAInputCol = 44  ' Pcs/Set
        Case 2: RAInputCol = 84  ' S/P
        Case 3: RAInputCol = 104 ' Share
        Case 4: RAInputCol = 64  ' Comp Ratio
    End Select
End Function

Private Function RAParamName(ByVal idx As Long) As String
    Select Case idx
        Case 1: RAParamName = "Pcs/Set"
        Case 2: RAParamName = "S/P"
        Case 3: RAParamName = "Share"
        Case 4: RAParamName = "Comp Ratio"
    End Select
End Function

Private Function RAStatus(ByVal effective As Long, ByVal matched As Long, _
    ByVal unequal As Long, ByVal errors As Long) As String
    If effective = 0 Then
        RAStatus = "NO_MONTH"
    ElseIf errors > 0 Then
        RAStatus = "INVALID"
    ElseIf matched = effective Then
        RAStatus = "ALL_CURRENT"
    ElseIf matched = 0 Then
        RAStatus = "NONE_CURRENT"
    Else
        RAStatus = "PART_CURRENT"
    End If
End Function

Private Function RAEqual(ByVal a As Variant, ByVal b As Variant) As Boolean
    If IsError(a) Or IsError(b) Then Exit Function
    If Len(Trim$(CStr(a))) = 0 Or Len(Trim$(CStr(b))) = 0 Then Exit Function
    If IsNumeric(a) And IsNumeric(b) Then
        RAEqual = (Abs(CDbl(a) - CDbl(b)) <= _
            0.00000001 * Application.Max(1#, Abs(CDbl(a)), Abs(CDbl(b))))
    Else
        RAEqual = StrComp(Trim$(CStr(a)), Trim$(CStr(b)), vbTextCompare) = 0
    End If
End Function

Private Function RAKey(ByVal v As Variant) As String
    If IsError(v) Then Err.Raise vbObjectError + 841, , "Invalid identifier cell."
    RAKey = Trim$(Replace(CStr(v), ChrW$(160), " "))
End Function

Private Function RAMonth(ByVal v As Variant) As Long
    Dim re As Object, matches As Object
    If IsError(v) Then Exit Function
    If VarType(v) = vbDate Then
        RAMonth = Year(CDate(v)) * 100 + Month(CDate(v))
        Exit Function
    End If
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "(20[0-9]{2})[_/\-](1[0-2]|0?[1-9])([^0-9]|$)"
    If re.Test(CStr(v)) Then
        Set matches = re.Execute(CStr(v))
        RAMonth = CLng(matches(0).SubMatches(0)) * 100 + _
                  CLng(matches(0).SubMatches(1))
    End If
End Function

Private Sub RAReadMonths(ByVal ws As Worksheet, ByRef months() As Long, _
    ByRef headerRow As Long)
    Dim rr As Long, mm As Long, count As Long, best As Long
    Dim key As Long
    For rr = 1 To 25
        count = 0
        For mm = 0 To RA_NMONTHS - 1
            key = RAMonth(ws.Cells(rr, 127 + mm).Value2)
            If key = 0 Then key = RAMonth(ws.Cells(rr, RA_FIRST_MONTH + mm).Value2)
            If key > 0 Then count = count + 1
        Next mm
        If count > best Then best = count: headerRow = rr
    Next rr
    If best < 12 Then Err.Raise vbObjectError + 842, , "Rolling month header not found."
    For mm = 0 To RA_NMONTHS - 1
        months(mm) = RAMonth(ws.Cells(headerRow, 127 + mm).Value2)
        If months(mm) = 0 Then months(mm) = RAMonth(ws.Cells(headerRow, RA_FIRST_MONTH + mm).Value2)
        If months(mm) = 0 Then Err.Raise vbObjectError + 843, , "Missing month header."
        If mm > 0 Then
            If months(mm) <> RANextMonth(months(mm - 1)) Then _
                Err.Raise vbObjectError + 844, , "Source month headers are not consecutive."
        End If
    Next mm
End Sub

Private Function RANextMonth(ByVal monthKey As Long) As Long
    If monthKey Mod 100 = 12 Then
        RANextMonth = ((monthKey \ 100) + 1) * 100 + 1
    Else
        RANextMonth = monthKey + 1
    End If
End Function

Private Function RAIsDataRow(ByVal ws As Worksheet, ByVal rowNum As Long) As Boolean
    Dim idx As Long, mm As Long, count As Long, v As Variant, bases As Variant
    Dim key As String
    key = RAKey(ws.Cells(rowNum, 19).Value2)
    If Len(key) = 0 Or LCase$(key) = "h40" Or LCase$(key) = "eop" Then Exit Function
    bases = Array(24, 44, 64, 84, 104)
    For idx = 0 To 4
        For mm = 0 To RA_NMONTHS - 1
            v = ws.Cells(rowNum, CLng(bases(idx)) + mm).Value2
            If Not IsError(v) Then
                If IsNumeric(v) And Len(Trim$(CStr(v))) > 0 Then
                    count = count + 1
                    Exit For
                End If
            End If
        Next mm
        If count >= 2 Then
            RAIsDataRow = True
            Exit Function
        End If
    Next idx
End Function
