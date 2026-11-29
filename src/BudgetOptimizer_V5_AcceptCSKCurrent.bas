Attribute VB_Name = "BudgetOptimizer_V5_AcceptCSKCurrent"
Option Explicit

' Explicitly accept the currently imported Budget_Data as the only Current.
' Archive Edit_Plan and Budget_Overview before disabling all old edits.
' Previous Overview E:P Set QTY plan is replaced from current CSK by model/month.
' H40 targets and 26F input are never reset.
' Always trial on a copy of the workbook first.

Public Sub AcceptCSKAsCurrentV5()
    Dim src As Worksheet, pl As Worksheet, ov As Worksheet
    Dim editBackup As Worksheet, ovBackup As Worksheet
    Dim months(0 To 19) As Long, monthHeader As Long, fy As Long
    Dim sourceRows As Object, rr As Long, r As Long, m As Long
    Dim lastSrc As Long, lastOv As Long, lastPl As Long, sourceR As Long
    Dim model As String, carry As String, monthCode As Long, monthIndex As Long
    Dim qty As Variant, refQty As Variant, edited As Long, models As Long
    Dim newQty As Object, key As String, suffix As String
    Dim stage As String, n As Long, desc As String
    Dim prevEvents As Boolean, prevScreen As Boolean, errN As Long, errD As String
    Dim editBackName As String, ovBackName As String
    Dim alreadyChanged As Boolean

    prevEvents = Application.EnableEvents
    prevScreen = Application.ScreenUpdating
    On Error GoTo Failed

    Set src = ThisWorkbook.Worksheets("Budget_Data")
    Set pl = ThisWorkbook.Worksheets("Edit_Plan")
    Set ov = ThisWorkbook.Worksheets("Budget_Overview")
    lastSrc = src.Cells(src.Rows.Count, 19).End(xlUp).Row
    lastPl = pl.Cells(pl.Rows.Count, 2).End(xlUp).Row
    lastOv = ov.Cells(ov.Rows.Count, 19).End(xlUp).Row
    fy = CLng(ov.Range("B3").Value2)

    stage = "Validate latest CSK months"
    ACReadMonths src, months, monthHeader

    ' Do not silently accept an Overview plan when the same model has
    ' different Set QTY values in multiple H40 source rows.
    stage = "Verify model/month source consistency"
    Set newQty = CreateObject("Scripting.Dictionary")
    newQty.CompareMode = vbTextCompare
    carry = vbNullString
    For r = monthHeader + 1 To lastSrc
        If Not IsError(src.Cells(r, 2).Value2) Then
            If Len(Trim$(CStr(src.Cells(r, 2).Value2))) > 0 Then _
                carry = Trim$(CStr(src.Cells(r, 2).Value2))
        End If
        If Len(carry) > 0 And ACDataRow(src, r) Then
            For m = 0 To 19
                If ACFY(months(m)) = fy Then
                    key = carry & "|" & CStr(months(m))
                    qty = src.Cells(r, 24 + m).Value2
                    If IsError(qty) Or Not IsNumeric(qty) Then Err.Raise vbObjectError + 890, , _
                        "Invalid Set QTY at source row " & r & ", month " & months(m)
                    If CDbl(qty) < 0 Or CDbl(qty) <> Fix(CDbl(qty)) Then _
                        Err.Raise vbObjectError + 891, , "Set QTY must be a nonnegative integer at row " & r
                    If newQty.Exists(key) Then
                        refQty = newQty(key)
                        If CDbl(refQty) <> CDbl(qty) Then Err.Raise vbObjectError + 892, , _
                            "CSK has different Set QTY for model " & carry & _
                            " in month " & months(m) & " (row " & r & "). Review source before accepting."
                    Else
                        newQty.Add key, CDbl(qty)
                    End If
                End If
            Next m
        End If
    Next r

    stage = "Validate Overview model rows"
    If lastOv < 40 Then Err.Raise vbObjectError + 893, , "No Overview models at row 40+."
    Set sourceRows = CreateObject("Scripting.Dictionary")
    sourceRows.CompareMode = vbTextCompare
    For rr = 40 To lastOv
        model = Trim$(CStr(ov.Cells(rr, 19).Value2))
        If Len(model) > 0 Then
            models = models + 1
            If sourceRows.Exists(model) Then Err.Raise vbObjectError + 894, , _
                "Duplicate model in Overview S column: " & model
            sourceRows.Add model, rr
            For m = 0 To 11
                monthCode = ACFYMonth(fy, m)
                key = model & "|" & CStr(monthCode)
                If Not newQty.Exists(key) Then Err.Raise vbObjectError + 895, , _
                    "CSK missing model/month Set QTY: " & model & ", " & monthCode
            Next m
        End If
    Next rr
    If models = 0 Then Err.Raise vbObjectError + 896, , "No Overview model rows."

    If MsgBox("ACCEPT LATEST CSK AS ALL CURRENT?" & vbCrLf & vbCrLf & _
        "1. Archive existing Edit_Plan and Budget_Overview sheets." & vbCrLf & _
        "2. Disable and clear old Edit_Plan inputs." & vbCrLf & _
        "3. Replace Overview E:P monthly Set QTY with CSK current." & vbCrLf & _
        "4. Refresh Budget_Trial using CSK as sole baseline." & vbCrLf & vbCrLf & _
        "Any still-pending edits will be archived, not kept active." & vbCrLf & _
        "First SAVE A BACKUP .xlsm. Proceed?", vbYesNo + vbExclamation, _
        "Accept new CSK baseline") <> vbYes Then Exit Sub

    stage = "Make in-workbook archive copies"
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    suffix = Format$(Now, "yymmdd_hhnnss")
    editBackName = ACFreeName("ED_prev_" & suffix)
    pl.Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    Set editBackup = ActiveSheet
    editBackup.Name = editBackName

    ovBackName = ACFreeName("OV_prev_" & suffix)
    ov.Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    Set ovBackup = ActiveSheet
    ovBackup.Name = ovBackName

    stage = "Deactivate old Edit_Plan"
    If lastPl >= 2 Then
        pl.Range("A2:J" & lastPl).ClearContents
        alreadyChanged = True
    End If

    stage = "Set all Overview monthly quantities to CSK current"
    For rr = 40 To lastOv
        model = Trim$(CStr(ov.Cells(rr, 19).Value2))
        If Len(model) > 0 Then
            For m = 0 To 11
                monthCode = ACFYMonth(fy, m)
                ov.Cells(rr, 5 + m).Value2 = CDbl(newQty(model & "|" & CStr(monthCode)))
            Next m
        End If
    Next rr
    ov.Range("B10").Value2 = "ACTIVE"
    alreadyChanged = True

    stage = "Refresh Budget_Trial with new current baseline"
    ' RefreshBudgetSheet1Preview False handles errors internally, so use
    ' silent=True to have it raise on failure, enabling restoration here.
    RefreshBudgetSheet1Preview True

    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    MsgBox "NEW CSK BASELINE ACCEPTED." & vbCrLf & _
        "Current now comes from Budget_Data." & vbCrLf & _
        "Archived Edit_Plan: " & editBackName & vbCrLf & _
        "Archived Overview: " & ovBackName & vbCrLf & _
        "Budget_Trial refreshed. H40 targets unchanged." & vbCrLf & _
        "Check sample Pcs/Set, S/P, Share, Comp Ratio and Set QTY before export.", vbInformation
    Exit Sub

Failed:
    errN = Err.Number: errD = Err.Description
    On Error Resume Next
    If alreadyChanged Then
        If Not editBackup Is Nothing Then
            pl.Range("A2:J" & Application.Max(2, pl.Cells(pl.Rows.Count, 2).End(xlUp).Row)).ClearContents
            editBackup.UsedRange.Copy Destination:=pl.Range("A1")
        End If
        If Not ovBackup Is Nothing Then
            ovBackup.Range("E40:P" & lastOv).Copy Destination:=ov.Range("E40")
            ov.Range("B10").Value2 = ovBackup.Range("B10").Value2
        End If
    End If
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    MsgBox "Accept CSK failed at: " & stage & vbCrLf & _
        "Error " & errN & ": " & errD & vbCrLf & _
        "Source CSK was not edited. Backups (if created) are preserved." & vbCrLf & _
        "Recheck Trial and any restored edits before exporting.", vbExclamation
End Sub

Private Function ACFreeName(ByVal proposed As String) As String
    Dim i As Long, testName As String, sh As Worksheet
    testName = Left$(proposed, 31)
    For i = 0 To 99
        Set sh = Nothing
        On Error Resume Next
        Set sh = ThisWorkbook.Worksheets(testName)
        On Error GoTo 0
        If sh Is Nothing Then
            ACFreeName = testName
            Exit Function
        End If
        testName = Left$(proposed, 27) & "_" & CStr(i + 1)
    Next i
    Err.Raise vbObjectError + 897, , "Cannot create archive worksheet name."
End Function

Private Function ACFYMonth(ByVal fy As Long, ByVal offset As Long) As Long
    Dim d As Date
    d = DateSerial(fy, 4 + offset, 1)
    ACFYMonth = Year(d) * 100 + Month(d)
End Function

Private Function ACFY(ByVal monthKey As Long) As Long
    ACFY = monthKey \ 100
    If monthKey Mod 100 < 4 Then ACFY = ACFY - 1
End Function

Private Function ACMonth(ByVal v As Variant) As Long
    Dim re As Object, matches As Object
    If IsError(v) Then Exit Function
    If VarType(v) = vbDate Then
        ACMonth = Year(CDate(v)) * 100 + Month(CDate(v))
        Exit Function
    End If
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "(20[0-9]{2})[_/\-](1[0-2]|0?[1-9])([^0-9]|$)"
    If re.Test(CStr(v)) Then
        Set matches = re.Execute(CStr(v))
        ACMonth = CLng(matches(0).SubMatches(0)) * 100 + CLng(matches(0).SubMatches(1))
    End If
End Function

Private Sub ACReadMonths(ByVal src As Worksheet, ByRef keys() As Long, ByRef hdr As Long)
    Dim r As Long, m As Long, n As Long, best As Long, key As Long
    For r = 1 To 25
        n = 0
        For m = 0 To 19
            key = ACMonth(src.Cells(r, 127 + m).Value2)
            If key = 0 Then key = ACMonth(src.Cells(r, 24 + m).Value2)
            If key > 0 Then n = n + 1
        Next m
        If n > best Then best = n: hdr = r
    Next r
    If best < 12 Then Err.Raise vbObjectError + 898, , "Source rolling 20-month header not found."
    For m = 0 To 19
        keys(m) = ACMonth(src.Cells(hdr, 127 + m).Value2)
        If keys(m) = 0 Then keys(m) = ACMonth(src.Cells(hdr, 24 + m).Value2)
        If keys(m) = 0 Then Err.Raise vbObjectError + 899, , "Unrecognized month in CSK at position " & m
        If m > 0 Then
            If keys(m) <> ACFYMonth(keys(m - 1) \ 100, keys(m - 1) Mod 100 - 3) Then
                ' Proper consecutive-month check, including December->January.
                If keys(m) <> ACNextMonth(keys(m - 1)) Then _
                    Err.Raise vbObjectError + 900, , "Nonconsecutive rolling months in CSK."
            End If
        End If
    Next m
End Sub

Private Function ACNextMonth(ByVal key As Long) As Long
    If key Mod 100 = 12 Then
        ACNextMonth = (key \ 100 + 1) * 100 + 1
    Else
        ACNextMonth = key + 1
    End If
End Function

Private Function ACDataRow(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    Dim bases As Variant, i As Long, m As Long, count As Long, v As Variant, h As String
    h = Trim$(CStr(ws.Cells(r, 19).Value2))
    If Len(h) = 0 Or LCase$(h) = "h40" Or LCase$(h) = "eop" Then Exit Function
    bases = Array(24, 44, 64, 84, 104)
    For i = 0 To 4
        For m = 0 To 19
            v = ws.Cells(r, CLng(bases(i)) + m).Value2
            If Not IsError(v) Then
                If IsNumeric(v) And Len(Trim$(CStr(v))) > 0 Then
                    count = count + 1
                    Exit For
                End If
            End If
        Next m
        If count >= 2 Then
            ACDataRow = True
            Exit Function
        End If
    Next i
End Function
