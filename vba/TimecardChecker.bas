Attribute VB_Name = "TimecardChecker"
'==============================================================================
' Timecard Checker
'------------------------------------------------------------------------------
' Reads a "TimePunches - Agency" export and creates "<file> - Checked.xlsx"
' with Checked and Issue Summary sheets:
'   Checked       : all data + Before lunch / During lunch + shift columns
'                   + Priority / Issue / Suggested Action
'   Issue Summary : count per issue + how the rules work
'
' Run  : button "Check Timecards" on sheet Start  (or Alt+F8 > RunTimecardCheck)
' Setup: Alt+F8 > CreateRunButton  (once, creates the button)
'
' Thresholds    -> sheet "Settings"
' Issue names   -> built into the code below; sheet "Issue Types" can override them
' Notes / hints -> sheet "Texts" (optional); defaults are short English notes
'==============================================================================
Option Explicit

Private Const PR_HIGH As String = "High"
Private Const PR_MED As String = "Medium"
Private Const PR_REV As String = "Review"
Private Const PR_INFO As String = "Info"
Private Const OUT_SUFFIX As String = " - Checked"

' ---- settings (minutes unless noted) ----
Private sSourceSheet As String
Private sCAText As String
Private mMeal1Req As Long, mMeal1Waive As Long, mMealMaxBefore As Long, mMealMin As Long
Private mMeal2Req As Long, mMeal2Waive As Long, mMinBreak As Long, mMicroPunch As Long
Private mShortSeg As Long, mLongSeg As Long, mNewShiftGap As Long, mWeekTol As Long

' ---- issue catalogue ----
Private catN As Long
Private catKey() As String, catLabel() As String, catPri() As String
Private catMeaning() As String, catAction() As String

'==============================================================================
' ENTRY POINTS
'==============================================================================
Public Sub RunTimecardCheck()
    Dim f As Variant, outPath As String
    f = Application.GetOpenFilename("Excel Files (*.xlsx;*.xlsm;*.xls),*.xlsx;*.xlsm;*.xls", , _
                                    "Choose the TimePunches file to check")
    If VarType(f) = vbBoolean Then Exit Sub
    outPath = ProcessFile(CStr(f))
    If outPath <> "" Then
        MsgBox "Done! Result file:" & vbCrLf & outPath, vbInformation, "Timecard Checker"
    End If
End Sub

Public Sub CreateRunButton()
    Dim ws As Worksheet, b As Object
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Start")
    On Error GoTo 0
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets(1)
    For Each b In ws.Buttons
        If b.name = "btnRunTimecardCheck" Then b.Delete
    Next b
    Set b = ws.Buttons.Add(ws.Range("B4").Left, ws.Range("B4").Top, 200, 40)
    b.name = "btnRunTimecardCheck"
    b.Caption = "Check Timecards"
    b.OnAction = "RunTimecardCheck"
    b.Font.Bold = True
    b.Font.Size = 12
    MsgBox "Created the 'Check Timecards' button on sheet " & ws.name & ".", vbInformation, "Timecard Checker"
End Sub

'==============================================================================
' MAIN
'==============================================================================
Public Function ProcessFile(ByVal srcPath As String) As String
    Dim wb As Workbook, wsRaw As Worksheet, ws As Worksheet, sm As Worksheet
    Dim data As Variant, lastRow As Long, lastCol As Long
    Dim calcMode As Long, outPath As String, basePath As String
    Dim i As Long, j As Long, k As Long, r As Long, c As Long, p As Long, q As Long
    Dim dErr As String, pErr As String, pCol As String

    ProcessFile = ""
    calcMode = Application.Calculation
    On Error GoTo Fail
    LoadSettings
    LoadCatalogue
    On Error GoTo Fail

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = -4135 ' xlCalculationManual

    ' ---- output path ----
    basePath = Left(srcPath, InStrRev(srcPath, ".") - 1)
    If LCase(Right(basePath, Len(OUT_SUFFIX))) = LCase(OUT_SUFFIX) Then
        basePath = Left(basePath, Len(basePath) - Len(OUT_SUFFIX))
    End If
    outPath = basePath & OUT_SUFFIX & ".xlsx"
    If LCase(outPath) = LCase(srcPath) Then outPath = basePath & OUT_SUFFIX & " " & Format(Now, "hhmmss") & ".xlsx"
    If IsWorkbookOpen(srcPath) Then
        Err.Raise vbObjectError + 1, , "The input file is open in Excel. Close it and run again:" & vbCrLf & srcPath
    End If
    If IsWorkbookOpen(outPath) Then
        Err.Raise vbObjectError + 1, , "The result file is open in Excel. Close it and run again:" & vbCrLf & outPath
    End If

    Set wb = Workbooks.Open(Filename:=srcPath, UpdateLinks:=0, ReadOnly:=True)
    Set wsRaw = Nothing
    On Error Resume Next
    Set wsRaw = wb.Worksheets(sSourceSheet)
    On Error GoTo Fail
    If wsRaw Is Nothing Then Set wsRaw = wb.Worksheets(1)

    ' ---- read raw data ----
    lastCol = wsRaw.Cells(1, wsRaw.Columns.Count).End(-4159).Column ' xlToLeft
    lastRow = wsRaw.UsedRange.Row + wsRaw.UsedRange.Rows.Count - 1
    If lastRow < 2 Then Err.Raise vbObjectError + 2, , "Sheet '" & wsRaw.name & "' has no data."
    data = wsRaw.Range(wsRaw.Cells(1, 1), wsRaw.Cells(lastRow, lastCol)).Value

    Dim colEmp As Long, colName As Long, colDate As Long, colAmt As Long, colLoc As Long, missing As String
    colEmp = HeaderCol(data, lastCol, "Employee ID")
    colName = HeaderCol(data, lastCol, "Full Name")
    colDate = HeaderCol(data, lastCol, "Date")
    colAmt = HeaderCol(data, lastCol, "Amount")
    colLoc = HeaderCol(data, lastCol, "Location Name")
    If colEmp = 0 Then missing = missing & " Employee ID,"
    If colName = 0 Then missing = missing & " Full Name,"
    If colDate = 0 Then missing = missing & " Date,"
    If colAmt = 0 Then missing = missing & " Amount,"
    If colLoc = 0 Then missing = missing & " Location Name,"
    If HeaderCol(data, lastCol, "Punch In 1") = 0 Then missing = missing & " Punch In 1,"
    If HeaderCol(data, lastCol, "Punch Out 1") = 0 Then missing = missing & " Punch Out 1,"
    If missing <> "" Then Err.Raise vbObjectError + 3, , "Sheet '" & wsRaw.name & "' is missing columns:" & missing

    ' punch columns (Punch In 1, Punch Out 1, Punch In 2, ...)
    Dim nPairs As Long, pinCol() As Long, poutCol() As Long
    nPairs = 0
    Do While HeaderCol(data, lastCol, "Punch In " & (nPairs + 1)) > 0 And _
             HeaderCol(data, lastCol, "Punch Out " & (nPairs + 1)) > 0
        nPairs = nPairs + 1
        ReDim Preserve pinCol(1 To nPairs): ReDim Preserve poutCol(1 To nPairs)
        pinCol(nPairs) = HeaderCol(data, lastCol, "Punch In " & nPairs)
        poutCol(nPairs) = HeaderCol(data, lastCol, "Punch Out " & nPairs)
    Loop
    Dim isComment() As Boolean, isPunch() As Boolean
    ReDim isComment(1 To lastCol): ReDim isPunch(1 To lastCol)
    For c = 1 To lastCol
        If LCase(Left(Trim(CStr(data(1, c))), 7)) = "comment" Then isComment(c) = True
    Next c
    For k = 1 To nPairs
        isPunch(pinCol(k)) = True: isPunch(poutCol(k)) = True
    Next k

    ' ---- records (non-empty rows) ----
    Dim nRec As Long, srcRow() As Long, empty_ As Boolean
    ReDim srcRow(1 To lastRow)
    nRec = 0
    For r = 2 To lastRow
        empty_ = True
        For c = 1 To lastCol
            If Not IsBlankV(data(r, c)) Then empty_ = False: Exit For
        Next c
        If Not empty_ Then nRec = nRec + 1: srcRow(nRec) = r
    Next r
    If nRec = 0 Then Err.Raise vbObjectError + 2, , "No data rows found."

    Dim rEmpIdx() As Long, rDay() As Long, rNP() As Long, rOOO() As Boolean, rOdd() As Boolean
    Dim rSegN() As Long, sgS() As Long, sgE() As Long, rMin() As Long, rAmt() As Double
    Dim rCA() As Boolean, rComment() As Boolean, rNoID() As Boolean
    ReDim rEmpIdx(1 To nRec): ReDim rDay(1 To nRec): ReDim rNP(1 To nRec)
    ReDim rOOO(1 To nRec): ReDim rOdd(1 To nRec): ReDim rSegN(1 To nRec)
    ReDim sgS(1 To nRec, 1 To nPairs): ReDim sgE(1 To nRec, 1 To nPairs)
    ReDim rMin(1 To nRec): ReDim rAmt(1 To nRec): ReDim rCA(1 To nRec): ReDim rComment(1 To nRec)
    ReDim rNoID(1 To nRec)

    Dim empCol As New Collection, nEmp As Long, empKey As String
    Dim pts() As Long, np As Long, x As Long, cur As Long, v As Variant
    ReDim pts(1 To 2 * nPairs)
    nEmp = 0
    For i = 1 To nRec
        r = srcRow(i)
        If IsBlankV(data(r, colEmp)) Then
            ' A blank Employee ID must not merge different workers into one
            ' phantom shift: every ID-less row gets its own worker key.
            empKey = "E#ROW" & i
            rNoID(i) = True
        Else
            empKey = "E" & CStr(data(r, colEmp))
        End If
        rEmpIdx(i) = 0
        On Error Resume Next
        rEmpIdx(i) = empCol(empKey)
        On Error GoTo Fail
        If rEmpIdx(i) = 0 Then nEmp = nEmp + 1: empCol.Add nEmp, empKey: rEmpIdx(i) = nEmp

        If IsBlankV(data(r, colDate)) Then
            Err.Raise vbObjectError + 10, , "Row " & r & " (" & CStr(data(r, colName)) & "): cannot read Date (blank)"
        End If
        On Error Resume Next
        rDay(i) = ParseDay(data(r, colDate))
        If Err.Number <> 0 Then
            dErr = Err.Description
            On Error GoTo Fail
            Err.Raise vbObjectError + 10, , "Row " & r & " (" & CStr(data(r, colName)) & "): cannot read Date " & CStr(data(r, colDate)) & " - " & dErr
        End If
        On Error GoTo Fail
        np = 0: cur = 0
        For k = 1 To nPairs
            For j = 1 To 2
                If j = 1 Then v = data(r, pinCol(k)) Else v = data(r, poutCol(k))
                If Not IsBlankV(v) Then
                    On Error Resume Next
                    x = rDay(i) * 1440 + ParseMinute(v)
                    If Err.Number <> 0 Then
                        pErr = Err.Description
                        If j = 1 Then pCol = CStr(data(1, pinCol(k))) Else pCol = CStr(data(1, poutCol(k)))
                        On Error GoTo Fail
                        Err.Raise vbObjectError + 11, , "Row " & r & " (" & CStr(data(r, colName)) & "): cannot read " & pCol & " " & CStr(v) & " - " & pErr
                    End If
                    On Error GoTo Fail
                    If np > 0 And x < cur Then
                        ' Roll over to the next day only when the earlier punch
                        ' is plausibly after midnight: an AM punch after a
                        ' late-evening punch. Anything else is out of order
                        ' (usually an AM/PM typo), not a next-day punch.
                        If (x Mod 1440) < 720 And (cur Mod 1440) >= 1020 Then
                            Do While x < cur: x = x + 1440: Loop
                        Else
                            rOOO(i) = True
                        End If
                    End If
                    np = np + 1: pts(np) = x
                    If np = 1 Or x > cur Then cur = x
                End If
            Next j
        Next k
        rNP(i) = np
        rOdd(i) = (np Mod 2 = 1)
        rSegN(i) = np \ 2
        rMin(i) = 0
        For k = 1 To rSegN(i)
            sgS(i, k) = pts(2 * k - 1): sgE(i, k) = pts(2 * k)
            If sgE(i, k) < sgS(i, k) Then
                ' Reversed In/Out pair: corrupt data, not a negative shift.
                sgE(i, k) = sgS(i, k)
                rOOO(i) = True
            End If
            rMin(i) = rMin(i) + (sgE(i, k) - sgS(i, k))
        Next k
        If IsNumeric(data(r, colAmt)) And Not IsBlankV(data(r, colAmt)) Then rAmt(i) = CDbl(data(r, colAmt))
        rCA(i) = (InStr(1, CStr(data(r, colLoc)), sCAText, vbTextCompare) > 0)
        For c = 1 To lastCol
            If isComment(c) Then
                If Not IsBlankV(data(r, c)) Then rComment(i) = True
            End If
        Next c
    Next i

    ' ---- all segments, sorted by employee then start ----
    Dim nSeg As Long, gS() As Long, gE() As Long, gRow() As Long, gEmp() As Long
    Dim gKey() As Double, ord() As Long
    nSeg = 0
    For i = 1 To nRec: nSeg = nSeg + rSegN(i): Next i
    If nSeg > 0 Then
        ReDim gS(1 To nSeg): ReDim gE(1 To nSeg): ReDim gRow(1 To nSeg): ReDim gEmp(1 To nSeg)
        ReDim gKey(1 To nSeg): ReDim ord(1 To nSeg)
    End If
    p = 0
    For i = 1 To nRec
        For k = 1 To rSegN(i)
            p = p + 1
            gS(p) = sgS(i, k): gE(p) = sgE(i, k): gRow(p) = i: gEmp(p) = rEmpIdx(i)
            gKey(p) = CDbl(gEmp(p)) * 1000000000# + gS(p) + gE(p) / 1000000000#
            ord(p) = p
        Next k
    Next i
    If nSeg > 1 Then QuickSortNum gKey, ord, 1, nSeg

    ' ---- stitch shifts ----
    Dim nSh As Long, shFrom() As Long, shTo() As Long
    ReDim shFrom(1 To nSeg + 1): ReDim shTo(1 To nSeg + 1)
    nSh = 0
    For p = 1 To nSeg
        q = ord(p)
        If p = 1 Then
            nSh = 1: shFrom(1) = 1
        ElseIf gEmp(q) <> gEmp(ord(p - 1)) Or (gS(q) - gE(ord(p - 1))) >= mNewShiftGap Then
            shTo(nSh) = p - 1
            nSh = nSh + 1: shFrom(nSh) = p
        End If
    Next p
    If nSh > 0 Then shTo(nSh) = nSeg

    Dim shTotal() As Long, shFirstBlock() As Long, shFirstBreak() As Long, shNBreaks() As Long
    Dim shStart() As Long, shEnd() As Long, shCA() As Boolean, shNRows() As Long, shFirstRow() As Long
    Dim shTags() As String
    Dim rowShifts() As String, rowStarts() As String
    ReDim rowShifts(1 To nRec): ReDim rowStarts(1 To nRec)
    If nSh > 0 Then
        ReDim shTotal(1 To nSh): ReDim shFirstBlock(1 To nSh): ReDim shFirstBreak(1 To nSh)
        ReDim shNBreaks(1 To nSh): ReDim shStart(1 To nSh): ReDim shEnd(1 To nSh)
        ReDim shCA(1 To nSh): ReDim shNRows(1 To nSh): ReDim shFirstRow(1 To nSh): ReDim shTags(1 To nSh)
    End If

    Dim s As Long, work As Long, blkEnd As Long, a As Long, b As Long, minRow As Long, seen As String
    For s = 1 To nSh
        q = ord(shFrom(s))
        work = gE(q) - gS(q): blkEnd = gE(q)
        shTotal(s) = 0: shNBreaks(s) = 0: shFirstBreak(s) = -1: shFirstBlock(s) = -1
        For p = shFrom(s) + 1 To shTo(s)
            q = ord(p)
            a = gS(q): b = gE(q)
            If a - blkEnd < mMinBreak Then
                If a < blkEnd Then a = blkEnd
                If b > a Then work = work + (b - a): blkEnd = b
            Else
                shTotal(s) = shTotal(s) + work
                If shNBreaks(s) = 0 Then shFirstBlock(s) = work: shFirstBreak(s) = a - blkEnd
                shNBreaks(s) = shNBreaks(s) + 1
                work = b - a: blkEnd = b
            End If
        Next p
        shTotal(s) = shTotal(s) + work
        If shNBreaks(s) = 0 Then shFirstBlock(s) = work
        shStart(s) = gS(ord(shFrom(s)))
        shEnd(s) = gE(ord(shTo(s)))
        shFirstRow(s) = gRow(ord(shFrom(s)))

        seen = ",": minRow = 0
        For p = shFrom(s) To shTo(s)
            i = gRow(ord(p))
            If InStr(seen, "," & i & ",") = 0 Then
                seen = seen & i & ","
                shNRows(s) = shNRows(s) + 1
                rowShifts(i) = rowShifts(i) & "," & s
                If minRow = 0 Or i < minRow Then minRow = i
            End If
        Next p
        rowStarts(shFirstRow(s)) = rowStarts(shFirstRow(s)) & "," & s
        shCA(s) = rCA(minRow)
        shTags(s) = ShiftTags(shTotal(s), shNBreaks(s), shFirstBlock(s), shFirstBreak(s), shCA(s), shNRows(s))
    Next s

    ' ---- weekly totals per employee ----
    Dim empAmt() As Double, empMin() As Long
    ReDim empAmt(1 To nEmp): ReDim empMin(1 To nEmp)
    For i = 1 To nRec
        empAmt(rEmpIdx(i)) = empAmt(rEmpIdx(i)) + rAmt(i)
        empMin(rEmpIdx(i)) = empMin(rEmpIdx(i)) + rMin(i)
    Next i

    ' ---- row tags ----
    Dim rowTagIdx() As String, has() As Boolean, ids As Variant, tg As Variant
    Dim dispSh() As Long, segMin As Long
    ReDim rowTagIdx(1 To nRec): ReDim dispSh(1 To nRec)
    For i = 1 To nRec
        ReDim has(1 To catN)
        If rowStarts(i) <> "" Then
            dispSh(i) = LastId(rowStarts(i))
            ids = Split(Mid(rowStarts(i), 2), ",")
            For k = LBound(ids) To UBound(ids)
                MarkTags has, shTags(CLng(ids(k)))
            Next k
        ElseIf rowShifts(i) <> "" Then
            dispSh(i) = LastId(rowShifts(i))
            MarkTags has, shTags(dispSh(i))
        End If
        If rOOO(i) Then MarkTag has, "OVERLAP"
        If rNoID(i) Then MarkTag has, "NOID"
        If rOdd(i) Then MarkTag has, "ORPHAN"
        If rNP(i) = 0 And rAmt(i) > 0 Then MarkTag has, "NOPUNCH"
        If rNP(i) > 4 Then MarkTag has, "EXTRA"
        For k = 1 To rSegN(i)
            segMin = sgE(i, k) - sgS(i, k)
            If segMin > mLongSeg Then MarkTag has, "LONGSEG"
            If segMin < mMicroPunch Then
                MarkTag has, "MICROSEG"
            ElseIf segMin < mShortSeg Then
                MarkTag has, "SHORTSEG"
            End If
            If k < rSegN(i) Then
                If sgS(i, k + 1) - sgE(i, k) >= 0 And sgS(i, k + 1) - sgE(i, k) < mMinBreak Then MarkTag has, "MICROGAP"
            End If
        Next k
        If Abs(empAmt(rEmpIdx(i)) * 60 - empMin(rEmpIdx(i))) > mWeekTol Then MarkTag has, "WEEKDIFF"
        If rComment(i) Then MarkTag has, "MANUAL"
        If Not rCA(i) Then MarkTag has, "NONCA"
        rowTagIdx(i) = OrderedTags(has)  ' e.g. ",1,5,17"
    Next i

    '==========================================================================
    ' OUTPUT SHEET "Checked"
    '==========================================================================
    DeleteSheetIfExists wb, "Checked"
    DeleteSheetIfExists wb, "Issue Summary"
    Set ws = wb.Worksheets.Add(After:=wsRaw)
    ws.name = "Checked"

    ' layout
    Dim nOut As Long, outHdr() As String, outSrc() As Long, outNew() As Boolean
    ReDim outHdr(1 To lastCol + 16): ReDim outSrc(1 To lastCol + 16): ReDim outNew(1 To lastCol + 16)
    Dim coBefore As Long, coDuring As Long, coShift As Long, coSType As Long, coSStart As Long, coSEnd As Long
    Dim coSHours As Long, coSBefore As Long, coSLunch As Long, coRHours As Long, coPri As Long
    Dim coIssue As Long, coAction As Long, coOrig As Long, coLastOrig As Long
    Dim srcToOut() As Long
    ReDim srcToOut(1 To lastCol)
    nOut = 0
    For c = 1 To lastCol
        nOut = nOut + 1: outHdr(nOut) = CStr(data(1, c)): outSrc(nOut) = c: srcToOut(c) = nOut
        If CStr(data(1, c)) = "Punch Out 1" Then
            nOut = nOut + 1: outHdr(nOut) = "Before lunch": outNew(nOut) = True: coBefore = nOut
        End If
        If CStr(data(1, c)) = "Punch In 2" Then
            nOut = nOut + 1: outHdr(nOut) = "During lunch": outNew(nOut) = True: coDuring = nOut
        End If
    Next c
    coLastOrig = nOut
    If coDuring = 0 Then nOut = nOut + 1: outHdr(nOut) = "During lunch": outNew(nOut) = True: coDuring = nOut
    nOut = nOut + 1: outHdr(nOut) = "Shift ID": coShift = nOut
    nOut = nOut + 1: outHdr(nOut) = "Shift Type": coSType = nOut
    nOut = nOut + 1: outHdr(nOut) = "Shift Start": coSStart = nOut
    nOut = nOut + 1: outHdr(nOut) = "Shift End": coSEnd = nOut
    nOut = nOut + 1: outHdr(nOut) = "Shift Total Hours (from punches)": coSHours = nOut
    nOut = nOut + 1: outHdr(nOut) = "Shift Work Before 1st Lunch": coSBefore = nOut
    nOut = nOut + 1: outHdr(nOut) = "Shift 1st Lunch Length": coSLunch = nOut
    nOut = nOut + 1: outHdr(nOut) = "Row Hours (from punches)": coRHours = nOut
    nOut = nOut + 1: outHdr(nOut) = "Priority": coPri = nOut
    nOut = nOut + 1: outHdr(nOut) = "Issue": coIssue = nOut
    nOut = nOut + 1: outHdr(nOut) = "Suggested Action": coAction = nOut
    nOut = nOut + 1: outHdr(nOut) = "Orig Row #": coOrig = nOut
    For c = coLastOrig + 1 To nOut: outNew(c) = True: Next c

    ' output order: name, employee, first punch
    Dim sortKey() As String, outOrd() As Long, firstMin As Long
    ReDim sortKey(1 To nRec): ReDim outOrd(1 To nRec)
    For i = 1 To nRec
        If rSegN(i) > 0 Then firstMin = sgS(i, 1) Else firstMin = rDay(i) * 1440
        sortKey(i) = LCase(CStr(data(srcRow(i), colName))) & vbTab & CStr(data(srcRow(i), colEmp)) & vbTab & _
                     Format(firstMin, "000000000000")
        outOrd(i) = i
    Next i
    If nRec > 1 Then QuickSortStr sortKey, outOrd, 1, nRec

    ' text columns stay text (keep IDs like 00123 intact)
    For c = 1 To lastCol
        If Not isPunch(c) And c <> colDate And c <> colAmt Then
            For r = 2 To lastRow
                If Not IsBlankV(data(r, c)) Then
                    If VarType(data(r, c)) = vbString Then ws.Columns(srcToOut(c)).NumberFormat = "@"
                    Exit For
                End If
            Next r
        End If
    Next c

    ' values
    Dim vals() As Variant, n As Long, sh As Long, tagList As Variant, issueTxt As String
    Dim topIdx As Long
    ReDim vals(1 To nRec + 1, 1 To nOut)
    For c = 1 To nOut: vals(1, c) = outHdr(c): Next c
    For n = 1 To nRec
        i = outOrd(n): r = srcRow(i)
        For c = 1 To nOut
            If Not outNew(c) Then
                k = outSrc(c)
                v = data(r, k)
                If isPunch(k) And Not IsBlankV(v) Then
                    vals(n + 1, c) = ParseMinute(v) / 1440#
                ElseIf k = colDate And Not IsBlankV(v) Then
                    vals(n + 1, c) = CDbl(rDay(i))
                Else
                    vals(n + 1, c) = v
                End If
            End If
        Next c
        sh = dispSh(i)
        If sh > 0 Then
            vals(n + 1, coShift) = sh
            vals(n + 1, coSType) = IIf(Int(shStart(sh) / 1440) <> Int(shEnd(sh) / 1440), "Overnight", "Day")
            vals(n + 1, coSStart) = shStart(sh) / 1440#
            vals(n + 1, coSEnd) = shEnd(sh) / 1440#
            vals(n + 1, coSHours) = Round(shTotal(sh) / 60#, 4)
            If shNBreaks(sh) > 0 Then
                vals(n + 1, coSBefore) = shFirstBlock(sh) / 1440#
                vals(n + 1, coSLunch) = shFirstBreak(sh) / 1440#
            Else
                vals(n + 1, coSBefore) = "No lunch"
            End If
        End If
        vals(n + 1, coOrig) = srcRow(i)
        If rowTagIdx(i) <> "" Then
            tagList = Split(Mid(rowTagIdx(i), 2), ",")
            issueTxt = ""
            For k = LBound(tagList) To UBound(tagList)
                If issueTxt <> "" Then issueTxt = issueTxt & " | "
                issueTxt = issueTxt & catLabel(CLng(tagList(k)))
            Next k
            topIdx = CLng(tagList(LBound(tagList)))
            vals(n + 1, coPri) = catPri(topIdx)
            vals(n + 1, coIssue) = issueTxt
            vals(n + 1, coAction) = catAction(topIdx)
        Else
            vals(n + 1, coPri) = "OK"
        End If
    Next n
    ws.Range(ws.Cells(1, 1), ws.Cells(nRec + 1, nOut)).Value = vals

    Dim lastOut As Long: lastOut = nRec + 1
    ' R1C1 formulas: identical text on every row (RC7 = same row, column 7).
    ' A negative difference (Out earlier than In) returns blank instead of
    ' wrapping to ~24h the way MOD(...,1) would, so the formula columns
    ' never contradict the code's own numbers.
    Dim pi1 As String, po1 As String, pi2 As String, terms As String
    pi1 = "RC" & srcToOut(pinCol(1)): po1 = "RC" & srcToOut(poutCol(1))
    ws.Range(ws.Cells(2, coBefore), ws.Cells(lastOut, coBefore)).FormulaR1C1 = _
        "=IF(OR(" & pi1 & "=""""," & po1 & "=""""),"""",IF(" & po1 & "<" & pi1 & "," & Chr(34) & Chr(34) & "," & po1 & "-" & pi1 & "))"
    If nPairs >= 2 Then
        pi2 = "RC" & srcToOut(pinCol(2))
        ws.Range(ws.Cells(2, coDuring), ws.Cells(lastOut, coDuring)).FormulaR1C1 = _
            "=IF(OR(" & po1 & "=""""," & pi2 & "=""""),"""",IF(" & pi2 & "<" & po1 & "," & Chr(34) & Chr(34) & "," & pi2 & "-" & po1 & "))"
    End If
    terms = ""
    For k = 1 To nPairs
        If terms <> "" Then terms = terms & "+"
        terms = terms & "IF(OR(RC" & srcToOut(pinCol(k)) & "="""",RC" & srcToOut(poutCol(k)) & _
                "=""""),0,IF(RC" & srcToOut(poutCol(k)) & "<RC" & srcToOut(pinCol(k)) & ",0,RC" & srcToOut(poutCol(k)) & "-RC" & srcToOut(pinCol(k)) & "))"
    Next k
    ws.Range(ws.Cells(2, coRHours), ws.Cells(lastOut, coRHours)).FormulaR1C1 = "=ROUND(24*(" & terms & "),4)"

    ' ---- formats ----
    With ws.Cells.Font
        .name = "Arial": .Size = 10
    End With
    For k = 1 To nPairs
        ws.Range(ws.Cells(2, srcToOut(pinCol(k))), ws.Cells(lastOut, srcToOut(pinCol(k)))).NumberFormat = "hh:mm AM/PM"
        ws.Range(ws.Cells(2, srcToOut(poutCol(k))), ws.Cells(lastOut, srcToOut(poutCol(k)))).NumberFormat = "hh:mm AM/PM"
    Next k
    ws.Range(ws.Cells(2, srcToOut(colDate)), ws.Cells(lastOut, srcToOut(colDate))).NumberFormat = "mm/dd/yyyy"
    ws.Range(ws.Cells(2, coBefore), ws.Cells(lastOut, coBefore)).NumberFormat = "[h]:mm"
    ws.Range(ws.Cells(2, coDuring), ws.Cells(lastOut, coDuring)).NumberFormat = "[h]:mm"
    ws.Range(ws.Cells(2, coSBefore), ws.Cells(lastOut, coSLunch)).NumberFormat = "[h]:mm"
    ws.Range(ws.Cells(2, coSStart), ws.Cells(lastOut, coSEnd)).NumberFormat = "mm/dd hh:mm AM/PM"
    ws.Range(ws.Cells(2, coSHours), ws.Cells(lastOut, coSHours)).NumberFormat = "0.00"
    ws.Range(ws.Cells(2, coRHours), ws.Cells(lastOut, coRHours)).NumberFormat = "0.00"

    ' header
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, nOut))
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .WrapText = True: .VerticalAlignment = -4108: .HorizontalAlignment = -4108
        .Interior.Color = RGB(&H40, &H40, &H40)
    End With
    For c = 1 To nOut
        If outNew(c) Then ws.Cells(1, c).Interior.Color = RGB(&H1F, &H4E, &H78)
    Next c
    ws.Rows(1).RowHeight = 42

    ' row colors
    Dim rowColor As Long, pri As String
    For n = 1 To nRec
        i = outOrd(n)
        If rowTagIdx(i) <> "" Then
            tagList = Split(Mid(rowTagIdx(i), 2), ",")
            pri = catPri(CLng(tagList(LBound(tagList))))
            rowColor = PriRowColor(pri)
            If rowColor >= 0 Then ws.Range(ws.Cells(n + 1, 1), ws.Cells(n + 1, coLastOrig)).Interior.Color = rowColor
            ws.Cells(n + 1, coPri).Interior.Color = PriColor(pri)
            ws.Cells(n + 1, coIssue).Interior.Color = PriColor(pri)
            If pri = PR_HIGH Then ws.Cells(n + 1, coIssue).Font.Bold = True
        End If
        sh = dispSh(i)
        If sh > 0 Then
            If HasTag(shTags(sh), "LATE") Then ws.Cells(n + 1, coSBefore).Interior.Color = RGB(255, 153, 153)
            If HasTag(shTags(sh), "SHORTL") Then ws.Cells(n + 1, coSLunch).Interior.Color = RGB(255, 153, 153)
            If HasTag(shTags(sh), "NO2ND") Or HasTag(shTags(sh), "GT12") Or _
               HasTag(shTags(sh), "WAIVER2") Or HasTag(shTags(sh), "GT10") Then
                If shTotal(sh) > 720 Then
                    ws.Cells(n + 1, coSHours).Interior.Color = RGB(255, 153, 153)
                Else
                    ws.Cells(n + 1, coSHours).Interior.Color = RGB(255, 230, 153)
                End If
            End If
            If InStr(Mid(rowShifts(i), 2), ",") > 0 Then
                ids = Split(Mid(rowShifts(i), 2), ",")
                For k = LBound(ids) To UBound(ids)
                    If CLng(ids(k)) <> sh Then
                        AddNote ws.Cells(n + 1, coShift), Replace(Replace(TextOf("SPLIT_ROW_NOTE", _
                            "This row holds 2 shifts: the first punches are the end of Shift {other}. " & _
                            "Shift and Issue columns on this row belong to Shift {id}."), "{other}", CStr(ids(k))), "{id}", CStr(sh))
                        Exit For
                    End If
                Next k
            End If
        End If
    Next n
    With ws.Range(ws.Cells(2, 1), ws.Cells(lastOut, nOut)).Borders(9) ' xlEdgeBottom per cell
        .LineStyle = 1: .Color = RGB(&HD9, &HD9, &HD9)
    End With
    ws.Range(ws.Cells(2, 1), ws.Cells(lastOut, nOut)).Borders(12).LineStyle = 1 ' xlInsideHorizontal
    ws.Range(ws.Cells(2, 1), ws.Cells(lastOut, nOut)).Borders(12).Color = RGB(&HD9, &HD9, &HD9)

    ' conditional formatting on row-level Before / During lunch
    Dim fc As Object
    ws.Activate
    ws.Cells(2, coBefore).Select
    Set fc = ws.Range(ws.Cells(2, coBefore), ws.Cells(lastOut, coBefore)).FormatConditions.Add( _
        Type:=2, Formula1:="=AND(ISNUMBER(" & ColL_(coBefore) & "2),ROUND(" & ColL_(coBefore) & "2*1440,0)>" & mMealMaxBefore & ")")
    fc.Interior.Color = RGB(255, 153, 153)
    ws.Cells(2, coDuring).Select
    Set fc = ws.Range(ws.Cells(2, coDuring), ws.Cells(lastOut, coDuring)).FormatConditions.Add( _
        Type:=2, Formula1:="=AND(ISNUMBER(" & ColL_(coDuring) & "2),ROUND(" & ColL_(coDuring) & "2*1440,0)<" & mMealMin & ")")
    fc.Interior.Color = RGB(255, 153, 153)
    Set fc = ws.Range(ws.Cells(2, coDuring), ws.Cells(lastOut, coDuring)).FormatConditions.Add( _
        Type:=2, Formula1:="=AND(ISNUMBER(" & ColL_(coDuring) & "2)," & ColL_(coDuring) & "2>3/24)")
    fc.Interior.Color = RGB(255, 230, 153)

    ' widths
    For c = 1 To nOut
        ws.Columns(c).ColumnWidth = 12
    Next c
    SetWidth ws, srcToOut(colName), 22
    SetWidth ws, srcToOut(colLoc), 30
    If HeaderCol(data, lastCol, "Worker's Manager") > 0 Then SetWidth ws, srcToOut(HeaderCol(data, lastCol, "Worker's Manager")), 20
    SetWidth ws, coSStart, 16: SetWidth ws, coSEnd, 16
    SetWidth ws, coPri, 9: SetWidth ws, coIssue, 60: SetWidth ws, coAction, 48: SetWidth ws, coOrig, 8

    ' header notes
    AddNote ws.Cells(1, coBefore), TextOf("NOTE_BEFORE", "Punch Out 1 - Punch In 1 (per row).")
    AddNote ws.Cells(1, coDuring), TextOf("NOTE_DURING", "Punch In 2 - Punch Out 1 (per row).")
    AddNote ws.Cells(1, coShift), TextOf("NOTE_SHIFT", "Punches of one Associate joined into real shifts.")
    AddNote ws.Cells(1, coSHours), TextOf("NOTE_SHOURS", "Total hours of the whole shift, from punches.")
    AddNote ws.Cells(1, coSBefore), TextOf("NOTE_SBEFORE", "Work before the 1st lunch of the shift.")
    AddNote ws.Cells(1, coSLunch), TextOf("NOTE_SLUNCH", "Length of the 1st lunch of the shift.")
    AddNote ws.Cells(1, coRHours), TextOf("NOTE_RHOURS", "Hours from punches on this row only.")
    AddNote ws.Cells(1, coPri), TextOf("NOTE_PRIORITY", "High / Medium / Review / Info")

    ws.Range(ws.Cells(1, 1), ws.Cells(lastOut, nOut)).AutoFilter
    ActiveWindow.FreezePanes = False
    ws.Cells(2, srcToOut(colDate)).Select
    ActiveWindow.FreezePanes = True
    ws.Cells(1, 1).Select

    '==========================================================================
    ' SUMMARY SHEET
    '==========================================================================
    Set sm = wb.Worksheets.Add(After:=ws)
    sm.name = "Issue Summary"
    sm.Cells.Font.name = "Arial": sm.Cells.Font.Size = 10

    Dim maxDay As Long, weekEnd As Long
    maxDay = 0
    For i = 1 To nRec
        If rDay(i) > maxDay Then maxDay = rDay(i)
    Next i
    weekEnd = maxDay + ((6 - ((maxDay + 5) Mod 7)) Mod 7)   ' next Sunday (serial 0 = Saturday)
    sm.Range("A1").Value = "Timecard Check - Week Ending " & DateText(weekEnd)
    sm.Range("A1").Font.Size = 14: sm.Range("A1").Font.Bold = True
    sm.Range("A2").Value = "Created " & Format(Now, "mm/dd/yyyy hh:mm AM/PM") & " from: " & _
        Mid(srcPath, InStrRev(srcPath, "\") + 1) & ".  " & TextOf("SUMMARY_SUBTITLE", "")
    sm.Range("A2").Font.Size = 9: sm.Range("A2").Font.Italic = True: sm.Range("A2").Font.Color = RGB(89, 89, 89)

    Dim hdrs As Variant
    hdrs = Array("Issue", "Priority", "# Rows", "# Shifts", TextOf("COL_MEANING", "Meaning"), TextOf("COL_ACTION", "Suggested action"))
    For k = 0 To 5
        sm.Cells(4, k + 1).Value = hdrs(k)
    Next k
    With sm.Range("A4:F4")
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(&H1F, &H4E, &H78)
        .WrapText = True: .VerticalAlignment = -4108
    End With

    ' distinct shifts per tag
    Dim tagSets() As Collection, key As String
    ReDim tagSets(1 To catN)
    For k = 1 To catN: Set tagSets(k) = New Collection: Next k
    For i = 1 To nRec
        If rowTagIdx(i) <> "" Then
            tagList = Split(Mid(rowTagIdx(i), 2), ",")
            If dispSh(i) > 0 Then key = "S" & dispSh(i) Else key = "R" & i
            For k = LBound(tagList) To UBound(tagList)
                On Error Resume Next
                tagSets(CLng(tagList(k))).Add 1, key
                On Error GoTo Fail
            Next k
        End If
    Next i

    Dim issRng As String, prRng As String, rr As Long, firstPr As Long
    issRng = "Checked!$" & ColL_(coIssue) & "$2:$" & ColL_(coIssue) & "$" & lastOut
    prRng = "Checked!$" & ColL_(coPri) & "$2:$" & ColL_(coPri) & "$" & lastOut
    rr = 5
    For k = 1 To catN
        sm.Cells(rr, 1).Value = catLabel(k): sm.Cells(rr, 1).Font.Bold = True
        sm.Cells(rr, 2).Value = catPri(k): sm.Cells(rr, 2).Interior.Color = PriColor(catPri(k))
        sm.Cells(rr, 3).Formula = "=COUNTIF(" & issRng & ",""*" & catLabel(k) & "*"")"
        sm.Cells(rr, 4).Value = tagSets(k).Count
        sm.Cells(rr, 5).Value = catMeaning(k)
        sm.Cells(rr, 6).Value = catAction(k)
        rr = rr + 1
    Next k
    sm.Range(sm.Cells(5, 1), sm.Cells(rr - 1, 6)).VerticalAlignment = -4160 ' top
    sm.Range(sm.Cells(5, 1), sm.Cells(rr - 1, 1)).WrapText = True
    sm.Range(sm.Cells(5, 5), sm.Cells(rr - 1, 6)).WrapText = True
    sm.Range(sm.Cells(5, 2), sm.Cells(rr - 1, 4)).HorizontalAlignment = -4108

    rr = rr + 1
    sm.Cells(rr, 1).Value = TextOf("SUMMARY_OVERVIEW", "Overview"): sm.Cells(rr, 1).Font.Bold = True: sm.Cells(rr, 1).Font.Size = 11
    rr = rr + 1: firstPr = rr
    Dim prs As Variant
    prs = Array(PR_HIGH, PR_MED, PR_REV, PR_INFO, "OK")
    For k = 0 To 4
        sm.Cells(rr, 1).Value = "Priority = " & prs(k)
        sm.Cells(rr, 3).Formula = "=COUNTIF(" & prRng & ",""" & prs(k) & """)"
        sm.Cells(rr, 3).HorizontalAlignment = -4108
        If k < 4 Then sm.Cells(rr, 2).Value = prs(k): sm.Cells(rr, 2).Interior.Color = PriColor(CStr(prs(k)))
        rr = rr + 1
    Next k
    sm.Cells(rr, 1).Value = TextOf("SUMMARY_TOTAL", "Total rows"): sm.Cells(rr, 1).Font.Bold = True
    sm.Cells(rr, 3).Formula = "=SUM(C" & firstPr & ":C" & (rr - 1) & ")"
    sm.Cells(rr, 3).Font.Bold = True: sm.Cells(rr, 3).HorizontalAlignment = -4108
    rr = rr + 2

    sm.Cells(rr, 1).Value = TextOf("SUMMARY_NOTES_TITLE", "How to read & thresholds"): sm.Cells(rr, 1).Font.Bold = True
    sm.Cells(rr, 1).Font.Size = 11
    rr = rr + 1
    Dim tw As Worksheet, tr As Long
    Set tw = Nothing
    On Error Resume Next
    Set tw = ThisWorkbook.Worksheets("Texts")
    On Error GoTo Fail
    If Not tw Is Nothing Then
        tr = 2
        Do While Trim(CStr(tw.Cells(tr, 1).Value)) <> "" Or Trim(CStr(tw.Cells(tr + 1, 1).Value)) <> ""
            If UCase(Trim(CStr(tw.Cells(tr, 1).Value))) = "SUMMARY_NOTE" Then
                sm.Range(sm.Cells(rr, 1), sm.Cells(rr, 6)).Merge
                sm.Cells(rr, 1).Value = ChrW(8226) & " " & tw.Cells(tr, 2).Value
                sm.Cells(rr, 1).WrapText = True: sm.Cells(rr, 1).VerticalAlignment = -4160
                sm.Rows(rr).RowHeight = 30
                rr = rr + 1
            End If
            tr = tr + 1
        Loop
    End If
    sm.Columns("A").ColumnWidth = 44: sm.Columns("B").ColumnWidth = 10
    sm.Columns("C").ColumnWidth = 9: sm.Columns("D").ColumnWidth = 9
    sm.Columns("E").ColumnWidth = 60: sm.Columns("F").ColumnWidth = 55
    sm.Activate
    ActiveWindow.FreezePanes = False
    sm.Range("A5").Select
    ActiveWindow.FreezePanes = True
    sm.Range("A1").Select

    ' ---- save ----
    Application.Calculation = calcMode
    wb.SaveAs Filename:=outPath, FileFormat:=51  ' xlOpenXMLWorkbook (.xlsx)
    ws.Activate
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    ProcessFile = outPath
    Exit Function

Fail:
    Dim msg As String
    msg = Err.Description
    On Error Resume Next
    Application.Calculation = calcMode
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    MsgBox "Error: " & msg, vbExclamation, "Timecard Checker"
    ProcessFile = ""
End Function

'==============================================================================
' RULES
'==============================================================================
Private Function ShiftTags(ByVal tot As Long, ByVal nBreaks As Long, ByVal firstBlock As Long, _
                           ByVal firstBreak As Long, ByVal isCA As Boolean, ByVal nRows As Long) As String
    Dim t As String
    If tot < mMicroPunch Then
        ShiftTags = ",ORPHAN,"
        Exit Function
    End If
    t = ","
    If isCA Then
        If tot > mMeal1Req Then
            If nBreaks = 0 Then
                If tot > mMeal1Waive Then t = t & "NOL6," Else t = t & "WAIVER,"
            Else
                Dim bad As String
                bad = ""
                If firstBlock > mMealMaxBefore Then bad = bad & "LATE,"
                If firstBreak < mMealMin Then bad = bad & "SHORTL,"
                If bad <> "" Then
                    If tot <= mMeal1Waive Then t = t & "WAIVER," Else t = t & bad
                End If
            End If
        End If
        If tot > mMeal2Waive Then
            If nBreaks < 2 Then t = t & "NO2ND," Else t = t & "GT12,"
        ElseIf tot > mMeal2Req Then
            If nBreaks < 2 Then t = t & "WAIVER2," Else t = t & "GT10,"
        End If
    Else
        If tot > mMeal2Waive Then
            t = t & "GT12,"
        ElseIf tot > mMeal2Req Then
            t = t & "GT10,"
        End If
    End If
    If nRows > 1 Then t = t & "SPLIT,"
    ShiftTags = t
End Function

Private Function HasTag(ByVal tags As String, ByVal key As String) As Boolean
    HasTag = (InStr(tags, "," & key & ",") > 0)
End Function

Private Sub MarkTags(has() As Boolean, ByVal tags As String)
    Dim parts As Variant, k As Long
    parts = Split(tags, ",")
    For k = LBound(parts) To UBound(parts)
        If parts(k) <> "" Then MarkTag has, CStr(parts(k))
    Next k
End Sub

Private Sub MarkTag(has() As Boolean, ByVal key As String)
    Dim k As Long
    For k = 1 To catN
        If catKey(k) = key Then has(k) = True: Exit Sub
    Next k
End Sub

' returns ",idx,idx,..." sorted by priority then catalogue order
Private Function OrderedTags(has() As Boolean) As String
    Dim pr As Variant, k As Long, s As String, rank As Long
    s = ""
    pr = Array(PR_HIGH, PR_MED, PR_REV, PR_INFO)
    For rank = 0 To 3
        For k = 1 To catN
            If has(k) And catPri(k) = pr(rank) Then s = s & "," & k
        Next k
    Next rank
    OrderedTags = s
End Function

Private Function LastId(ByVal lst As String) As Long
    LastId = CLng(Mid(lst, InStrRev(lst, ",") + 1))
End Function

'==============================================================================
' SETTINGS & CATALOGUE
'==============================================================================
Private Sub LoadSettings()
    sSourceSheet = CStr(SettingVal("Source sheet name", "TimePunches - Agency"))
    sCAText = CStr(SettingVal("California location text", "-US-CA-"))
    mMeal1Req = HoursToMin(SettingVal("Meal 1 required when shift over (hours)", 5))
    mMeal1Waive = HoursToMin(SettingVal("Meal 1 waivable up to (hours)", 6))
    mMealMaxBefore = HoursToMin(SettingVal("Max work before 1st lunch (hours)", 5))
    mMealMin = CLng(SettingVal("Min lunch length (minutes)", 30))
    mMeal2Req = HoursToMin(SettingVal("Meal 2 required when shift over (hours)", 10))
    mMeal2Waive = HoursToMin(SettingVal("Meal 2 waivable up to (hours)", 12))
    mMinBreak = CLng(SettingVal("Min break to count as lunch (minutes)", 10))
    mMicroPunch = CLng(SettingVal("Micro punch under (minutes)", 5))
    mShortSeg = HoursToMin(SettingVal("Short segment under (hours)", 1))
    mLongSeg = HoursToMin(SettingVal("Long In-Out over (hours)", 10))
    mNewShiftGap = HoursToMin(SettingVal("New shift when gap at least (hours)", 3))
    mWeekTol = CLng(SettingVal("Weekly Amount tolerance (minutes)", 15))
End Sub

Private Function HoursToMin(ByVal h As Variant) As Long
    HoursToMin = CLng(Round(CDbl(h) * 60, 0))
End Function

' Find a sheet by name without error handling, so the caller's error
' handler (if any) stays installed.
Private Function FindSheet(ByVal nm As String) As Worksheet
    Dim sh As Worksheet
    For Each sh In ThisWorkbook.Worksheets
        If sh.name = nm Then Set FindSheet = sh: Exit Function
    Next sh
End Function

Private Function SettingVal(ByVal settingName As String, ByVal dflt As Variant) As Variant
    Dim ws As Worksheet, r As Long
    SettingVal = dflt
    Set ws = FindSheet("Settings")
    If ws Is Nothing Then Exit Function
    For r = 2 To 200
        If Trim(CStr(ws.Cells(r, 1).Value)) = settingName Then
            If Not IsBlankV(ws.Cells(r, 2).Value) Then SettingVal = ws.Cells(r, 2).Value
            Exit Function
        End If
    Next r
End Function

Private Function TextOf(ByVal key As String, ByVal dflt As String) As String
    Dim ws As Worksheet, r As Long
    TextOf = dflt
    Set ws = FindSheet("Texts")
    If ws Is Nothing Then Exit Function
    For r = 2 To 300
        If UCase(Trim(CStr(ws.Cells(r, 1).Value))) = UCase(key) Then
            TextOf = CStr(ws.Cells(r, 2).Value)
            Exit Function
        End If
    Next r
End Function

Private Sub LoadCatalogue()
    ' Built-in defaults: key, priority, and text built from the loaded
    ' thresholds, the same way the Python version builds its catalogue.
    ' An "Issue Types" sheet can still override label / priority / meaning / action.
    Dim keys As Variant, k As Long
    keys = Array("LATE", "SHORTL", "NOL6", "NO2ND", "WAIVER", "WAIVER2", "GT12", "GT10", _
                 "ORPHAN", "LONGSEG", "NOPUNCH", "OVERLAP", "BADROW", "NOID", "EXTRA", _
                 "MICROSEG", "MICROGAP", "SHORTSEG", "WEEKDIFF", "MANUAL", "SPLIT", "NONCA")
    catN = UBound(keys) - LBound(keys) + 1
    ReDim catKey(1 To catN): ReDim catLabel(1 To catN): ReDim catPri(1 To catN)
    ReDim catMeaning(1 To catN): ReDim catAction(1 To catN)
    For k = 1 To catN
        catKey(k) = keys(k - 1)
        catLabel(k) = LabelFor(catKey(k))
        catPri(k) = PriFor(catKey(k))
        catMeaning(k) = MeaningFor(catKey(k))
        catAction(k) = ActionFor(catKey(k))
    Next k

    ' overrides from sheet "Issue Types": Key | Issue | Priority | Meaning | Action
    Dim ws As Worksheet, r As Long, kk As Long
    Set ws = FindSheet("Issue Types")
    If ws Is Nothing Then Exit Sub
    For r = 2 To 200
        If Trim(CStr(ws.Cells(r, 1).Value)) = "" Then Exit For
        For kk = 1 To catN
            If catKey(kk) = UCase(Trim(CStr(ws.Cells(r, 1).Value))) Then
                If Trim(CStr(ws.Cells(r, 2).Value)) <> "" Then catLabel(kk) = Trim(CStr(ws.Cells(r, 2).Value))
                Select Case Trim(CStr(ws.Cells(r, 3).Value))
                    Case PR_HIGH, PR_MED, PR_REV, PR_INFO: catPri(kk) = Trim(CStr(ws.Cells(r, 3).Value))
                End Select
                catMeaning(kk) = CStr(ws.Cells(r, 4).Value)
                catAction(kk) = CStr(ws.Cells(r, 5).Value)
            End If
        Next kk
    Next r
End Sub

' Hours formatting: 300 -> "5h", 90 -> "1.5h"
Private Function Hrs(ByVal mins As Long) As String
    If mins Mod 60 = 0 Then Hrs = CStr(mins \ 60) & "h" Else Hrs = Format(mins / 60, "0.##") & "h"
End Function

Private Function PriFor(ByVal key As String) As String
    Select Case key
        Case "LATE", "SHORTL", "NOL6", "NO2ND": PriFor = PR_HIGH
        Case "WAIVER", "WAIVER2", "GT12", "ORPHAN", "LONGSEG", "NOPUNCH": PriFor = PR_MED
        Case "GT10", "OVERLAP", "BADROW", "NOID", "EXTRA", "MICROSEG", "MICROGAP", "SHORTSEG", "WEEKDIFF", "MANUAL": PriFor = PR_REV
        Case Else: PriFor = PR_INFO
    End Select
End Function

Private Function LabelFor(ByVal key As String) As String
    Select Case key
        Case "LATE": LabelFor = "PENALTY - Lunch after " & Hrs(mMealMaxBefore)
        Case "SHORTL": LabelFor = "PENALTY - Lunch < " & mMealMin & " min"
        Case "NOL6": LabelFor = "PENALTY - No lunch, worked > " & Hrs(mMeal1Waive)
        Case "NO2ND": LabelFor = "PENALTY - No 2nd lunch, worked > " & Hrs(mMeal2Waive)
        Case "WAIVER": LabelFor = "WAIVER NEEDED - Lunch 1 (shift " & (mMeal1Req \ 60) & "-" & Hrs(mMeal1Waive) & ")"
        Case "WAIVER2": LabelFor = "WAIVER NEEDED - 2nd lunch (shift " & (mMeal2Req \ 60) & "-" & Hrs(mMeal2Waive) & ")"
        Case "GT12": LabelFor = "LONG SHIFT - Over " & Hrs(mMeal2Waive)
        Case "GT10": LabelFor = "LONG SHIFT - " & (mMeal2Req \ 60) & " to " & Hrs(mMeal2Waive)
        Case "ORPHAN": LabelFor = "MISSED PUNCH? - Missing or stray punch"
        Case "LONGSEG": LabelFor = "TYPO? - One In/Out over " & Hrs(mLongSeg) & " (check AM/PM)"
        Case "NOPUNCH": LabelFor = "NO PUNCHES - Amount > 0"
        Case "OVERLAP": LabelFor = "OUT OF ORDER - Punch earlier than previous punch"
        Case "BADROW": LabelFor = "DATA ERROR - Cannot read date, time or Amount"
        Case "NOID": LabelFor = "MISSING ID - Employee ID is blank"
        Case "EXTRA": LabelFor = "EXTRA PUNCHES - 3+ In/Out pairs"
        Case "MICROSEG": LabelFor = "MICRO PUNCH - In to Out < " & mMicroPunch & " min"
        Case "MICROGAP": LabelFor = "MICRO BREAK - Out to In < " & mMinBreak & " min"
        Case "SHORTSEG": LabelFor = "SHORT SEGMENT - In to Out under " & Hrs(mShortSeg)
        Case "WEEKDIFF": LabelFor = "AMOUNT MISMATCH - Weekly Amount differs from punches"
        Case "MANUAL": LabelFor = "MANUAL EDIT - Has comment"
        Case "SPLIT": LabelFor = "OVERNIGHT - Shift split across rows"
        Case "NONCA": LabelFor = "NON-CA LOCATION - CA meal rules skipped"
    End Select
End Function

Private Function MeaningFor(ByVal key As String) As String
    Select Case key
        Case "LATE": MeaningFor = "CA: worked more than " & Hrs(mMealMaxBefore) & " before the 1st lunch (shift over " & Hrs(mMeal1Waive) & ")."
        Case "SHORTL": MeaningFor = "CA: 1st lunch (Out -> In) shorter than " & mMealMin & " min (shift over " & Hrs(mMeal1Waive) & ")."
        Case "NOL6": MeaningFor = "CA: no lunch on a shift over " & Hrs(mMeal1Waive) & " (cannot be waived)."
        Case "NO2ND": MeaningFor = "CA: a shift over " & Hrs(mMeal2Waive) & " needs a 2nd lunch (cannot be waived) but has only one."
        Case "WAIVER": MeaningFor = "CA: shift over " & Hrs(mMeal1Req) & " and up to " & Hrs(mMeal1Waive) & " with no lunch (or a late/short lunch). Valid if a signed meal waiver exists."
        Case "WAIVER2": MeaningFor = "CA: shift over " & Hrs(mMeal2Req) & " and up to " & Hrs(mMeal2Waive) & " with only one lunch. Valid if a 2nd-meal waiver exists (the 1st lunch was not waived)."
        Case "GT12": MeaningFor = "Shift over " & Hrs(mMeal2Waive) & " (has 2 lunches, or outside CA). CA: hours over " & Hrs(mMeal2Waive) & " are double time."
        Case "GT10": MeaningFor = "Shift over " & Hrs(mMeal2Req) & " and up to " & Hrs(mMeal2Waive) & " (has 2 lunches, or outside CA)."
        Case "ORPHAN": MeaningFor = "Missing Punch Out (odd number of punches), or an In/Out pair only seconds long, hours away from the main shift."
        Case "LONGSEG": MeaningFor = "One continuous In -> Out longer than " & Hrs(mLongSeg) & ", usually an AM/PM typo or a forgotten punch."
        Case "NOPUNCH": MeaningFor = "The row has no punches but the Amount column has hours."
        Case "OVERLAP": MeaningFor = "A later punch is earlier than the previous punch (duplicate or overlapping time)."
        Case "BADROW": MeaningFor = "A date, time or Amount on this row could not be read. The row was skipped, so its hours are not in any shift total."
        Case "NOID": MeaningFor = "The row has no Employee ID, so it cannot be grouped with other rows for the same worker. It was checked on its own."
        Case "EXTRA": MeaningFor = "The row has Punch In 3 / Punch Out 3 or more."
        Case "MICROSEG": MeaningFor = "Punch In and Punch Out only seconds or minutes apart (usually a mis-tap)."
        Case "MICROGAP": MeaningFor = "Punched Out and back In after less than " & mMinBreak & " min (not a real lunch)."
        Case "SHORTSEG": MeaningFor = "A work segment (In -> Out) from " & mMicroPunch & " min to under " & Hrs(mShortSeg) & "."
        Case "WEEKDIFF": MeaningFor = "The worker's weekly Amount differs from the punch hours by more than " & mWeekTol & " min. This is a worker-level check, so it appears on every row for that worker."
        Case "MANUAL": MeaningFor = "The row has a comment (new hire, missed punch, error, ...), so hours were entered or edited by hand."
        Case "SPLIT": MeaningFor = "An overnight shift split into 2 rows by the system. The real lunch sits between the rows; Amount is usually on one row and 0 on the other."
        Case "NONCA": MeaningFor = "The location is not in California, so CA meal-period rules are not applied."
    End Select
End Function

Private Function ActionFor(ByVal key As String) As String
    Dim premium As String
    premium = "Confirm with the manager; if correct, pay a 1-hour meal premium."
    Select Case key
        Case "LATE", "SHORTL", "NOL6": ActionFor = premium
        Case "NO2ND": ActionFor = premium & " Also check double time."
        Case "WAIVER": ActionFor = "Request the meal waiver; without it, pay a 1-hour premium."
        Case "WAIVER2": ActionFor = "Request the 2nd meal waiver; without it, pay a 1-hour premium."
        Case "GT12": ActionFor = "Check overtime / double time."
        Case "GT10": ActionFor = "Check overtime."
        Case "ORPHAN": ActionFor = "Ask the manager for the actual In/Out times."
        Case "LONGSEG": ActionFor = "Get the correct time from the manager and fix it before payroll."
        Case "NOPUNCH": ActionFor = "Match this Amount with the adjacent shift row (often part of an overnight shift)."
        Case "OVERLAP": ActionFor = "Delete the duplicate punch in the time system."
        Case "BADROW": ActionFor = "Fix the date, time or Amount in the time system and re-run the check."
        Case "NOID": ActionFor = "Add the Employee ID in the time system and re-run the check."
        Case "EXTRA": ActionFor = "Check whether the extra punches are mis-taps."
        Case "MICROSEG": ActionFor = "Confirm it was a mis-tap; it does not count as a lunch."
        Case "MICROGAP": ActionFor = "Confirm; this gap does not count as a lunch."
        Case "SHORTSEG": ActionFor = "Check that the short segment is correct."
        Case "WEEKDIFF": ActionFor = "Reconcile paid hours with the punches."
        Case "MANUAL": ActionFor = "Read the comment; confirm the hours with the manager if needed."
        Case "SPLIT": ActionFor = "Read by Shift ID and use the Shift ... columns."
        Case "NONCA": ActionFor = "Check that state's rules if needed."
    End Select
End Function

'==============================================================================
' HELPERS
'==============================================================================
Private Function IsBlankV(ByVal v As Variant) As Boolean
    If IsError(v) Then IsBlankV = False: Exit Function
    If IsEmpty(v) Or IsNull(v) Then IsBlankV = True: Exit Function
    IsBlankV = (Trim(CStr(v)) = "")
End Function

Private Function HeaderCol(data As Variant, ByVal lastCol As Long, ByVal hdrName As String) As Long
    Dim c As Long
    HeaderCol = 0
    For c = 1 To lastCol
        If LCase(Trim(CStr(data(1, c)))) = LCase(hdrName) Then HeaderCol = c: Exit Function
    Next c
End Function

' date cell -> day serial (Long). Accepts real dates or text mm/dd/yyyy
Private Function ParseDay(ByVal v As Variant) As Long
    Dim parts As Variant, y As Long
    If VarType(v) <> vbString Then
        ParseDay = CLng(Int(CDbl(v)))
        Exit Function
    End If
    parts = Split(Trim(CStr(v)), "/")
    If UBound(parts) = 2 Then
        y = CLng(parts(2)): If y < 100 Then y = y + 2000
        ParseDay = DaySerial(y, CLng(parts(0)), CLng(parts(1)))
        Exit Function
    End If
    parts = Split(Trim(CStr(v)), "-")
    If UBound(parts) = 2 Then
        ParseDay = DaySerial(CLng(parts(0)), CLng(parts(1)), CLng(Left(parts(2), 2)))
        Exit Function
    End If
    Err.Raise vbObjectError + 10, , "Cannot read date: " & CStr(v)
End Function

' Excel day serial (days since 1899-12-30), pure integer math
Private Function DaySerial(ByVal y As Long, ByVal m As Long, ByVal d As Long) As Long
    Dim era As Long, yoe As Long, doy As Long, doe As Long, mp As Long
    If m <= 2 Then y = y - 1
    era = y \ 400
    yoe = y - era * 400
    If m > 2 Then mp = m - 3 Else mp = m + 9
    doy = (153 * mp + 2) \ 5 + d - 1
    doe = yoe * 365 + yoe \ 4 - yoe \ 100 + doy
    DaySerial = era * 146097 + doe - 719468 + 25569
End Function

' day serial -> "mm/dd/yyyy" (pure integer math)
Private Function DateText(ByVal serial As Long) As String
    Dim z As Long, era As Long, doe As Long, yoe As Long, y As Long, doy As Long, mp As Long, d As Long, m As Long
    z = serial - 25569 + 719468
    era = z \ 146097
    doe = z - era * 146097
    yoe = (doe - doe \ 1460 + doe \ 36524 - doe \ 146096) \ 365
    y = yoe + era * 400
    doy = doe - (365 * yoe + yoe \ 4 - yoe \ 100)
    mp = (5 * doy + 2) \ 153
    d = doy - (153 * mp + 2) \ 5 + 1
    If mp < 10 Then m = mp + 3 Else m = mp - 9
    If m <= 2 Then y = y + 1
    DateText = Format(m, "00") & "/" & Format(d, "00") & "/" & CStr(y)
End Function

' punch cell -> minute of day (0..1439), seconds dropped.
' Accepts text "03:41:52 PM", "03:41 PM", "15:41", or real Excel times
Private Function ParseMinute(ByVal v As Variant) As Long
    Dim s As String, ampm As String, hm As Variant, h As Long, m As Long, f As Double
    If VarType(v) = vbDate Or (VarType(v) <> vbString And IsNumeric(v)) Then
        f = CDbl(v) - Int(CDbl(v))
        ParseMinute = CLng(Int(Round(f * 86400#, 0) / 60#))
        If ParseMinute >= 1440 Then ParseMinute = ParseMinute - 1440
        Exit Function
    End If
    s = UCase(Trim(CStr(v)))
    ampm = ""
    If Right(s, 2) = "AM" Or Right(s, 2) = "PM" Then
        ampm = Right(s, 2)
        s = Trim(Left(s, Len(s) - 2))
    End If
    hm = Split(s, ":")
    If UBound(hm) < 1 Then Err.Raise vbObjectError + 11, , "Cannot read time: " & CStr(v)
    h = CLng(hm(0)): m = CLng(hm(1))
    If ampm = "AM" And h = 12 Then h = 0
    If ampm = "PM" And h < 12 Then h = h + 12
    ParseMinute = h * 60 + m
End Function

Private Function ColL_(ByVal c As Long) As String
    Dim s As String
    s = ""
    Do While c > 0
        s = Chr(65 + ((c - 1) Mod 26)) & s
        c = (c - 1) \ 26
    Loop
    ColL_ = s
End Function

Private Sub SetWidth(ws As Worksheet, ByVal c As Long, ByVal w As Double)
    If c > 0 Then ws.Columns(c).ColumnWidth = w
End Sub

Private Sub AddNote(ByVal cell As Range, ByVal txt As String)
    If txt = "" Then Exit Sub
    On Error Resume Next
    If Not cell.Comment Is Nothing Then cell.Comment.Delete
    cell.AddComment txt
    cell.Comment.Shape.Width = 260
    cell.Comment.Shape.Height = 90
    On Error GoTo 0
End Sub

Private Function PriColor(ByVal pri As String) As Long
    Select Case pri
        Case PR_HIGH: PriColor = RGB(&HF8, &HCB, &HAD)
        Case PR_MED: PriColor = RGB(&HFC, &HE4, &HD6)
        Case PR_REV: PriColor = RGB(&HFF, &HF2, &HCC)
        Case Else: PriColor = RGB(&HDD, &HEB, &HF7)
    End Select
End Function

Private Function PriRowColor(ByVal pri As String) As Long
    Select Case pri
        Case PR_HIGH: PriRowColor = RGB(&HFB, &HE5, &HDC)
        Case PR_MED: PriRowColor = RGB(&HFE, &HF3, &HEC)
        Case PR_REV: PriRowColor = RGB(&HFF, &HFA, &HE6)
        Case Else: PriRowColor = -1
    End Select
End Function

Private Sub DeleteSheetIfExists(wb As Workbook, ByVal nm As String)
    Dim sh As Object
    For Each sh In wb.Sheets
        If sh.name = nm Then sh.Delete: Exit For
    Next sh
End Sub

Private Function IsWorkbookOpen(ByVal fullPath As String) As Boolean
    Dim w As Workbook
    For Each w In Application.Workbooks
        If LCase(w.FullName) = LCase(fullPath) Then IsWorkbookOpen = True: Exit Function
    Next w
End Function

Private Sub QuickSortNum(keys() As Double, idx() As Long, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, pivot As Double, tk As Double, ti As Long
    i = lo: j = hi
    pivot = keys((lo + hi) \ 2)
    Do While i <= j
        Do While keys(i) < pivot: i = i + 1: Loop
        Do While keys(j) > pivot: j = j - 1: Loop
        If i <= j Then
            tk = keys(i): keys(i) = keys(j): keys(j) = tk
            ti = idx(i): idx(i) = idx(j): idx(j) = ti
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then QuickSortNum keys, idx, lo, j
    If i < hi Then QuickSortNum keys, idx, i, hi
End Sub

Private Sub QuickSortStr(keys() As String, idx() As Long, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, pivot As String, tk As String, ti As Long
    i = lo: j = hi
    pivot = keys((lo + hi) \ 2)
    Do While i <= j
        Do While StrComp(keys(i), pivot, vbBinaryCompare) < 0: i = i + 1: Loop
        Do While StrComp(keys(j), pivot, vbBinaryCompare) > 0: j = j - 1: Loop
        If i <= j Then
            tk = keys(i): keys(i) = keys(j): keys(j) = tk
            ti = idx(i): idx(i) = idx(j): idx(j) = ti
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then QuickSortStr keys, idx, lo, j
    If i < hi Then QuickSortStr keys, idx, i, hi
End Sub
