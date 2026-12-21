Attribute VB_Name = "PriceBoardMake"
Option Explicit
' Price boards, stage 3: the real key (Ctrl+Shift+W). Reads the regs in the cells you have
' selected, finds each car's page (PriceBoardFinder), reads it fresh (PriceBoardReader),
' builds ONE Word file with a page per car (PriceBoardWord) and lists every reg it skipped
' and why. Reads cells only; writes nothing except the cache file; the Word file is left
' open and unsaved.

Public Sub RunMakeBoards()
    DoBoards False, False
End Sub

' Ctrl+Shift+L: like Ctrl+Shift+W but for EVERY reg on the sheet (whatever is selected), and only makes boards for cars that are new or whose
' price, name or mileage changed since the last time boards were made this way (or with W).
Public Sub RunMakeBoardsSinceLast()
    DoBoards False, True
End Sub

' Ctrl+Shift+P: the same lookup for EVERY reg on the sheet (the Reg Number column), but no Word file. Lists every reg whose website price
' differs from the sheet price (Price ex VAT, else Selling Price), so the website can be fixed.
Public Sub RunCheckPrices()
    DoBoards True, False
End Sub

Private Sub DoBoards(ByVal checkOnly As Boolean, ByVal sinceLast As Boolean)
    Dim c As Object, regs() As String, n As Long, i As Long, k As Long, v As String, dupe As Boolean
    Dim st() As String, kd() As String, nm() As String, hm() As String, hp() As String, hv() As String, sm() As String, prob As String
    Dim cars() As CarReading, nCars As Long, skipped As String, notes As String
    Dim sp() As String, sv() As String, sr() As String, diffs As String, resultRows As String
    Dim tabName As String, doc As Object, wprob As String, msg As String, t As Double
    Dim snap As String, todo() As CarReading, nTodo As Long, sinceSummary As String, changedRegs As String, notAsked As String, allCars() As CarReading, nAll As Long
    If Selection Is Nothing Then Exit Sub
    Dim src As Object
    Set src = Selection
    If checkOnly Or sinceLast Then Set src = AllRegCells()
    If src Is Nothing Then
        MsgBox "This sheet has no ""Reg Number"" column with regs in it (the Trimmed tab has one).", vbInformation, IIf(checkOnly, "Check website prices", "Make price boards")
        Exit Sub
    End If
    ReDim regs(1 To src.Cells.Count + 1)
    For Each c In src.Cells
        v = Trim$(CStr(c.Value))
        If Len(NormaliseReg(v)) > 0 Then
            dupe = False
            For k = 1 To n
                If NormaliseReg(regs(k)) = NormaliseReg(v) Then dupe = True: Exit For
            Next k
            If Not dupe Then n = n + 1: regs(n) = v
        End If
    Next c
    If n = 0 Then
        If sinceLast Then MsgBox "There are no regs in the Reg Number column.", vbInformation, "Make price boards": Exit Sub
        MsgBox "Select the cells that hold the regs first, then press " & IIf(checkOnly, "Ctrl+Shift+P.", "Ctrl+Shift+W."), vbInformation, IIf(checkOnly, "Check website prices", "Make price boards")
        Exit Sub
    End If
    If Len(LoadCacheText(CachePath())) = 0 Then
        If MsgBox("This is the first run on this PC, so it can take about 15 minutes. Excel stays open but busy, and the status bar at the bottom shows how far it is. Press Esc to stop (nothing found is lost)." & vbLf & vbLf & "Start now?", vbOKCancel + vbInformation, "Make price boards") <> vbOK Then Exit Sub
    End If
    ShowStatus "Price boards: starting, " & n & " reg(s)..."
    t = Timer
    ReDim cars(1 To n + 1)
    ReadSheetPrices regs, n, sp, sv, sr, sm
    If checkOnly Then
        FindListPrices regs, n, sm, CachePath(), st, kd, nm, hp, hv, prob
        ComparePrices regs, n, st, kd, nm, hp, sp, sr, nCars, skipped, diffs, resultRows
        ShowStatus ""
        msg = "Checked " & n & " reg(s) in " & Format$(Timer - t, "0") & " seconds."
        If Len(resultRows) > 0 Then tabName = WritePriceCheckTab(resultRows)
        If Len(tabName) > 0 Then
            msg = msg & vbLf & vbLf & (UBound(Split(diffs, vbLf)) + 1) & " website price(s) differ from the sheet. They are in the new tab """ & tabName & """."
        ElseIf Len(diffs) > 0 Then
            msg = msg & vbLf & vbLf & "Website price is different from the sheet (the results tab could not be made):" & vbLf & diffs
        ElseIf nCars > 0 Then
            msg = msg & vbLf & vbLf & "No differences: the website prices match the sheet."
        End If
        If Len(skipped) > 0 Then msg = msg & vbLf & (UBound(Split(skipped, vbLf)) + 1) & " reg(s) could not be checked:" & vbLf & skipped
        If Len(prob) > 0 Then msg = msg & vbLf & vbLf & prob
        MsgBox msg, IIf(Len(diffs) = 0 And Len(skipped) = 0, vbInformation, vbExclamation), "Check website prices"
        Exit Sub
    End If
    FindCarPages regs, n, CachePath(), st, kd, nm, hm, prob
    SortBoards regs, n, st, hm, kd, nm, sp, sv, sr, cars, nCars, skipped, notes, diffs, resultRows
    UseSheetTitles cars, nCars
    snap = LoadCacheText(SnapshotPath())
    ReDim allCars(1 To nCars + 1)
    For i = 1 To nCars: CopyCar cars(i), allCars(i): Next i
    nAll = nCars
    If sinceLast Then
        ReDim todo(1 To nAll + 1)
        SelectSinceLast allCars, nAll, snap, todo, nTodo, sinceSummary, changedRegs
        If nTodo > 0 Then
            For i = 1 To nTodo: CopyCar todo(i), cars(i): Next i
            nCars = nTodo
        Else
            nCars = 0
        End If
        notAsked = SnapshotNotAsked(snap, regs, n)
        If nTodo > 0 Then
            ShowStatus ""
            If MsgBox("Make boards for these " & nTodo & " car(s)? (" & sinceSummary & ")" & vbLf & vbLf & changedRegs, vbOKCancel + vbQuestion, "Price boards since last run") <> vbOK Then
                MsgBox "No boards made. Nothing was saved, so these cars still count as new or changed next time.", vbInformation, "Price boards since last run"
                Exit Sub
            End If
        End If
    End If
    If nCars > 0 Then
        ShowStatus "Price boards: making the Word file..."
        Set doc = MakeBoardDocument(cars, nCars, wprob)
    End If
    ShowStatus ""
    If nCars > 0 And doc Is Nothing Then
        msg = "The boards could not be made: " & wprob
    ElseIf nCars > 0 Then
        msg = nCars & " of " & n & " boards made in " & Format$(Timer - t, "0") & " seconds. The Word file is open and not saved."
    ElseIf sinceLast And nAll > 0 Then
        msg = "No boards needed: nothing has changed since the last run."
    Else
        msg = "No boards were made (0 of " & n & ")."
    End If
    If sinceLast And nAll > 0 Then
        msg = msg & vbLf & vbLf & "Since the last run: " & sinceSummary & "."
        If Len(changedRegs) > 0 Then msg = msg & vbLf & changedRegs
        If Len(notAsked) > 0 Then msg = msg & vbLf & vbLf & "Remembered from earlier runs but not on this sheet: " & notAsked
        If Len(snap) = 0 Then msg = msg & vbLf & vbLf & "This is the first since-last-run, so every board counts as new."
    End If
    ' remember the details of every car read, but only when the boards were made (or none were needed)
    If nAll > 0 And Not (nCars > 0 And doc Is Nothing) Then
        If Not SaveCacheText(SnapshotPath(), MergeSnapshot(snap, allCars, nAll)) Then msg = msg & vbLf & vbLf & "Could not save this run's details, so the next since-last-run will compare with an older one."
    End If
    If Len(skipped) > 0 Then msg = msg & vbLf & vbLf & "Skipped:" & vbLf & skipped
    If Len(notes) > 0 Then msg = msg & vbLf & vbLf & "Check these boards:" & vbLf & notes
    If Len(wprob) > 0 And Not doc Is Nothing Then msg = msg & vbLf & vbLf & "Layout: " & wprob
    If Len(prob) > 0 Then msg = msg & vbLf & vbLf & prob
    MsgBox msg, IIf(nCars > 0 And Len(skipped) = 0, vbInformation, vbExclamation), "Make price boards"
End Sub

' For each asked reg: the sheet's board price (Price ex VAT when filled in, else Selling Price) and
' its VAT note, found by the headings in row 1 of the sheet the cells were selected on. "" when
' the sheet has no such columns, the reg is not in them, or neither cell holds a number.
Private Sub ReadSheetPrices(ByRef regs() As String, ByVal n As Long, ByRef sp() As String, ByRef sv() As String, ByRef sr() As String, ByRef sm() As String)
    Dim ws As Object, cReg As Long, cSell As Long, cEx As Long, cMiles As Long, c As Long, last As Long, r As Long, i As Long
    Dim h As String, vn As String
    ReDim sp(1 To n + 1): ReDim sv(1 To n + 1): ReDim sr(1 To n + 1): ReDim sm(1 To n + 1)
    Set ws = ActiveSheet
    If Not Selection Is Nothing Then Set ws = Selection.Worksheet
    For c = 1 To ws.UsedRange.Columns.Count + ws.UsedRange.Column
        h = Trim$(CStr(ws.Cells(1, c).Value))
        If h = "Reg Number" Then cReg = c
        If h = "Selling Price" Then cSell = c
        If h = "Price ex VAT" Then cEx = c
        If h = "Mileage" Then cMiles = c
    Next c
    If cReg = 0 Or (cSell = 0 And cEx = 0) Then Exit Sub
    last = ws.Cells(ws.Rows.Count, cReg).End(-4162).Row
    For r = 2 To last
        h = NormaliseReg(CStr(ws.Cells(r, cReg).Value))
        If Len(h) > 0 Then
            For i = 1 To n
                If sp(i) = "" And NormaliseReg(regs(i)) = h Then
                    Dim ev As Variant, sl As Variant
                    ev = Empty: sl = Empty
                    If cEx > 0 Then ev = ws.Cells(r, cEx).Value
                    If cSell > 0 Then sl = ws.Cells(r, cSell).Value
                    sp(i) = SheetBoardPrice(ev, sl, vn)
                    sv(i) = vn
                    sr(i) = SheetRawPrice(ev, sl)
                    If cMiles > 0 Then sm(i) = DigitsOnly(CStr(ws.Cells(r, cMiles).Value))
                End If
            Next i
        End If
    Next r
End Sub

' The board title comes from the sheet (the "Veh Description" column of the same row as the reg),
' not from the website. A reg whose sheet has no such column or text keeps the website's name.
Private Sub UseSheetTitles(ByRef cars() As CarReading, ByVal nCars As Long)
    Dim ws As Object, cReg As Long, cDesc As Long, c As Long, last As Long, r As Long, i As Long
    Dim h As String, d As String
    Set ws = ActiveSheet
    If Not Selection Is Nothing Then Set ws = Selection.Worksheet
    For c = 1 To ws.UsedRange.Columns.Count + ws.UsedRange.Column
        h = Trim$(CStr(ws.Cells(1, c).Value))
        If h = "Reg Number" Then cReg = c
        If h = "Veh Description" Then cDesc = c
    Next c
    If cReg = 0 Or cDesc = 0 Then Exit Sub
    last = ws.Cells(ws.Rows.Count, cReg).End(-4162).Row
    For r = 2 To last
        h = NormaliseReg(CStr(ws.Cells(r, cReg).Value))
        d = Trim$(CStr(ws.Cells(r, cDesc).Value))
        If Len(h) > 0 And Len(d) > 0 Then
            For i = 1 To nCars
                If NormaliseReg(cars(i).Reg) = h Then cars(i).Name = d: cars(i).NameFromSheet = True: cars(i).Notice = ""
            Next i
        End If
    Next r
End Sub

' Every cell under the "Reg Number" heading (row 1) of the active sheet, or Nothing.
Private Function AllRegCells() As Object
    Dim ws As Object, c As Long, last As Long
    Set ws = ActiveSheet
    For c = 1 To ws.UsedRange.Columns.Count + ws.UsedRange.Column
        If Trim$(CStr(ws.Cells(1, c).Value)) = "Reg Number" Then
            last = ws.Cells(ws.Rows.Count, c).End(-4162).Row
            If last >= 2 Then Set AllRegCells = ws.Range(ws.Cells(2, c), ws.Cells(last, c))
            Exit Function
        End If
    Next c
End Function

' Writes the check results into a new tab "Price check" (or "Price check (2)" ...) after the active
' sheet, as a table of the mismatches only: Reg, CDK price, CDK price rounded, Website price, Result, Link. resultRows = lines "reg|raw|rounded|site|result|address".
' Returns the tab's name, or "" if it could not be made.
Private Function WritePriceCheckTab(ByVal resultRows As String) As String
    Dim wb As Object, ws As Object, nm As String, k As Long, r As Long, parts() As String, lines() As String, ex As Boolean
    On Error GoTo Failed
    Set wb = ActiveSheet.Parent
    nm = "Price check": k = 1
    Do
        ex = False
        For Each ws In wb.Worksheets
            If LCase$(ws.Name) = LCase$(nm) Then ex = True
        Next ws
        If Not ex Then Exit Do
        k = k + 1: nm = "Price check (" & k & ")"
    Loop
    Set ws = wb.Worksheets.Add(After:=ActiveSheet)
    ws.Name = nm
    ws.Cells(1, 1).Value = "Reg": ws.Cells(1, 2).Value = "CDK price"
    ws.Cells(1, 3).Value = "CDK price rounded": ws.Cells(1, 4).Value = "Website price": ws.Cells(1, 5).Value = "Result": ws.Cells(1, 6).Value = "Link"
    ws.Range("A1:F1").Font.Bold = True
    If Len(resultRows) > 0 Then
        lines = Split(resultRows, vbLf)
        For r = 0 To UBound(lines)
            parts = Split(lines(r), "|")
            ws.Cells(r + 2, 1).Value = parts(0)
            ws.Cells(r + 2, 2).NumberFormat = "@": ws.Cells(r + 2, 2).Value = parts(1)
            ws.Cells(r + 2, 3).NumberFormat = "@": ws.Cells(r + 2, 3).Value = parts(2)
            ws.Cells(r + 2, 4).NumberFormat = "@": ws.Cells(r + 2, 4).Value = parts(3)
            ws.Cells(r + 2, 5).Value = parts(4)
            ws.Hyperlinks.Add ws.Cells(r + 2, 6), parts(5), , , "Open the car page"
        Next r
    End If
    On Error Resume Next
    ws.ListObjects.Add 1, ws.Range(ws.Cells(1, 1), ws.Cells(UBound(Split(resultRows, vbLf)) + 2, 6)), , 1
    ws.Range("A:F").EntireColumn.AutoFit
    On Error GoTo Failed
    WritePriceCheckTab = nm
    Exit Function
Failed:
    WritePriceCheckTab = ""
End Function
