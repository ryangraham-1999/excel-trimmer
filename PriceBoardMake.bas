Attribute VB_Name = "PriceBoardMake"
Option Explicit
' Price boards, stage 3: the real key (Ctrl+Shift+W). Reads the regs in the cells you have
' selected, finds each car's page (PriceBoardFinder), reads it fresh (PriceBoardReader),
' builds ONE Word file with a page per car (PriceBoardWord) and lists every reg it skipped
' and why. Reads cells only; writes nothing except the cache file; the Word file is left
' open and unsaved.

Public Sub RunMakeBoards()
    DoBoards False
End Sub

' Ctrl+Shift+P: the same lookup for EVERY reg on the sheet (the Reg Number column), but no Word file. Lists every reg whose website price
' differs from the sheet price (Price ex VAT, else Selling Price), so the website can be fixed.
Public Sub RunCheckPrices()
    DoBoards True
End Sub

Private Sub DoBoards(ByVal checkOnly As Boolean)
    Dim c As Object, regs() As String, n As Long, i As Long, k As Long, v As String, dupe As Boolean
    Dim st() As String, kd() As String, nm() As String, hm() As String, prob As String
    Dim cars() As CarReading, nCars As Long, skipped As String, notes As String
    Dim sp() As String, sv() As String, diffs As String
    Dim doc As Object, wprob As String, msg As String, t As Double
    If Selection Is Nothing Then Exit Sub
    Dim src As Object
    Set src = Selection
    If checkOnly Then Set src = AllRegCells()
    If src Is Nothing Then
        MsgBox "This sheet has no ""Reg Number"" column with regs in it (the Trimmed tab has one).", vbInformation, "Check website prices"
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
        MsgBox "Select the cells that hold the regs first, then press " & IIf(checkOnly, "Ctrl+Shift+P.", "Ctrl+Shift+W."), vbInformation, IIf(checkOnly, "Check website prices", "Make price boards")
        Exit Sub
    End If
    If Len(LoadCacheText(CachePath())) = 0 Then
        If MsgBox("This is the first run on this PC, so it can take about 15 minutes. Excel stays open but busy, and the status bar at the bottom shows how far it is. Press Esc to stop (nothing found is lost)." & vbLf & vbLf & "Start now?", vbOKCancel + vbInformation, "Make price boards") <> vbOK Then Exit Sub
    End If
    ShowStatus "Price boards: starting, " & n & " reg(s)..."
    t = Timer
    FindCarPages regs, n, CachePath(), st, kd, nm, hm, prob
    ReDim cars(1 To n + 1)
    ReadSheetPrices regs, n, sp, sv
    SortBoards regs, n, st, hm, sp, sv, cars, nCars, skipped, notes, diffs
    If checkOnly Then
        ShowStatus ""
        msg = "Checked " & n & " reg(s) in " & Format$(Timer - t, "0") & " seconds."
        If Len(diffs) > 0 Then
            msg = msg & vbLf & vbLf & "Website price is different from the sheet (fix the website):" & vbLf & diffs
        ElseIf nCars > 0 Then
            msg = msg & vbLf & vbLf & "No differences: the website prices match the sheet."
        End If
        If Len(skipped) > 0 Then msg = msg & vbLf & vbLf & "Not checked:" & vbLf & skipped
        If Len(prob) > 0 Then msg = msg & vbLf & vbLf & prob
        MsgBox msg, IIf(Len(diffs) = 0 And Len(skipped) = 0, vbInformation, vbExclamation), "Check website prices"
        Exit Sub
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
    Else
        msg = "No boards were made (0 of " & n & ")."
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
Private Sub ReadSheetPrices(ByRef regs() As String, ByVal n As Long, ByRef sp() As String, ByRef sv() As String)
    Dim ws As Object, cReg As Long, cSell As Long, cEx As Long, c As Long, last As Long, r As Long, i As Long
    Dim h As String, vn As String
    ReDim sp(1 To n + 1): ReDim sv(1 To n + 1)
    Set ws = ActiveSheet
    If Not Selection Is Nothing Then Set ws = Selection.Worksheet
    For c = 1 To ws.UsedRange.Columns.Count + ws.UsedRange.Column
        h = Trim$(CStr(ws.Cells(1, c).Value))
        If h = "Reg Number" Then cReg = c
        If h = "Selling Price" Then cSell = c
        If h = "Price ex VAT" Then cEx = c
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
                End If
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
