Attribute VB_Name = "PriceBoardMake"
Option Explicit
' Price boards, stage 3: the real key (Ctrl+Shift+W). Reads the regs in the cells you have
' selected, finds each car's page (PriceBoardFinder), reads it fresh (PriceBoardReader),
' builds ONE Word file with a page per car (PriceBoardWord) and lists every reg it skipped
' and why. Reads cells only; writes nothing except the cache file; the Word file is left
' open and unsaved.

Public Sub RunMakeBoards()
    Dim c As Object, regs() As String, n As Long, i As Long, k As Long, v As String, dupe As Boolean
    Dim st() As String, kd() As String, nm() As String, hm() As String, prob As String
    Dim cars() As CarReading, nCars As Long, skipped As String, notes As String
    Dim doc As Object, wprob As String, msg As String, t As Double
    If Selection Is Nothing Then Exit Sub
    ReDim regs(1 To Selection.Cells.Count + 1)
    For Each c In Selection.Cells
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
        MsgBox "Select the cells that hold the regs first, then press Ctrl+Shift+W.", vbInformation, "Make price boards"
        Exit Sub
    End If
    If Len(LoadCacheText(CachePath())) = 0 Then
        If MsgBox("This is the first run on this PC, so it can take about 15 minutes. Excel stays open but busy, and the status bar at the bottom shows how far it is. Press Esc to stop (nothing found is lost)." & vbLf & vbLf & "Start now?", vbOKCancel + vbInformation, "Make price boards") <> vbOK Then Exit Sub
    End If
    ShowStatus "Price boards: starting, " & n & " reg(s)..."
    t = Timer
    FindCarPages regs, n, CachePath(), st, kd, nm, hm, prob
    ReDim cars(1 To n + 1)
    SortBoards regs, n, st, hm, cars, nCars, skipped, notes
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
