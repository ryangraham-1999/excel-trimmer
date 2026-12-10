Attribute VB_Name = "PriceBoardFindKey"
Option Explicit
' Price boards, stage 2: the temporary key Ctrl+Shift+K (design D6; Ctrl+Shift+F is Excel's own Font box). Finds the car page of
' every reg in the cells you have selected and shows the result in a box. Stage 3 replaces
' it with the real "make boards" key. Reads cells, goes to the website through
' PriceBoardNet only, writes nothing except the cache file.

Public Sub RunFindCars()
    Dim c As Object, regs() As String, n As Long, t As Double, i As Long
    Dim st() As String, kd() As String, nm() As String, hm() As String, prob As String
    Dim msg As String, found As Long, v As String
    If Selection Is Nothing Then Exit Sub
    ReDim regs(1 To Selection.Cells.Count + 1)
    For Each c In Selection.Cells
        v = Trim$(CStr(c.Value))
        If Len(NormaliseReg(v)) > 0 Then n = n + 1: regs(n) = v
    Next c
    If n = 0 Then
        MsgBox "Select the cells that hold the regs first, then press Ctrl+Shift+K.", vbInformation, "Find car pages"
        Exit Sub
    End If
    If Len(LoadCacheText(CachePath())) = 0 Then
        If MsgBox("This is the first run on this PC, so it can take about 15 minutes. Excel stays open but busy, and the status bar at the bottom shows how far it is. Press Esc to stop (nothing found is lost)." & vbLf & vbLf & "Start now?", vbOKCancel + vbInformation, "Find car pages") <> vbOK Then Exit Sub
    End If
    ShowStatus "Price boards: starting, " & n & " reg(s)..."
    t = Timer
    found = FindCarPages(regs, n, CachePath(), st, kd, nm, hm, prob)
    For i = 1 To n
        msg = msg & NormaliseReg(regs(i)) & "   " & st(i)
        If st(i) = "found" Then msg = msg & "   " & kd(i) & " " & nm(i)
        msg = msg & vbLf
    Next i
    msg = msg & vbLf & found & " of " & n & " found in " & Format$(Timer - t, "0") & " seconds."
    If Len(prob) > 0 Then msg = msg & vbLf & prob
    MsgBox msg, vbInformation, "Find car pages"
End Sub
