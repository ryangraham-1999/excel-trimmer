Attribute VB_Name = "PriceBoardSince"
Option Explicit
' Price boards, "since last run": remembers each car's board details (price, name, mileage)
' from the last run in a small file, so the next run can make boards only for cars that are
' new or whose details changed. Pure text work here (no Excel, no Word) so it can be checked
' in LibreOffice. The file lives beside the reg cache and holds only reg + details.

' %APPDATA%\TrimmerPriceBoards\lastrun.txt, or "" when there is no APPDATA.
Public Function SnapshotPath() As String
    Dim a As String
    a = Environ$("APPDATA")
    If Len(a) = 0 Then Exit Function
    SnapshotPath = a & "\TrimmerPriceBoards\lastrun.txt"
End Function

' What a board shows that can change: price (with any VAT note), name, mileage.
Public Function BoardSignature(ByRef car As CarReading) As String
    BoardSignature = car.Price & car.VatNote & "|" & car.Name & "|" & car.Mileage
End Function

' The details saved for a reg, or "" when the reg is not in the snapshot.
Public Function SnapshotFind(ByVal snap As String, ByVal reg As String) As String
    Dim ls() As String, i As Long, p As Long, want As String
    want = NormaliseReg(reg)
    If Len(snap) = 0 Or Len(want) = 0 Then Exit Function
    ls = Split(Replace(snap, vbCr, ""), vbLf)
    For i = 0 To UBound(ls)
        p = InStr(ls(i), vbTab)
        If p > 1 Then
            If Left$(ls(i), p - 1) = want Then SnapshotFind = Mid$(ls(i), p + 1): Exit Function
        End If
    Next i
End Function

' Splits the cars into the ones to make boards for (new or changed since the snapshot).
' todo (already sized to hold nCars) gets those cars in 1..nTodo; summary says how many were new, changed and unchanged;
' changedRegs lists the new and changed regs, one per line.
Public Sub SelectSinceLast(ByRef cars() As CarReading, ByVal nCars As Long, ByVal snap As String, _
        ByRef todo() As CarReading, ByRef nTodo As Long, ByRef summary As String, ByRef changedRegs As String)
    Dim i As Long, old As String, nNew As Long, nChg As Long, nSame As Long
    nTodo = 0
    changedRegs = ""
    For i = 1 To nCars
        old = SnapshotFind(snap, cars(i).Reg)
        If Len(old) = 0 Then
            nNew = nNew + 1
            nTodo = nTodo + 1: CopyCar cars(i), todo(nTodo)
            changedRegs = changedRegs & cars(i).Reg & ": new" & vbLf
        ElseIf old <> BoardSignature(cars(i)) Then
            nChg = nChg + 1
            nTodo = nTodo + 1: CopyCar cars(i), todo(nTodo)
            changedRegs = changedRegs & cars(i).Reg & ": changed" & vbLf
        Else
            nSame = nSame + 1
        End If
    Next i
    If Len(changedRegs) > 0 Then changedRegs = Left$(changedRegs, Len(changedRegs) - 1)
    summary = nNew & " new, " & nChg & " changed, " & nSame & " unchanged"
End Sub

' Regs in the snapshot that are not among the asked regs (not part of this run), comma separated.
Public Function SnapshotNotAsked(ByVal snap As String, ByRef asked() As String, ByVal nAsked As Long) As String
    Dim ls() As String, i As Long, k As Long, p As Long, r As String, hit As Boolean, out As String
    If Len(snap) = 0 Then Exit Function
    ls = Split(Replace(snap, vbCr, ""), vbLf)
    For i = 0 To UBound(ls)
        p = InStr(ls(i), vbTab)
        If p > 1 Then
            r = Left$(ls(i), p - 1)
            hit = False
            For k = 1 To nAsked
                If NormaliseReg(asked(k)) = r Then hit = True: Exit For
            Next k
            If Not hit Then out = out & r & ", "
        End If
    Next i
    If Len(out) > 0 Then out = Left$(out, Len(out) - 2)
    SnapshotNotAsked = out
End Function

' The old snapshot with the given cars' details updated or added (cars not given stay as they were).
Public Function MergeSnapshot(ByVal snap As String, ByRef cars() As CarReading, ByVal nCars As Long) As String
    Dim ls() As String, i As Long, k As Long, p As Long, r As String, hit As Boolean, out As String
    If Len(snap) > 0 Then
        ls = Split(Replace(snap, vbCr, ""), vbLf)
        For i = 0 To UBound(ls)
            p = InStr(ls(i), vbTab)
            If p > 1 Then
                r = Left$(ls(i), p - 1)
                hit = False
                For k = 1 To nCars
                    If NormaliseReg(cars(k).Reg) = r Then hit = True: Exit For
                Next k
                If Not hit Then out = out & ls(i) & vbLf
            End If
        Next i
    End If
    For i = 1 To nCars
        out = out & NormaliseReg(cars(i).Reg) & vbTab & BoardSignature(cars(i)) & vbLf
    Next i
    MergeSnapshot = out
End Function
