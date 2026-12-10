Attribute VB_Name = "PriceBoardSort"
Option Explicit
' Price boards, stage 3: turns the lookup results into boards and a skipped list. No Excel, Word
' or internet in here, so it is checked in LibreOffice. For each asked reg (same order as the
' lookup): "found" -> its page text is read (PriceBoardReader); a page that cannot be read, or
' whose reg differs from the asked reg, is skipped with the reason; "not found" and
' "not looked up" are skipped with their own reasons. Nothing is guessed.

' cars() must be sized by the caller (1 To nAsked) and gets nCars readings (1-based) in asked order. skipped is one line per skipped reg
' ("REG: reason", lines joined by vbLf). notes is one line per board that needs a look
' ("REG: ..."), such as a name taken from the page title.
Public Sub SortBoards(ByRef asked() As String, ByVal nAsked As Long, ByRef status() As String, _
        ByRef pageText() As String, ByRef cars() As CarReading, ByRef nCars As Long, _
        ByRef skipped As String, ByRef notes As String)
    Dim i As Long, car As CarReading, prob As String, reg As String
    nCars = 0: skipped = "": notes = ""
    For i = 1 To nAsked
        reg = NormaliseReg(asked(i))
        If status(i) = "found" Then
            prob = ReadCarPage(pageText(i), car)
            If Len(prob) > 0 Then
                skipped = AddLine(skipped, reg & ": " & prob)
            ElseIf car.Reg <> reg Then
                skipped = AddLine(skipped, reg & ": the page shows reg " & car.Reg & ", so no board was made")
            Else
                nCars = nCars + 1
                cars(nCars).Price = car.Price: cars(nCars).VatNote = car.VatNote
                cars(nCars).Name = car.Name: cars(nCars).Year = car.Year: cars(nCars).Notice = car.Notice
                cars(nCars).Reg = car.Reg: cars(nCars).Mileage = car.Mileage
                If Len(car.Notice) > 0 Then notes = AddLine(notes, reg & ": " & car.Notice)
            End If
        ElseIf status(i) = "not found" Then
            skipped = AddLine(skipped, reg & ": not found (the website does not list this reg)")
        Else
            skipped = AddLine(skipped, reg & ": not looked up (stopped, or the website could not be reached)")
        End If
    Next i
End Sub

Private Function AddLine(ByVal s As String, ByVal t As String) As String
    If Len(s) = 0 Then AddLine = t Else AddLine = s & vbLf & t
End Function
