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
        ByRef pageText() As String, ByRef sheetPrice() As String, ByRef sheetVat() As String, ByRef sheetEx() As String, ByRef sheetSell() As String, _
        ByRef cars() As CarReading, ByRef nCars As Long, _
        ByRef skipped As String, ByRef notes As String, ByRef priceDiffs As String, ByRef checkRows As String)
    Dim i As Long, car As CarReading, prob As String, reg As String, cmpText As String, tol As Double
    nCars = 0: skipped = "": notes = "": priceDiffs = "": checkRows = ""
    For i = 1 To nAsked
        reg = NormaliseReg(asked(i))
        If status(i) = "found" Then
            prob = ReadCarPage(pageText(i), car)
            If Len(prob) > 0 Then
                skipped = AddLine(skipped, reg & ": " & prob)
                checkRows = AddLine(checkRows, reg & "|" & sheetPrice(i) & "||Not checked: " & prob)
            ElseIf car.Reg <> reg Then
                skipped = AddLine(skipped, reg & ": the page shows reg " & car.Reg & ", so no board was made")
                checkRows = AddLine(checkRows, reg & "|" & sheetPrice(i) & "||Not checked: the page shows reg " & car.Reg)
            Else
                cmpText = ComparableSheetPrice(sheetEx(i), sheetSell(i), car.VatNote, tol)
                If Len(cmpText) = 0 Then
                    checkRows = AddLine(checkRows, reg & "||" & car.Price & "|No sheet price")
                ElseIf PricesDiffer(cmpText, car.Price, tol) Then
                    priceDiffs = AddLine(priceDiffs, reg & ": sheet " & cmpText & ", website " & car.Price)
                    checkRows = AddLine(checkRows, reg & "|" & cmpText & "|" & car.Price & "|Different")
                Else
                    checkRows = AddLine(checkRows, reg & "|" & cmpText & "|" & car.Price & "|Same")
                End If
                If Len(sheetPrice(i)) > 0 Then
                    car.Price = sheetPrice(i): car.VatNote = sheetVat(i)
                End If
                nCars = nCars + 1
                cars(nCars).Price = car.Price: cars(nCars).VatNote = car.VatNote
                cars(nCars).Name = car.Name: cars(nCars).Year = car.Year: cars(nCars).Notice = car.Notice
                cars(nCars).Reg = car.Reg: cars(nCars).Mileage = car.Mileage
                If Len(car.Notice) > 0 Then notes = AddLine(notes, reg & ": " & car.Notice)
            End If
        ElseIf status(i) = "not found" Then
            skipped = AddLine(skipped, reg & ": not found (the website does not list this reg)")
            checkRows = AddLine(checkRows, reg & "|" & sheetPrice(i) & "||Not checked: not found on the website")
        Else
            skipped = AddLine(skipped, reg & ": not looked up (stopped, or the website could not be reached)")
            checkRows = AddLine(checkRows, reg & "|" & sheetPrice(i) & "||Not checked: not looked up")
        End If
    Next i
End Sub

' The board price taken from the sheet: the Price ex VAT cell when it holds a number (then the
' board says "+ VAT", vatNote), else the Selling Price cell when it holds a number, else "" (the
' board then keeps the website price). Text such as "POA" or "1,200" typed as text counts only if
' it reads as a number.
Public Function SheetBoardPrice(ByVal exVat As Variant, ByVal selling As Variant, ByRef vatNote As String) As String
    Dim v As Double
    vatNote = ""
    SheetBoardPrice = ""
    If PriceNumber(exVat, v) Then
        vatNote = "+ VAT"
    ElseIf Not PriceNumber(selling, v) Then
        Exit Function
    End If
    If v <= 0 Then vatNote = "": Exit Function
    SheetBoardPrice = PoundText(v)
End Function

' A sheet price as the board writes it: rounded to the nearest whole pound (24,994.99 -> 24,995).
Public Function PoundText(ByVal v As Double) As String
    PoundText = ChrW(163) & Format$(Int(v + 0.5), "#,##0")
End Function

' The sheet's Price ex VAT or Selling Price cell as pound text, rounded to the whole pound; "" when it holds no number above 0.
Public Function SheetCellPound(ByVal x As Variant) As String
    Dim v As Double
    SheetCellPound = ""
    If PriceNumber(x, v) Then If v > 0 Then SheetCellPound = PoundText(v)
End Function

' The sheet price to compare with the website's, on the same VAT basis. A website price marked
' "+ VAT" is compared with Price ex VAT (or Selling Price / 1.2 when that is blank); any other
' website price is an inc-VAT price and is compared with Selling Price (or Price ex VAT x 1.2).
' tol is how many pounds apart still counts as the same: 0 for a straight cell, 1 when the
' figure was worked out with 1.2. "" when the sheet has nothing to compare.
Public Function ComparableSheetPrice(ByVal exText As String, ByVal sellText As String, ByVal siteVat As String, ByRef tol As Double) As String
    Dim e As Double, s As Double
    tol = 0: ComparableSheetPrice = ""
    If Len(exText) > 0 Then PriceNumber exText, e
    If Len(sellText) > 0 Then PriceNumber sellText, s
    If Len(siteVat) > 0 Then
        If e > 0 Then
            ComparableSheetPrice = exText
        ElseIf s > 0 Then
            ComparableSheetPrice = PoundText(s / 1.2): tol = 1
        End If
    Else
        If s > 0 Then
            ComparableSheetPrice = sellText
        ElseIf e > 0 Then
            ComparableSheetPrice = PoundText(e * 1.2): tol = 1
        End If
    End If
End Function

Private Function PriceNumber(ByVal x As Variant, ByRef v As Double) As Boolean
    Dim t As String, i As Long, ch As String, clean As String
    PriceNumber = False
    If IsEmpty(x) Or IsNull(x) Or IsError(x) Then Exit Function
    If VarType(x) = vbBoolean Then Exit Function
    If VarType(x) = vbString Then
        t = Trim$(CStr(x))
        For i = 1 To Len(t)
            ch = Mid$(t, i, 1)
            If ch Like "[0-9.]" Then
                clean = clean & ch
            ElseIf ch <> "," And ch <> ChrW(163) And ch <> " " Then
                Exit Function
            End If
        Next i
        If Len(clean) = 0 Then Exit Function
        If Not IsNumeric(clean) Then Exit Function
        v = Val(clean)
    Else
        If Not IsNumeric(x) Then Exit Function
        v = CDbl(x)
    End If
    PriceNumber = True
End Function

' True when the two price texts (like the pound sign then 10,795) are different amounts. An unreadable one counts as different.
Private Function PricesDiffer(ByVal a As String, ByVal b As String, ByVal tol As Double) As Boolean
    Dim x As Double, y As Double
    If Not PriceNumber(a, x) Or Not PriceNumber(b, y) Then PricesDiffer = True: Exit Function
    PricesDiffer = (Abs(x - y) > tol + 0.005)
End Function

Private Function AddLine(ByVal s As String, ByVal t As String) As String
    If Len(s) = 0 Then AddLine = t Else AddLine = s & vbLf & t
End Function
