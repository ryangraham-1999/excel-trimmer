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
        ByRef pageText() As String, ByRef kindIn() As String, ByRef numIn() As String, ByRef sheetPrice() As String, ByRef sheetVat() As String, ByRef sheetRaw() As String, _
        ByRef cars() As CarReading, ByRef nCars As Long, _
        ByRef skipped As String, ByRef notes As String, ByRef priceDiffs As String, ByRef checkRows As String)
    Dim i As Long, car As CarReading, prob As String, reg As String
    nCars = 0: skipped = "": notes = "": priceDiffs = "": checkRows = ""
    For i = 1 To nAsked
        reg = NormaliseReg(asked(i))
        If status(i) = "found" Then
            prob = ReadCarPage(pageText(i), car)
            If Len(prob) > 0 Then
                skipped = AddLine(skipped, reg & ": " & prob)
            ElseIf car.Reg <> reg Then
                skipped = AddLine(skipped, reg & ": the page shows reg " & car.Reg & ", so no board was made")
            Else
                If Len(sheetPrice(i)) > 0 Then
                    If PricesDiffer(sheetPrice(i), car.Price, 0) Then
                        priceDiffs = AddLine(priceDiffs, reg & ": sheet " & sheetPrice(i) & ", website " & car.Price)
                        checkRows = AddLine(checkRows, reg & "|" & sheetRaw(i) & "|" & sheetPrice(i) & "|" & car.Price & "|" & DiffText(sheetPrice(i), car.Price) & "|" & CarUrl(kindIn(i), numIn(i)))
                    End If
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
        Else
            skipped = AddLine(skipped, reg & ": not looked up (stopped, or the website could not be reached)")
        End If
    Next i
    SortCarsByReg cars, nCars
End Sub

' Puts the boards in A-Z order by reg (ignoring case and spaces, as the trimmer does). Stable: equal regs keep their order.
Public Sub SortCarsByReg(ByRef cars() As CarReading, ByVal nCars As Long)
    Dim i As Long, j As Long, tmp As CarReading, moving As Boolean
    For i = 2 To nCars
        CopyCar cars(i), tmp
        j = i - 1
        moving = True
        Do While moving And j >= 1
            If StrComp(NormaliseReg(cars(j).Reg), NormaliseReg(tmp.Reg), 0) > 0 Then
                CopyCar cars(j), cars(j + 1)
                j = j - 1
            Else
                moving = False
            End If
        Loop
        CopyCar tmp, cars(j + 1)
    Next i
End Sub

Private Sub CopyCar(ByRef src As CarReading, ByRef dst As CarReading)
    dst.Price = src.Price: dst.VatNote = src.VatNote: dst.Year = src.Year: dst.Name = src.Name
    dst.Notice = src.Notice: dst.Reg = src.Reg: dst.Mileage = src.Mileage: dst.NameFromSheet = src.NameFromSheet
End Sub

' The price check: for each asked reg found on the list pages, compares the sheet price with the
' website's list price (same rule as the boards: whole pounds, VAT differences are flagged).
' checkRows: lines "reg|raw|rounded|site|result|address" for mismatches only; priceDiffs: one
' "REG: sheet .., website .." line per mismatch; skipped: regs that could not be checked, with the reason;
' nCompared: how many regs had a sheet price and a website price to compare.
Public Sub ComparePrices(ByRef asked() As String, ByVal nAsked As Long, ByRef status() As String, _
        ByRef kindIn() As String, ByRef numIn() As String, ByRef sitePrice() As String, _
        ByRef sheetPrice() As String, ByRef sheetRaw() As String, ByRef nCompared As Long, _
        ByRef skipped As String, ByRef priceDiffs As String, ByRef checkRows As String)
    Dim i As Long, reg As String
    nCompared = 0: skipped = "": priceDiffs = "": checkRows = ""
    For i = 1 To nAsked
        reg = NormaliseReg(asked(i))
        If status(i) = "found" Then
            If Len(sheetPrice(i)) = 0 Then
                skipped = AddLine(skipped, reg & ": no price on the sheet")
            Else
                nCompared = nCompared + 1
                If PricesDiffer(sheetPrice(i), sitePrice(i), 0) Then
                    priceDiffs = AddLine(priceDiffs, reg & ": sheet " & sheetPrice(i) & ", website " & sitePrice(i))
                    checkRows = AddLine(checkRows, reg & "|" & sheetRaw(i) & "|" & sheetPrice(i) & "|" & sitePrice(i) & "|" & DiffText(sheetPrice(i), sitePrice(i)) & "|" & CarUrl(kindIn(i), numIn(i)))
                End If
            End If
        ElseIf status(i) = "not found" Then
            skipped = AddLine(skipped, reg & ": not found (the website does not list this reg)")
        Else
            skipped = AddLine(skipped, reg & ": not looked up (stopped, or the website could not be reached)")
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

' The price as typed in the sheet cell that SheetBoardPrice used (Price ex VAT when it holds a number, else
' Selling Price), with its pence: "" & pound sign & "24,994.99". "" when SheetBoardPrice gives "".
Public Function SheetRawPrice(ByVal exVat As Variant, ByVal selling As Variant) As String
    Dim v As Double
    If Not PriceNumber(exVat, v) Then
        If Not PriceNumber(selling, v) Then Exit Function
    End If
    If v <= 0 Then Exit Function
    SheetRawPrice = ChrW(163) & Format$(v, "#,##0.00")
End Function

' "Sheet 15 higher" / "Sheet 15 lower": by how many pounds the sheet price is above or below the website's.
Private Function DiffText(ByVal sheetP As String, ByVal siteP As String) As String
    Dim x As Double, y As Double
    If Not PriceNumber(sheetP, x) Or Not PriceNumber(siteP, y) Then DiffText = "Different": Exit Function
    If x > y Then DiffText = "Sheet " & ChrW(163) & Format$(x - y, "#,##0") & " higher" Else DiffText = "Sheet " & ChrW(163) & Format$(y - x, "#,##0") & " lower"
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
