Attribute VB_Name = "PriceBoardReader"
Option Explicit
' Price boards, stage 1, step a: turns the HTML text of ONE Shelbourne car page
' (a "car page") into a "reading": price, name, reg, mileage (design 4.1 to 4.2b).
' Plain InStr / Mid$ text search only: no regular expressions, no CreateObject,
' no internet. Every field is looked for inside its own marker, never anywhere
' else in the page. ASCII only: the pound sign is ChrW(163).

Public Type CarReading
    Price As String      ' pound sign + number, exactly as the site writes it
    VatNote As String    ' "+ VAT" when the page writes it after the price, else ""
    Year As String       ' four digits, e.g. "2022" (the page may add "(22)"), or "" when the page has none
    Name As String       ' the page's description line, trim list applied
    Notice As String     ' "" or the notice that the name came from the page title
    Reg As String        ' upper case, no spaces
    Mileage As String    ' digits and commas, e.g. "71,136"
End Type

Private Const NOT_FOUND As String = "<<not found>>"
Private Const NAME_NOTICE As String = "name taken from the page title: check it"
Private Const NO_YEAR_NOTICE As String = "no year on the page: the board has no year"
Private Const MISMATCH As String = "reg on page does not match the page tag"

' Returns "" when all four fields were read; otherwise one sentence naming each
' problem, e.g. "Could not read: price, mileage." On a problem the fields are
' cleared: a car with any problem gets no board and nothing is guessed.
Public Function ReadCarPage(ByVal html As String, ByRef car As CarReading) As String
    Dim p As String, nm As String, rg As String, ml As String
    Dim vat As String, notice As String, tagReg As String
    Dim bad As String, pound As String

    car.Price = "": car.VatNote = "": car.Name = "": car.Year = ""
    car.Notice = "": car.Reg = "": car.Mileage = ""

    p = ReadPrice(html, vat)
    If p = NOT_FOUND Then bad = AddItem(bad, "price")

    nm = ReadName(html, notice)
    If nm = NOT_FOUND Then bad = AddItem(bad, "name")

    rg = ReadReg(html)
    If rg = NOT_FOUND Then
        bad = AddItem(bad, "reg")
    Else
        tagReg = ReadTagReg(html)
        If Len(tagReg) > 0 Then
            If tagReg <> rg Then bad = AddItem(bad, MISMATCH)
        End If
    End If

    ml = ReadMileage(html)
    If ml = NOT_FOUND Then bad = AddItem(bad, "mileage")

    If Len(bad) > 0 Then
        ReadCarPage = "Could not read: " & bad & "."
        Exit Function
    End If

    car.Price = p
    car.VatNote = vat
    car.Name = nm
    car.Year = ReadYear(html)
    If Len(car.Year) = 0 Then notice = AddItem(notice, NO_YEAR_NOTICE)
    car.Notice = notice
    car.Reg = rg
    car.Mileage = ml
    ReadCarPage = ""
End Function

' Names the fallback of 4.2a on its own, for the checks: the name built from the
' page's title (make, model, variant), trim list applied, or "" when any of the
' three is missing.
Public Function NameFromTitle(ByVal html As String) As String
    Dim r As String
    r = TitleName(html)
    If r = NOT_FOUND Then NameFromTitle = "" Else NameFromTitle = r
End Function

' Trim list of 4.2b, on its own, for the checks.
Public Function TrimName(ByVal s As String) As String
    TrimName = ApplyTrimList(s)
End Function

Private Function AddItem(ByVal list As String, ByVal item As String) As String
    If Len(list) = 0 Then AddItem = item Else AddItem = list & ", " & item
End Function

' ---------------------------------------------------------------- price
Private Function ReadPrice(ByVal html As String, ByRef vatNote As String) As String
    Dim a As Long, e As Long, v As Long, s As Long, f As Long
    Dim valueText As String, rest As String, pound As String
    pound = ChrW(163)
    vatNote = ""
    ReadPrice = NOT_FOUND
    a = InStr(1, html, "<div class=""price-now"">", vbBinaryCompare)
    If a = 0 Then Exit Function
    e = InStr(a, html, "</div>", vbBinaryCompare)
    If e = 0 Then Exit Function
    v = InStr(a, html, "class=""value"">", vbBinaryCompare)
    If v = 0 Or v > e Then Exit Function
    s = v + Len("class=""value"">")
    f = InStr(s, html, "</span>", vbBinaryCompare)
    If f = 0 Or f > e Then Exit Function
    valueText = CleanText(Mid$(html, s, f - s))
    If Left$(valueText, 1) <> pound Then Exit Function
    If Not HasDigit(valueText) Then Exit Function
    rest = CleanText(Mid$(html, f + Len("</span>"), e - f - Len("</span>")))
    If InStr(1, rest, "+ VAT", vbBinaryCompare) > 0 Then vatNote = "+ VAT"
    ReadPrice = valueText
End Function

' ---------------------------------------------------------------- year
' The text of <span class="year"> (e.g. "2022(22)"): its first four characters when they are
' digits, else "" (nothing is guessed).
Private Function ReadYear(ByVal html As String) As String
    Dim a As Long, e As Long, t As String
    a = InStr(1, html, "<span class=""year"">", vbBinaryCompare)
    If a = 0 Then Exit Function
    a = a + Len("<span class=""year"">")
    e = InStr(a, html, "</span>", vbBinaryCompare)
    If e = 0 Then Exit Function
    t = CleanText(Mid$(html, a, e - a))
    If Len(t) < 4 Then Exit Function
    t = Left$(t, 4)
    If t Like "####" Then ReadYear = t
End Function

' ---------------------------------------------------------------- name
Private Function ReadName(ByVal html As String, ByRef notice As String) As String
    Dim a As Long, inner As Long, pPos As Long, pEnd As Long, blockEnd As Long
    Dim t As String, r As String
    notice = ""
    a = InStr(1, html, "<div class=""description module", vbBinaryCompare)
    If a > 0 Then
        inner = InStr(a, html, "<div class=""inner"">", vbBinaryCompare)
        If inner > 0 Then
            blockEnd = InStr(inner, html, "</div>", vbBinaryCompare)
            pPos = InStr(inner, html, "<p>", vbBinaryCompare)
            If pPos > 0 And (blockEnd = 0 Or pPos < blockEnd) Then
                pEnd = InStr(pPos, html, "</p>", vbBinaryCompare)
                If pEnd > 0 Then
                    t = ApplyTrimList(CleanText(Mid$(html, pPos + 3, pEnd - pPos - 3)))
                    If Len(t) > 0 Then
                        ReadName = t
                        Exit Function
                    End If
                End If
            End If
        End If
    End If
    ' No usable description line: the fallback of 4.2a, flagged with a notice.
    r = TitleName(html)
    If r = NOT_FOUND Then
        ReadName = NOT_FOUND
    Else
        notice = NAME_NOTICE
        ReadName = r
    End If
End Function

' 4.2a: make, model, variant from the title h3's spans.
Private Function TitleName(ByVal html As String) As String
    Dim a As Long, e As Long, h As String
    Dim mk As String, md As String, vr As String, r As String
    TitleName = NOT_FOUND
    a = InStr(1, html, "<span class=""make"">", vbBinaryCompare)
    If a = 0 Then Exit Function
    e = InStr(a, html, "</h3>", vbBinaryCompare)
    If e = 0 Then Exit Function
    h = Mid$(html, a, e - a)
    mk = SpanText(h, "make")
    md = SpanText(h, "model")
    vr = SpanText(h, "variant")
    If Len(mk) = 0 Or Len(md) = 0 Or Len(vr) = 0 Then Exit Function
    vr = RemoveBracketGroups(vr)
    vr = RemoveEuroDigit(vr)
    vr = RemoveWords(vr, "Petrol,Diesel,Electric,Hybrid,Manual,SUV,Hatchback,Estate,Saloon,MPV,Coupe,Convertible")
    r = UCase$(mk) & " " & UCase$(md) & " " & vr
    r = ApplyTrimList(CollapseSpaces(r))
    If Len(r) = 0 Then Exit Function
    TitleName = r
End Function

Private Function SpanText(ByVal h As String, ByVal cls As String) As String
    Dim a As Long, s As Long, e As Long
    a = InStr(1, h, "<span class=""" & cls & """>", vbBinaryCompare)
    If a = 0 Then Exit Function
    s = a + Len("<span class=""" & cls & """>")
    e = InStr(s, h, "</span>", vbBinaryCompare)
    If e = 0 Then Exit Function
    SpanText = CleanText(Mid$(h, s, e - s))
End Function

' Every bracketed group, brackets included: (s/s) (114 ps) [x]
Private Function RemoveBracketGroups(ByVal s As String) As String
    Dim o As Long, c As Long, r As String, guard As Long
    r = s
    Do
        o = FirstOpen(r)
        If o = 0 Then Exit Do
        c = InStr(o + 1, r, IIf(Mid$(r, o, 1) = "(", ")", "]"), vbBinaryCompare)
        If c = 0 Then Exit Do
        r = Left$(r, o - 1) & " " & Mid$(r, c + 1)
        guard = guard + 1
    Loop While guard < 50
    RemoveBracketGroups = CollapseSpaces(r)
End Function

Private Function FirstOpen(ByVal s As String) As Long
    Dim a As Long, b As Long
    a = InStr(1, s, "(", vbBinaryCompare)
    b = InStr(1, s, "[", vbBinaryCompare)
    If a = 0 Then
        FirstOpen = b
    ElseIf b = 0 Then
        FirstOpen = a
    ElseIf a < b Then
        FirstOpen = a
    Else
        FirstOpen = b
    End If
End Function

' "Euro" followed by one digit, any case.
Private Function RemoveEuroDigit(ByVal s As String) As String
    Dim w() As String, i As Long, r As String, skip As Boolean, nxt As String
    w = Split(CollapseSpaces(s), " ")
    For i = 0 To UBound(w)
        If skip Then
            skip = False
        ElseIf LCase$(w(i)) = "euro" And i < UBound(w) Then
            nxt = w(i + 1)
            If Len(nxt) = 1 And nxt >= "0" And nxt <= "9" Then
                skip = True
            Else
                r = r & " " & w(i)
            End If
        Else
            r = r & " " & w(i)
        End If
    Next i
    RemoveEuroDigit = CollapseSpaces(r)
End Function

' Whole words only, any case. words is a comma list.
Private Function RemoveWords(ByVal s As String, ByVal words As String) As String
    Dim w() As String, i As Long, r As String
    w = Split(CollapseSpaces(s), " ")
    For i = 0 To UBound(w)
        If InStr(1, "," & LCase$(words) & ",", "," & LCase$(w(i)) & ",", vbBinaryCompare) = 0 Then
            r = r & " " & w(i)
        End If
    Next i
    RemoveWords = CollapseSpaces(r)
End Function

' 4.2b: Safety, New, and every spelling of stop-start, whole words only, any
' case. A bracket group holding only one of these goes with it. Nothing else is
' changed and the case of the rest is left as written.
Private Function ApplyTrimList(ByVal s As String) As String
    Dim r As String, o As Long, c As Long, inner As String, guard As Long, pos As Long
    r = CollapseSpaces(s)
    ' 1. bracket groups that hold only one trim word
    pos = 1
    Do While guard < 100
        guard = guard + 1
        o = NextOpen(r, pos)
        If o = 0 Then Exit Do
        c = InStr(o + 1, r, IIf(Mid$(r, o, 1) = "(", ")", "]"), vbBinaryCompare)
        If c = 0 Then Exit Do
        inner = Trim$(Mid$(r, o + 1, c - o - 1))
        If IsTrimPhrase(inner) Then
            r = Left$(r, o - 1) & " " & Mid$(r, c + 1)
            pos = 1
        Else
            pos = c + 1
        End If
    Loop
    ' 2. loose words
    ApplyTrimList = RemoveTrimWords(CollapseSpaces(r))
End Function

Private Function NextOpen(ByVal s As String, ByVal from As Long) As Long
    Dim a As Long, b As Long
    a = InStr(from, s, "(", vbBinaryCompare)
    b = InStr(from, s, "[", vbBinaryCompare)
    If a = 0 Then
        NextOpen = b
    ElseIf b = 0 Then
        NextOpen = a
    ElseIf a < b Then
        NextOpen = a
    Else
        NextOpen = b
    End If
End Function

Private Function IsTrimPhrase(ByVal p As String) As Boolean
    Dim l As String
    l = LCase$(CollapseSpaces(p))
    IsTrimPhrase = (l = "safety" Or l = "new" Or l = "stop start" Or l = "stop & start" Or l = "stop/start" _
        Or l = "stop-start" Or l = "s/s")
End Function

Private Function RemoveTrimWords(ByVal s As String) As String
    Dim w() As String, i As Long, r As String, skip2 As Long
    If Len(s) = 0 Then Exit Function
    w = Split(s, " ")
    For i = 0 To UBound(w)
        If skip2 > 0 Then
            skip2 = skip2 - 1
        ElseIf LCase$(w(i)) = "stop" And i + 2 <= UBound(w) And LCase$(w(IIf(i + 2 <= UBound(w), i + 2, i))) = "start" And w(IIf(i + 1 <= UBound(w), i + 1, i)) = "&" Then
            skip2 = 2
        ElseIf LCase$(w(i)) = "stop" And i < UBound(w) And LCase$(w(IIf(i < UBound(w), i + 1, i))) = "start" Then
            skip2 = 1
        ElseIf IsTrimPhrase(w(i)) Then
            ' dropped
        Else
            r = r & " " & w(i)
        End If
    Next i
    RemoveTrimWords = CollapseSpaces(r)
End Function

' ---------------------------------------------------------------- reg
Private Function ReadReg(ByVal html As String) As String
    Dim a As Long, v As Long, s As Long, e As Long, t As String, i As Long, ch As String
    ReadReg = NOT_FOUND
    a = InStr(1, html, "<span class=""label"">Registration</span>", vbBinaryCompare)
    If a = 0 Then Exit Function
    v = InStr(a, html, "class=""value__field"">", vbBinaryCompare)
    If v = 0 Then Exit Function
    s = v + Len("class=""value__field"">")
    e = InStr(s, html, "</span>", vbBinaryCompare)
    If e = 0 Then Exit Function
    t = UCase$(Replace(CleanText(Mid$(html, s, e - s)), " ", ""))
    If Len(t) < 2 Or Len(t) > 8 Then Exit Function
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If Not ((ch >= "A" And ch <= "Z") Or (ch >= "0" And ch <= "9")) Then Exit Function
    Next i
    ReadReg = t
End Function

' The reg-XXXX class on the body tag, upper-cased; "" when there is none.
Private Function ReadTagReg(ByVal html As String) As String
    Dim a As Long, e As Long, tag As String, r As Long, i As Long, ch As String, t As String
    a = InStr(1, html, "<body", vbBinaryCompare)
    If a = 0 Then Exit Function
    e = InStr(a, html, ">", vbBinaryCompare)
    If e = 0 Then Exit Function
    tag = Mid$(html, a, e - a)
    r = InStr(1, tag, " reg-", vbBinaryCompare)
    If r = 0 Then r = InStr(1, tag, """reg-", vbBinaryCompare)
    If r = 0 Then Exit Function
    i = r + 5
    Do While i <= Len(tag)
        ch = Mid$(tag, i, 1)
        If (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Then
            t = t & ch
            i = i + 1
        Else
            Exit Do
        End If
    Loop
    ReadTagReg = UCase$(t)
End Function

' ---------------------------------------------------------------- mileage
Private Function ReadMileage(ByVal html As String) As String
    Dim a As Long, v As Long, s As Long, e As Long, t As String, k As String, i As Long, ch As String
    ReadMileage = NOT_FOUND
    a = InStr(1, html, "statistic-mileage", vbBinaryCompare)
    If a = 0 Then Exit Function
    v = InStr(a, html, "class=""value__field"">", vbBinaryCompare)
    If v = 0 Then Exit Function
    s = v + Len("class=""value__field"">")
    e = InStr(s, html, "</span>", vbBinaryCompare)
    If e = 0 Then Exit Function
    t = CleanText(Mid$(html, s, e - s))
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If (ch >= "0" And ch <= "9") Or ch = "," Then k = k & ch
    Next i
    If Not HasDigit(k) Then Exit Function
    If Left$(k, 1) = "," Or Right$(k, 1) = "," Then Exit Function
    ReadMileage = k
End Function

' ---------------------------------------------------------------- helpers
Private Function HasDigit(ByVal s As String) As Boolean
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then HasDigit = True: Exit Function
    Next i
End Function

Private Function CollapseSpaces(ByVal s As String) As String
    Dim r As String
    r = Replace(s, vbCr, " ")
    r = Replace(r, vbLf, " ")
    r = Replace(r, vbTab, " ")
    Do While InStr(1, r, "  ", vbBinaryCompare) > 0
        r = Replace(r, "  ", " ")
    Loop
    CollapseSpaces = Trim$(r)
End Function

' 4.1 clean-up: decode the listed entities, drop tags still inside, whitespace
' runs to one space, trim.
Private Function CleanText(ByVal s As String) As String
    Dim r As String, a As Long, e As Long
    r = s
    Do
        a = InStr(1, r, "<", vbBinaryCompare)
        If a = 0 Then Exit Do
        e = InStr(a, r, ">", vbBinaryCompare)
        If e = 0 Then Exit Do
        r = Left$(r, a - 1) & Mid$(r, e + 1)
    Loop
    r = Replace(r, "&nbsp;", " ")
    r = Replace(r, "&pound;", ChrW(163))
    r = Replace(r, "&quot;", """")
    r = Replace(r, "&#39;", "'")
    r = Replace(r, "&#x27;", "'")
    r = Replace(r, "&lt;", "<")
    r = Replace(r, "&gt;", ">")
    r = Replace(r, "&amp;", "&")
    CleanText = CollapseSpaces(r)
End Function
