Attribute VB_Name = "PriceBoardFinder"
Option Explicit
' Price boards, stage 2, step a: the pure text helpers of the reg finder (design 4.2,
' 4.3, 4.4). No internet, no files, no Excel here: PriceBoardNet (fetch) and
' PriceBoardCache (file) come in step b. ASCII only.

' A reg: letters and digits only, upper case. "fsz 7417" and "FSZ7417" are the same.
Public Function NormaliseReg(ByVal s As String) As String
    Dim i As Long, c As String, out As String
    For i = 1 To Len(s)
        c = UCase$(Mid$(s, i, 1))
        If (c >= "A" And c <= "Z") Or (c >= "0" And c <= "9") Then out = out & c
    Next i
    NormaliseReg = out
End Function

' Finds every car address in the text of a list page (design 4.2): "used-cars" or
' "used-vans", a slash (plain, or written \/ inside the page's JSON), exactly 8 digits,
' then a hyphen. items() gets "cars|21844695" style entries, de-duplicated, in page
' order (1-based). Returns how many. Nothing else in the page is read.
Public Function ParseListPage(ByVal html As String, ByRef items() As String) As Long
    Dim n As Long, p As Long, q As Long, kind As String, num As String, item As String
    Dim j As Long, dup As Boolean, k As Long
    ReDim items(1 To 64)
    p = InStr(1, html, "used-", vbBinaryCompare)
    Do While p > 0
        kind = Mid$(html, p + 5, 4)
        If kind = "cars" Or kind = "vans" Then
            q = p + 9
            If Mid$(html, q, 2) = "\/" Then
                q = q + 2
            ElseIf Mid$(html, q, 1) = "/" Then
                q = q + 1
            Else
                q = 0
            End If
            If q > 0 Then
                num = Mid$(html, q, 8)
                If Len(num) = 8 And IsDigits(num) And Mid$(html, q + 8, 1) = "-" Then
                    item = kind & "|" & num
                    dup = False
                    For j = 1 To n
                        If items(j) = item Then dup = True: Exit For
                    Next j
                    If Not dup Then
                        n = n + 1
                        If n > UBound(items) Then GrowStrings items, n + 63
                        items(n) = item
                    End If
                End If
            End If
        End If
        p = InStr(p + 5, html, "used-", vbBinaryCompare)
    Loop
    ParseListPage = n
End Function

' Bigger copy of a 1-based string array (ReDim Preserve is avoided: LibreOffice
' re-bases the array when it is passed ByRef, which broke the list checks).
Private Sub GrowStrings(ByRef a() As String, ByVal newMax As Long)
    Dim b() As String, i As Long
    ReDim b(1 To newMax)
    For i = 1 To UBound(a)
        b(i) = a(i)
    Next i
    ReDim a(1 To newMax)
    For i = 1 To UBound(b)
        a(i) = b(i)
    Next i
End Sub

Private Function IsDigits(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next i
    IsDigits = True
End Function

' The reg of a car page, from its <body class="..."> token reg-XXXX only (design 4.3).
' "" when there is no such token, or two different ones: never guessed.
Public Function RegFromCarPage(ByVal html As String) As String
    Dim p As Long, e As Long, c As Long, d As Long, cls As String
    Dim t() As String, i As Long, reg As String, one As String
    p = InStr(1, html, "<body", vbTextCompare)
    If p = 0 Then Exit Function
    e = InStr(p, html, ">", vbBinaryCompare)
    If e = 0 Then Exit Function
    c = InStr(p, html, "class=""", vbTextCompare)
    If c = 0 Or c > e Then Exit Function
    c = c + 7
    d = InStr(c, html, """", vbBinaryCompare)
    If d = 0 Or d > e Then Exit Function
    cls = Mid$(html, c, d - c)
    t = Split(cls, " ")
    For i = 0 To UBound(t)
        If LCase$(Left$(t(i), 4)) = "reg-" And Len(t(i)) > 4 Then
            one = NormaliseReg(Mid$(t(i), 5))
            If Len(one) > 0 Then
                If Len(reg) > 0 And reg <> one Then Exit Function
                reg = one
            End If
        End If
    Next i
    RegFromCarPage = reg
End Function

' Cache file text (design 4.4): a header line, then one line per car,
' <web number> TAB <reg> TAB <kind>, LF between lines. Parallel 1-based arrays.
Public Function CacheFormat(ByRef nums() As String, ByRef regs() As String, _
        ByRef kinds() As String, ByVal n As Long) As String
    Dim i As Long, s As String
    s = "# TrimmerPriceBoards regcache v1"
    For i = 1 To n
        s = s & vbLf & nums(i) & vbTab & regs(i) & vbTab & kinds(i)
    Next i
    CacheFormat = s & vbLf
End Function

' Reads cache text; lines it cannot read are skipped; an empty text is an empty cache.
Public Function CacheParse(ByVal text As String, ByRef nums() As String, _
        ByRef regs() As String, ByRef kinds() As String) As Long
    Dim lines() As String, f() As String, i As Long, n As Long
    text = Replace(text, vbCr, "")
    lines = Split(text, vbLf)
    ReDim nums(1 To UBound(lines) + 2): ReDim regs(1 To UBound(lines) + 2): ReDim kinds(1 To UBound(lines) + 2)
    For i = 0 To UBound(lines)
        f = Split(lines(i), vbTab)
        If UBound(f) = 2 Then
            If Len(f(0)) = 8 And IsDigits(f(0)) And NormaliseReg(f(1)) = f(1) And Len(f(1)) > 0 _
               And (f(2) = "cars" Or f(2) = "vans") Then
                n = n + 1
                nums(n) = f(0): regs(n) = f(1): kinds(n) = f(2)
            End If
        End If
    Next i
    CacheParse = n
End Function

' ---------------------------------------------------------------------------
' Step b: the lookup (design 4.1). asked() holds nAsked regs as typed (1-based).
' Outputs, one per asked reg, same order: status() is "found", "not found" or "not looked up";
' kindOut()/numOut() the car's address parts; htmlOut() the page text fetched in THIS run
' (always fresh, D3). problem is "" or a sentence about a stop or a failure. Returns how
' many were found. cachePath "" means no cache file.
Public Function FindCarPages(ByRef asked() As String, ByVal nAsked As Long, ByVal cachePath As String, _
        ByRef status() As String, ByRef kindOut() As String, ByRef numOut() As String, _
        ByRef htmlOut() As String, ByRef problem As String) As Long
    Dim ar() As String, done() As Boolean, i As Long, j As Long, k As Long
    Dim cn() As String, cr() As String, ck() As String, nc As Long
    Dim ln() As String, lk() As String, nl As Long
    Dim html As String, prob As String, reg As String, aborted As Boolean, abortWhy As String
    Dim items() As String, cnt As Long, page As Long, kinds(1 To 2) As String, kk As Long
    Dim best As Long, found As Long, unresolved As Long, sinceSave As Long, scanned As Long
    Dim totalUnknown As Long, t0 As Double, unknown() As String, nu As Long, listOk As Boolean, dupe As Boolean, t As String
    problem = ""
    ReDim ar(1 To nAsked + 1): ReDim done(1 To nAsked + 1)
    ReDim status(1 To nAsked + 1): ReDim kindOut(1 To nAsked + 1): ReDim numOut(1 To nAsked + 1): ReDim htmlOut(1 To nAsked + 1)
    For i = 1 To nAsked
        ar(i) = NormaliseReg(asked(i))
        status(i) = "not looked up"
    Next i
    If nAsked = 0 Then Exit Function
    NetStartRun
    nc = CacheParse(LoadCacheText(cachePath), cn, cr, ck)
    ' 2. cached addresses: open each page fresh and check its reg
    For i = 1 To nAsked
        If Len(ar(i)) = 0 Then
            status(i) = "not found": done(i) = True
        ElseIf Not done(i) Then
            best = 0
            For j = 1 To nc
                If cr(j) = ar(i) Then
                    If best = 0 Then
                        best = j
                    ElseIf cn(j) > cn(best) Then
                        best = j
                    End If
                End If
            Next j
            If best > 0 Then
                ShowStatus BarText(0, "checking " & ar(i) & " (Esc stops)")
                html = FetchPage(CarUrl(ck(best), cn(best)), prob)
                If prob = "" And RegFromCarPage(html) = ar(i) Then
                    status(i) = "found": kindOut(i) = ck(best): numOut(i) = cn(best): htmlOut(i) = html
                    done(i) = True
                ElseIf prob = "" Or prob = "gone" Then
                    cn(best) = "": cr(best) = "": ck(best) = ""    ' stale: drop, the scan will look
                Else
                    aborted = True: abortWhy = prob: Exit For
                End If
            End If
        End If
    Next i
    ' (a reg asked twice shares the first one's answer at the end)
    For i = 1 To nAsked
        If Not done(i) Then unresolved = unresolved + 1
    Next i
    ' 3. the list pages, only when a reg is still unresolved
    If unresolved > 0 And Not aborted Then
        ReDim ln(1 To 64): ReDim lk(1 To 64)
        kinds(1) = "cars": kinds(2) = "vans"
        For kk = 1 To 2
            For page = 1 To 60
                ShowStatus BarText(Int(8 * IIf(((kk - 1) * 30 + page) > 40, 40, ((kk - 1) * 30 + page)) / 40), "step 1 of 2, reading the " & kinds(kk) & " list, page " & page & " (Esc stops)")
                html = FetchPage(ListUrl(kinds(kk), page), prob)
                If prob <> "" Then aborted = True: abortWhy = prob: Exit For
                cnt = ParseListPage(html, items)
                If cnt = 0 Then Exit For
                For j = 1 To cnt
                    dupe = False
                    For k = 1 To nl
                        If ln(k) = Mid$(items(j), 6) Then dupe = True: Exit For
                    Next k
                    If Not dupe Then
                        nl = nl + 1
                        If nl > UBound(ln) Then GrowStrings ln, nl + 63: GrowStrings lk, nl + 63
                        ln(nl) = Mid$(items(j), 6): lk(nl) = Left$(items(j), 4)
                    End If
                Next j
            Next page
            If aborted Then Exit For
        Next kk
        If Not aborted And nl = 0 Then
            aborted = True: abortWhy = "the site returned no cars: check the website"
        End If
    End If
    ' 4/5. prune, then open unknown cars newest first
    If unresolved > 0 And Not aborted Then
        ReDim unknown(1 To nl + 1)
        For k = 1 To nl
            unknown(k) = ln(k) & "|" & lk(k)
        Next k
        SortDescending unknown, nl
        For k = 1 To nl
            ln(k) = Left$(unknown(k), 8): lk(k) = Mid$(unknown(k), 10)
        Next k
        For j = 1 To nc
            If Len(cn(j)) > 0 Then
                dupe = False
                For k = 1 To nl
                    If ln(k) = cn(j) Then dupe = True: Exit For
                Next k
                If Not dupe Then cn(j) = "": cr(j) = "": ck(j) = ""
            End If
        Next j
        For k = 1 To nl
            dupe = False
            For j = 1 To nc
                If cn(j) = ln(k) Then dupe = True: Exit For
            Next j
            If Not dupe Then totalUnknown = totalUnknown + 1
        Next k
        t0 = Timer
        For k = 1 To nl
            If unresolved = 0 Then Exit For
            dupe = False
            For j = 1 To nc
                If cn(j) = ln(k) Then dupe = True: Exit For
            Next j
            If Not dupe Then
                ShowStatus ProgressText(scanned + 1, totalUnknown, t0)
                html = FetchPage(CarUrl(lk(k), ln(k)), prob)
                If prob = "gone" Then
                    ' sold between the list and now: skip
                ElseIf prob <> "" Then
                    aborted = True: abortWhy = prob: Exit For
                Else
                    scanned = scanned + 1
                    reg = RegFromCarPage(html)
                    If Len(reg) > 0 Then
                        nc = nc + 1
                        If nc > UBound(cn) Then GrowStrings cn, nc + 63: GrowStrings cr, nc + 63: GrowStrings ck, nc + 63
                        cn(nc) = ln(k): cr(nc) = reg: ck(nc) = lk(k)
                        For i = 1 To nAsked
                            If Not done(i) And ar(i) = reg Then
                                status(i) = "found": kindOut(i) = lk(k): numOut(i) = ln(k): htmlOut(i) = html
                                done(i) = True: unresolved = unresolved - 1
                            End If
                        Next i
                    End If
                    sinceSave = sinceSave + 1
                    If sinceSave >= 20 Then SaveCacheText cachePath, CompactCache(cn, cr, ck, nc): sinceSave = 0
                End If
            End If
        Next k
    End If
    ' 6. what is left
    For i = 1 To nAsked
        If Not done(i) Then
            If aborted Then status(i) = "not looked up" Else status(i) = "not found"
        End If
    Next i
    For i = 1 To nAsked
        For j = 1 To i - 1
            If ar(j) = ar(i) And Len(ar(i)) > 0 Then
                status(i) = status(j): kindOut(i) = kindOut(j): numOut(i) = numOut(j): htmlOut(i) = htmlOut(j)
                Exit For
            End If
        Next j
        If status(i) = "found" Then FindCarPages = FindCarPages + 1
    Next i
    If nc > 0 Or Len(LoadCacheText(cachePath)) > 0 Then SaveCacheText cachePath, CompactCache(cn, cr, ck, nc)
    If aborted Then
        If StopRequested() Then abortWhy = "stopped with Esc"
        problem = "Lookup stopped: " & abortWhy & "."
    End If
    ShowStatus ""
End Function

' "Price boards: step 2 of 2, car 12 of 447 (3%), about 12 min left (Esc stops)". The car
' count is at most the cars not in the cache; the run stops earlier when every reg is found.
Private Function ProgressText(ByVal n As Long, ByVal total As Long, ByVal t0 As Double) As String
    Dim el As Double, remain As Double, s As String, pct As Long
    el = Timer - t0
    If el < 0 Then el = el + 86400
    s = "step 2 of 2, car " & n & " of up to " & total
    pct = 8
    If total > 0 Then pct = 8 + Int(92 * (n - 1) / total)
    If n > 3 Then
        remain = el / (n - 1) * (total - n + 1)
        s = s & ", about " & (Int(remain / 60) + 1) & " min left at most"
    End If
    ProgressText = BarText(pct, s & " (Esc stops)")
End Function

' Cache text without the entries that were blanked out, newest first.
Private Function CompactCache(ByRef cn() As String, ByRef cr() As String, ByRef ck() As String, ByVal n As Long) As String
    Dim a() As String, i As Long, m As Long, s As String
    ReDim a(1 To n + 1)
    For i = 1 To n
        If Len(cn(i)) > 0 Then m = m + 1: a(m) = cn(i) & vbTab & cr(i) & vbTab & ck(i)
    Next i
    SortDescending a, m
    s = "# TrimmerPriceBoards regcache v1"
    For i = 1 To m
        s = s & vbLf & a(i)
    Next i
    CompactCache = s & vbLf
End Function

' Sorts the first n entries of a() from the highest to the lowest (they start with an
' 8-digit number). Simple insertion sort: about 450 items.
Private Sub SortDescending(ByRef a() As String, ByVal n As Long)
    Dim i As Long, j As Long, t As String
    For i = 2 To n
        t = a(i)
        j = i - 1
        Do While j >= 1
            If a(j) >= t Then Exit Do
            a(j + 1) = a(j)
            j = j - 1
        Loop
        a(j + 1) = t
    Next i
End Sub

' ---------------------------------------------------------------------------
' The price check (Ctrl+Shift+P): prices are read from the LIST pages, read fresh on every run.
' Each list page holds, for its cars, "price":"<pound>7,995.00 [+ VAT]","url":".../used-cars/<8 digits>-...".
' ---------------------------------------------------------------------------

' Finds every car's price and address in the text of a list page. Entries (1-based, in page
' order, de-duplicated by number): kinds() "cars"/"vans", nums() 8 digits, prices() like
' pound-sign + "7,995" (".00" dropped), vats() "+ VAT" or "". Returns how many.
Public Function ParseListOffers(ByVal html As String, ByRef kinds() As String, ByRef nums() As String, _
        ByRef prices() As String, ByRef vats() As String, ByRef miles() As String) As Long
    Dim n As Long, p As Long, q As Long, e As Long, mp As Long, np As Long, raw As String, u As Long, kind As String, num As String
    Dim j As Long, dup As Boolean, vat As String, tail As String
    ReDim kinds(1 To 64): ReDim nums(1 To 64): ReDim prices(1 To 64): ReDim vats(1 To 64): ReDim miles(1 To 64)
    p = InStr(1, html, """price"":""", vbBinaryCompare)
    Do While p > 0
        q = p + 9
        e = InStr(q, html, """", vbBinaryCompare)
        If e = 0 Then Exit Do
        raw = Mid$(html, q, e - q)
        If Mid$(html, e, 9) = """,""url"":""" Then
            u = e + 9
            q = InStr(u, html, "used-", vbBinaryCompare)
            If q > 0 And q < u + 120 Then
                kind = Mid$(html, q + 5, 4)
                tail = Mid$(html, q + 9, 11)
                If Left$(tail, 2) = "\/" Then tail = Mid$(tail, 3) Else tail = Mid$(tail, 2)
                num = Left$(tail, 8)
                If (kind = "cars" Or kind = "vans") And Len(num) = 8 And IsDigits(num) And Mid$(tail, 9, 1) = "-" Then
                    dup = False
                    For j = 1 To n
                        If nums(j) = num Then dup = True: Exit For
                    Next j
                    If Not dup Then
                        n = n + 1
                        If n > UBound(nums) Then GrowStrings kinds, n + 63: GrowStrings nums, n + 63: GrowStrings prices, n + 63: GrowStrings vats, n + 63: GrowStrings miles, n + 63
                        kinds(n) = kind: nums(n) = num
                        raw = Replace(raw, "\u00a3", ChrW(163))
                        vat = ""
                        If InStr(1, raw, "+ VAT", vbBinaryCompare) > 0 Then vat = "+ VAT": raw = Trim$(Replace(raw, "+ VAT", ""))
                        If Right$(raw, 3) = ".00" Then raw = Left$(raw, Len(raw) - 3)
                        prices(n) = raw: vats(n) = vat
                        ' the car's mileage, written after its address and before the next car's price
                        miles(n) = ""
                        mp = InStr(u, html, """mileageFromOdometer"":""", vbBinaryCompare)
                        np = InStr(u, html, """price"":""", vbBinaryCompare)
                        If mp > 0 And (np = 0 Or mp < np) Then
                            mp = mp + 23
                            q = InStr(mp, html, """", vbBinaryCompare)
                            If q > mp And q - mp < 10 Then miles(n) = DigitsOnly(Mid$(html, mp, q - mp))
                        End If
                    End If
                End If
            End If
        End If
        p = InStr(e, html, """price"":""", vbBinaryCompare)
    Loop
    ParseListOffers = n
End Function

Public Function DigitsOnly(ByVal s As String) As String
    Dim i As Long, ch As String, o As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then o = o & ch
    Next i
    DigitsOnly = o
End Function

' Like FindCarPages, but for the price check. Reads every list page fresh (cars, then vans), so
' every price is from this run. The remembered reg -> web number links are used to match regs;
' a car in the list that is not remembered yet has its own page opened (newest first, only until
' every asked reg is placed) and is then remembered. status() is "found", "not found" or "not looked up";
' kindOut()/numOut()/priceOut()/vatOut() are the car's address and its list price/VAT note.
Public Function FindListPrices(ByRef asked() As String, ByVal nAsked As Long, ByRef askedMiles() As String, ByVal cachePath As String, _
        ByRef status() As String, ByRef kindOut() As String, ByRef numOut() As String, _
        ByRef priceOut() As String, ByRef vatOut() As String, ByRef problem As String) As Long
    Dim ar() As String, done() As Boolean, i As Long, j As Long, k As Long, m As Long
    Dim cn() As String, cr() As String, ck() As String, nc As Long
    Dim ln() As String, lk() As String, lp() As String, lv() As String, lm() As String, nl As Long
    Dim ik() As String, inn() As String, ip() As String, iv() As String, im() As String, cnt As Long
    Dim html As String, prob As String, reg As String, aborted As Boolean, abortWhy As String
    Dim kinds(1 To 2) As String, kk As Long, page As Long, best As Long, unresolved As Long
    Dim sinceSave As Long, scanned As Long, totalUnknown As Long, t0 As Double, dupe As Boolean, unk() As String
    problem = ""
    ReDim ar(1 To nAsked + 1): ReDim done(1 To nAsked + 1)
    ReDim status(1 To nAsked + 1): ReDim kindOut(1 To nAsked + 1): ReDim numOut(1 To nAsked + 1)
    ReDim priceOut(1 To nAsked + 1): ReDim vatOut(1 To nAsked + 1)
    For i = 1 To nAsked
        ar(i) = NormaliseReg(asked(i))
        status(i) = "not looked up"
    Next i
    If nAsked = 0 Then Exit Function
    NetStartRun
    nc = CacheParse(LoadCacheText(cachePath), cn, cr, ck)
    ' 1. the list pages, fresh
    ReDim ln(1 To 64): ReDim lk(1 To 64): ReDim lp(1 To 64): ReDim lv(1 To 64): ReDim lm(1 To 64)
    kinds(1) = "cars": kinds(2) = "vans"
    For kk = 1 To 2
        For page = 1 To 60
            ShowStatus BarText(Int(40 * ((kk - 1) * 30 + page) / 90), "reading the " & kinds(kk) & " list, page " & page & " (Esc stops)")
            html = FetchPage(ListUrl(kinds(kk), page), prob)
            If prob <> "" Then aborted = True: abortWhy = prob: Exit For
            cnt = ParseListOffers(html, ik, inn, ip, iv, im)
            If cnt = 0 Then Exit For
            For j = 1 To cnt
                dupe = False
                For k = 1 To nl
                    If ln(k) = inn(j) Then dupe = True: Exit For
                Next k
                If Not dupe Then
                    nl = nl + 1
                    If nl > UBound(ln) Then GrowStrings ln, nl + 63: GrowStrings lk, nl + 63: GrowStrings lp, nl + 63: GrowStrings lv, nl + 63: GrowStrings lm, nl + 63
                    ln(nl) = inn(j): lk(nl) = ik(j): lp(nl) = ip(j): lv(nl) = iv(j): lm(nl) = im(j)
                End If
            Next j
        Next page
        If aborted Then Exit For
    Next kk
    If Not aborted And nl = 0 Then aborted = True: abortWhy = "the site returned no cars: check the website"
    If Not aborted Then
        ' 2. forget remembered cars that are no longer listed
        For j = 1 To nc
            If Len(cn(j)) > 0 Then
                dupe = False
                For k = 1 To nl
                    If ln(k) = cn(j) Then dupe = True: Exit For
                Next k
                If Not dupe Then cn(j) = "": cr(j) = "": ck(j) = ""
            End If
        Next j
        ' 3. match the asked regs through the remembered links
        For i = 1 To nAsked
            If aborted Then Exit For
            If Len(ar(i)) = 0 Then
                status(i) = "not found": done(i) = True
            Else
                best = 0
                For j = 1 To nc
                    If cr(j) = ar(i) And Len(cn(j)) > 0 Then
                        If best = 0 Then best = j Else If cn(j) > cn(best) Then best = j
                    End If
                Next j
                If best > 0 Then
                    ' Guard: a remembered link is only trusted when the car's mileage on the list matches
                    ' the sheet's. If it does not (or either is missing), the car's own page is opened and
                    ' its reg checked. A wrong link is forgotten and the car is looked for again below.
                    If Len(askedMiles(i)) > 0 And ListMiles(cn(best), ln, lm, nl) = askedMiles(i) Then
                        SetListHit i, cn(best), ln, lk, lp, lv, nl, status, kindOut, numOut, priceOut, vatOut: done(i) = True
                    Else
                        ShowStatus BarText(45, "checking " & ar(i) & " (Esc stops)")
                        html = FetchPage(CarUrl(ListKind(cn(best), ln, lk, nl), cn(best)), prob)
                        If prob = "" And RegFromCarPage(html) = ar(i) Then
                            SetListHit i, cn(best), ln, lk, lp, lv, nl, status, kindOut, numOut, priceOut, vatOut: done(i) = True
                        ElseIf prob = "" Or prob = "gone" Then
                            cn(best) = "": cr(best) = "": ck(best) = ""
                        Else
                            aborted = True: abortWhy = prob
                        End If
                    End If
                End If
            End If
            If Not done(i) Then unresolved = unresolved + 1
        Next i
        ' 4. listed cars not remembered yet: open their pages, newest first, until every reg is placed
        If unresolved > 0 And Not aborted Then
            ReDim unk(1 To nl + 1)
            For k = 1 To nl
                unk(k) = ln(k) & "|" & lk(k)
            Next k
            SortDescending unk, nl
            For k = 1 To nl
                dupe = False
                For j = 1 To nc
                    If cn(j) = Left$(unk(k), 8) Then dupe = True: Exit For
                Next j
                If Not dupe Then totalUnknown = totalUnknown + 1
            Next k
            t0 = Timer
            For k = 1 To nl
                If unresolved = 0 Then Exit For
                dupe = False
                For j = 1 To nc
                    If cn(j) = Left$(unk(k), 8) Then dupe = True: Exit For
                Next j
                If Not dupe Then
                    ShowStatus ProgressText(scanned + 1, totalUnknown, t0)
                    html = FetchPage(CarUrl(Mid$(unk(k), 10), Left$(unk(k), 8)), prob)
                    If prob = "gone" Then
                        ' sold since the list was read: skip
                    ElseIf prob <> "" Then
                        aborted = True: abortWhy = prob: Exit For
                    Else
                        scanned = scanned + 1
                        reg = RegFromCarPage(html)
                        If Len(reg) > 0 Then
                            nc = nc + 1
                            If nc > UBound(cn) Then GrowStrings cn, nc + 63: GrowStrings cr, nc + 63: GrowStrings ck, nc + 63
                            cn(nc) = Left$(unk(k), 8): cr(nc) = reg: ck(nc) = Mid$(unk(k), 10)
                            For i = 1 To nAsked
                                If Not done(i) And ar(i) = reg Then
                                    SetListHit i, cn(nc), ln, lk, lp, lv, nl, status, kindOut, numOut, priceOut, vatOut
                                    done(i) = True: unresolved = unresolved - 1
                                End If
                            Next i
                        End If
                        sinceSave = sinceSave + 1
                        If sinceSave >= 20 Then SaveCacheText cachePath, CompactCache(cn, cr, ck, nc): sinceSave = 0
                    End If
                End If
            Next k
        End If
    End If
    ' 5. what is left
    For i = 1 To nAsked
        If Not done(i) Then
            If aborted Then status(i) = "not looked up" Else status(i) = "not found"
        End If
    Next i
    For i = 1 To nAsked
        For j = 1 To i - 1
            If ar(j) = ar(i) And Len(ar(i)) > 0 Then
                status(i) = status(j): kindOut(i) = kindOut(j): numOut(i) = numOut(j): priceOut(i) = priceOut(j): vatOut(i) = vatOut(j)
                Exit For
            End If
        Next j
        If status(i) = "found" Then FindListPrices = FindListPrices + 1
    Next i
    If nc > 0 Or Len(LoadCacheText(cachePath)) > 0 Then SaveCacheText cachePath, CompactCache(cn, cr, ck, nc)
    If aborted Then
        If StopRequested() Then abortWhy = "stopped with Esc"
        problem = "Lookup stopped: " & abortWhy & "."
    End If
    ShowStatus ""
End Function

Private Sub SetListHit(ByVal i As Long, ByVal num As String, ByRef ln() As String, ByRef lk() As String, _
        ByRef lp() As String, ByRef lv() As String, ByVal nl As Long, ByRef status() As String, _
        ByRef kindOut() As String, ByRef numOut() As String, ByRef priceOut() As String, ByRef vatOut() As String)
    Dim k As Long
    For k = 1 To nl
        If ln(k) = num Then
            status(i) = "found": kindOut(i) = lk(k): numOut(i) = ln(k): priceOut(i) = lp(k): vatOut(i) = lv(k)
            Exit For
        End If
    Next k
End Sub

Private Function ListMiles(ByVal num As String, ByRef ln() As String, ByRef lm() As String, ByVal nl As Long) As String
    Dim k As Long
    For k = 1 To nl
        If ln(k) = num Then ListMiles = lm(k): Exit Function
    Next k
End Function

Private Function ListKind(ByVal num As String, ByRef ln() As String, ByRef lk() As String, ByVal nl As Long) As String
    Dim k As Long
    For k = 1 To nl
        If ln(k) = num Then ListKind = lk(k): Exit Function
    Next k
End Function
