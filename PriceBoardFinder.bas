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
