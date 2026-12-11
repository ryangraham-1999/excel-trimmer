Attribute VB_Name = "PriceBoardNetFake"
Option Explicit
' Price boards, stage 2: a pretend website for the checks (design 3, 6). Switched on only by
' the checks; on a work PC FakeActive() is always False, so PriceBoardNet goes to the real
' site. The cars are made up by the caller as text lines "kind|number|reg|price"; the fake
' serves them as list pages (4 cars a page, the real site gives 24) and car pages.

Private fakeOn As Boolean
Private fakeCars As String
Private failPart As String
Private reqLog As String
Private pauseCount As Long

Public Sub FakeStart(ByVal carLines As String)
    fakeOn = True: fakeCars = carLines: failPart = "": reqLog = "": pauseCount = 0
End Sub

Public Sub FakeStop()
    fakeOn = False: fakeCars = "": failPart = "": reqLog = "": pauseCount = 0
End Sub

Public Function FakeActive() As Boolean
    FakeActive = fakeOn
End Function

' Every request whose address contains this text fails (a network failure).
Public Sub FakeFailOn(ByVal urlPart As String)
    failPart = urlPart
End Sub

Public Sub FakeSetCars(ByVal carLines As String)
    fakeCars = carLines
End Sub

Public Sub FakeNotePause()
    pauseCount = pauseCount + 1
End Sub

Public Function FakePauses() As Long
    FakePauses = pauseCount
End Function

Public Function FakeRequestCount(ByVal part As String) As Long
    Dim l() As String, i As Long, n As Long
    If Len(reqLog) = 0 Then Exit Function
    l = Split(reqLog, vbLf)
    For i = 0 To UBound(l)
        If InStr(1, l(i), part, vbBinaryCompare) > 0 Then n = n + 1
    Next i
    FakeRequestCount = n
End Function

Public Sub FakeClearLog()
    reqLog = "": pauseCount = 0
End Sub

' problem is "" for a page, "gone" for a missing page, or a network message.
Public Function FakeFetch(ByVal url As String, ByRef problem As String) As String
    Dim lines() As String, f() As String, i As Long, kind As String, p As Long, q As Long
    Dim page As Long, k As Long, s As String, num As String, mi As String
    reqLog = reqLog & IIf(Len(reqLog) > 0, vbLf, "") & url
    problem = ""
    If Len(failPart) > 0 Then
        If InStr(1, url, failPart, vbBinaryCompare) > 0 Then problem = "network down": Exit Function
    End If
    lines = Split(fakeCars, vbLf)
    p = InStr(1, url, "?page=", vbBinaryCompare)
    If p > 0 Then
        kind = IIf(InStr(1, url, "/used-vans/", vbBinaryCompare) > 0, "vans", "cars")
        page = CLng(Mid$(url, p + 6))
        k = 0
        s = "<html>"
        For i = 0 To UBound(lines)
            f = Split(lines(i), "|")
            If UBound(f) >= 3 Then
                If f(0) = kind Then
                    k = k + 1
                    mi = "": If UBound(f) >= 4 Then mi = f(4)
                    If k > (page - 1) * 4 And k <= page * 4 Then
                        s = s & "{""price"":""\u00a3" & f(3) & ".00"",""url"":""https:\/\/www.example.test\/used-" & kind & "\/" & f(1) & "-fake-car"",""mileageFromOdometer"":""" & mi & """}" & vbLf
                    End If
                End If
            End If
        Next i
        FakeFetch = s & "</html>"
        Exit Function
    End If
    p = InStr(1, url, "/used-", vbBinaryCompare)
    kind = Mid$(url, p + 6, 4)
    num = Mid$(url, p + 11, 8)
    For i = 0 To UBound(lines)
        f = Split(lines(i), "|")
        If UBound(f) >= 3 Then
            If f(0) = kind And f(1) = num Then
                FakeFetch = "<html><body class=""q reg-" & f(2) & " template-id-1""><div>price=" & f(3) & "</div></body></html>"
                Exit Function
            End If
        End If
    Next i
    problem = "gone"
End Function
