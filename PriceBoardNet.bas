Attribute VB_Name = "PriceBoardNet"
Option Explicit
' Price boards, stage 2: the ONLY module that goes to the internet (design 3, 4.1, D2, D5).
' FetchPage reads one address: it waits at least 1 second after the previous request
' (never faster), retries once after 5 seconds, and watches for Esc. Late-bound MSXML2
' (nothing to install). When the checks have switched the fake site on (PriceBoardNetFake)
' it answers from that instead and only counts the waits.

Private Const SITE As String = "https://www.shelbournemotors.com"
Public Const PAUSE_MS As Long = 1000
Public Const RETRY_WAIT_MS As Long = 5000

Private requestsMade As Long
Private lastStart As Double      ' Timer value when the previous request was started
Private useGzip As Boolean
Private stopFlag As Boolean
Private armed As Boolean

Public Function ListUrl(ByVal kind As String, ByVal page As Long) As String
    ListUrl = SITE & "/used-" & kind & "/?page=" & page
End Function

Public Function CarUrl(ByVal kind As String, ByVal num As String) As String
    CarUrl = SITE & "/used-" & kind & "/" & num & "-x/"
End Function

Public Sub NetStartRun()
    requestsMade = 0: stopFlag = False: useGzip = True
End Sub

Public Function StopRequested() As Boolean
    StopRequested = stopFlag
End Function

' Shows msg where you can see it: the status bar (bottom), the Excel window's title bar (top)
' and an hourglass pointer. "" puts everything back. DoEvents lets Excel redraw.
Public Sub ShowStatus(ByVal msg As String)
    Dim app As Object
    If FakeActive() Then Exit Sub
    On Error Resume Next
    Set app = Application
    If Len(msg) > 0 Then
        app.StatusBar = msg
        app.Caption = msg
        app.Cursor = 2            ' xlWait
    Else
        app.StatusBar = False
        app.Caption = Empty
        app.Cursor = -4143        ' xlDefault
    End If
    DoEvents
End Sub

' "Price boards [#####-----] 50%  " + msg: a drawn bar of 20 blocks for pct 0 to 100 (full and
' empty block characters; ASCII only in this file, so they come from ChrW).
Public Function BarText(ByVal pct As Long, ByVal msg As String) As String
    Dim n As Long, i As Long, b As String
    If pct < 0 Then pct = 0
    If pct > 100 Then pct = 100
    n = pct \ 5
    For i = 1 To 20
        b = b & IIf(i <= n, ChrW(9608), ChrW(9617))
    Next i
    BarText = "Price boards  " & b & "  " & pct & "%  " & msg
End Function

Private Sub ArmEsc()
    Dim app As Object
    If armed Then Exit Sub
    armed = True
    On Error Resume Next
    Set app = Application
    app.EnableCancelKey = 2   ' xlErrorHandler: Esc raises error 18 instead of breaking the macro
End Sub

' Waits ms milliseconds, letting Excel breathe. Esc during the wait sets the stop flag.
Private Sub WaitMs(ByVal ms As Long)
    Dim t As Double
    If FakeActive() Then FakeNotePause: Exit Sub
    t = Timer
    Do While Timer - t < ms / 1000# And Timer >= t
        On Error Resume Next
        DoEvents
        If Err.Number = 18 Then stopFlag = True: Err.Clear
        On Error GoTo 0
        If stopFlag Then Exit Sub
    Loop
End Sub

' Returns the page text. problem is "" (all good), "gone" (the site says not found) or a
' short message for any other failure (D5: after one retry).
Public Function FetchPage(ByVal url As String, ByRef problem As String) As String
    Dim attempt As Long, body As String, st As Long, req As Object
    problem = ""
    If stopFlag Then problem = "stopped": Exit Function
    ArmEsc
    If requestsMade > 0 Then
        ' Requests START at least PAUSE_MS apart (never more than one a second). The time the
        ' last request itself took counts towards the pause.
        If FakeActive() Then
            WaitMs PAUSE_MS
        ElseIf Timer < lastStart Then
            WaitMs PAUSE_MS
        ElseIf (Timer - lastStart) * 1000# < PAUSE_MS Then
            WaitMs CLng(PAUSE_MS - (Timer - lastStart) * 1000#)
        End If
    End If
    If stopFlag Then problem = "stopped": Exit Function
    For attempt = 1 To 2
        requestsMade = requestsMade + 1
        lastStart = Timer
        If FakeActive() Then
            body = FakeFetch(url, problem)
        Else
            problem = ""
            On Error Resume Next
            Set req = CreateObject("MSXML2.XMLHTTP.6.0")
            If req Is Nothing Then Set req = CreateObject("MSXML2.XMLHTTP")
            req.Open "GET", url, False
            req.setRequestHeader "User-Agent", "TrimmerPriceBoards (Excel add-in)"
            If useGzip Then req.setRequestHeader "Accept-Encoding", "gzip, deflate"
            req.send
            If Err.Number <> 0 Then
                problem = "network: " & Err.Description: Err.Clear
            Else
                st = req.Status
                If st = 200 Then
                    body = req.responseText
                    ' Compressed pages are about 8 times smaller. If Excel hands the page back
                    ' still compressed (no "<" near the start), stop asking for compression and
                    ' read this page again plainly.
                    If useGzip And InStr(1, Left$(body, 300), "<", vbBinaryCompare) = 0 Then
                        useGzip = False
                        req.Open "GET", url, False
                        req.setRequestHeader "User-Agent", "TrimmerPriceBoards (Excel add-in)"
                        req.send
                        body = req.responseText
                    End If
                ElseIf st = 404 Or st = 410 Then
                    problem = "gone"
                Else
                    problem = "HTTP " & st
                End If
            End If
            On Error GoTo 0
        End If
        If problem = "" Or problem = "gone" Then Exit For
        If attempt = 1 Then WaitMs RETRY_WAIT_MS
        If stopFlag Then problem = "stopped": Exit Function
    Next attempt
    If problem = "" Or problem = "gone" Then FetchPage = body Else FetchPage = ""
End Function
