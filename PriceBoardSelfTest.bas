Attribute VB_Name = "PriceBoardSelfTest"
Option Explicit
' Price boards, stage 1, step b: the board self-test (key Ctrl+Shift+B, design 6 and D4).
' Builds 3 boards from the EXPECTED readings of the first 3 fixtures (not from the
' reader), then reads the Word document back and compares: section count, page count,
' orientation, and for every paragraph its text, bold, font, size, colour and
' alignment. Expected TEXTS come from the fixtures; sizes and colours from the table
' in PriceBoardLayout. Needs Word, so it runs on the work PC only. After a pass the
' 3-board file is left open and unsaved so one test board can be printed (D6).
' No module-level variables (the LibreOffice dry compile joins modules together).

Private Function SelfKey(ByVal expected As String, ByVal k As String) As String
    Dim ls() As String, i As Long
    ls = Split(expected, vbLf)
    For i = 0 To UBound(ls)
        If Left$(ls(i), Len(k) + 1) = k & "=" Then
            SelfKey = Mid$(ls(i), Len(k) + 2)
            Exit Function
        End If
    Next i
End Function

Private Sub SelfCheck(ByRef nRun As Long, ByRef nFail As Long, ByRef failLines As String, _
        ByVal what As String, ByVal got As String, ByVal want As String)
    nRun = nRun + 1
    If got <> want Then
        nFail = nFail + 1
        If nFail <= 5 Then failLines = failLines & vbLf & "FAIL " & what & ": got [" & got & "] want [" & want & "]"
    End If
End Sub

Private Function PlainText(ByVal s As String) As String
    ' paragraph text without its paragraph mark or section break (Chr(13), Chr(12))
    s = Replace(s, Chr(13), "")
    s = Replace(s, Chr(12), "")
    PlainText = s
End Function

' includeCanary: builds the price in BLUE; the colour checks must then fail, and the
' canary document is closed afterwards (the only time this code closes a document).
Public Function BoardSelfTestResult(ByVal includeCanary As Boolean) As String
    Dim nRun As Long, nFail As Long, failLines As String
    Dim cars() As CarReading, n As Long, i As Long, k As Long
    Dim ex As String, problem As String, doc As Object, sec As Object, para As Object
    Dim want(1 To 3) As String, wantSize As Double, wantColour As Long, nm As String
    Dim sz As Double

    n = 3
    If RealFixtureCount() < n Then n = RealFixtureCount()
    ReDim cars(1 To n)
    For i = 1 To n
        ex = FixtureExpected(i - 1)
        cars(i).Price = SelfKey(ex, "price")
        cars(i).VatNote = SelfKey(ex, "vatnote")
        cars(i).Name = SelfKey(ex, "name")
        cars(i).Year = SelfKey(ex, "year")
        cars(i).Reg = SelfKey(ex, "reg")
        cars(i).Mileage = SelfKey(ex, "mileage")
    Next i

    If includeCanary Then
        Set doc = BuildBoardDocument(cars, n, problem, RGB(0, 0, 255))
    Else
        Set doc = MakeBoardDocument(cars, n, problem)
    End If
    If doc Is Nothing Then
        BoardSelfTestResult = "BOARDS FAIL 1 of 1" & vbLf & "FAIL " & problem
        Exit Function
    End If

    doc.Repaginate
    SelfCheck nRun, nFail, failLines, "section count", CStr(doc.Sections.Count), CStr(n)
    SelfCheck nRun, nFail, failLines, "page count", CStr(doc.ComputeStatistics(2)), CStr(n)
    SelfCheck nRun, nFail, failLines, "fit problems", problem, ""
    For i = 1 To doc.Sections.Count
        If i > n Then Exit For
        ex = FixtureExpected(i - 1)
        nm = FixtureName(i - 1)
        want(1) = SelfKey(ex, "line1")
        want(2) = SelfKey(ex, "line2")
        want(3) = SelfKey(ex, "line3")
        Set sec = doc.Sections(i)
        SelfCheck nRun, nFail, failLines, nm & " orientation", CStr(sec.PageSetup.Orientation), CStr(BOARD_ORIENT_LANDSCAPE)
        SelfCheck nRun, nFail, failLines, nm & " paragraphs", CStr(sec.Range.Paragraphs.Count), "3"
        For k = 1 To 3
            Set para = sec.Range.Paragraphs(k)
            SelfCheck nRun, nFail, failLines, nm & " line" & k & " text", PlainText(para.Range.Text), want(k)
            SelfCheck nRun, nFail, failLines, nm & " line" & k & " bold", CStr(para.Range.Font.Bold = True), "True"
            SelfCheck nRun, nFail, failLines, nm & " line" & k & " font", para.Range.Font.Name, BOARD_FONT
            SelfCheck nRun, nFail, failLines, nm & " line" & k & " centred", CStr(para.Alignment), CStr(BOARD_ALIGN_CENTRE)
            sz = para.Range.Font.Size
            If k = 1 Then
                SelfCheck nRun, nFail, failLines, nm & " price size", CStr(sz), CStr(BOARD_PRICE_PT)
                wantColour = RGB(BOARD_PRICE_R, BOARD_PRICE_G, BOARD_PRICE_B)
                SelfCheck nRun, nFail, failLines, nm & " price colour", CStr(para.Range.Font.Color), CStr(wantColour)
            ElseIf k = 2 Then
                SelfCheck nRun, nFail, failLines, nm & " name size in range", CStr(sz <= BOARD_NAME_START_PT And sz >= BOARD_NAME_MIN_PT), "True"
                SelfCheck nRun, nFail, failLines, nm & " name colour", CStr(para.Range.Font.Color), "0"
            Else
                SelfCheck nRun, nFail, failLines, nm & " reg size", CStr(sz), CStr(BOARD_REG_PT)
                SelfCheck nRun, nFail, failLines, nm & " reg colour", CStr(para.Range.Font.Color), "0"
            End If
        Next k
    Next i

    If nFail = 0 Then
        BoardSelfTestResult = "BOARDS PASS " & nRun & "/" & nRun
    Else
        BoardSelfTestResult = "BOARDS FAIL " & nFail & " of " & nRun & failLines
    End If
    If includeCanary Then doc.Close False
End Function

' Ctrl+Shift+B
Public Sub RunBoardSelfTest()
    Dim res As String
    res = BoardSelfTestResult(False)
    If Left$(res, 12) = "BOARDS PASS " Then
        MsgBox res & vbLf & vbLf & "The 3 test boards are open in Word, not saved. Print one to see it.", vbInformation, "Price board self-test"
    Else
        MsgBox res, vbExclamation, "Price board self-test"
    End If
End Sub

' Not bound to a key: proves the checks can fail (blue price must be reported).
Public Sub RunBoardSelfTestWithCanary()
    MsgBox BoardSelfTestResult(True), vbInformation, "Price board self-test (canary: must say FAIL)"
End Sub
