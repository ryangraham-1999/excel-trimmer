Attribute VB_Name = "BoardReaderChecks"
Option Explicit
' LibreOffice-only checks for the price board reader (design 6). NOT installed in
' Excel: tools/run-board-tests.sh loads it with PriceBoardReader and PriceBoardTestData.
' Expected values come from fixtures/*.expected (typed from the live pages), never
' from running the reader.

' No module-level variables: LibreOffice only sees the CarReading type from code in
' the same module, so tools/lo_run.py joins this file onto PriceBoardReader.bas, and
' module-level Dim lines would then land after procedures. Counters are passed in.
Private Sub Check(ByRef nRun As Long, ByRef nFail As Long, ByRef failLines As String, _
        ByVal what As String, ByVal got As String, ByVal want As String)
    nRun = nRun + 1
    If got <> want Then
        nFail = nFail + 1
        If nFail <= 5 Then failLines = failLines & vbLf & "FAIL " & what & ": got [" & got & "] want [" & want & "]"
    End If
End Sub

Private Function Key(ByVal expected As String, ByVal k As String) As String
    Dim lines() As String, i As Long
    lines = Split(expected, vbLf)
    For i = 0 To UBound(lines)
        If Left$(lines(i), Len(k) + 1) = k & "=" Then
            Key = Mid$(lines(i), Len(k) + 2)
            Exit Function
        End If
    Next i
End Function

Private Function Summary(ByVal nRun As Long, ByVal nFail As Long, ByVal failLines As String) As String
    If nFail = 0 Then
        Summary = "BOARDS PASS " & nRun & "/" & nRun
    Else
        Summary = "BOARDS FAIL " & nFail & " of " & nRun & failLines
    End If
End Function

Private Function RunAll(ByVal includeCanary As Boolean) As String
    Dim nRun As Long, nFail As Long, failLines As String
    Dim i As Long, html As String, ex As String, car As CarReading
    Dim problem As String, nm As String
    Dim l1 As String, l2 As String, l3 As String, ec As CarReading, pnd As String
    For i = 0 To FixtureCount() - 1
        html = FixtureHtml(i)
        ex = FixtureExpected(i)
        problem = ReadCarPage(html, car)
        nm = FixtureName(i)
        Check nRun, nFail, failLines, nm & " problem", problem, Key(ex, "problem")
        Check nRun, nFail, failLines, nm & " price", car.Price, Key(ex, "price")
        Check nRun, nFail, failLines, nm & " vatnote", car.VatNote, Key(ex, "vatnote")
        Check nRun, nFail, failLines, nm & " name", car.Name, Key(ex, "name")
        Check nRun, nFail, failLines, nm & " notice", car.Notice, Key(ex, "notice")
        Check nRun, nFail, failLines, nm & " reg", car.Reg, Key(ex, "reg")
        Check nRun, nFail, failLines, nm & " mileage", car.Mileage, Key(ex, "mileage")
        If i < RealFixtureCount() Then
            Check nRun, nFail, failLines, nm & " title name (4.2a)", NameFromTitle(html), Key(ex, "titlename")
        End If
    Next i
    ' 4.5 BoardLines: from each real fixture's EXPECTED reading (typed, not read by the code)
    For i = 0 To RealFixtureCount() - 1
        ex = FixtureExpected(i)
        nm = FixtureName(i)
        If Len(Key(ex, "line1")) > 0 Then
            ec.Price = Key(ex, "price"): ec.VatNote = Key(ex, "vatnote"): ec.Name = Key(ex, "name")
            ec.Reg = Key(ex, "reg"): ec.Mileage = Key(ex, "mileage")
            BoardLines ec, l1, l2, l3
            Check nRun, nFail, failLines, nm & " line1", l1, Key(ex, "line1")
            Check nRun, nFail, failLines, nm & " line2", l2, Key(ex, "line2")
            Check nRun, nFail, failLines, nm & " line3", l3, Key(ex, "line3")
        End If
    Next i
    ' 4.5 / P5 mileage edges and the " + VAT" rule, on made-up readings
    pnd = ChrW(163)
    ec.Price = pnd & "1,000": ec.VatNote = "": ec.Name = "X Y": ec.Reg = "AB12CDE"
    ec.Mileage = "0":  BoardLines ec, l1, l2, l3: Check nRun, nFail, failLines, "miles 0", l3, "AB12CDE        Delivery miles"
    ec.Mileage = "19": BoardLines ec, l1, l2, l3: Check nRun, nFail, failLines, "miles 19", l3, "AB12CDE        Delivery miles"
    ec.Mileage = "20": BoardLines ec, l1, l2, l3: Check nRun, nFail, failLines, "miles 20", l3, "AB12CDE        20 Miles"
    ec.Mileage = "1,234": BoardLines ec, l1, l2, l3: Check nRun, nFail, failLines, "miles 1,234", l3, "AB12CDE        1,234 Miles"
    Check nRun, nFail, failLines, "no vat note", l1, pnd & "1,000"
    ec.VatNote = "+ VAT": BoardLines ec, l1, l2, l3: Check nRun, nFail, failLines, "vat note", l1, pnd & "1,000 + VAT"
    Check nRun, nFail, failLines, "name untouched", l2, "X Y"
    ' 4.2b trim list, on its own (examples from the design, plus cases it must leave alone)
    Check nRun, nFail, failLines, "trim safety", TrimName("RENAULT TRAFIC LL30 Blue dCi 150 Extra Sport [Safety] Crew Van"), "RENAULT TRAFIC LL30 Blue dCi 150 Extra Sport Crew Van"
    Check nRun, nFail, failLines, "trim new+stop start", TrimName("RENAULT CLIO New 1.0 TCe Stop Start"), "RENAULT CLIO 1.0 TCe"
    Check nRun, nFail, failLines, "trim unchanged", TrimName("DACIA DUSTER 1.0 TCe 100 Bi-Fuel Prestige 5dr"), "DACIA DUSTER 1.0 TCe 100 Bi-Fuel Prestige 5dr"
    Check nRun, nFail, failLines, "trim whole words", TrimName("Newton Safety-Plus"), "Newton Safety-Plus"
    Check nRun, nFail, failLines, "trim stop/start", TrimName("A Stop/Start B"), "A B"
    Check nRun, nFail, failLines, "trim stop-start", TrimName("A STOP-START B"), "A B"
    Check nRun, nFail, failLines, "trim s/s", TrimName("A S/S B"), "A B"
    Check nRun, nFail, failLines, "trim (s/s)", TrimName("A (s/s) B"), "A B"
    Check nRun, nFail, failLines, "trim (Stop/Start)", TrimName("A (Stop/Start) B"), "A B"
    Check nRun, nFail, failLines, "trim (Stop Start)", TrimName("A (Stop Start) B"), "A B"
    Check nRun, nFail, failLines, "trim other bracket stays", TrimName("A (114 ps) B"), "A (114 ps) B"
    Check nRun, nFail, failLines, "trim stop & start", TrimName("A Stop & Start B"), "A B"
    Check nRun, nFail, failLines, "trim (Stop & Start)", TrimName("A (Stop & Start) B"), "A B"
    Check nRun, nFail, failLines, "trim STOP & START end", TrimName("A STOP & START"), "A"
    Check nRun, nFail, failLines, "trim lone ampersand", TrimName("A & B"), "A & B"
    Check nRun, nFail, failLines, "trim lone stop", TrimName("A Stop B"), "A Stop B"
    Check nRun, nFail, failLines, "trim case kept", TrimName("a SAFETY Bc"), "a Bc"
    If includeCanary Then
        ' Proof the checks can fail: this expected text is wrong on purpose.
        Check nRun, nFail, failLines, "CANARY (wrong on purpose)", ReadCarPage(FixtureHtml(0), car), "Could not read: price."
        ec.Mileage = "19": BoardLines ec, l1, l2, l3
        Check nRun, nFail, failLines, "CANARY BoardLines (wrong on purpose)", l3, "AB12CDE        19 Miles"
    End If
    RunAll = Summary(nRun, nFail, failLines)
End Function

Public Function BoardReaderChecksRun() As String
    BoardReaderChecksRun = RunAll(False)
End Function

Public Function BoardReaderChecksCanary() As String
    BoardReaderChecksCanary = RunAll(True)
End Function
