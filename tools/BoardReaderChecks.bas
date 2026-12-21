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

' The pretend cars for the lookup checks: kind|number|reg|price per line. Made up: none of
' these is in a stage 1 fixture. Newest by number: 30000020 (van), then 30000012 down.
Private Function FakeLines(ByVal price As String) As String
    Dim s As String
    s = "cars|30000012|AA01AAA|" & price & vbLf & "cars|30000011|BB02BBB|" & price & vbLf
    s = s & "cars|30000010|CC03CCC|" & price & vbLf & "cars|30000009|DD04DDD|" & price & vbLf
    s = s & "cars|30000008|EE05EEE|" & price & vbLf & "cars|30000007|FF06FFF|" & price & vbLf
    s = s & "cars|30000006|GG07GGG|" & price & vbLf & "cars|30000005|HH08HHH|" & price & vbLf
    s = s & "vans|30000020|VA20AAA|" & price & vbLf & "vans|30000003|VB03BBB|" & price & vbLf
    s = s & "vans|30000002|VC04CCC|" & price & vbLf & "vans|30000001|VD05DDD|" & price
    FakeLines = s
End Function

Private Function CachePathForChecks() As String
    CachePathForChecks = "/tmp/pbtest_cache/regcache.txt"
End Function

Private Sub ClearCacheFile()
    If Len(Dir$(CachePathForChecks())) > 0 Then Kill CachePathForChecks()
End Sub

' Runs the lookup for up to 3 regs given as one text "A|B|C"; fills st/kd/nm/hm.
Private Function Lookup(ByVal regs As String, ByRef st() As String, ByRef kd() As String, _
        ByRef nm() As String, ByRef hm() As String, ByRef prob As String) As Long
    Dim a() As String, n As Long, i As Long, parts() As String
    parts = Split(regs, "|")
    n = UBound(parts) + 1
    ReDim a(1 To n)
    For i = 1 To n
        a(i) = parts(i - 1)
    Next i
    FakeClearLog
    Lookup = FindCarPages(a, n, CachePathForChecks(), st, kd, nm, hm, prob)
End Function

' Runs the price check lookup for regs given as "A|B|C".
Private Function ListLookup(ByVal regs As String, ByRef st() As String, ByRef kd() As String, ByRef nm() As String, _
        ByRef pr() As String, ByRef vt() As String, ByRef prob As String, ByVal miles As String) As Long
    Dim a() As String, am() As String, n As Long, i As Long, parts() As String, mp() As String
    parts = Split(regs, "|")
    n = UBound(parts) + 1
    ReDim a(1 To n): ReDim am(1 To n)
    If Len(miles) > 0 Then mp = Split(miles, "|")
    For i = 1 To n
        a(i) = parts(i - 1)
        If Len(miles) > 0 Then am(i) = mp(i - 1)
    Next i
    FakeClearLog
    ListLookup = FindListPrices(a, n, am, CachePathForChecks(), st, kd, nm, pr, vt, prob)
End Function

Private Function CacheLineCount() As Long
    Dim a() As String, b() As String, c() As String
    CacheLineCount = CacheParse(LoadCacheText(CachePathForChecks()), a, b, c)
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
        Check nRun, nFail, failLines, nm & " year", car.Year, Key(ex, "year")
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
            ec.Price = Key(ex, "price"): ec.VatNote = Key(ex, "vatnote"): ec.Name = Key(ex, "name"): ec.Year = Key(ex, "year")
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
    ec.Year = "": BoardLines ec, l1, l2, l3
    Check nRun, nFail, failLines, "name untouched (no year)", l2, "X Y"
    ec.Year = "2019": BoardLines ec, l1, l2, l3
    Check nRun, nFail, failLines, "year at the front", l2, "2019 X Y"
    ' 4.2b trim list, on its own (examples from the design, plus cases it must leave alone)
    Check nRun, nFail, failLines, "trim safety", TrimName("RENAULT TRAFIC LL30 Blue dCi 150 Extra Sport [Safety] Crew Van"), "RENAULT TRAFIC LL30 Blue dCi 150 Extra Sport Crew Van"
    Check nRun, nFail, failLines, "trim keeps New, drops stop start", TrimName("RENAULT CLIO New 1.0 TCe Stop Start"), "RENAULT CLIO New 1.0 TCe"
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
    ' ---- stage 2 step a: finder helpers (design 6, checks 1-4) ----
    Dim items() As String, cnt As Long, j As Long, joined As String, h As String
    For i = 0 To ListPageCount() - 1
        cnt = ParseListPage(ListPageHtml(i), items)
        joined = ""
        For j = 1 To cnt
            joined = joined & IIf(j > 1, vbLf, "") & items(j)
        Next j
        Check nRun, nFail, failLines, "list " & ListPageName(i) & " addresses", joined, ListPageExpected(i)
        Check nRun, nFail, failLines, "list " & ListPageName(i) & " count", CStr(cnt), CStr(UBound(Split(ListPageExpected(i), vbLf)) + 1)
        cnt = ParseListPage(Replace(ListPageHtml(i), "\/", "/"), items)
        Check nRun, nFail, failLines, "list " & ListPageName(i) & " unescaped count", CStr(cnt), CStr(UBound(Split(ListPageExpected(i), vbLf)) + 1)
        cnt = ParseListPage(ListPageHtml(i) & vbLf & ListPageHtml(i), items)
        Check nRun, nFail, failLines, "list " & ListPageName(i) & " duplicates dropped", CStr(cnt), CStr(UBound(Split(ListPageExpected(i), vbLf)) + 1)
    Next i
    Check nRun, nFail, failLines, "list page with no cars", CStr(ParseListPage("<html>no cars here</html>", items)), "0"
    Check nRun, nFail, failLines, "list 4-digit number ignored", CStr(ParseListPage("x\/used-cars\/2184-dacia", items)), "0"
    Check nRun, nFail, failLines, "list 9-digit number ignored", CStr(ParseListPage("x\/used-cars\/218446951-dacia", items)), "0"
    Check nRun, nFail, failLines, "list other word ignored", CStr(ParseListPage("x\/used-bikes\/21844695-dacia", items)), "0"
    cnt = ParseListPage("a\/used-vans\/21631548-renault b used-cars/11112222-x", items)
    Check nRun, nFail, failLines, "list mixed forms", items(1) & ";" & items(2), "vans|21631548;cars|11112222"
    For i = 0 To RealFixtureCount() - 1
        If Len(Key(FixtureExpected(i), "reg")) > 0 Then
            Check nRun, nFail, failLines, FixtureName(i) & " reg from body class", RegFromCarPage(FixtureHtml(i)), Key(FixtureExpected(i), "reg")
        End If
    Next i
    Check nRun, nFail, failLines, "reg: no token", RegFromCarPage("<body class=""a b"">"), ""
    Check nRun, nFail, failLines, "reg: no body", RegFromCarPage("<html></html>"), ""
    Check nRun, nFail, failLines, "reg: two different tokens", RegFromCarPage("<body class=""reg-AB12CDE x reg-AB12CDF"">"), ""
    Check nRun, nFail, failLines, "reg: same token twice", RegFromCarPage("<body class=""reg-AB12CDE x reg-AB12CDE"">"), "AB12CDE"
    Check nRun, nFail, failLines, "reg: token outside body ignored", RegFromCarPage("<div class=""reg-ZZ99ZZZ""><body class=""x"">"), ""
    Check nRun, nFail, failLines, "reg: made-up car", RegFromCarPage("<body class=""q reg-KL70XYZ template-id-5"">"), "KL70XYZ"
    Check nRun, nFail, failLines, "normalise lower with space", NormaliseReg("fsz 7417"), "FSZ7417"
    Check nRun, nFail, failLines, "normalise padded", NormaliseReg("  FSZ7417 "), "FSZ7417"
    Check nRun, nFail, failLines, "normalise hyphen", NormaliseReg("fsz-7417"), "FSZ7417"
    Check nRun, nFail, failLines, "normalise empty", NormaliseReg("  "), ""
    Dim cn() As String, cr() As String, ck() As String
    Dim n2() As String, r2() As String, k2() As String, c2 As Long, txt As String
    ReDim cn(1 To 2): ReDim cr(1 To 2): ReDim ck(1 To 2)
    cn(1) = "21844695": cr(1) = "FSZ7417": ck(1) = "cars"
    cn(2) = "21631548": cr(2) = "WXZ2097": ck(2) = "vans"
    txt = CacheFormat(cn, cr, ck, 2)
    c2 = CacheParse(txt, n2, r2, k2)
    Check nRun, nFail, failLines, "cache round trip count", CStr(c2), "2"
    Check nRun, nFail, failLines, "cache round trip line 2", n2(2) & r2(2) & k2(2), "21631548WXZ2097vans"
    Check nRun, nFail, failLines, "cache header", Left$(txt, 33), "# TrimmerPriceBoards regcache v1" & vbLf
    c2 = CacheParse("junk" & vbLf & "123" & vbTab & "AB1" & vbTab & "cars" & vbLf & "21844695" & vbTab & "FSZ7417" & vbTab & "cars" & vbCrLf & "21844695" & vbTab & "fsz 74" & vbTab & "cars", n2, r2, k2)
    Check nRun, nFail, failLines, "cache garbage skipped", CStr(c2) & n2(1), "121844695"
    Check nRun, nFail, failLines, "cache empty text", CStr(CacheParse("", n2, r2, k2)), "0"
    ' ---- stage 2 step b: the lookup on a pretend site (design 6, checks 5-10) ----
    Dim st() As String, kd() As String, nmb() As String, hm() As String, prob As String, nf As Long
    FakeStart FakeLines("1000")
    ClearCacheFile
    nf = Lookup("VA20AAA", st, kd, nmb, hm, prob)
    Check nRun, nFail, failLines, "lookup newest: status", st(1) & kd(1) & nmb(1), "foundvans30000020"
    Check nRun, nFail, failLines, "lookup newest: car pages opened", CStr(FakeRequestCount("-x/")), "1"
    Check nRun, nFail, failLines, "lookup newest: list requests", CStr(FakeRequestCount("?page=")), "5"
    Check nRun, nFail, failLines, "lookup newest: pauses", CStr(FakePauses()), CStr(FakeRequestCount("") - 1)
    Check nRun, nFail, failLines, "lookup newest: fresh page text", CStr(InStr(hm(1), "price=1000") > 0), "True"
    ClearCacheFile
    nf = Lookup("VD05DDD", st, kd, nmb, hm, prob)
    Check nRun, nFail, failLines, "lookup oldest: status", st(1) & nmb(1), "found30000001"
    Check nRun, nFail, failLines, "lookup oldest: all 12 opened", CStr(FakeRequestCount("-x/")), "12"
    Check nRun, nFail, failLines, "lookup oldest: cache lines", CStr(CacheLineCount()), "12"
    ClearCacheFile
    nf = Lookup("AA01AAA|VC04CCC", st, kd, nmb, hm, prob)
    Check nRun, nFail, failLines, "lookup two: found", CStr(nf) & st(1) & st(2), "2foundfound"
    Check nRun, nFail, failLines, "lookup two: stops at the older one", CStr(FakeRequestCount("-x/")), "11"
    ClearCacheFile
    nf = Lookup("ZZ99ZZZ", st, kd, nmb, hm, prob)
    Check nRun, nFail, failLines, "lookup made-up: status", st(1) & CStr(nf) & prob, "not found0"
    Check nRun, nFail, failLines, "lookup made-up: all opened", CStr(FakeRequestCount("-x/")), "12"
    ClearCacheFile
    nf = Lookup("aa01 aaa", st, kd, nmb, hm, prob)
    Check nRun, nFail, failLines, "lookup typed with space", st(1) & kd(1) & nmb(1), "foundcars30000012"
    ' cache: remembers the address only, always opens the page fresh (D3)
    ClearCacheFile
    nf = Lookup("ZZ99ZZZ", st, kd, nmb, hm, prob)
    FakeSetCars FakeLines("2222")
    nf = Lookup("BB02BBB|HH08HHH", st, kd, nmb, hm, prob)
    Check nRun, nFail, failLines, "cached: found", CStr(nf) & nmb(1) & nmb(2), "23000001130000005"
    Check nRun, nFail, failLines, "cached: one fresh page per reg", CStr(FakeRequestCount("-x/")), "2"
    Check nRun, nFail, failLines, "cached: no list pages", CStr(FakeRequestCount("?page=")), "0"
    Check nRun, nFail, failLines, "cached: the page is the fresh one (new price)", CStr(InStr(hm(1), "price=2222") > 0), "True"
    nf = Lookup("ZZ99ZZZ", st, kd, nmb, hm, prob)
    Check nRun, nFail, failLines, "cached made-up: not found", st(1), "not found"
    Check nRun, nFail, failLines, "cached made-up: list read, no car page", FakeRequestCount("?page=") & "/" & FakeRequestCount("-x/"), "5/0"
    FakeSetCars "cars|30000030|NW30NEW|3000" & vbLf & FakeLines("2222")
    nf = Lookup("NW30NEW", st, kd, nmb, hm, prob)
    Check nRun, nFail, failLines, "new car: found by opening only it", st(1) & nmb(1) & "/" & FakeRequestCount("-x/"), "found30000030/1"
    ' a cached page that has gone, or now shows another reg: entry dropped, scan decides
    FakeSetCars "cars|30000030|NW30NEW|3000" & vbLf & Replace(FakeLines("2222"), "cars|30000011|BB02BBB|2222" & vbLf, "")
    nf = Lookup("BB02BBB", st, kd, nmb, hm, prob)
    Check nRun, nFail, failLines, "cached page gone: not found", st(1) & "/" & FakeRequestCount("-x/"), "not found/1"
    Check nRun, nFail, failLines, "cached page gone: entry dropped", CStr(CacheLineCount()), "12"
    FakeSetCars "cars|30000030|NW30NEW|3000" & vbLf & Replace(FakeLines("2222"), "cars|30000011|BB02BBB|2222", "cars|30000011|ZZ09ZZZ|2222")
    ClearCacheFile
    FakeSetCars "cars|30000011|BB02BBB|2222"
    nf = Lookup("BB02BBB", st, kd, nmb, hm, prob)
    FakeSetCars "cars|30000011|ZZ09ZZZ|2222"
    nf = Lookup("BB02BBB", st, kd, nmb, hm, prob)
    Check nRun, nFail, failLines, "cached page shows another reg: not found, rescanned", st(1) & "/" & FakeRequestCount("-x/"), "not found/2"
    ' pruning, and an empty site
    FakeSetCars FakeLines("1000")
    ClearCacheFile
    nf = Lookup("ZZ99ZZZ", st, kd, nmb, hm, prob)
    SaveCacheText CachePathForChecks(), LoadCacheText(CachePathForChecks()) & "30000099" & vbTab & "OLD1OLD" & vbTab & "cars" & vbLf
    Check nRun, nFail, failLines, "prune: stale line planted", CStr(CacheLineCount()), "13"
    nf = Lookup("ZZ99ZZZ", st, kd, nmb, hm, prob)
    Check nRun, nFail, failLines, "prune: sold car removed", CStr(CacheLineCount()), "12"
    FakeSetCars ""
    nf = Lookup("ZZ99ZZZ", st, kd, nmb, hm, prob)
    Check nRun, nFail, failLines, "empty site: reported, not looked up", st(1) & "/" & CStr(InStr(prob, "no cars") > 0), "not looked up/True"
    Check nRun, nFail, failLines, "empty site: cache kept", CStr(CacheLineCount()), "12"
    ' a network failure part way
    FakeSetCars FakeLines("1000")
    ClearCacheFile
    FakeFailOn "30000009"
    nf = Lookup("ZZ99ZZZ", st, kd, nmb, hm, prob)
    Check nRun, nFail, failLines, "network failure: not looked up", st(1) & "/" & CStr(Len(prob) > 0), "not looked up/True"
    Check nRun, nFail, failLines, "network failure: cars read so far kept", CStr(CacheLineCount()), "4"
    Check nRun, nFail, failLines, "network failure: one retry", CStr(FakeRequestCount("30000009")), "2"
    ' stage 3: SortBoards (boards and the skipped list)
    Dim sa(1 To 6) As String, ss(1 To 6) As String, sh(1 To 6) As String
    Dim sc(1 To 7) As CarReading, sn As Long, sk As String, snote As String, sdiff As String, srows As String
    Dim skd(1 To 6) As String, snm(1 To 6) As String
    Dim spr(1 To 6) As String, svt(1 To 6) As String, vn As String, sraw(1 To 6) As String
    sa(1) = Key(FixtureExpected(0), "reg"): ss(1) = "found": sh(1) = FixtureHtml(0)
    sa(2) = "zz99 zzz": ss(2) = "not found"
    sa(3) = Key(FixtureExpected(1), "reg"): ss(3) = "found": sh(3) = FixtureHtml(1)
    sa(4) = "QQ11QQQ": ss(4) = "not looked up"
    sa(5) = "AB12CDE": ss(5) = "found": sh(5) = FixtureHtml(2)
    sa(6) = "BB22BBB": ss(6) = "found": sh(6) = "<html>no car here</html>"
    skd(1) = "cars": snm(1) = "21844695": skd(3) = "vans": snm(3) = "21748932"
    spr(1) = SheetBoardPrice(Empty, 1234, vn): svt(1) = vn: sraw(1) = SheetRawPrice(Empty, 1234)
    spr(3) = SheetBoardPrice(1000.5, 2000, vn): svt(3) = vn: sraw(3) = SheetRawPrice(1000.5, 2000)
    SortBoards sa, 6, ss, sh, skd, snm, spr, svt, sraw, sc, sn, sk, snote, sdiff, srows
    Check nRun, nFail, failLines, "sheet price: selling price used", sc(2).Price & "/" & sc(2).VatNote, ChrW(163) & "1,234/"
    Check nRun, nFail, failLines, "sheet price: ex VAT wins, with + VAT", sc(1).Price & "/" & sc(1).VatNote, ChrW(163) & "1,001/+ VAT"
    Check nRun, nFail, failLines, "sheet price: differences listed", CStr(InStr(sdiff, Key(FixtureExpected(0), "reg") & ": sheet ") > 0), "True"
    Check nRun, nFail, failLines, "sheet price: table has only the mismatches", CStr(UBound(Split(srows, vbLf)) + 1), "2"
    Check nRun, nFail, failLines, "sheet price: row has raw, rounded, website and result", CStr(InStr(srows, "|" & ChrW(163) & "1,234.00|" & ChrW(163) & "1,234|") > 0 And InStr(srows, "|Sheet ") > 0), "True"
    Check nRun, nFail, failLines, "sheet price: row ends with the car page address", CStr(InStr(srows, "|" & CarUrl("cars", "21844695")) > 0 And InStr(srows, "|" & CarUrl("vans", "21748932")) > 0), "True"
    Check nRun, nFail, failLines, "sheet price: raw keeps pence", SheetRawPrice(Empty, 24994.99) & "/" & SheetRawPrice(Empty, "POA"), ChrW(163) & "24,994.99/"
    Check nRun, nFail, failLines, "sheet price: pennies round to the pound", SheetBoardPrice(Empty, 24994.99, vn) & "/" & SheetBoardPrice(Empty, 19195.01, vn), ChrW(163) & "24,995/" & ChrW(163) & "19,195"
    Check nRun, nFail, failLines, "sheet price: blank cells give nothing", SheetBoardPrice(Empty, "POA", vn) & "|" & SheetBoardPrice("", "", vn), "|"
    Check nRun, nFail, failLines, "sheet price: ex VAT blank uses selling", SheetBoardPrice("", 9995, vn) & "/" & vn, ChrW(163) & "9,995/"
    Check nRun, nFail, failLines, "sort: boards made", CStr(sn), "2"
    Check nRun, nFail, failLines, "sort: second board reg", sc(2).Reg, Key(FixtureExpected(0), "reg")
    Check nRun, nFail, failLines, "sort: first board reg", sc(1).Reg, Key(FixtureExpected(1), "reg")
    Check nRun, nFail, failLines, "sort: not found listed", CStr(InStr(sk, "ZZ99ZZZ: not found") > 0), "True"
    Check nRun, nFail, failLines, "sort: not looked up listed", CStr(InStr(sk, "QQ11QQQ: not looked up") > 0), "True"
    Check nRun, nFail, failLines, "sort: wrong reg on page listed", CStr(InStr(sk, "AB12CDE: the page shows reg") > 0), "True"
    Check nRun, nFail, failLines, "sort: unreadable page listed", CStr(InStr(sk, "BB22BBB: Could not read") > 0), "True"
    Dim srt(1 To 4) As CarReading
    srt(1).Reg = "YNZ7776": srt(2).Reg = "AB12CDE": srt(3).Reg = "ab12 cdd": srt(4).Reg = "FSZ7417"
    SortCarsByReg srt, 4
    Check nRun, nFail, failLines, "sort: boards A-Z by reg", srt(1).Reg & "," & srt(2).Reg & "," & srt(3).Reg & "," & srt(4).Reg, "ab12 cdd,AB12CDE,FSZ7417,YNZ7776"
    Check nRun, nFail, failLines, "sort: four skipped lines", CStr(UBound(Split(sk, vbLf)) + 1), "4"
    ' since last run: new / changed / unchanged cars
    Dim ca(1 To 3) As CarReading, td() As CarReading, ntd As Long, sm As String, chg As String, sn1 As String, ask(1 To 1) As String
    ca(1).Reg = "AB12 CDE": ca(1).Price = ChrW(163) & "5,000": ca(1).Name = "Clio": ca(1).Mileage = "100"
    ca(2).Reg = "FSZ7417": ca(2).Price = ChrW(163) & "6,000": ca(2).Name = "Juke": ca(2).Mileage = "200"
    ca(3).Reg = "YNZ7776": ca(3).Price = ChrW(163) & "7,000": ca(3).Name = "Kuga": ca(3).Mileage = "300"
    ReDim td(1 To 4)
    sn1 = MergeSnapshot("", ca, 2)
    Check nRun, nFail, failLines, "since: snapshot find ignores spaces and case", SnapshotFind(sn1, "ab12cde"), BoardSignature(ca(1))
    ca(2).Price = ChrW(163) & "5,995"
    SelectSinceLast ca, 3, sn1, td, ntd, sm, chg
    Check nRun, nFail, failLines, "since: summary", sm, "1 new, 1 changed, 1 unchanged"
    Check nRun, nFail, failLines, "since: boards for changed and new only", CStr(ntd) & td(1).Reg & td(2).Reg, "2FSZ7417YNZ7776"
    Check nRun, nFail, failLines, "since: changed regs listed", chg, "FSZ7417: changed" & vbLf & "YNZ7776: new"
    ask(1) = "ab12cde"
    Check nRun, nFail, failLines, "since: regs not selected this time", SnapshotNotAsked(sn1, ask, 1), "FSZ7417"
    sn1 = MergeSnapshot(sn1, ca, 3)
    SelectSinceLast ca, 3, sn1, td, ntd, sm, chg
    Check nRun, nFail, failLines, "since: nothing changed after saving", CStr(ntd) & "/" & sm, "0/0 new, 0 changed, 3 unchanged"
    ca(1).Mileage = "150"
    SelectSinceLast ca, 3, sn1, td, ntd, sm, chg
    Check nRun, nFail, failLines, "since: mileage change counts", CStr(ntd) & td(1).Reg, "1AB12 CDE"
    Check nRun, nFail, failLines, "since: merge keeps one line per reg", CStr(UBound(Split(MergeSnapshot(sn1, ca, 1), vbLf))), "3"
    ' the price check reads prices from the list pages, fresh every run
    Dim lk() As String, ln() As String, lp() As String, lv() As String, lmi() As String
    Dim pst() As String, pkd() As String, pnm() As String, ppr() As String, pvt() As String, pf As Long
    Check nRun, nFail, failLines, "list offers: parsed", CStr(ParseListOffers("x{""price"":""\u00a37,995.00"",""url"":""https:\/\/w.test\/used-cars\/21844695-dacia"",""mileageFromOdometer"":""71136""},{""price"":""\u00a319,995.00 + VAT"",""url"":""https:\/\/w.test\/used-vans\/19244476-ford""}", lk, ln, lp, lv, lmi)), "2"
    Check nRun, nFail, failLines, "list offers: car price", lk(1) & ln(1) & lp(1) & "/" & lv(1), "cars21844695" & ChrW(163) & "7,995/"
    Check nRun, nFail, failLines, "list offers: mileage", lmi(1) & "/" & lmi(2), "71136/"
    Check nRun, nFail, failLines, "list offers: van price and VAT", lk(2) & ln(2) & lp(2) & "/" & lv(2), "vans19244476" & ChrW(163) & "19,995/+ VAT"
    FakeStart FakeLines("1000")
    ClearCacheFile
    pf = ListLookup("VA20AAA|ZZ99ZZZ|BB02BBB", pst, pkd, pnm, ppr, pvt, prob, "")
    Check nRun, nFail, failLines, "list price: found two", CStr(pf) & "/" & pst(1) & "/" & pst(2) & "/" & pst(3), "2/found/not found/found"
    Check nRun, nFail, failLines, "list price: price from the list", ppr(1) & "/" & ppr(3), ChrW(163) & "1000/" & ChrW(163) & "1000"
    Check nRun, nFail, failLines, "list price: address", pkd(1) & pnm(1), "vans30000020"
    ' second run: same cars, prices changed, every link remembered. With mileage given and matching,
    ' no car page is opened; the prices are the new ones (never remembered).
    FakeSetCars Replace(Replace(FakeLines("1500"), "VA20AAA|1500", "VA20AAA|1500|7"), "BB02BBB|1500", "BB02BBB|1500|8")
    pf = ListLookup("VA20AAA|BB02BBB", pst, pkd, pnm, ppr, pvt, prob, "7|8")
    Check nRun, nFail, failLines, "list price: never from cache, price is fresh", ppr(1) & "/" & ppr(2), ChrW(163) & "1500/" & ChrW(163) & "1500"
    Check nRun, nFail, failLines, "list price: matching mileage needs no car page", CStr(FakeRequestCount("-x/")), "0"
    Check nRun, nFail, failLines, "list price: pauses", CStr(FakePauses()), CStr(FakeRequestCount("") - 1)
    ' guard: mileage differs -> the car's page is opened and its reg checked (right reg: kept)
    pf = ListLookup("VA20AAA|BB02BBB", pst, pkd, pnm, ppr, pvt, prob, "7|999")
    Check nRun, nFail, failLines, "guard: mileage differs, page checked, link kept", CStr(FakeRequestCount("-x/")) & pst(2) & pnm(2), "1found30000011"
    ' guard: the web number now belongs to a different car -> link dropped, price NOT taken from it
    FakeSetCars Replace(Replace(FakeLines("1500"), "BB02BBB|1500", "ZZ77ZZZ|1500|55"), "VA20AAA|1500", "VA20AAA|1500|7")
    pf = ListLookup("BB02BBB", pst, pkd, pnm, ppr, pvt, prob, "8")
    Check nRun, nFail, failLines, "guard: moved web number is not used", pst(1) & "/" & ppr(1), "not found/"
    Check nRun, nFail, failLines, "guard: moved web number is forgotten", CStr(InStr(LoadCacheText(CachePathForChecks()), "BB02BBB") = 0), "True"
    FakeStop
    ClearCacheFile
    Check nRun, nFail, failLines, "bar: half", BarText(50, "x"), "Price boards  " & String(10, ChrW(9608)) & String(10, ChrW(9617)) & "  50%  x"
    Check nRun, nFail, failLines, "bar: clamps", CStr(InStr(BarText(250, "x"), "100%") > 0 And InStr(BarText(-5, "x"), " 0%") > 0), "True"
    FakeStop
    Check nRun, nFail, failLines, "pause is at least one second", CStr(PAUSE_MS >= 1000), "True"
    Check nRun, nFail, failLines, "no search address (list)", CStr(InStr(ListUrl("cars", 3), "search") = 0 And InStr(ListUrl("cars", 3), "?page=3") > 0), "True"
    Check nRun, nFail, failLines, "no search address (car)", CStr(InStr(CarUrl("vans", "21631548"), "search") = 0), "True"
    ClearCacheFile
    If includeCanary Then
        ' Proof the checks can fail: this expected text is wrong on purpose.
        Check nRun, nFail, failLines, "CANARY (wrong on purpose)", ReadCarPage(FixtureHtml(0), car), "Could not read: price."
        FakeStart FakeLines("1000")
        ClearCacheFile
        nf = Lookup("VA20AAA", st, kd, nmb, hm, prob)
        Check nRun, nFail, failLines, "CANARY lookup (wrong on purpose)", CStr(FakeRequestCount("-x/")), "5"
        FakeStop
        Check nRun, nFail, failLines, "CANARY sort (wrong on purpose)", CStr(sn), "3"
        Check nRun, nFail, failLines, "CANARY finder (wrong on purpose)", RegFromCarPage(FixtureHtml(0)), "XXX0000"
        Check nRun, nFail, failLines, "CANARY normalise (wrong on purpose)", NormaliseReg("ab 12"), "ab12"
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
