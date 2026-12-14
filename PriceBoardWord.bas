Attribute VB_Name = "PriceBoardWord"
Option Explicit
' Price boards, stage 1, step b: makes ONE Word file, one landscape page (section) per
' car (design 4.6). Word is late bound (As Object, CreateObject) so nothing needs a
' reference. Every size, colour and Word number comes from PriceBoardLayout. Nothing is
' saved here and the document is left open. Cannot run in LibreOffice (no Word): checked
' on the work PC with Ctrl+Shift+B.

' The open, unsaved document, or Nothing with problem set.
Public Function MakeBoardDocument(cars() As CarReading, ByVal count As Long, _
        ByRef problem As String) As Object
    Set MakeBoardDocument = BuildBoardDocument(cars, count, problem, _
        RGB(BOARD_PRICE_R, BOARD_PRICE_G, BOARD_PRICE_B))
End Function

' Same, with the price colour given (the self-test canary passes blue).
Public Function BuildBoardDocument(cars() As CarReading, ByVal count As Long, _
        ByRef problem As String, ByVal priceColour As Long) As Object
    Dim app As Object, doc As Object, rng As Object, sec As Object
    Dim i As Long, k As Long, sz As Double, target As Long, pagesBefore As Long
    Dim l1 As String, l2 As String, l3 As String
    Dim para As Object, notes As String

    problem = ""
    Set BuildBoardDocument = Nothing
    On Error Resume Next
    Set app = CreateObject("Word.Application")
    On Error GoTo 0
    If app Is Nothing Then
        problem = "Word could not be started."
        Exit Function
    End If
    app.Visible = True
    Set doc = app.Documents.Add
    With doc.PageSetup
        .PaperSize = BOARD_PAPER_A4
        .Orientation = BOARD_ORIENT_LANDSCAPE
        .TopMargin = BOARD_TOP_MARGIN_PT
        .BottomMargin = BOARD_BOTTOM_MARGIN_PT
        .LeftMargin = BOARD_MARGIN_PT
        .RightMargin = BOARD_MARGIN_PT
        .VerticalAlignment = BOARD_VALIGN_TOP
    End With

    For i = 1 To count
        BoardLines cars(i), l1, l2, l3
        doc.Repaginate
        pagesBefore = doc.ComputeStatistics(2)          ' 2 = wdStatisticPages
        If i > 1 Then
            ' one section per car: a next-page section break before the final paragraph mark
            Set rng = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
            rng.InsertBreak BOARD_SECTION_BREAK_NEXT
            target = pagesBefore + 1
        Else
            target = pagesBefore
        End If
        doc.Content.InsertAfter l1 & vbCr & l2 & vbCr & l3
        Set sec = doc.Sections(doc.Sections.Count)
        sec.PageSetup.VerticalAlignment = BOARD_VALIGN_TOP
        For k = 1 To 3
            Set para = sec.Range.Paragraphs(k)
            para.Alignment = BOARD_ALIGN_CENTRE
            para.Range.Font.Name = BOARD_FONT
            para.Range.Font.Bold = True
            para.SpaceBefore = 0
            para.SpaceAfter = 0
            para.LineSpacingRule = 0   ' wdLineSpaceSingle
        Next k
        With sec.Range.Paragraphs(1)
            .SpaceBefore = BOARD_SPACE_BEFORE_PT
            .SpaceAfter = BOARD_SPACE_AFTER_PT
            .Range.Font.Size = BOARD_PRICE_PT
            .Range.Font.Color = priceColour
        End With
        With sec.Range.Paragraphs(2)
            .SpaceAfter = BOARD_SPACE_AFTER_PT
            .Range.Font.Size = BOARD_NAME_START_PT
            .Range.Font.Color = 0                        ' black
        End With
        With sec.Range.Paragraphs(3)
            .Range.Font.Size = BOARD_REG_PT
            .Range.Font.Color = 0
        End With
        ' fit rule: lower only the NAME size until the board is one page
        sz = BOARD_NAME_START_PT
        doc.Repaginate
        Do While doc.ComputeStatistics(2) > target And sz > BOARD_NAME_MIN_PT
            sz = sz - BOARD_NAME_STEP_PT
            sec.Range.Paragraphs(2).Range.Font.Size = sz
            doc.Repaginate
        Loop
        If doc.ComputeStatistics(2) > target Then
            notes = notes & IIf(Len(notes) > 0, " ", "") & cars(i).Reg & _
                ": name too long to fit one page at " & BOARD_NAME_MIN_PT & " pt"
        End If
    Next i
    problem = notes
    Set BuildBoardDocument = doc
End Function
