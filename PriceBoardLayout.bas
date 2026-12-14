Attribute VB_Name = "PriceBoardLayout"
Option Explicit
' Price boards, stage 1, step b: the board lines (design 4.5) and every layout constant
' of the Word file (design 4.6 and D2/D3), in ONE block. To match ryan's real .docx
' (P3) swap values here and nowhere else. No Word code in this module, so it is
' testable in LibreOffice. ASCII only.

' ---- layout constants (design 4.6) ----
Public Const BOARD_PAPER_A4 As Long = 7             ' Word paper size wdPaperA4
Public Const BOARD_ORIENT_LANDSCAPE As Long = 1     ' Word orientation wdOrientLandscape
Public Const BOARD_MARGIN_PT As Double = 42.5       ' 1.5 cm in points, left and right
Public Const BOARD_TOP_MARGIN_PT As Double = 60    ' space above the price, so the text sits in the top half (ryan 14 Dec)
Public Const BOARD_BOTTOM_MARGIN_PT As Double = 298 ' A4 landscape is 595 pt tall: text may not pass the fold at 297.6 pt
Public Const BOARD_SECTION_BREAK_NEXT As Long = 2   ' Word break wdSectionBreakNextPage
Public Const BOARD_VALIGN_TOP As Long = 0           ' Word wdAlignVerticalTop
Public Const BOARD_ALIGN_CENTRE As Long = 1         ' Word wdAlignParagraphCenter
Public Const BOARD_FONT As String = "Ebrima"
Public Const BOARD_PRICE_PT As Double = 62
Public Const BOARD_NAME_PT As Double = 38
Public Const BOARD_REG_PT As Double = 20
Public Const BOARD_SPACE_BEFORE_PT As Double = 0    ' no vertical spacing (ryan 11 Dec)
Public Const BOARD_SPACE_AFTER_PT As Double = 0
Public Const BOARD_PRICE_R As Long = 255            ' price colour: red
Public Const BOARD_PRICE_G As Long = 0
Public Const BOARD_PRICE_B As Long = 0
Public Const BOARD_REG_GAP As String = "        "   ' eight spaces between reg and mileage (4.5)
Public Const BOARD_DELIVERY_BELOW As Long = 20      ' mileage under this prints "Delivery miles" (P5)

' Board lines of one car (design 4.5). line1 = price (+ " + VAT" when the page wrote it),
' line2 = year (when the page has one), a space, then the name exactly as read, line3 = reg, eight spaces, mileage text.
Public Sub BoardLines(ByRef car As CarReading, ByRef line1 As String, _
        ByRef line2 As String, ByRef line3 As String)
    Dim digits As String, mileText As String
    line1 = car.Price
    If Len(car.VatNote) > 0 Then line1 = line1 & " " & car.VatNote
    line2 = DedupeWords(car.Name)
    If Len(car.Year) > 0 Then line2 = DedupeWords(car.Year & " " & car.Name)
    If car.NameFromSheet Then           ' the sheet's title is printed exactly as written (ryan 14 Dec)
        line2 = car.Name
        If Len(car.Year) > 0 Then line2 = car.Year & " " & car.Name
    End If
    digits = Replace(car.Mileage, ",", "")
    If Len(digits) > 0 And IsNumeric(digits) Then
        If CDbl(digits) < BOARD_DELIVERY_BELOW Then
            mileText = "Delivery miles"
        Else
            mileText = car.Mileage & " Miles"
        End If
    Else
        mileText = car.Mileage & " Miles"   ' the reader never returns this; nothing is guessed
    End If
    line3 = car.Reg & BOARD_REG_GAP & mileText
End Sub

' Drops a run of words that repeats straight after itself, ignoring case ("E-TECH E-Tech" -> "E-TECH").
Public Function DedupeWords(ByVal txt As String) As String
    Dim w() As String, i As Long, j As Long, k As Long, n As Long, same As Boolean
    Do While InStr(txt, "  ") > 0: txt = Replace(txt, "  ", " "): Loop
    w = Split(Trim$(txt), " ")
    n = UBound(w) + 1
    i = 0
    Do While i < n
        For k = 3 To 1 Step -1
            If i + 2 * k <= n Then
                same = True
                For j = 0 To k - 1
                    If LCase$(w(i + j)) <> LCase$(w(i + k + j)) Then same = False: Exit For
                Next j
                If same Then
                    For j = i + k To n - k - 1: w(j) = w(j + k): Next j
                    n = n - k
                    k = 4   ' check this spot again
                End If
            End If
        Next k
        i = i + 1
    Loop
    If n <= 0 Then DedupeWords = "": Exit Function
    ReDim Preserve w(0 To n - 1)
    DedupeWords = Join(w, " ")
End Function
