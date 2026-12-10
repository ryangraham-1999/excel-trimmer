Attribute VB_Name = "PriceBoardCache"
Option Explicit
' Price boards, stage 2: the cache FILE (design D1, 4.4). The text itself is made and read
' by PriceBoardFinder. It remembers only which page address a reg was on, never a price.

' %APPDATA%\TrimmerPriceBoards\regcache.txt, or "" when there is no APPDATA (no cache).
Public Function CachePath() As String
    Dim a As String
    a = Environ$("APPDATA")
    If Len(a) = 0 Then Exit Function
    CachePath = a & "\TrimmerPriceBoards\regcache.txt"
End Function

' The file's text, or "" when there is no file or it cannot be read (an empty cache).
Public Function LoadCacheText(ByVal path As String) As String
    Dim f As Integer, s As String
    If Len(path) = 0 Then Exit Function
    If Len(Dir$(path)) = 0 Then Exit Function
    On Error GoTo bad
    f = FreeFile
    Open path For Input As #f
    If LOF(f) > 0 Then s = Input$(LOF(f), #f)
    Close #f
    LoadCacheText = s
    Exit Function
bad:
    On Error Resume Next
    Close #f
End Function

' True when written. A folder that cannot be made or a file that cannot be written gives
' False: the run carries on without a cache (D1).
Public Function SaveCacheText(ByVal path As String, ByVal text As String) As Boolean
    Dim f As Integer, d As String, p As Long
    If Len(path) = 0 Then Exit Function
    On Error GoTo bad
    p = InStrRev(path, "\")
    If p = 0 Then p = InStrRev(path, "/")
    If p > 0 Then
        d = Left$(path, p - 1)
        If Len(Dir$(d, 16)) = 0 Then MkDir d
    End If
    f = FreeFile
    Open path For Output As #f
    Print #f, text;
    Close #f
    SaveCacheText = True
    Exit Function
bad:
    On Error Resume Next
    Close #f
End Function
