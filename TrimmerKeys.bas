Attribute VB_Name = "TrimmerKeys"
Option Explicit

' Gives the trimmer its keys when the add-in Trimmer.xlam loads (designs/stage-B-trimmer.md 13):
' Ctrl+Shift+T runs the trim, Ctrl+Shift+Y the self-test. Excel runs Auto_Open when it loads an
' add-in and Auto_Close when it unloads it. The keys are only set while the add-in is loaded.
Public Const KEY_TRIM As String = "^+T"
Public Const KEY_SELFTEST As String = "^+Y"
Public Const KEY_BOARDTEST As String = "^+B"
Public Const KEY_MAKEBOARDS As String = "^+W"
Public Const KEY_CHECKPRICES As String = "^+P"
Public Const KEY_BOARDSLAST As String = "^+L"

Private watcher As TrimmerWatch

Public Sub Auto_Open()
    On Error Resume Next
    Set watcher = New TrimmerWatch
    watcher.Start
    Application.OnKey KEY_TRIM, "'" & ThisWorkbook.Name & "'!TrimStock"
    Application.OnKey KEY_SELFTEST, "'" & ThisWorkbook.Name & "'!RunSelfTest"
    Application.OnKey KEY_BOARDTEST, "'" & ThisWorkbook.Name & "'!RunBoardSelfTest"
    Application.OnKey KEY_MAKEBOARDS, "'" & ThisWorkbook.Name & "'!RunMakeBoards"
    Application.OnKey KEY_CHECKPRICES, "'" & ThisWorkbook.Name & "'!RunCheckPrices"
    Application.OnKey KEY_BOARDSLAST, "'" & ThisWorkbook.Name & "'!RunMakeBoardsSinceLast"
    AddBoardButtons
End Sub

Public Sub Auto_Close()
    On Error Resume Next
    Set watcher = Nothing
    Application.OnKey KEY_TRIM
    Application.OnKey KEY_SELFTEST
    Application.OnKey KEY_BOARDTEST
    Application.OnKey KEY_MAKEBOARDS
    Application.OnKey KEY_CHECKPRICES
    Application.OnKey KEY_BOARDSLAST
    RemoveBoardButtons
End Sub
