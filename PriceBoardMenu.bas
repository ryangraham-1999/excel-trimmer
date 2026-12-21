Attribute VB_Name = "PriceBoardMenu"
Option Explicit
' Price boards: buttons you can click when a shortcut key does nothing. Excel shows them
' under the "Add-ins" tab of the ribbon, in a bar called "Price boards", while the add-in is
' loaded. Late-bound (CommandBars as Object) and wrapped so that a problem here can never
' stop the add-in loading.

Public Sub AddBoardButtons()
    Dim bar As Object
    On Error Resume Next
    Application.CommandBars("Price boards").Delete
    Err.Clear
    Set bar = Application.CommandBars.Add("Price boards", 1, False, True)   ' msoBarTop, not a menu bar, temporary
    If bar Is Nothing Then Exit Sub
    AddButton bar, "Make price boards (Ctrl+Shift+W)", "RunMakeBoards"
    AddButton bar, "Price boards since last run (Ctrl+Shift+L)", "RunMakeBoardsSinceLast"
    AddButton bar, "Check website prices (Ctrl+Shift+P)", "RunCheckPrices"
    AddButton bar, "Board self-test (Ctrl+Shift+B)", "RunBoardSelfTest"
    AddButton bar, "Trim stock (Ctrl+Shift+T)", "TrimStock"
    AddButton bar, "Trimmer self-test (Ctrl+Shift+Y)", "RunSelfTest"
    bar.Visible = True
End Sub

Public Sub RemoveBoardButtons()
    On Error Resume Next
    Application.CommandBars("Price boards").Delete
End Sub

Private Sub AddButton(ByVal bar As Object, ByVal caption As String, ByVal macroName As String)
    Dim b As Object
    Set b = bar.Controls.Add(1)    ' msoControlButton
    b.Caption = caption
    b.Style = 2                    ' msoButtonCaption: text only
    b.OnAction = "'" & ThisWorkbook.Name & "'!" & macroName
End Sub
