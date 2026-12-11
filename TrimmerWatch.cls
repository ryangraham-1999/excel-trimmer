VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TrimmerWatch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Watches every open workbook (while the add-in is loaded): when regs are pasted or typed into
' column N of a Trimmed tab, ticks the matching vehicles in column D (Trimmer.TickFromList).
Private WithEvents App As Application

Public Sub Start()
    Set App = Application
End Sub

Private Sub App_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Dim wasEvents As Boolean
    On Error GoTo Done
    If TypeName(Sh) <> "Worksheet" Then Exit Sub
    If Not Trimmer.IsResultTabName(Sh.Name) Then Exit Sub
    If Intersect(Target, Sh.Columns(Trimmer.LIST_COL)) Is Nothing Then Exit Sub
    wasEvents = Application.EnableEvents
    Application.EnableEvents = False
    Trimmer.TickFromList Sh
Done:
    Application.EnableEvents = True
End Sub
