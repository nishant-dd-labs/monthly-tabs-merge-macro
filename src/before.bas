Attribute VB_Name = "modConsolidate"
' The macro as it was "handed over": written for this demo with faults that old macros often have.
Declare Function GetTickCount Lib "kernel32" () As Long

Sub Consolidate()
    Dim t As Long
    t = GetTickCount()
    On Error Resume Next
    tabs = Array("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
    For i = 0 To 11
        Sheets(tabs(i)).Select
        Range("A2:G500").Select
        Selection.Copy
        Sheets("All months").Select
        Range("A65536").End(xlUp).Offset(1, 0).Select
        ActiveSheet.Paste
    Next i
    Application.CutCopyMode = False
    MsgBox "Done in " & (GetTickCount() - t) / 1000 & " seconds"
End Sub
