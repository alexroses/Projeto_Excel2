Option Explicit

Private Sub Workbook_Open()
    InitializeLogin
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Dim ws As Worksheet
    
    For Each ws In ThisWorkbook.Worksheets
        On Error Resume Next
        ws.Protect Password:="Admin@123", UserInterfaceOnly:=True
        On Error GoTo 0
    Next ws
    
    ThisWorkbook.Save
End Sub
