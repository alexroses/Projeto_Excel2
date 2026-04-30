VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmUnidades 
   Caption         =   "Cadastro de Unidades"
   ClientHeight    =   6420
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8760.001
   OleObjectBlob   =   "frmUnidades.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmUnidades"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private ws As Worksheet
Private Sub lstUnidades_Click()
If lstUnidades.ListIndex = -1 Then Exit Sub
txtUnidade.Text = lstUnidades.List(lstUnidades.ListIndex, 0)
txtAbrev.Text = lstUnidades.List(lstUnidades.ListIndex, 1)
End Sub
Private Sub cmdAddU_Click()
If txtUnidade = "" Then Exit Sub
Dim nr As Long: nr = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
ws.Cells(nr, 1) = txtUnidade: ws.Cells(nr, 2) = txtAbrev
txtUnidade = "": txtAbrev = "": Call LoadUnits
End Sub
Private Sub cmdEditU_Click()
If lstUnidades.ListIndex = -1 Then Exit Sub
Dim r As Long: r = lstUnidades.ListIndex + 2
ws.Cells(r, 1) = txtUnidade: ws.Cells(r, 2) = txtAbrev
Call LoadUnits
End Sub
Private Sub cmdDelU_Click()
If lstUnidades.ListIndex = -1 Then Exit Sub
Dim r As Long: r = lstUnidades.ListIndex + 2
ws.Rows(r).Delete: txtUnidade = "": txtAbrev = "": Call LoadUnits
End Sub
Private Sub cmdCloseU_Click(): Me.Hide: frmSubCadastros.Show: End Sub
Sub LoadUnits()
Dim r As Long: lstUnidades.Clear
For r = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
With lstUnidades: .AddItem ws.Cells(r, 1): .List(.ListCount - 1, 1) = ws.Cells(r, 2): End With
Next r
End Sub

Private Sub UserForm_Initialize()
On Error Resume Next: Set ws = ThisWorkbook.Sheets("tblUnidades")
If ws Is Nothing Then MsgBox "Erro: Tabela não existe": Exit Sub
ws.Unprotect "Admin@123"
Call LoadUnits
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
        frmSubCadastros.Show
    End If
End Sub

