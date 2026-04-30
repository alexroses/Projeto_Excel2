VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmMarcas 
   Caption         =   "Cadastro de Marcas"
   ClientHeight    =   6420
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8760.001
   OleObjectBlob   =   "frmMarcas.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmMarcas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private ws As Worksheet
Private Sub lstMarcas_Click()
If lstMarcas.ListIndex = -1 Then Exit Sub
txtMarca.Text = lstMarcas.List(lstMarcas.ListIndex, 0)
txtEmpresa.Text = lstMarcas.List(lstMarcas.ListIndex, 1)
End Sub
Private Sub cmdAddM_Click()
If txtMarca = "" Then Exit Sub
Dim nr As Long: nr = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
ws.Cells(nr, 1) = txtMarca: ws.Cells(nr, 2) = txtEmpresa
txtMarca = "": txtEmpresa = "": Call LoadMarcas
End Sub
Private Sub cmdEditM_Click()
If lstMarcas.ListIndex = -1 Then Exit Sub
Dim r As Long: r = lstMarcas.ListIndex + 2
ws.Cells(r, 1) = txtMarca: ws.Cells(r, 2) = txtEmpresa
Call LoadMarcas
End Sub
Private Sub cmdDelM_Click()
If lstMarcas.ListIndex = -1 Then Exit Sub
Dim r As Long: r = lstMarcas.ListIndex + 2
ws.Rows(r).Delete: txtMarca = "": txtEmpresa = "": Call LoadMarcas
End Sub
Private Sub cmdCloseM_Click(): Me.Hide: frmSubCadastros.Show: End Sub
Sub LoadMarcas()
Dim r As Long: lstMarcas.Clear
For r = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
With lstMarcas: .AddItem ws.Cells(r, 1): .List(.ListCount - 1, 1) = ws.Cells(r, 2): End With
Next r
End Sub

Private Sub UserForm_Initialize()
On Error Resume Next: Set ws = ThisWorkbook.Sheets("tblMarcas")
If ws Is Nothing Then MsgBox "Erro: Tabela não existe": Exit Sub
ws.Unprotect "Admin@123"
Call LoadMarcas
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
        frmSubCadastros.Show
    End If
End Sub

