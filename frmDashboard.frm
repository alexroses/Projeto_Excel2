VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmDashboard 
   Caption         =   "Painel de Controle"
   ClientHeight    =   7020
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6165
   OleObjectBlob   =   "frmDashboard.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmDashboard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub UserForm_Initialize()
lblWelcome.Caption = "Bem-vindo, " & CurrentUser & "!"
End Sub
Private Sub cmdAdmin_Click()
    If CheckUserRole = "Administrador" Then
        frmAdmin.Show
    Else
        MsgBox "Acesso restrito!", vbCritical
    End If
End Sub
Private Sub cmdRelatorios_Click()
MsgBox "Em desenvolvimento..."
End Sub
Private Sub cmdConfig_Click()
MsgBox "Em desenvolvimento..."
End Sub
Private Sub cmdLogout_Click()
 Unload Me ' Remove o dashboard da memória
    Logout    ' Chama a rotina de limpeza e login
End Sub
Private Function CheckUserRole() As String
Dim ws As Worksheet, i As Long
On Error Resume Next: Set ws = ThisWorkbook.Sheets("Users")
For i = 2 To ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
If ws.Cells(i, "A").Value = CurrentUser Then CheckUserRole = ws.Cells(i, "C").Value
Next i
End Function
Private Sub cmdCadastros_Click()
    Me.Hide
    frmSubCadastros.Show ' Chama o novo formulário
End Sub
