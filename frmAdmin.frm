VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAdmin 
   Caption         =   "Gerenciar Usuários"
   ClientHeight    =   7410
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11760
   OleObjectBlob   =   "frmAdmin.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmAdmin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private ws As Worksheet
Private Sub cmdClose_Click(): Me.Hide: End Sub
Private Sub cmdDelete_Click()
If txtEditUser = "" Or txtEditUser = "admin" Then MsgBox "Inválido": Exit Sub
If MsgBox("Excluir " & txtEditUser & "?", vbYesNo) = vbNo Then Exit Sub
Dim r As Long, usr As String: usr = txtEditUser
For r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row To 2 Step -1
If ws.Cells(r, 1) = usr Then ws.Rows(r).Delete: Exit For
Next r
txtEditUser = "": txtEditPass = "": Call CarregarLista
End Sub

Private Sub cmdEdit_Click()
If txtEditUser = "" Then Exit Sub
Dim r As Long, usr As String: usr = txtEditUser
For r = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
If ws.Cells(r, 1) = usr Then
If txtEditPass <> "" Then ws.Cells(r, 2) = txtEditPass
If cmbEditRole <> "" Then ws.Cells(r, 3) = cmbEditRole
If optActive.Value Then ws.Cells(r, 4) = "Ativo" Else ws.Cells(r, 4) = "Inativo"
Exit For
End If
Next r
Call CarregarLista: MsgBox "Usuário atualizado!"
End Sub

Private Sub cmdAdd_Click()
If txtNewUser = "" Or txtNewPass = "" Or cmbNewRole = "" Then MsgBox "Preencha tudo": Exit Sub
Dim nr As Long: nr = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
ws.Cells(nr, 1) = txtNewUser: ws.Cells(nr, 2) = txtNewPass: ws.Cells(nr, 3) = cmbNewRole: ws.Cells(nr, 4) = "Ativo"
txtNewUser = "": txtNewPass = "": cmbNewRole = ""
Call CarregarLista: MsgBox "Adicionado com sucesso!"
End Sub

Private Sub lstUsers_Click()
If lstUsers.ListIndex = -1 Then Exit Sub
txtEditUser.Text = lstUsers.List(lstUsers.ListIndex, 0)
txtEditPass.Text = "": txtEditPass.PasswordChar = "*"
End Sub

Sub CarregarLista()
Dim r As Long: lstUsers.Clear
For r = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
With lstUsers: .AddItem ws.Cells(r, 1): .List(.ListCount - 1, 1) = ws.Cells(r, 3): .List(.ListCount - 1, 2) = ws.Cells(r, 4): End With
Next r
End Sub

Private Sub UserForm_Initialize()
On Error Resume Next: Set ws = ThisWorkbook.Sheets("Users")
If ws Is Nothing Then MsgBox "Erro: Planilha Users não existe": Exit Sub
ws.Unprotect "Admin@123"
cmbNewRole.AddItem "Administrador": cmbNewRole.AddItem "Usuário"
cmbEditRole.AddItem "Administrador": cmbEditRole.AddItem "Usuário"
Call CarregarLista
End Sub

