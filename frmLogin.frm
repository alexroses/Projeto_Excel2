VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmLogin 
   Caption         =   "Sistema de Login"
   ClientHeight    =   4500
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6000
   OleObjectBlob   =   "frmLogin.frx":0000
   StartUpPosition =   1
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private AttemptCount As Integer
Private Const MaxAttempts As Integer = 3

Private Sub UserForm_Initialize()
    AttemptCount = 0
    txtUsername.SetFocus
End Sub

Private Sub cmdLogin_Click()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim username As String
    Dim password As String
    Dim userStatus As String
    Dim found As Boolean
    
    username = Trim(txtUsername.Value)
    password = txtPassword.Value
    
    If username = "" Or password = "" Then
        MsgBox "Por favor, preencha todos os campos!", vbExclamation, "Campos Obrigatórios"
        Exit Sub
    End If
    
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Users")
    On Error GoTo 0
    
    If ws Is Nothing Then
        MsgBox "Base de dados de usuários não encontrada!", vbCritical, "Erro"
        Exit Sub
    End If
    
    On Error Resume Next
    ws.Unprotect Password:="Admin@123"
    On Error GoTo 0
    
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    found = False
    
    For i = 2 To lastRow
        If LCase(ws.Cells(i, "A").Value) = LCase(username) Then
            found = True
            If ws.Cells(i, "B").Value = password Then
                userStatus = ws.Cells(i, "D").Value
                
                If userStatus = "Inativo" Then
                    MsgBox "Sua conta está inativa. Contate o administrador.", vbCritical, "Conta Inativa"
                    Exit Sub
                End If
                
                CurrentUser = username
                LoginSuccess = True
                ws.Cells(i, "F").Value = Now
                
                ShowAllSheets
                MsgBox "Bem-vindo, " & username & "!", vbInformation, "Login Bem-sucedido"
                Me.Hide
                Exit Sub
            Else
                AttemptCount = AttemptCount + 1
                If AttemptCount >= MaxAttempts Then
                    MsgBox "Número máximo de tentativas excedido!", vbCritical, "Acesso Bloqueado"
                    Application.Quit
                End If
                MsgBox "Senha incorreta! Tentativa " & AttemptCount & " de " & MaxAttempts, vbCritical, "Erro de Login"
                txtPassword.Value = ""
                txtPassword.SetFocus
                Exit Sub
            End If
        End If
    Next i
    
    If Not found Then
        AttemptCount = AttemptCount + 1
        If AttemptCount >= MaxAttempts Then
            MsgBox "Número máximo de tentativas excedido!", vbCritical, "Acesso Bloqueado"
            Application.Quit
        End If
        MsgBox "Usuário não encontrado! Tentativa " & AttemptCount & " de " & MaxAttempts, vbCritical, "Erro de Login"
        txtUsername.Value = ""
        txtPassword.Value = ""
        txtUsername.SetFocus
    End If
    
    On Error Resume Next
    ws.Protect Password:="Admin@123", UserInterfaceOnly:=True
    On Error GoTo 0
End Sub

Private Sub cmdCancel_Click()
    If MsgBox("Deseja realmente sair?", vbQuestion + vbYesNo, "Confirmar Saída") = vbYes Then
        Application.Quit
    End If
End Sub

Private Sub ShowAllSheets()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> "Users" Then ws.Visible = xlSheetVisible
    Next ws
    For Each ws In ThisWorkbook.Worksheets
        If ws.Visible = xlSheetVisible Then
            ws.Activate
            Exit For
        End If
    Next ws
End Sub

Private Sub txtPassword_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii = 13 Then cmdLogin_Click
End Sub

Private Sub txtUsername_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii = 13 Then txtPassword.SetFocus
End Sub
