VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmLogin 
   Caption         =   "Sistema de Login"
   ClientHeight    =   3855
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5760
   OleObjectBlob   =   "frmLogin.frx":0000
   StartUpPosition =   1  'CenterOwner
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
' 1. Bloqueia o botão "X" do formulário
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then ' Se clicou no X
        Cancel = True
        If MsgBox("Deseja realmente sair do sistema?", vbQuestion + vbYesNo, "Confirmar Saída") = vbYes Then
            Application.Quit
        End If
    End If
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
    ws.Unprotect password:="Admin@123"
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
                
                ' --- SUCESSO NO LOGIN ---
                CurrentUser = username
                LoginSuccess = True
                
                ws.Cells(i, "F").Value = Now
                
                ' Mostra as planilhas de dados
                ShowDataSheets
                
                ' Esconde a tela de Login
                On Error Resume Next
                ThisWorkbook.Sheets("Login").Visible = xlSheetVeryHidden
                On Error GoTo 0
                
                ' Ativa a primeira planilha de dados
                ActivateDataSheet
                
                ' Fecha o Login e ABRE O DASHBOARD
                Application.Visible = True
                Me.Hide
                frmDashboard.Show vbModal
                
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
    ws.Protect password:="Admin@123", UserInterfaceOnly:=True
    On Error GoTo 0
        
End Sub
Private Sub cmdCancel_Click()
    If MsgBox("Deseja realmente sair?", vbQuestion + vbYesNo, "Confirmar Saída") = vbYes Then
        ' Application.Visible = True ' Traz o Excel de volta antes de fechar
        Application.Quit
    End If
End Sub
' Função para mostrar apenas as planilhas de dados (ignora Users e Login)
Private Sub ShowDataSheets()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> "Users" And ws.Name <> "Login" Then
            ws.Visible = xlSheetVisible
        End If
    Next ws
End Sub
' Função para ir para a primeira planilha de dados disponível
Private Sub ActivateDataSheet()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ' Procura a primeira planilha que não seja Login ou Users
        If ws.Name <> "Login" And ws.Name <> "Users" Then
            ws.Activate
            Exit For
        End If
    Next ws
End Sub

Private Sub UserForm_Activate()
    Application.Visible = False
End Sub
