Option Explicit

Public CurrentUser As String
Public LoginSuccess As Boolean

Sub InitializeLogin()
    Application.Visible = False
    
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ws.Visible = xlSheetVeryHidden
    Next ws
    
    frmLogin.Show
End Sub

Sub Auto_Open()
    InitializeWorkbook
End Sub

Sub InitializeWorkbook()
    Dim ws As Worksheet
    
    ' Esconde todas as planilhas
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> "Login" Then
            ws.Visible = xlSheetVeryHidden
        End If
    Next ws
    
    ' Mostra apenas a planilha Login
    On Error Resume Next
    ThisWorkbook.Sheets("Login").Visible = xlSheetVisible
    On Error GoTo 0
    
    ' Abre o formulário de login
    frmLogin.Show
End Sub

Sub OpenAdminPanel()
    If CurrentUser = "" Then
        MsgBox "Faça login primeiro!", vbExclamation, "Acesso Negado"
        Exit Sub
    End If
    
    ' Verifica se é administrador
    Dim ws As Worksheet
    Dim i As Long
    
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Users")
    On Error GoTo 0
    
    If ws Is Nothing Then
        MsgBox "Planilha de usuários não encontrada!", vbCritical, "Erro"
        Exit Sub
    End If
    
    For i = 2 To ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        If ws.Cells(i, "A").Value = CurrentUser Then
            If ws.Cells(i, "C").Value = "Administrador" Then
                frmAdmin.Show
                Exit Sub
            Else
                MsgBox "Acesso restrito a administradores!", vbCritical, "Acesso Negado"
                Exit Sub
            End If
        End If
    Next i
    
    MsgBox "Usuário não encontrado!", vbCritical, "Erro"
End Sub

Sub ProtectWorkbook()
    Dim ws As Worksheet
    
    For Each ws In ThisWorkbook.Worksheets
        ws.Protect Password:="Admin@123", UserInterfaceOnly:=True
    Next ws
    
    MsgBox "Planilhas protegidas com sucesso!", vbInformation
End Sub

Sub UnprotectWorkbook()
    Dim ws As Worksheet
    
    For Each ws In ThisWorkbook.Worksheets
        ws.Unprotect Password:="Admin@123"
    Next ws
End Sub

Sub Logout()
    Dim ws As Worksheet
    
    Application.ScreenUpdating = False
    
    ' Esconde todas as planilhas exceto Login
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> "Login" Then
            ws.Visible = xlSheetVeryHidden
        End If
    Next ws
    
    CurrentUser = ""
    LoginSuccess = False
    
    Application.ScreenUpdating = True
    
    ' Abre o formulário de login novamente
    frmLogin.Show
End Sub

Sub CreateAdminUser()
    Dim ws As Worksheet
    Dim wsExists As Boolean
    
    ' Verifica se a planilha "Users" já existe
    wsExists = False
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Users")
    wsExists = Not (ws Is Nothing)
    On Error GoTo 0
    
    If Not wsExists Then
        Application.ScreenUpdating = False
        
        Set ws = ThisWorkbook.Sheets.Add(Before:=ThisWorkbook.Sheets(1))
        ws.Name = "Users"
        
        ' Cria o cabeçalho
        ws.Range("A1").Value = "Username"
        ws.Range("B1").Value = "Password"
        ws.Range("C1").Value = "Role"
        ws.Range("D1").Value = "Status"
        ws.Range("E1").Value = "Ultimo_Login"
        
        ' Cria o usuário administrador padrão
        ws.Range("A2").Value = "admin"
        ws.Range("B2").Value = "admin123"
        ws.Range("C2").Value = "Administrador"
        ws.Range("D2").Value = "Ativo"
        
        ' Protege e esconde a planilha
        ws.Visible = xlSheetVeryHidden
        ws.Protect Password:="Admin@123", UserInterfaceOnly:=True
        
        Application.ScreenUpdating = True
        
        MsgBox "Usuário administrador criado com sucesso!" & vbCrLf & _
               "Username: admin" & vbCrLf & _
               "Password: admin123", vbInformation
    Else
        MsgBox "A planilha de usuários já existe.", vbInformation
    End If
End Sub
