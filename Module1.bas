Attribute VB_Name = "Module1"
Option Explicit
Public CurrentUser As String
Public LoginSuccess As Boolean
Sub InitializeLogin()
    Dim ws As Worksheet
    Dim loginWs As Worksheet
    
    Application.ScreenUpdating = False
    Application.Visible = True
    
    ' 1. Cria a planilha de usuários se não existir (Corrige o erro!)
    SetupUsersSheet
    
    ' 2. Prepara a planilha de Login
    On Error Resume Next
    Set loginWs = ThisWorkbook.Sheets("Login")
    On Error GoTo 0
    
    If loginWs Is Nothing Then
        If ThisWorkbook.Sheets.Count = 0 Then
            Set loginWs = ThisWorkbook.Sheets.Add
            loginWs.Name = "Login"
        Else
            Set loginWs = ThisWorkbook.Sheets(1)
            loginWs.Name = "Login"
        End If
    End If
    
    loginWs.Visible = xlSheetVisible
    
    ' 3. Esconde as outras planilhas
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> "Login" Then
            ws.Visible = xlSheetVeryHidden
        End If
    Next ws
    
    loginWs.Activate
    frmLogin.Show vbModal
End Sub
' --- NOVA SUB: Cria a base de dados automaticamente ---
Sub SetupUsersSheet()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Users")
    On Error GoTo 0
    
    ' Se não encontrou a planilha Users, cria agora!
    If ws Is Nothing Then
        Application.Visible = True
        Set ws = ThisWorkbook.Sheets.Add(Before:=ThisWorkbook.Sheets(1))
        ws.Name = "Users"
        
        ' Cria o cabeçalho
        ws.Range("A1").Value = "Username"
        ws.Range("B1").Value = "Password"
        ws.Range("C1").Value = "Role"
        ws.Range("D1").Value = "Status"
        
        ' Cria o usuário Admin padrão
        ws.Range("A2").Value = "admin"
        ws.Range("B2").Value = "admin123"
        ws.Range("C2").Value = "Administrador"
        ws.Range("D2").Value = "Ativo"
        
        ' Protege e esconde a planilha
        ws.Visible = xlSheetVeryHidden
        ws.Protect password:="Admin@123", UserInterfaceOnly:=True
    End If
End Sub
Sub Logout()
    Dim ws As Worksheet
    Dim loginWs As Worksheet
    
    On Error Resume Next
    Application.ScreenUpdating = False
    Application.Visible = True
    
    ' 1. Garante que a planilha Login existe
    Set loginWs = ThisWorkbook.Sheets("Login")
    If loginWs Is Nothing Then
        If ThisWorkbook.Sheets.Count = 0 Then
            Set loginWs = ThisWorkbook.Sheets.Add
        Else
            Set loginWs = ThisWorkbook.Sheets(1)
        End If
        loginWs.Name = "Login"
    End If
    
    ' 2. Torna Login visível
    loginWs.Visible = xlSheetVisible
    
    ' 3. Esconde todas as outras
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> "Login" Then
            ws.Visible = xlSheetVeryHidden
        End If
    Next ws
    
    ' 4. Limpa variáveis
    CurrentUser = ""
    LoginSuccess = False
    
    On Error GoTo 0
    Application.ScreenUpdating = True
    
    ' 5. Ativa a planilha e abre o Login
    loginWs.Activate
    frmLogin.Show vbModal
End Sub



