VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAdmin 
   Caption         =   "Painel Administrativo"
   ClientHeight    =   6600
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8640
   OleObjectBlob   =   "frmAdmin.frx":0000
   StartUpPosition =   1
End
Attribute VB_Name = "frmAdmin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private ws As Worksheet

Private Sub UserForm_Initialize()
    Set ws = ThisWorkbook.Sheets("Users")
    On Error Resume Next
    ws.Unprotect Password:="Admin@123"
    On Error GoTo 0
    
    Me.Caption = "Painel Administrativo - Gerenciamento de Usuários"
    Me.BackColor = RGB(240, 240, 240)
    
    Dim ctrl As MSForms.Control
    Dim lbl As MSForms.Label
    Dim txt As MSForms.TextBox
    Dim cmb As MSForms.ComboBox
    Dim btn As MSForms.CommandButton
    Dim opt As MSForms.OptionButton
    Dim grp As MSForms.Frame
    
    ' Título
    Set lbl = Me.Controls.Add("Forms.Label.1", "lblTitle", True)
    With lbl
        .Caption = "GERENCIAMENTO DE USUÁRIOS"
        .Font.Size = 14
        .Font.Bold = True
        .ForeColor = RGB(0, 51, 102)
        .TextAlign = fmTextAlignCenter
        .Left = 120
        .Top = 20
        .Width = 7800
        .Height = 35
    End With
    
    ' Frame Adicionar Usuário
    Set grp = Me.Controls.Add("Forms.Frame.1", "grpAdd", True)
    With grp
        .Caption = "Adicionar Novo Usuário"
        .Left = 20
        .Top = 70
        .Width = 4000
        .Height = 170
    End With
    
    Set lbl = Me.Controls.Add("Forms.Label.1", "lblAddUser", True)
    With lbl
        .Caption = "Usuário:"
        .Left = 50
        .Top = 100
        .Width = 500
        .Height = 18
    End With
    
    Set txt = Me.Controls.Add("Forms.TextBox.1", "txtNewUsername", True)
    With txt
        .Left = 50
        .Top = 120
        .Width = 1200
        .Height = 22
    End With
    
    Set lbl = Me.Controls.Add("Forms.Label.1", "lblAddPass", True)
    With lbl
        .Caption = "Senha:"
        .Left = 1300
        .Top = 100
        .Width = 500
        .Height = 18
    End With
    
    Set txt = Me.Controls.Add("Forms.TextBox.1", "txtNewPassword", True)
    With txt
        .Left = 1300
        .Top = 120
        .Width = 1200
        .Height = 22
        .PasswordChar = "*"
    End With
    
    Set lbl = Me.Controls.Add("Forms.Label.1", "lblAddRole", True)
    With lbl
        .Caption = "Perfil:"
        .Left = 2550
        .Top = 100
        .Width = 500
        .Height = 18
    End With
    
    Set cmb = Me.Controls.Add("Forms.ComboBox.1", "cmbRole", True)
    With cmb
        .Left = 2550
        .Top = 120
        .Width = 1000
        .Height = 22
        .AddItem "Administrador"
        .AddItem "Usuário"
    End With
    
    Set btn = Me.Controls.Add("Forms.CommandButton.1", "cmdAdd", True)
    With btn
        .Caption = "Adicionar"
        .Left = 3600
        .Top = 118
        .Width = 350
        .Height = 25
        .Font.Bold = True
        .BackColor = RGB(0, 153, 0)
        .ForeColor = RGB(255, 255, 255)
    End With
    
    ' Lista de Usuários
    Set lbl = Me.Controls.Add("Forms.Label.1", "lblList", True)
    With lbl
        .Caption = "Lista de Usuários:"
        .Font.Bold = True
        .Left = 50
        .Top = 260
        .Width = 1500
        .Height = 20
    End With
    
    Dim lst As MSForms.ListBox
    Set lst = Me.Controls.Add("Forms.ListBox.1", "lstUsers", True)
    With lst
        .Left = 50
        .Top = 285
        .Width = 3900
        .Height = 2500
        .ColumnCount = 3
        .ColumnWidths = "150;120;80"
        .ColumnHeads = True
    End With
    
    ' Frame Editar Usuário
    Set grp = Me.Controls.Add("Forms.Frame.1", "grpEdit", True)
    With grp
        .Caption = "Editar Usuário Selecionado"
        .Left = 4050
        .Top = 70
        .Width = 4100
        .Height = 2000
    End With
    
    Set lbl = Me.Controls.Add("Forms.Label.1", "lblEditUser", True)
    With lbl
        .Caption = "Usuário:"
        .Left = 4100
        .Top = 300
        .Width = 500
        .Height = 18
    End With
    
    Set txt = Me.Controls.Add("Forms.TextBox.1", "txtEditUsername", True)
    With txt
        .Left = 4100
        .Top = 320
        .Width = 1200
        .Height = 22
        .Enabled = False
    End With
    
    Set lbl = Me.Controls.Add("Forms.Label.1", "lblEditPass", True)
    With lbl
        .Caption = "Nova Senha:"
        .Left = 4100
        .Top = 360
        .Width = 700
        .Height = 18
    End With
    
    Set txt = Me.Controls.Add("Forms.TextBox.1", "txtEditPassword", True)
    With txt
        .Left = 4100
        .Top = 380
        .Width = 1200
        .Height = 22
        .PasswordChar = "*"
    End With
    
    Set lbl = Me.Controls.Add("Forms.Label.1", "lblEditRole", True)
    With lbl
        .Caption = "Perfil:"
        .Left = 4100
        .Top = 420
        .Width = 500
        .Height = 18
    End With
    
    Set cmb = Me.Controls.Add("Forms.ComboBox.1", "cmbEditRole", True)
    With cmb
        .Left = 4100
        .Top = 440
        .Width = 1000
        .Height = 22
        .AddItem "Administrador"
        .AddItem "Usuário"
    End With
    
    Set lbl = Me.Controls.Add("Forms.Label.1", "lblStatus", True)
    With lbl
        .Caption = "Status:"
        .Left = 4100
        .Top = 490
        .Width = 500
        .Height = 18
    End With
    
    Set opt = Me.Controls.Add("Forms.OptionButton.1", "optActive", True)
    With opt
        .Caption = "Ativo"
        .Left = 4100
        .Top = 515
        .Width = 600
        .Height = 20
        .Value = True
    End With
    
    Set opt = Me.Controls.Add("Forms.OptionButton.1", "optInactive", True)
    With opt
        .Caption = "Inativo"
        .Left = 4700
        .Top = 515
        .Width = 700
        .Height = 20
    End With
    
    Set btn = Me.Controls.Add("Forms.CommandButton.1", "cmdEdit", True)
    With btn
        .Caption = "Salvar Alterações"
        .Left = 4100
        .Top = 560
        .Width = 1400
        .Height = 28
        .Font.Bold = True
        .BackColor = RGB(0, 102, 204)
        .ForeColor = RGB(255, 255, 255)
    End With
    
    Set btn = Me.Controls.Add("Forms.CommandButton.1", "cmdDelete", True)
    With btn
        .Caption = "Excluir Usuário"
        .Left = 4100
        .Top = 600
        .Width = 1400
        .Height = 28
        .Font.Bold = True
        .BackColor = RGB(204, 0, 0)
        .ForeColor = RGB(255, 255, 255)
    End With
    
    ' Botão Fechar
    Set btn = Me.Controls.Add("Forms.CommandButton.1", "cmdClose", True)
    With btn
        .Caption = "Fechar"
        .Left = 7200
        .Top = 6100
        .Width = 1200
        .Height = 30
    End With
    
    LoadUsersList
End Sub

Private Sub LoadUsersList()
    Dim lastRow As Long
    Dim i As Long
    
    lstUsers.Clear
    
    On Error Resume Next
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    If lastRow < 2 Then
        On Error GoTo 0
        Exit Sub
    End If
    
    For i = 2 To lastRow
        With lstUsers
            .AddItem ws.Cells(i, "A").Value
            .List(.ListCount - 1, 1) = ws.Cells(i, "C").Value
            .List(.ListCount - 1, 2) = ws.Cells(i, "D").Value
        End With
    Next i
    On Error GoTo 0
End Sub

Private Sub cmdAdd_Click()
    Dim lastRow As Long
    Dim newUser As String
    Dim newPass As String
    Dim newRole As String
    
    newUser = Trim(txtNewUsername.Value)
    newPass = txtNewPassword.Value
    newRole = cmbRole.Value
    
    If newUser = "" Or newPass = "" Or newRole = "" Then
        MsgBox "Preencha todos os campos!", vbExclamation, "Campos Obrigatórios"
        Exit Sub
    End If
    
    If UserExists(newUser) Then
        MsgBox "Usuário já existe!", vbCritical, "Erro"
        Exit Sub
    End If
    
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1
    
    ws.Cells(lastRow, "A").Value = newUser
    ws.Cells(lastRow, "B").Value = newPass
    ws.Cells(lastRow, "C").Value = newRole
    ws.Cells(lastRow, "D").Value = "Ativo"
    
    MsgBox "Usuário adicionado com sucesso!", vbInformation, "Sucesso"
    
    txtNewUsername.Value = ""
    txtNewPassword.Value = ""
    cmbRole.Value = ""
    
    LoadUsersList
End Sub

Private Sub cmdEdit_Click()
    Dim selIndex As Long
    Dim i As Long
    Dim username As String
    
    If lstUsers.ListIndex = -1 Then
        MsgBox "Selecione um usuário!", vbExclamation, "Seleção Obrigatória"
        Exit Sub
    End If
    
    selIndex = lstUsers.ListIndex
    username = lstUsers.List(selIndex, 0)
    
    For i = 2 To ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        If ws.Cells(i, "A").Value = username Then
            If txtEditPassword.Value <> "" Then
                ws.Cells(i, "B").Value = txtEditPassword.Value
            End If
            
            If cmbEditRole.Value <> "" Then
                ws.Cells(i, "C").Value = cmbEditRole.Value
            End If
            
            If optActive.Value Then
                ws.Cells(i, "D").Value = "Ativo"
            ElseIf optInactive.Value Then
                ws.Cells(i, "D").Value = "Inativo"
            End If
            
            MsgBox "Usuário atualizado com sucesso!", vbInformation, "Sucesso"
            LoadUsersList
            Exit For
        End If
    Next i
End Sub

Private Sub cmdDelete_Click()
    Dim selIndex As Long
    Dim username As String
    Dim i As Long
    Dim response As VbMsgBoxResult
    
    If lstUsers.ListIndex = -1 Then
        MsgBox "Selecione um usuário!", vbExclamation, "Seleção Obrigatória"
        Exit Sub
    End If
    
    selIndex = lstUsers.ListIndex
    username = lstUsers.List(selIndex, 0)
    
    If username = "admin" Then
        MsgBox "Não é possível excluir o administrador principal!", vbCritical, "Erro"
        Exit Sub
    End If
    
    response = MsgBox("Deseja realmente excluir o usuário '" & username & "'?", vbQuestion + vbYesNo, "Confirmar Exclusão")
    
    If response = vbYes Then
        For i = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row To 2 Step -1
            If ws.Cells(i, "A").Value = username Then
                ws.Rows(i).Delete
                MsgBox "Usuário excluído com sucesso!", vbInformation, "Sucesso"
                LoadUsersList
                ClearEditFields
                Exit For
            End If
        Next i
    End If
End Sub

Private Sub cmdClose_Click()
    Me.Hide
End Sub

Private Sub lstUsers_Click()
    Dim selIndex As Long
    Dim username As String
    Dim i As Long
    
    If lstUsers.ListIndex = -1 Then Exit Sub
    
    selIndex = lstUsers.ListIndex
    username = lstUsers.List(selIndex, 0)
    
    txtEditUsername.Value = username
    txtEditPassword.Value = ""
    
    For i = 2 To ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        If ws.Cells(i, "A").Value = username Then
            cmbEditRole.Value = ws.Cells(i, "C").Value
            
            If ws.Cells(i, "D").Value = "Ativo" Then
                optActive.Value = True
            Else
                optInactive.Value = True
            End If
            
            Exit For
        End If
    Next i
End Sub

Private Function UserExists(username As String) As Boolean
    Dim i As Long
    Dim lastRow As Long
    
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    For i = 2 To lastRow
        If LCase(ws.Cells(i, "A").Value) = LCase(username) Then
            UserExists = True
            Exit Function
        End If
    Next i
    
    UserExists = False
End Function

Private Sub ClearEditFields()
    txtEditUsername.Value = ""
    txtEditPassword.Value = ""
    cmbEditRole.Value = ""
    optActive.Value = False
    optInactive.Value = False
End Sub

Private Sub UserForm_Terminate()
    On Error Resume Next
    ws.Protect Password:="Admin@123", UserInterfaceOnly:=True
    On Error GoTo 0
End Sub
