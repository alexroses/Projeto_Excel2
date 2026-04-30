'===============================================
' SCRIPT 4: CriarfrmImageUpload
' via VBA Extensibility
' Cria formulário para upload de imagens
'===============================================
Option Explicit

Sub CriarfrmImageUpload()
    Dim vbProj As Object
    Dim comp As Object
    Dim frm As Object
    Dim ctrl As Object
    
    ' Verifica se o arquivo foi salvo
    If ThisWorkbook.Path = "" Then
        MsgBox "SALVE o arquivo Excel antes de executar este script!", vbCritical
        Exit Sub
    End If
    
    On Error Resume Next
    Set vbProj = ThisWorkbook.VBProject
    If vbProj Is Nothing Then
        MsgBox "Erro: Acesso ao projeto VBA negado." & vbCrLf & _
              "Habilite 'Confiar no acesso ao modelo de objeto do VBA' " & _
              "nas configuracoes de macro.", vbCritical
        Exit Sub
    End If
    On Error GoTo 0
    
    ' Remove formulário existente se houver
    Call DeleteComponent(vbProj, "frmImageUpload")
    
    ' Cria novo UserForm
    Set comp = vbProj.VBComponents.Add(3) ' 3 = vbext_ct_MSForm
    comp.Name = "frmImageUpload"
    
    ' Propriedades do formulário
    comp.Properties("Caption") = "Upload de Imagem"
    comp.Properties("Width") = 400
    comp.Properties("Height") = 380
    comp.Properties("StartUpPosition") = 1
    
    Set frm = comp
    
    ' Título
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblTitulo", True)
    ctrl.Caption = "SELECIONE UMA IMAGEM"
    ctrl.Font.Size = 12
    ctrl.Font.Bold = True
    ctrl.ForeColor = RGB(0, 51, 102)
    ctrl.Left = 10: ctrl.Top = 10: ctrl.Width = 250: ctrl.Height = 20
    
    ' Preview da Imagem
    Set ctrl = frm.Designer.Controls.Add("Forms.Image.1", "imgPreview", True)
    ctrl.Left = 10: ctrl.Top = 40: ctrl.Width = 250: ctrl.Height = 200
    ctrl.BorderStyle = 1
    ctrl.BackColor = RGB(230, 230, 230)
    
    ' Label caminho
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblCaminho", True)
    ctrl.Caption = "Caminho:"
    ctrl.Left = 10: ctrl.Top = 250: ctrl.Width = 50: ctrl.Height = 15
    
    ' TextBox caminho
    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtCaminho", True)
    ctrl.Left = 60: ctrl.Top = 247: ctrl.Width = 200: ctrl.Height = 20
    
    ' Botão Procurar
    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "cmdProcurar", True)
    ctrl.Caption = "Procurar..."
    ctrl.Left = 270: ctrl.Top = 245: ctrl.Width = 90: ctrl.Height = 25
    
    ' Linha separadora
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblSep", True)
    ctrl.BorderStyle = 1
    ctrl.Left = 10: ctrl.Top = 280: ctrl.Width = 350: ctrl.Height = 2
    
    ' Botão Salvar
    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "cmdSalvarImg", True)
    ctrl.Caption = "Salvar Imagem"
    ctrl.Left = 10: ctrl.Top = 295: ctrl.Width = 120: ctrl.Height = 30
    ctrl.BackColor = RGB(0, 102, 204)
    ctrl.ForeColor = RGB(255, 255, 255)
    
    ' Botão Cancelar
    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "cmdCancelarImg", True)
    ctrl.Caption = "Cancelar"
    ctrl.Left = 140: ctrl.Top = 295: ctrl.Width = 120: ctrl.Height = 30
    
    ' Pasta destino (oculto)
    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtPastaDestino", True)
    ctrl.Visible = False
    ctrl.Value = "C:\Projetos\Images"
    
    ' Nome do arquivo (oculto)
    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtNomeArquivo", True)
    ctrl.Visible = False
    
    ' Injeta código VBA
    Call InjectCodigofrmImageUpload(comp)
    
    MsgBox "Formulario frmImageUpload criado com sucesso!", vbInformation, "SCRIPT 4 OK"
End Sub

Sub DeleteComponent(vbProj As Object, compName As String)
    Dim comp As Object
    On Error Resume Next
    Set comp = vbProj.VBComponents(compName)
    If Not comp Is Nothing Then
        vbProj.VBComponents.Remove comp
    End If
    On Error GoTo 0
End Sub

Sub InjectCodigofrmImageUpload(comp As Object)
    Dim lines As String
    Dim codeMod As Object
    Set codeMod = comp.CodeModule
    
    lines = "Option Explicit" & vbCrLf
    lines = lines & "Private sFileOrig As String" & vbCrLf
    lines = lines & "Private sFileDest As String" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Public Function GetCaminho() As String" & vbCrLf
    lines = lines & "    GetCaminho = sFileDest" & vbCrLf
    lines = lines & "End Function" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub cmdProcurar_Click()" & vbCrLf
    lines = lines & "    Dim sFile As String" & vbCrLf
    lines = lines & "    sFile = Application.GetOpenFilename(" & Chr(34) & "Imagens|*.jpg;*.jpeg;*.png;*.bmp;*.gif" & Chr(34) & ")" & vbCrLf
    lines = lines & "    If sFile <> " & Chr(34) & "Falso" & Chr(34) & " And sFile <> " & Chr(34) & Chr(34) & " Then" & vbCrLf
    lines = lines & "        sFileOrig = sFile" & vbCrLf
    lines = lines & "        txtCaminho.Value = sFile" & vbCrLf
    lines = lines & "        On Error Resume Next" & vbCrLf
    lines = lines & "        imgPreview.Picture = LoadPicture(sFile)" & vbCrLf
    lines = lines & "        On Error GoTo 0" & vbCrLf
    lines = lines & "    End If" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub cmdSalvarImg_Click()" & vbCrLf
    lines = lines & "    Dim sExt As String, sNome As String, sTimeStamp As String" & vbCrLf
    lines = lines & "    Dim n As Long" & vbCrLf
    lines = lines & "    If sFileOrig = " & Chr(34) & Chr(34) & " Then" & vbCrLf
    lines = lines & "        MsgBox " & Chr(34) & "Selecione uma imagem primeiro." & Chr(34) & ", vbExclamation" & vbCrLf
    lines = lines & "        Exit Sub" & vbCrLf
    lines = lines & "    End If" & vbCrLf
    lines = lines & "    On Error Resume Next" & vbCrLf
    lines = lines & "    MkDir " & Chr(34) & "C:\Projetos\Images" & Chr(34) & vbCrLf
    lines = lines & "    On Error GoTo 0" & vbCrLf
    lines = lines & "    sExt = Right(sFileOrig, 4)" & vbCrLf
    lines = lines & "    If Left(sExt, 1) <> " & Chr(34) & "." & Chr(34) & " Then sExt = " & Chr(34) & "." & Chr(34) & " & sExt" & vbCrLf
    lines = lines & "    sTimeStamp = Format(Now, " & Chr(34) & "yymmddhhnnss" & Chr(34) & ")" & vbCrLf
    lines = lines & "    sNome = " & Chr(34) & "img_" & Chr(34) & " & sTimeStamp & sExt" & vbCrLf
    lines = lines & "    sFileDest = txtPastaDestino.Value & " & Chr(34) & "\" & Chr(34) & " & sNome" & vbCrLf
    lines = lines & "    On Error Resume Next" & vbCrLf
    lines = lines & "    FileCopy sFileOrig, sFileDest" & vbCrLf
    lines = lines & "    If Err.Number <> 0 Then" & vbCrLf
    lines = lines & "        MsgBox " & Chr(34) & "Erro ao copiar arquivo: " & Chr(34) & " & Err.Description, vbCritical" & vbCrLf
    lines = lines & "        Exit Sub" & vbCrLf
    lines = lines & "    End If" & vbCrLf
    lines = lines & "    On Error GoTo 0" & vbCrLf
    lines = lines & "    MsgBox " & Chr(34) & "Imagem salva com sucesso!" & Chr(34) & ", vbInformation" & vbCrLf
    lines = lines & "    Unload Me" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub cmdCancelarImg_Click()" & vbCrLf
    lines = lines & "    sFileDest = " & Chr(34) & Chr(34) & vbCrLf
    lines = lines & "    Unload Me" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    
    codeMod.AddFromString lines
End Sub