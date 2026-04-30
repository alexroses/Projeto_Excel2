'===============================================
' SCRIPT 2: CriarfrmProdutos
' via VBA Extensibility
' Cria formulário de Cadastro de Produtos
'===============================================
Option Explicit

Sub CriarfrmProdutos()
    Dim vbProj As Object
    Dim comp As Object
    Dim frm As Object
    Dim ctrl As Object
    Dim vbComp As Object
    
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
    Call DeleteComponent(vbProj, "frmProdutos")
    
    ' Cria novo UserForm
    Set comp = vbProj.VBComponents.Add(3) ' 3 = vbext_ct_MSForm
    comp.Name = "frmProdutos"
    
    ' Propriedades do formulário
    comp.Properties("Caption") = "Cadastro de Produtos"
    comp.Properties("Width") = 800
    comp.Properties("Height") = 650
    comp.Properties("StartUpPosition") = 1
    
    Set frm = comp
    
    '=== CONTROLES ===
    
    ' Título
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblTitle", True)
    ctrl.Caption = "CADASTRO DE PRODUTOS"
    ctrl.Font.Size = 14
    ctrl.Font.Bold = True
    ctrl.ForeColor = RGB(0, 51, 102)
    ctrl.Left = 10: ctrl.Top = 10: ctrl.Width = 400: ctrl.Height = 25
    
    ' Linha separadora
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblSep", True)
    ctrl.BorderStyle = 1
    ctrl.Left = 10: ctrl.Top = 38: ctrl.Width = 780: ctrl.Height = 2
    
    '=== Coluna Esquerda - Campos ===
    
    ' SKU
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblSKU", True)
    ctrl.Caption = "SKU:*"
    ctrl.Left = 10: ctrl.Top = 50: ctrl.Width = 60: ctrl.Height = 15
    
    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtSKU", True)
    ctrl.Left = 10: ctrl.Top = 65: ctrl.Width = 100: ctrl.Height = 20
    
    ' Nome Produto
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblNome", True)
    ctrl.Caption = "Nome Produto:*"
    ctrl.Left = 120: ctrl.Top = 50: ctrl.Width = 100: ctrl.Height = 15
    
    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtNome", True)
    ctrl.Left = 120: ctrl.Top = 65: ctrl.Width = 200: ctrl.Height = 20
    
    ' Modelo
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblModelo", True)
    ctrl.Caption = "Modelo:"
    ctrl.Left = 10: ctrl.Top = 95: ctrl.Width = 60: ctrl.Height = 15
    
    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtModelo", True)
    ctrl.Left = 10: ctrl.Top = 110: ctrl.Width = 100: ctrl.Height = 20
    
    ' Tamanho
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblTamanho", True)
    ctrl.Caption = "Tamanho:"
    ctrl.Left = 120: ctrl.Top = 95: ctrl.Width = 60: ctrl.Height = 15
    
    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtTamanho", True)
    ctrl.Left = 120: ctrl.Top = 110: ctrl.Width = 80: ctrl.Height = 20
    
    ' Cor
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblCor", True)
    ctrl.Caption = "Cor:"
    ctrl.Left = 210: ctrl.Top = 95: ctrl.Width = 40: ctrl.Height = 15
    
    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtCor", True)
    ctrl.Left = 210: ctrl.Top = 110: ctrl.Width = 80: ctrl.Height = 20
    
    ' Marca
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblMarca", True)
    ctrl.Caption = "Marca:*"
    ctrl.Left = 10: ctrl.Top = 140: ctrl.Width = 60: ctrl.Height = 15
    
    Set ctrl = frm.Designer.Controls.Add("Forms.ComboBox.1", "cmbMarca", True)
    ctrl.Left = 10: ctrl.Top = 155: ctrl.Width = 150: ctrl.Height = 20
    
    ' Unidade
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblUnidade", True)
    ctrl.Caption = "Unidade:*"
    ctrl.Left = 170: ctrl.Top = 140: ctrl.Width = 60: ctrl.Height = 15
    
    Set ctrl = frm.Designer.Controls.Add("Forms.ComboBox.1", "cmbUnidade", True)
    ctrl.Left = 170: ctrl.Top = 155: ctrl.Width = 100: ctrl.Height = 20
    
    ' CheckBoxes
    Set ctrl = frm.Designer.Controls.Add("Forms.CheckBox.1", "chkServico", True)
    ctrl.Caption = "E Servico"
    ctrl.Left = 10: ctrl.Top = 185: ctrl.Width = 100: ctrl.Height = 15
    
    Set ctrl = frm.Designer.Controls.Add("Forms.CheckBox.1", "chkKit", True)
    ctrl.Caption = "E Kit"
    ctrl.Left = 120: ctrl.Top = 185: ctrl.Width = 100: ctrl.Height = 15
    
    '=== Campos Primeira Vez (Qtd/Preço) ===
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblQtdInicial", True)
    ctrl.Caption = "Qtd Inicial:"
    ctrl.Visible = False
    ctrl.Left = 10: ctrl.Top = 210: ctrl.Width = 80: ctrl.Height = 15
    
    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtQtdInicial", True)
    ctrl.Visible = False
    ctrl.Left = 10: ctrl.Top = 225: ctrl.Width = 80: ctrl.Height = 20
    
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblPrecoInicial", True)
    ctrl.Caption = "Preco Unit. Inicial:"
    ctrl.Visible = False
    ctrl.Left = 100: ctrl.Top = 210: ctrl.Width = 110: ctrl.Height = 15
    
    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtPrecoInicial", True)
    ctrl.Visible = False
    ctrl.Left = 100: ctrl.Top = 225: ctrl.Width = 100: ctrl.Height = 20
    
    ' Botão Componentes Kit
    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "cmdKitComp", True)
    ctrl.Caption = "Componentes Kit"
    ctrl.Visible = False
    ctrl.Left = 290: ctrl.Top = 220: ctrl.Width = 110: ctrl.Height = 25
    
    '=== Observação ===
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblObservacao", True)
    ctrl.Caption = "Observacao:"
    ctrl.Left = 10: ctrl.Top = 255: ctrl.Width = 80: ctrl.Height = 15
    
    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtObservacao", True)
    ctrl.Left = 10: ctrl.Top = 270: ctrl.Width = 310: ctrl.Height = 50
    ctrl.MultiLine = True
    ctrl.ScrollBars = 2 ' Vertical
    
    '=== Imagem ===
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblImagem", True)
    ctrl.Caption = "Imagem:"
    ctrl.Left = 350: ctrl.Top = 50: ctrl.Width = 60: ctrl.Height = 15
    
    Set ctrl = frm.Designer.Controls.Add("Forms.Image.1", "imgProduto", True)
    ctrl.Left = 350: ctrl.Top = 65: ctrl.Width = 100: ctrl.Height = 100
    ctrl.BorderStyle = 1
    ctrl.BackColor = RGB(230, 230, 230)
    
    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "cmdUploadImg", True)
    ctrl.Caption = "..."
    ctrl.Left = 460: ctrl.Top = 120: ctrl.Width = 30: ctrl.Height = 25
    
    '=== Lista de Produtos ===
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblLista", True)
    ctrl.Caption = "Produtos Cadastrados:"
    ctrl.Left = 10: ctrl.Top = 335: ctrl.Width = 150: ctrl.Height = 15
    
    Set ctrl = frm.Designer.Controls.Add("Forms.ListBox.1", "lstProdutos", True)
    ctrl.Left = 10: ctrl.Top = 350: ctrl.Width = 480: ctrl.Height = 150
    ctrl.ColumnCount = 3
    ctrl.ColumnWidths = "80;200;60"
    
    '=== Botões ===
    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "cmdNovo", True)
    ctrl.Caption = "Novo"
    ctrl.Left = 510: ctrl.Top = 350: ctrl.Width = 80: ctrl.Height = 25
    ctrl.BackColor = RGB(0, 128, 0)
    ctrl.ForeColor = RGB(255, 255, 255)
    
    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "cmdSalvar", True)
    ctrl.Caption = "Salvar"
    ctrl.Left = 510: ctrl.Top = 380: ctrl.Width = 80: ctrl.Height = 25
    ctrl.BackColor = RGB(0, 102, 204)
    ctrl.ForeColor = RGB(255, 255, 255)
    
    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "cmdExcluir", True)
    ctrl.Caption = "Excluir"
    ctrl.Left = 510: ctrl.Top = 410: ctrl.Width = 80: ctrl.Height = 25
    ctrl.BackColor = RGB(204, 0, 0)
    ctrl.ForeColor = RGB(255, 255, 255)
    
    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "cmdVoltar", True)
    ctrl.Caption = "Voltar"
    ctrl.Left = 510: ctrl.Top = 440: ctrl.Width = 80: ctrl.Height = 25
    
    '=== ID Oculto ===
    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtID", True)
    ctrl.Visible = False
    
    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtFotoPath", True)
    ctrl.Visible = False
    
    '=== INJETAR CODIGO VBA ===
    Call InjectCodigofrmProdutos(comp)
    
    MsgBox "Formulario frmProdutos criado com sucesso!", vbInformation, "SCRIPT 2 OK"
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

Sub InjectCodigofrmProdutos(comp As Object)
    Dim lines As String
    Dim codeMod As Object
    Set codeMod = comp.CodeModule
    
    lines = "Option Explicit" & vbCrLf
    lines = lines & "Private wsP As Worksheet" & vbCrLf
    lines = lines & "Private wsE As Worksheet" & vbCrLf
    lines = lines & "Private wsK As Worksheet" & vbCrLf
    lines = lines & "Private nID As Long" & vbCrLf
    lines = lines & "Private sPhotoPath As String" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub UserForm_Initialize()" & vbCrLf
    lines = lines & "    On Error Resume Next" & vbCrLf
    lines = lines & "    Set wsP = ThisWorkbook.Sheets(" & Chr(34) & "tblProdutos" & Chr(34) & ")" & vbCrLf
    lines = lines & "    Set wsE = ThisWorkbook.Sheets(" & Chr(34) & "tblEstoque" & Chr(34) & ")" & vbCrLf
    lines = lines & "    Set wsK = ThisWorkbook.Sheets(" & Chr(34) & "tblKitProdutos" & Chr(34) & ")" & vbCrLf
    lines = lines & "    On Error GoTo 0" & vbCrLf
    lines = lines & "    wsP.Unprotect Password:=" & Chr(34) & "Admin@123" & Chr(34) & vbCrLf
    lines = lines & "    wsE.Unprotect Password:=" & Chr(34) & "Admin@123" & Chr(34) & vbCrLf
    lines = lines & "    wsK.Unprotect Password:=" & Chr(34) & "Admin@123" & Chr(34) & vbCrLf
    lines = lines & "    Call CarregarCombos" & vbCrLf
    lines = lines & "    Call CarregarLista" & vbCrLf
    lines = lines & "    Call LimparCampos" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub CarregarCombos()" & vbCrLf
    lines = lines & "    Dim wsM As Worksheet, wsU As Worksheet" & vbCrLf
    lines = lines & "    Dim r As Long" & vbCrLf
    lines = lines & "    On Error Resume Next" & vbCrLf
    lines = lines & "    Set wsM = ThisWorkbook.Sheets(" & Chr(34) & "tblMarcas" & Chr(34) & ")" & vbCrLf
    lines = lines & "    Set wsU = ThisWorkbook.Sheets(" & Chr(34) & "tblUnidades" & Chr(34) & ")" & vbCrLf
    lines = lines & "    On Error GoTo 0" & vbCrLf
    lines = lines & "    cmbMarca.Clear" & vbCrLf
    lines = lines & "    cmbUnidade.Clear" & vbCrLf
    lines = lines & "    If Not wsM Is Nothing Then" & vbCrLf
    lines = lines & "        For r = 2 To wsM.Cells(wsM.Rows.Count, 1).End(xlUp).Row" & vbCrLf
    lines = lines & "            cmbMarca.AddItem wsM.Cells(r, 1)" & vbCrLf
    lines = lines & "        Next r" & vbCrLf
    lines = lines & "    End If" & vbCrLf
    lines = lines & "    If Not wsU Is Nothing Then" & vbCrLf
    lines = lines & "        For r = 2 To wsU.Cells(wsU.Rows.Count, 1).End(xlUp).Row" & vbCrLf
    lines = lines & "            cmbUnidade.AddItem wsU.Cells(r, 1)" & vbCrLf
    lines = lines & "        Next r" & vbCrLf
    lines = lines & "    End If" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub CarregarLista()" & vbCrLf
    lines = lines & "    Dim r As Long, sSKU As String, sNome As String, sMarca As String" & vbCrLf
    lines = lines & "    lstProdutos.Clear" & vbCrLf
    lines = lines & "    For r = 2 To wsP.Cells(wsP.Rows.Count, 1).End(xlUp).Row" & vbCrLf
    lines = lines & "        If wsP.Cells(r, 14).Value = " & Chr(34) & "Ativo" & Chr(34) & " Then" & vbCrLf
    lines = lines & "            sSKU = wsP.Cells(r, 2).Value" & vbCrLf
    lines = lines & "            sNome = wsP.Cells(r, 3).Value" & vbCrLf
    lines = lines & "            lstProdutos.AddItem sSKU" & vbCrLf
    lines = lines & "            lstProdutos.List(lstProdutos.ListCount - 1, 1) = sNome" & vbCrLf
    lines = lines & "            lstProdutos.List(lstProdutos.ListCount - 1, 2) = wsP.Cells(r, 10).Value" & vbCrLf
    lines = lines & "        End If" & vbCrLf
    lines = lines & "    Next r" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub LimparCampos()" & vbCrLf
    lines = lines & "    txtID.Value = " & Chr(34) & Chr(34) & vbCrLf
    lines = lines & "    txtSKU.Value = " & Chr(34) & Chr(34) & vbCrLf
    lines = lines & "    txtNome.Value = " & Chr(34) & Chr(34) & vbCrLf
    lines = lines & "    txtModelo.Value = " & Chr(34) & Chr(34) & vbCrLf
    lines = lines & "    txtTamanho.Value = " & Chr(34) & Chr(34) & vbCrLf
    lines = lines & "    txtCor.Value = " & Chr(34) & Chr(34) & vbCrLf
    lines = lines & "    txtObservacao.Value = " & Chr(34) & Chr(34) & vbCrLf
    lines = lines & "    chkServico.Value = False" & vbCrLf
    lines = lines & "    chkKit.Value = False" & vbCrLf
    lines = lines & "    cmbMarca.Value = " & Chr(34) & Chr(34) & vbCrLf
    lines = lines & "    cmbUnidade.Value = " & Chr(34) & Chr(34) & vbCrLf
    lines = lines & "    txtQtdInicial.Value = " & Chr(34) & Chr(34) & vbCrLf
    lines = lines & "    txtPrecoInicial.Value = " & Chr(34) & Chr(34) & vbCrLf
    lines = lines & "    txtFotoPath.Value = " & Chr(34) & Chr(34) & vbCrLf
    lines = lines & "    imgProduto.Picture = LoadPicture(" & Chr(34) & Chr(34) & ")" & vbCrLf
    lines = lines & "    lblQtdInicial.Visible = True" & vbCrLf
    lines = lines & "    txtQtdInicial.Visible = True" & vbCrLf
    lines = lines & "    lblPrecoInicial.Visible = True" & vbCrLf
    lines = lines & "    txtPrecoInicial.Visible = True" & vbCrLf
    lines = lines & "    cmdKitComp.Visible = False" & vbCrLf
    lines = lines & "    txtSKU.SetFocus" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub cmdNovo_Click()" & vbCrLf
    lines = lines & "    Call LimparCampos" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub cmdSalvar_Click()" & vbCrLf
    lines = lines & "    Dim r As Long, lastRow As Long, newRow As Long" & vbCrLf
    lines = lines & "    Dim sErro As String" & vbCrLf
    lines = lines & "    sErro = " & Chr(34) & Chr(34) & vbCrLf
    lines = lines & "    If txtSKU.Value = " & Chr(34) & Chr(34) & " Then sErro = sErro & " & Chr(34) & "- SKU obrigatorio" & Chr(34) & vbCrLf" & vbCrLf
    lines = lines & "    If txtNome.Value = " & Chr(34) & Chr(34) & " Then sErro = sErro & " & Chr(34) & "- Nome obrigatorio" & Chr(34) & vbCrLf" & vbCrLf
    lines = lines & "    If cmbMarca.Value = " & Chr(34) & Chr(34) & " Then sErro = sErro & " & Chr(34) & "- Marca obrigatoria" & Chr(34) & vbCrLf" & vbCrLf
    lines = lines & "    If cmbUnidade.Value = " & Chr(34) & Chr(34) & " Then sErro = sErro & " & Chr(34) & "- Unidade obrigatoria" & Chr(34) & vbCrLf" & vbCrLf
    lines = lines & "    If sErro <> " & Chr(34) & Chr(34) & " Then" & vbCrLf
    lines = lines & "        MsgBox sErro, vbExclamation, " & Chr(34) & "Campos Obrigatorios" & Chr(34) & vbCrLf
    lines = lines & "        Exit Sub" & vbCrLf
    lines = lines & "    End If" & vbCrLf
    lines = lines & "    lastRow = wsP.Cells(wsP.Rows.Count, 1).End(xlUp).Row" & vbCrLf
    lines = lines & "    If txtID.Value <> " & Chr(34) & Chr(34) & " Then" & vbCrLf
    lines = lines & "        r = CLng(txtID.Value)" & vbCrLf
    lines = lines & "    Else" & vbCrLf
    lines = lines & "        r = lastRow + 1" & vbCrLf
    lines = lines & "    End If" & vbCrLf
    lines = lines & "    wsP.Cells(r, 1).Value = r" & vbCrLf
    lines = lines & "    wsP.Cells(r, 2).Value = txtSKU.Value" & vbCrLf
    lines = lines & "    wsP.Cells(r, 3).Value = txtNome.Value" & vbCrLf
    lines = lines & "    wsP.Cells(r, 4).Value = txtModelo.Value" & vbCrLf
    lines = lines & "    wsP.Cells(r, 5).Value = txtTamanho.Value" & vbCrLf
    lines = lines & "    wsP.Cells(r, 6).Value = txtCor.Value" & vbCrLf
    lines = lines & "    wsP.Cells(r, 7).Value = txtObservacao.Value" & vbCrLf
    lines = lines & "    wsP.Cells(r, 8).Value = chkServico.Value" & vbCrLf
    lines = lines & "    wsP.Cells(r, 9).Value = chkKit.Value" & vbCrLf
    lines = lines & "    wsP.Cells(r, 10).Value = cmbMarca.Value" & vbCrLf
    lines = lines & "    wsP.Cells(r, 11).Value = cmbUnidade.Value" & vbCrLf
    lines = lines & "    wsP.Cells(r, 12).Value = txtFotoPath.Value" & vbCrLf
    lines = lines & "    If txtID.Value = " & Chr(34) & Chr(34) & " Then wsP.Cells(r, 13).Value = Now" & vbCrLf
    lines = lines & "    wsP.Cells(r, 14).Value = " & Chr(34) & "Ativo" & Chr(34) & vbCrLf
    lines = lines & "    If txtID.Value = " & Chr(34) & Chr(34) & " And (txtQtdInicial.Value <> " & Chr(34) & Chr(34) & " Or txtPrecoInicial.Value <> " & Chr(34) & Chr(34) & ") Then" & vbCrLf
    lines = lines & "        newRow = wsE.Cells(wsE.Rows.Count, 1).End(xlUp).Row + 1" & vbCrLf
    lines = lines & "        wsE.Cells(newRow, 1).Value = newRow" & vbCrLf
    lines = lines & "        wsE.Cells(newRow, 2).Value = r" & vbCrLf
    lines = lines & "        wsE.Cells(newRow, 3).Value = Val(Replace(txtQtdInicial.Value, " & Chr(34) & "," & Chr(34) & ", " & Chr(34) & "." & Chr(34) & "))" & vbCrLf
    lines = lines & "        wsE.Cells(newRow, 4).Value = Val(Replace(txtPrecoInicial.Value, " & Chr(34) & "," & Chr(34) & ", " & Chr(34) & "." & Chr(34) & "))" & vbCrLf
    lines = lines & "        wsE.Cells(newRow, 5).Value = Now" & vbCrLf
    lines = lines & "    End If" & vbCrLf
    lines = lines & "    wsP.Protect Password:=" & Chr(34) & "Admin@123" & Chr(34) & ", UserInterfaceOnly:=True" & vbCrLf
    lines = lines & "    wsE.Protect Password:=" & Chr(34) & "Admin@123" & Chr(34) & ", UserInterfaceOnly:=True" & vbCrLf
    lines = lines & "    MsgBox " & Chr(34) & "Produto salvo com sucesso!" & Chr(34) & ", vbInformation" & vbCrLf
    lines = lines & "    Call CarregarLista" & vbCrLf
    lines = lines & "    Call LimparCampos" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub cmdExcluir_Click()" & vbCrLf
    lines = lines & "    Dim r As Long" & vbCrLf
    lines = lines & "    If txtID.Value = " & Chr(34) & Chr(34) & " Then" & vbCrLf
    lines = lines & "        MsgBox " & Chr(34) & "Selecione um produto para excluir." & Chr(34) & ", vbExclamation" & vbCrLf
    lines = lines & "        Exit Sub" & vbCrLf
    lines = lines & "    End If" & vbCrLf
    lines = lines & "    If MsgBox(" & Chr(34) & "Deseja realmente excluir este produto?" & Chr(34) & ", vbYesNo + vbQuestion) = vbNo Then Exit Sub" & vbCrLf
    lines = lines & "    r = CLng(txtID.Value)" & vbCrLf
    lines = lines & "    wsP.Cells(r, 14).Value = " & Chr(34) & "Inativo" & Chr(34) & vbCrLf
    lines = lines & "    wsP.Protect Password:=" & Chr(34) & "Admin@123" & Chr(34) & ", UserInterfaceOnly:=True" & vbCrLf
    lines = lines & "    MsgBox " & Chr(34) & "Produto excluido com sucesso!" & Chr(34) & ", vbInformation" & vbCrLf
    lines = lines & "    Call CarregarLista" & vbCrLf
    lines = lines & "    Call LimparCampos" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub cmdVoltar_Click()" & vbCrLf
    lines = lines & "    Unload Me" & vbCrLf
    lines = lines & "    frmSubCadastros.Show" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub cmdUploadImg_Click()" & vbCrLf
    lines = lines & "    Dim sFile As String" & vbCrLf
    lines = lines & "    sFile = Application.GetOpenFilename(" & Chr(34) & "Imagens|*.jpg;*.jpeg;*.png;*.bmp" & Chr(34) & ")" & vbCrLf
    lines = lines & "    If sFile <> " & Chr(34) & "Falso" & Chr(34) & " And sFile <> " & Chr(34) & Chr(34) & " Then" & vbCrLf
    lines = lines & "        txtFotoPath.Value = sFile" & vbCrLf
    lines = lines & "        On Error Resume Next" & vbCrLf
    lines = lines & "        imgProduto.Picture = LoadPicture(sFile)" & vbCrLf
    lines = lines & "        On Error GoTo 0" & vbCrLf
    lines = lines & "    End If" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub chkKit_Change()" & vbCrLf
    lines = lines & "    cmdKitComp.Visible = chkKit.Value" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub cmdKitComp_Click()" & vbCrLf
    lines = lines & "    If txtID.Value <> " & Chr(34) & Chr(34) & " Then" & vbCrLf
    lines = lines & "        frmKitProdutos.Show" & vbCrLf
    lines = lines & "    Else" & vbCrLf
    lines = lines & "        MsgBox " & Chr(34) & "Salve o produto primeiro antes de adicionar componentes." & Chr(34) & ", vbExclamation" & vbCrLf
    lines = lines & "    End If" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub lstProdutos_Click()" & vbCrLf
    lines = lines & "    Dim i As Long, r As Long, sSKU As String" & vbCrLf
    lines = lines & "    If lstProdutos.ListIndex = -1 Then Exit Sub" & vbCrLf
    lines = lines & "    sSKU = lstProdutos.List(lstProdutos.ListIndex, 0)" & vbCrLf
    lines = lines & "    For r = 2 To wsP.Cells(wsP.Rows.Count, 1).End(xlUp).Row" & vbCrLf
    lines = lines & "        If wsP.Cells(r, 2).Value = sSKU Then" & vbCrLf
    lines = lines & "            txtID.Value = wsP.Cells(r, 1).Value" & vbCrLf
    lines = lines & "            txtSKU.Value = wsP.Cells(r, 2).Value" & vbCrLf
    lines = lines & "            txtNome.Value = wsP.Cells(r, 3).Value" & vbCrLf
    lines = lines & "            txtModelo.Value = wsP.Cells(r, 4).Value" & vbCrLf
    lines = lines & "            txtTamanho.Value = wsP.Cells(r, 5).Value" & vbCrLf
    lines = lines & "            txtCor.Value = wsP.Cells(r, 6).Value" & vbCrLf
    lines = lines & "            txtObservacao.Value = wsP.Cells(r, 7).Value" & vbCrLf
    lines = lines & "            chkServico.Value = wsP.Cells(r, 8).Value" & vbCrLf
    lines = lines & "            chkKit.Value = wsP.Cells(r, 9).Value" & vbCrLf
    lines = lines & "            cmbMarca.Value = wsP.Cells(r, 10).Value" & vbCrLf
    lines = lines & "            cmbUnidade.Value = wsP.Cells(r, 11).Value" & vbCrLf
    lines = lines & "            txtFotoPath.Value = wsP.Cells(r, 12).Value" & vbCrLf
    lines = lines & "            cmdKitComp.Visible = chkKit.Value" & vbCrLf
    lines = lines & "            lblQtdInicial.Visible = False" & vbCrLf
    lines = lines & "            txtQtdInicial.Visible = False" & vbCrLf
    lines = lines & "            lblPrecoInicial.Visible = False" & vbCrLf
    lines = lines & "            txtPrecoInicial.Visible = False" & vbCrLf
    lines = lines & "            If txtFotoPath.Value <> " & Chr(34) & Chr(34) & " Then" & vbCrLf
    lines = lines & "                On Error Resume Next" & vbCrLf
    lines = lines & "                imgProduto.Picture = LoadPicture(txtFotoPath.Value)" & vbCrLf
    lines = lines & "                On Error GoTo 0" & vbCrLf
    lines = lines & "            Else" & vbCrLf
    lines = lines & "                imgProduto.Picture = LoadPicture(" & Chr(34) & Chr(34) & ")" & vbCrLf
    lines = lines & "            End If" & vbCrLf
    lines = lines & "            Exit For" & vbCrLf
    lines = lines & "        End If" & vbCrLf
    lines = lines & "    Next r" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)" & vbCrLf
    lines = lines & "    If CloseMode = vbFormControlMenu Then" & vbCrLf
    lines = lines & "        Cancel = True" & vbCrLf
    lines = lines & "    End If" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    
    codeMod.AddFromString lines
End Sub