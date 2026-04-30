'===============================================
' SCRIPT 3: CriarfrmKitProdutos
' via VBA Extensibility
' Cria formulário popup para gerenciar componentes do Kit
'===============================================
Option Explicit

Sub CriarfrmKitProdutos()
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
    Call DeleteComponent(vbProj, "frmKitProdutos")
    
    ' Cria novo UserForm
    Set comp = vbProj.VBComponents.Add(3) ' 3 = vbext_ct_MSForm
    comp.Name = "frmKitProdutos"
    
    ' Propriedades do formulário
    comp.Properties("Caption") = "Componentes do Kit"
    comp.Properties("Width") = 550
    comp.Properties("Height") = 450
    comp.Properties("StartUpPosition") = 1
    
    Set frm = comp
    
    ' Título
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblTitulo", True)
    ctrl.Caption = "GERENCIAR COMPONENTES DO KIT"
    ctrl.Font.Size = 12
    ctrl.Font.Bold = True
    ctrl.ForeColor = RGB(0, 51, 102)
    ctrl.Left = 10: ctrl.Top = 10: ctrl.Width = 350: ctrl.Height = 20
    
    ' Lista de Componentes do Kit
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblComponentes", True)
    ctrl.Caption = "Componentes:"
    ctrl.Left = 10: ctrl.Top = 40: ctrl.Width = 80: ctrl.Height = 15
    
    Set ctrl = frm.Designer.Controls.Add("Forms.ListBox.1", "lstKit", True)
    ctrl.Left = 10: ctrl.Top = 55: ctrl.Width = 350: ctrl.Height = 150
    ctrl.ColumnCount = 3
    ctrl.ColumnWidths = "150;70;50"
    
    ' Adicionar Componente - Label Produto
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblProduto", True)
    ctrl.Caption = "Produto:"
    ctrl.Left = 10: ctrl.Top = 215: ctrl.Width = 60: ctrl.Height = 15
    
    ' ComboBox Produtos
    Set ctrl = frm.Designer.Controls.Add("Forms.ComboBox.1", "cmbProduto", True)
    ctrl.Left = 10: ctrl.Top = 230: ctrl.Width = 200: ctrl.Height = 20
    
    ' Label Quantidade
    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblQtd", True)
    ctrl.Caption = "Qtd:"
    ctrl.Left = 220: ctrl.Top = 215: ctrl.Width = 30: ctrl.Height = 15
    
    ' TextBox Quantidade
    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtQtd", True)
    ctrl.Left = 220: ctrl.Top = 230: ctrl.Width = 50: ctrl.Height = 20
    ctrl.Value = "1"
    
    ' Botão Adicionar
    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "cmdAdicionar", True)
    ctrl.Caption = "Adicionar"
    ctrl.Left = 280: ctrl.Top = 228: ctrl.Width = 80: ctrl.Height = 25
    ctrl.BackColor = RGB(0, 128, 0)
    ctrl.ForeColor = RGB(255, 255, 255)
    
    ' Botão Remover
    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "cmdRemover", True)
    ctrl.Caption = "Remover"
    ctrl.Left = 370: ctrl.Top = 228: ctrl.Width = 80: ctrl.Height = 25
    ctrl.BackColor = RGB(204, 102, 0)
    ctrl.ForeColor = RGB(255, 255, 255)
    
    ' Botão Salvar
    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "cmdSalvarKit", True)
    ctrl.Caption = "Salvar"
    ctrl.Left = 10: ctrl.Top = 270: ctrl.Width = 100: ctrl.Height = 30
    ctrl.BackColor = RGB(0, 102, 204)
    ctrl.ForeColor = RGB(255, 255, 255)
    
    ' Botão Fechar
    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "cmdFechar", True)
    ctrl.Caption = "Fechar"
    ctrl.Left = 120: ctrl.Top = 270: ctrl.Width = 100: ctrl.Height = 30
    
    ' ID Kit Atual (oculto)
    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtKitID", True)
    ctrl.Visible = False
    
    ' Injeta código VBA
    Call InjectCodigofrmKitProdutos(comp)
    
    MsgBox "Formulario frmKitProdutos criado com sucesso!", vbInformation, "SCRIPT 3 OK"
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

Sub InjectCodigofrmKitProdutos(comp As Object)
    Dim lines As String
    Dim codeMod As Object
    Set codeMod = comp.CodeModule
    
    lines = "Option Explicit" & vbCrLf
    lines = lines & "Private wsP As Worksheet" & vbCrLf
    lines = lines & "Private wsK As Worksheet" & vbCrLf
    lines = lines & "Private kitID As Long" & vbCrLf
    lines = lines & "Private aComp() As String" & vbCrLf
    lines = lines & "Private nComp As Long" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Public Sub Init(pID As Long)" & vbCrLf
    lines = lines & "    kitID = pID" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub UserForm_Initialize()" & vbCrLf
    lines = lines & "    On Error Resume Next" & vbCrLf
    lines = lines & "    Set wsP = ThisWorkbook.Sheets(" & Chr(34) & "tblProdutos" & Chr(34) & ")" & vbCrLf
    lines = lines & "    Set wsK = ThisWorkbook.Sheets(" & Chr(34) & "tblKitProdutos" & Chr(34) & ")" & vbCrLf
    lines = lines & "    On Error GoTo 0" & vbCrLf
    lines = lines & "    wsK.Unprotect Password:=" & Chr(34) & "Admin@123" & Chr(34) & vbCrLf
    lines = lines & "    kitID = Val(frmProdutos.txtID.Value)" & vbCrLf
    lines = lines & "    If kitID = 0 Then kitID = 1" & vbCrLf
    lines = lines & "    txtKitID.Value = kitID" & vbCrLf
    lines = lines & "    Call CarregarProdutos" & vbCrLf
    lines = lines & "    Call CarregarKit" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub CarregarProdutos()" & vbCrLf
    lines = lines & "    Dim r As Long, sNome As String" & vbCrLf
    lines = lines & "    cmbProduto.Clear" & vbCrLf
    lines = lines & "    For r = 2 To wsP.Cells(wsP.Rows.Count, 1).End(xlUp).Row" & vbCrLf
    lines = lines & "        If wsP.Cells(r, 14).Value = " & Chr(34) & "Ativo" & Chr(34) & " And wsP.Cells(r, 9).Value = False Then" & vbCrLf
    lines = lines & "            If wsP.Cells(r, 1).Value <> kitID Then" & vbCrLf
    lines = lines & "                sNome = wsP.Cells(r, 2).Value & " & Chr(34) & " - " & Chr(34) & " & wsP.Cells(r, 3).Value" & vbCrLf
    lines = lines & "                cmbProduto.AddItem sNome" & vbCrLf
    lines = lines & "            End If" & vbCrLf
    lines = lines & "        End If" & vbCrLf
    lines = lines & "    Next r" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub CarregarKit()" & vbCrLf
    lines = lines & "    Dim r As Long, i As Long, sProd As String, sNome As String" & vbCrLf
    lines = lines & "    lstKit.Clear" & vbCrLf
    lines = lines & "    nComp = 0" & vbCrLf
    lines = lines & "    ReDim aComp(100, 3)" & vbCrLf
    lines = lines & "    For r = 2 To wsK.Cells(wsK.Rows.Count, 1).End(xlUp).Row" & vbCrLf
    lines = lines & "        If wsK.Cells(r, 1).Value = kitID Then" & vbCrLf
    lines = lines & "            For i = 2 To wsP.Cells(wsP.Rows.Count, 1).End(xlUp).Row" & vbCrLf
    lines = lines & "                If wsP.Cells(i, 1).Value = wsK.Cells(r, 2).Value Then" & vbCrLf
    lines = lines & "                    sProd = wsP.Cells(i, 2).Value" & vbCrLf
    lines = lines & "                    sNome = wsP.Cells(i, 3).Value" & vbCrLf
    lines = lines & "                    lstKit.AddItem sProd" & vbCrLf
    lines = lines & "                    lstKit.List(lstKit.ListCount - 1, 1) = sNome" & vbCrLf
    lines = lines & "                    lstKit.List(lstKit.ListCount - 1, 2) = wsK.Cells(r, 3).Value" & vbCrLf
    lines = lines & "                    aComp(nComp, 0) = wsK.Cells(r, 2).Value" & vbCrLf
    lines = lines & "                    aComp(nComp, 1) = sProd" & vbCrLf
    lines = lines & "                    aComp(nComp, 2) = wsK.Cells(r, 3).Value" & vbCrLf
    lines = lines & "                    nComp = nComp + 1" & vbCrLf
    lines = lines & "                    Exit For" & vbCrLf
    lines = lines & "                End If" & vbCrLf
    lines = lines & "            Next i" & vbCrLf
    lines = lines & "        End If" & vbCrLf
    lines = lines & "    Next r" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub cmdAdicionar_Click()" & vbCrLf
    lines = lines & "    Dim sProd As String, sNome As String" & vbCrLf
    lines = lines & "    Dim nProdID As Long, nQtd As Double" & vbCrLf
    lines = lines & "    Dim r As Long, i As Long, j As Long" & vbCrLf
    lines = lines & "    If cmbProduto.Value = " & Chr(34) & Chr(34) & " Then" & vbCrLf
    lines = lines & "        MsgBox " & Chr(34) & "Selecione um produto." & Chr(34) & ", vbExclamation" & vbCrLf
    lines = lines & "        Exit Sub" & vbCrLf
    lines = lines & "    End If" & vbCrLf
    lines = lines & "    nQtd = Val(txtQtd.Value)" & vbCrLf
    lines = lines & "    If nQtd <= 0 Then nQtd = 1" & vbCrLf
    lines = lines & "    sProd = Left(cmbProduto.Value, InStr(cmbProduto.Value, " & Chr(34) & " - " & Chr(34) & ") - 1)" & vbCrLf
    lines = lines & "    For r = 2 To wsP.Cells(wsP.Rows.Count, 1).End(xlUp).Row" & vbCrLf
    lines = lines & "        If wsP.Cells(r, 2).Value = sProd Then" & vbCrLf
    lines = lines & "            nProdID = wsP.Cells(r, 1).Value" & vbCrLf
    lines = lines & "            sNome = wsP.Cells(r, 3).Value" & vbCrLf
    lines = lines & "            Exit For" & vbCrLf
    lines = lines & "        End If" & vbCrLf
    lines = lines & "    Next r" & vbCrLf
    lines = lines & "    For i = 0 To lstKit.ListCount - 1" & vbCrLf
    lines = lines & "        If lstKit.List(i, 0) = sProd Then" & vbCrLf
    lines = lines & "            MsgBox " & Chr(34) & "Produto ja adicionado ao kit." & Chr(34) & ", vbExclamation" & vbCrLf
    lines = lines & "            Exit Sub" & vbCrLf
    lines = lines & "        End If" & vbCrLf
    lines = lines & "    Next i" & vbCrLf
    lines = lines & "    lstKit.AddItem sProd" & vbCrLf
    lines = lines & "    lstKit.List(lstKit.ListCount - 1, 1) = sNome" & vbCrLf
    lines = lines & "    lstKit.List(lstKit.ListCount - 1, 2) = nQtd" & vbCrLf
    lines = lines & "    cmbProduto.Value = " & Chr(34) & Chr(34) & vbCrLf
    lines = lines & "    txtQtd.Value = " & Chr(34) & "1" & Chr(34) & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub cmdRemover_Click()" & vbCrLf
    lines = lines & "    Dim i As Long" & vbCrLf
    lines = lines & "    If lstKit.ListIndex = -1 Then" & vbCrLf
    lines = lines & "        MsgBox " & Chr(34) & "Selecione um componente para remover." & Chr(34) & ", vbExclamation" & vbCrLf
    lines = lines & "        Exit Sub" & vbCrLf
    lines = lines & "    End If" & vbCrLf
    lines = lines & "    i = lstKit.ListIndex" & vbCrLf
    lines = lines & "    lstKit.RemoveItem i" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub cmdSalvarKit_Click()" & vbCrLf
    lines = lines & "    Dim r As Long, i As Long, nProdID As Long, nQtd As Double" & vbCrLf
    lines = lines & "    Dim lastRow As Long" & vbCrLf
    lines = lines & "    lastRow = wsK.Cells(wsK.Rows.Count, 1).End(xlUp).Row" & vbCrLf
    lines = lines & "    For r = lastRow To 2 Step -1" & vbCrLf
    lines = lines & "        If wsK.Cells(r, 1).Value = kitID Then" & vbCrLf
    lines = lines & "            wsK.Rows(r).Delete" & vbCrLf
    lines = lines & "        End If" & vbCrLf
    lines = lines & "    Next r" & vbCrLf
    lines = lines & "    For i = 0 To lstKit.ListCount - 1" & vbCrLf
    lines = lines & "        lastRow = wsK.Cells(wsK.Rows.Count, 1).End(xlUp).Row + 1" & vbCrLf
    lines = lines & "        wsK.Cells(lastRow, 1).Value = kitID" & vbCrLf
    lines = lines & "        wsK.Cells(lastRow, 3).Value = lstKit.List(i, 2)" & vbCrLf
    lines = lines & "        For r = 2 To wsP.Cells(wsP.Rows.Count, 1).End(xlUp).Row" & vbCrLf
    lines = lines & "            If wsP.Cells(r, 2).Value = lstKit.List(i, 0) Then" & vbCrLf
    lines = lines & "                wsK.Cells(lastRow, 2).Value = wsP.Cells(r, 1).Value" & vbCrLf
    lines = lines & "                Exit For" & vbCrLf
    lines = lines & "            End If" & vbCrLf
    lines = lines & "        Next r" & vbCrLf
    lines = lines & "    Next i" & vbCrLf
    lines = lines & "    wsK.Protect Password:=" & Chr(34) & "Admin@123" & Chr(34) & ", UserInterfaceOnly:=True" & vbCrLf
    lines = lines & "    MsgBox " & Chr(34) & "Componentes do kit salvos com sucesso!" & Chr(34) & ", vbInformation" & vbCrLf
    lines = lines & "    Unload Me" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    lines = lines & vbCrLf
    
    lines = lines & "Private Sub cmdFechar_Click()" & vbCrLf
    lines = lines & "    Unload Me" & vbCrLf
    lines = lines & "End Sub" & vbCrLf
    
    codeMod.AddFromString lines
End Sub