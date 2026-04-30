'===============================================
' SCRIPT 1: CriarBaseDados
' via VBA Extensibility
' Cria as tabelas: tblProdutos, tblEstoque, tblKitProdutos
'===============================================
Option Explicit

Sub CriarBaseDados()
    Dim vbProj As Object
    Dim wsProdutos As Worksheet
    Dim wsEstoque As Worksheet
    Dim wsKit As Worksheet
    Dim wsLogin As Worksheet
    Dim wsExists As Boolean
    Dim s As Worksheet
    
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
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    '--- Cria/verifica planilha Login ---
    On Error Resume Next
    Set wsLogin = ThisWorkbook.Sheets("Login")
    On Error GoTo 0
    If wsLogin Is Nothing Then
        Set wsLogin = ThisWorkbook.Sheets.Add
        wsLogin.Name = "Login"
        wsLogin.Range("A1").Value = "Sistema de Login"
        wsLogin.Visible = xlSheetVisible
    Else
        wsLogin.Visible = xlSheetVisible
    End If
    
    '--- Cria tblProdutos ---
    wsExists = False
    On Error Resume Next
    Set wsProdutos = ThisWorkbook.Sheets("tblProdutos")
    wsExists = Not (wsProdutos Is Nothing)
    On Error GoTo 0
    
    If Not wsExists Then
        Set wsProdutos = ThisWorkbook.Sheets.Add(Before:=ThisWorkbook.Sheets(1))
        wsProdutos.Name = "tblProdutos"
        
        ' Cabeçalhos tblProdutos
        wsProdutos.Range("A1").Value = "ID"
        wsProdutos.Range("B1").Value = "SKU"
        wsProdutos.Range("C1").Value = "Nome"
        wsProdutos.Range("D1").Value = "Modelo"
        wsProdutos.Range("E1").Value = "Tamanho"
        wsProdutos.Range("F1").Value = "Cor"
        wsProdutos.Range("G1").Value = "Observacao"
        wsProdutos.Range("H1").Value = "EhServico"
        wsProdutos.Range("I1").Value = "EhKit"
        wsProdutos.Range("J1").Value = "MarcaID"
        wsProdutos.Range("K1").Value = "UnidadeID"
        wsProdutos.Range("L1").Value = "FotoPath"
        wsProdutos.Range("M1").Value = "DataCadastro"
        wsProdutos.Range("N1").Value = "Ativo"
        
        ' Formatação cabeçalho
        wsProdutos.Range("A1:N1").Font.Bold = True
        wsProdutos.Range("A1:N1").Interior.Color = RGB(200, 200, 200)
    End If
    
    '--- Cria tblEstoque ---
    wsExists = False
    On Error Resume Next
    Set wsEstoque = ThisWorkbook.Sheets("tblEstoque")
    wsExists = Not (wsEstoque Is Nothing)
    On Error GoTo 0
    
    If Not wsExists Then
        Set wsEstoque = ThisWorkbook.Sheets.Add(Before:=ThisWorkbook.Sheets(1))
        wsEstoque.Name = "tblEstoque"
        
        ' Cabeçalhos tblEstoque
        wsEstoque.Range("A1").Value = "ID"
        wsEstoque.Range("B1").Value = "ProdutoID"
        wsEstoque.Range("C1").Value = "Quantidade"
        wsEstoque.Range("D1").Value = "PrecoUnitario"
        wsEstoque.Range("E1").Value = "DataUltimaEntrada"
        
        ' Formatação cabeçalho
        wsEstoque.Range("A1:E1").Font.Bold = True
        wsEstoque.Range("A1:E1").Interior.Color = RGB(200, 200, 200)
    End If
    
    '--- Cria tblKitProdutos ---
    wsExists = False
    On Error Resume Next
    Set wsKit = ThisWorkbook.Sheets("tblKitProdutos")
    wsExists = Not (wsKit Is Nothing)
    On Error GoTo 0
    
    If Not wsExists Then
        Set wsKit = ThisWorkbook.Sheets.Add(Before:=ThisWorkbook.Sheets(1))
        wsKit.Name = "tblKitProdutos"
        
        ' Cabeçalhos tblKitProdutos
        wsKit.Range("A1").Value = "KitID"
        wsKit.Range("B1").Value = "ProdutoID"
        wsKit.Range("C1").Value = "Quantidade"
        
        ' Formatação cabeçalho
        wsKit.Range("A1:C1").Font.Bold = True
        wsKit.Range("A1:C1").Interior.Color = RGB(200, 200, 200)
    End If
    
    '--- Protege e oculta ---
    On Error Resume Next
    
    wsProdutos.Visible = xlSheetVeryHidden
    wsProdutos.Unprotect Password:="Admin@123"
    wsProdutos.Protect Password:="Admin@123", UserInterfaceOnly:=True
    
    wsEstoque.Visible = xlSheetVeryHidden
    wsEstoque.Unprotect Password:="Admin@123"
    wsEstoque.Protect Password:="Admin@123", UserInterfaceOnly:=True
    
    wsKit.Visible = xlSheetVeryHidden
    wsKit.Unprotect Password:="Admin@123"
    wsKit.Protect Password:="Admin@123", UserInterfaceOnly:=True
    
    On Error GoTo 0
    
    '--- Cria pasta para imagens ---
    On Error Resume Next
    MkDir "C:\Projetos\Images"
    On Error GoTo 0
    
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    
    MsgBox "Base de dados criada com sucesso!" & vbCrLf & vbCrLf & _
           "Tabelas geradas:" & vbCrLf & _
           "- tblProdutos" & vbCrLf & _
           "- tblEstoque" & vbCrLf & _
           "- tblKitProdutos" & vbCrLf & vbCrLf & _
           "Pasta criada: C:\Projetos\Images", vbInformation, "SCRIPT 1 OK"
End Sub