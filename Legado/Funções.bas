Attribute VB_Name = "Funções"
Option Explicit
'Valida e verifica a existência ou não da tag selecionada.
Public Function ValidarTag(ByVal Node As IXMLDOMNode, Tag As String)

    If Node.SelectSingleNode(Tag) Is Nothing Then

        ValidarTag = "-----------------------"
    
    Else
    
        ValidarTag = Node.SelectSingleNode(Tag).Text
    
    End If

End Function
'Valida e verifica as tags de CST ou CSOSN.
Public Function CST_ICMS(ByVal Node As IXMLDOMNode)

Dim orig$
Dim CST$

        orig = ValidarTag(Node, "imposto/ICMS//orig")
    
    If Node.SelectSingleNode("imposto/ICMS//CST") Is Nothing Then

        CST = ValidarTag(Node, "imposto/ICMS//CSOSN")
    
    Else
    
        CST = ValidarTag(Node, "imposto/ICMS//CST")
    
    End If

    CST_ICMS = orig & CST
    
End Function
'Valida e verifica a existência ou não das tags que possuem valores.
Public Function ValidarValores(ByVal Node As IXMLDOMNode, Tag As String) As Double

    If Node.SelectSingleNode(Tag) Is Nothing Then

        ValidarValores = 0
    
    Else
    
        ValidarValores = Replace(Node.SelectSingleNode(Tag).Text, ".", ",")
    
    End If

End Function
'Valida e verifica a existência ou não das tags que possuem alíquotas.
Public Function ValidarAliquota(ByVal Node As IXMLDOMNode, Tag As String) As Double

    If Node.SelectSingleNode(Tag) Is Nothing Then

        ValidarAliquota = 0
    
    Else
    
        ValidarAliquota = Replace(Node.SelectSingleNode(Tag).Text, ".", ",") / 100
    
    End If

End Function
'Desativa os elementos da macro.
Public Sub DesativarElementos()
    
    With Application
    
        .DisplayAlerts = False
        .ScreenUpdating = False
        .EnableEvents = False
        .Calculation = xlCalculationManual
    
    End With

End Sub
'Ativa os elementos da macro.
Public Sub ReativarElementos()

      With Application
    
        .DisplayAlerts = True
        .ScreenUpdating = True
        .EnableEvents = True
        .Calculation = xlCalculationAutomatic
        
    
    End With

End Sub
'Limpa as variáveis escolhidas.
Public Sub ApagarDadosNF()

    With Dados
    
            .nNF = ""
            .chNFE = ""
            .nItem = ""
            .Mod = ""
            .cUF = ""
            .natOp = ""
            .finNFe = ""
            .EmitCNPJ = ""
            .EmitxNome = ""
            .EmitIE = ""
            .EmitCRT = ""
            .DestCNPJ = ""
            .DestxNome = ""
            .DestIE = ""
            .xProd = ""
            .cProd = ""
            .NCM = ""
            .CEST = ""
            .CFOP = ""
            .cEnq = ""
            .modFrete = ""
            .nProt = ""
            .cStat = ""
            .cMotivo = ""
            .CHAVE = ""
            
            
'Variáveis do tipo variante:
            .dhEmi = ""
            .dhRecbto = ""
            .CSTICMS = ""
            .CSTIPI = ""
            .CSTPIS = ""
            .CSTCOFINS = ""
    
    
    
'Variáveis do tipo double:
            .vProd = 0
            .qCom = 0
            .vBCICMS = 0
            .pICMS = 0
            .vICMS = 0
            .vBCIPI = 0
            .pIPI = 0
            .vIPI = 0
            .vBCPIS = 0
            .pPIS = 0
            .vPis = 0
            .vBCCOFINS = 0
            .pCOFINS = 0
            .vCOFINS = 0
            .vBCTot = 0
            .vICMSTot = 0
            .vICMSDeson = 0
            .vFCP = 0
            .vProdTot = 0
            .vFrete = 0
            .vSeg = 0
            .vDesc = 0
            .vII = 0
            .vIPITot = 0
            .vPisTot = 0
            .vCOFINSTot = 0
            .vNF = 0
        
    End With
    
End Sub

'Desbloqueia todas as planilhas do sistema
Public Sub Desbloquear()

    ThisWorkbook.Unprotect Password:="ffpr2023"
    RelatórioNF.Unprotect Password:="ffpr2023"
    RelatórioCTE.Unprotect Password:="ffpr2023"
    RelatórioD.Unprotect Password:="ffpr2023"
    RelatórioComplementar.Unprotect Password:="ffpr2023"
    RelatorioPF.Unprotect Password:="ffpr2023"
    RelatorioPJ.Unprotect Password:="ffpr2023"
    
End Sub

'Bloqueia todas as planilhas do sistema
Public Sub Bloquear()

    RelatórioNF.Protect Password:="ffpr2023", AllowFiltering:=True
    RelatórioCTE.Protect Password:="ffpr2023", AllowFiltering:=True
    RelatórioD.Protect Password:="ffpr2023", AllowFiltering:=True
    RelatórioComplementar.Protect Password:="ffpr2023", AllowFiltering:=True
    RelatorioPF.Protect Password:="ffpr2023", AllowFiltering:=True
    RelatorioPJ.Protect Password:="ffpr2023", AllowFiltering:=True
    ThisWorkbook.Protect Password:="ffpr2023", Structure:=True, Windows:=True

End Sub

Function SelecionarPasta() As String

Dim pasta                   As FileDialog
Dim CAMINHO                 As String
    
' Cria o diálogo de seleção de pasta
Set pasta = Application.FileDialog(msoFileDialogFolderPicker)

With pasta
    .Title = "Selecione a pasta contendo os arquivos XML"
    .InitialFileName = Application.DefaultFilePath ' Pasta padrão inicial
    .AllowMultiSelect = False
    
    ' Se o usuário selecionou uma pasta
    If .Show = -1 Then
    
        CAMINHO = .SelectedItems(1)
        
        ' Garante que termina com barra
        If Right(CAMINHO, 1) <> "\" Then
        
            CAMINHO = CAMINHO & "\"
            
        End If
        
    Else
    
        CAMINHO = "" ' Usuário cancelou
        
    End If
    
End With

Set pasta = Nothing

SelecionarPasta = CAMINHO
    
End Function

Sub FormatarPlanilha_REINF(WS As Worksheet, UL As Long, UC As Long)


' =============================================================================
' ===== String ================================================================
' =============================================================================
Dim ultColLetra                         As String

' Converte o número da última coluna para letra
ultColLetra = Split(WS.Cells(1, UC).Address, "$")(1)

With WS
    .Range("A2:" & ultColLetra & "2").Font.Bold = True
    .Cells.RowHeight = 20
    .Range("A1").RowHeight = 115
    .Range("A2").RowHeight = 30
    .Range("A1:" & ultColLetra & "1").Interior.Color = RGB(216, 228, 223)
    .Range("A2:" & ultColLetra & "2").Interior.Color = RGB(42, 71, 52)
    .Range("A2:" & ultColLetra & "2").Font.Color = RGB(247, 248, 247)
    .Range("A2").Interior.Color = RGB(221, 238, 165)
    .Range("A2").Font.Color = RGB(42, 71, 52)
    .Cells.Font.Name = "Calibri"
    .Cells.Font.Size = 10
    .Range("A2:" & ultColLetra & "2").Font.Size = 13
    .Cells.HorizontalAlignment = xlCenter
    .Cells.VerticalAlignment = xlCenter
    
    If .AutoFilterMode = False Then .Range("A2:" & ultColLetra & UL).AutoFilter
    
    WS.Activate
    .Range("A3").Select
    ActiveWindow.FreezePanes = True
    .Range("A2").Select
    .Cells.EntireColumn.AutoFit
End With

End Sub
