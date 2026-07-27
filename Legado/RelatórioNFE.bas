Attribute VB_Name = "RelatórioNFE"
Option Explicit

Public Sub RelatorioXML_Pasta()

Dim FSO                 As Object
Dim pasta               As Object
Dim ARQUIVO             As Object

Dim TOTAL_ARQS          As Long
Dim ARQ_ATUAL           As Long
Dim LOTE_ATUAL          As Long
Dim TAMANHO_LOTE        As Long
Dim INICIO_LOTE         As Long
Dim FIM_LOTE            As Long

Dim INI                 As Date

Dim CONTINUAR           As VbMsgBoxResult

Dim ARQUIVOS_XML        As Collection

Dim CAMINHO_PASTA       As String
Dim DT_EMISSÃO          As String

TAMANHO_LOTE = 15000

' Criar objetos
Set FSO = CreateObject("Scripting.FileSystemObject")
Set ARQUIVOS_XML = New Collection

'Chama a macro para desativar elementos
Call DesativarElementos
Call Desbloquear

On Error GoTo erro:

    ' Selecionar pasta ao invés de arquivos individuais
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Selecione a pasta contendo os arquivos XML"
        .AllowMultiSelect = False
        
        If .Show = -1 Then
        
            CAMINHO_PASTA = .SelectedItems(1)
            
        Else
        
            Call Bloquear
            Call ReativarElementos
            
            Exit Sub
            
        End If
        
    End With
    
    ' Coletar todos os arquivos XML da pasta
    Set pasta = FSO.GetFolder(CAMINHO_PASTA)
    
    Application.StatusBar = "Coletando arquivos XML..."
    
    For Each ARQUIVO In pasta.Files
    
        If LCase(Right(ARQUIVO.Name, 4)) = ".xml" Then
        
            ARQUIVOS_XML.Add ARQUIVO.Path
            
        End If
        
    Next ARQUIVO
    
    TOTAL_ARQS = ARQUIVOS_XML.Count
    
    If TOTAL_ARQS = 0 Then
    
        MsgBox "Nenhum arquivo XML encontrado na pasta selecionada.", vbExclamation
        
        Call Bloquear
        Call ReativarElementos
        
        Exit Sub
        
    End If
    
    ' Informar sobre o processamento
    MsgBox "Encontrados " & TOTAL_ARQS & " arquivos XML." & vbCrLf & _
           "Serão processados em lotes de " & TAMANHO_LOTE & " arquivos." & vbCrLf & _
           "Número de lotes: " & Application.WorksheetFunction.RoundUp(TOTAL_ARQS / TAMANHO_LOTE, 0), _
           vbInformation, "Processamento em Lotes"
    
    INI = Now
    
    ' Processar em lotes
    For LOTE_ATUAL = 1 To Application.WorksheetFunction.RoundUp(TOTAL_ARQS / TAMANHO_LOTE, 0)
        
        INICIO_LOTE = ((LOTE_ATUAL - 1) * TAMANHO_LOTE) + 1
        FIM_LOTE = Application.WorksheetFunction.Min(INICIO_LOTE + TAMANHO_LOTE - 1, TOTAL_ARQS)
        
        Application.StatusBar = "Processando lote " & LOTE_ATUAL & " - Arquivos " & INICIO_LOTE & " a " & FIM_LOTE
        
        ' Processar arquivos do lote atual
        For ARQ_ATUAL = INICIO_LOTE To FIM_LOTE
            
            Call PROCESSAR_XML(ARQUIVOS_XML(ARQ_ATUAL))
            
            ' Atualizar barra de status periodicamente
            If ARQ_ATUAL Mod 100 = 0 Then
            
                Application.StatusBar = "Lote " & LOTE_ATUAL & " - Processando arquivo " & (ARQ_ATUAL - INICIO_LOTE + 1) & " de " & (FIM_LOTE - INICIO_LOTE + 1)
            
            End If
            
        Next ARQ_ATUAL
        
        ' Perguntar se deseja continuar para o próximo lote
        If LOTE_ATUAL < Application.WorksheetFunction.RoundUp(TOTAL_ARQS / TAMANHO_LOTE, 0) Then
        
            CONTINUAR = MsgBox("Lote " & LOTE_ATUAL & " concluído!" & vbCrLf & _
                               "Arquivos processados: " & FIM_LOTE & " de " & TOTAL_ARQS & vbCrLf & _
                               "Deseja continuar com o próximo lote?", _
                               vbYesNo + vbQuestion, "Continuar?")
            
            If CONTINUAR = vbNo Then Exit For
            
        End If
        
    Next LOTE_ATUAL
    
    Application.StatusBar = False
    
    ' Aplicar formatação final
    Call FORMATAR_PLANILHA
    
    ' Mensagem final
    MsgBox "Processamento concluído!" & vbCrLf & _
           "Total de arquivos processados: " & FIM_LOTE & " de " & TOTAL_ARQS & vbCrLf & _
           "Tempo total: " & Format(Now - INI, "hh:mm:ss"), _
           vbInformation, "Concluído!"

Call Bloquear
Call ReativarElementos

Exit Sub

erro:

Application.StatusBar = False

MsgBox "Erro no processamento: " & Err.Description, vbCritical

Call Bloquear
Call ReativarElementos

End Sub

' ============================================================
'  PROCESSAR_XML - Adaptado para Microsoft XML, v6.0
'  Biblioteca: MSXML2.DOMDocument60
' ============================================================
'
'  RESUMO DAS ALTERAÇÕES:
'  [CORREÇÃO CRÍTICA 1] NFe nunca era instanciado com "New" - objeto era Nothing
'  [CORREÇÃO CRÍTICA 2] ".Text" indevido em ValidarTag(CHAVE,"//dEmi") - ValidarTag já retorna String
'  [CORREÇÃO CRÍTICA 3] infAdFisco e infCpl ambos gravavam em .Offset(,104) - segundo corrigido para .Offset(,105)
'  [MELHORIA v6.0 - 1]  NFe.async = False          -> carregamento síncrono garantido
'  [MELHORIA v6.0 - 2]  NFe.validateOnParse = False -> evita falhas em XMLs sem schema local
'  [MELHORIA v6.0 - 3]  setProperty "SelectionLanguage","XPath" -> força XPath explícito
'  [MELHORIA v6.0 - 4]  Tratamento do namespace padrão da NF-e (xmlns="...portalfiscal...")
'                        O MSXML v6.0 é rigorosamente namespace-aware: sem remoção do namespace,
'                        todos os XPath como "//det", "//nNF", etc. retornariam Nothing.
'                        Solução: ler o arquivo como String, remover a declaração de namespace
'                        e carregar via loadXML (em vez de Load direto no arquivo).
'  [MELHORIA v6.0 - 5]  Verificação de erro pós-carga via NFe.parseError
'  [MELHORIA v6.0 - 6]  Tipos declarados com prefixo MSXML2 completo para Early Binding correto
'  [MELHORIA v6.0 - 7]  Set NFe = Nothing no encerramento (liberação explícita de memória)
' ============================================================

Private Sub PROCESSAR_XML(CAMINHO_ARQUIVO As String)

' ---- [MELHORIA v6.0 - 6] Tipos com prefixo MSXML2 completo ----
Dim NFe                 As MSXML2.DOMDocument60

Dim PRODUTOS            As MSXML2.IXMLDOMNodeList
Dim CHAVES              As MSXML2.IXMLDOMNodeList

Dim PRODUTO             As MSXML2.IXMLDOMNode
Dim CHAVE               As MSXML2.IXMLDOMNode

Dim DT_EMISSÃO          As String

' ---- [MELHORIA v6.0 - 4] Variáveis para leitura e limpeza do XML ----
Dim sXML                As String
Dim iFile               As Integer

' ---- [CORREÇÃO CRÍTICA 1] Instanciar o objeto (antes era Nothing) ----
Set NFe = New MSXML2.DOMDocument60

' ---- [MELHORIA v6.0 - 1 / 2 / 3] Configurações do DOMDocument60 ----
NFe.async = False
NFe.validateOnParse = False
NFe.SetProperty "SelectionLanguage", "XPath"

' ---- [MELHORIA v6.0 - 4] Ler arquivo, remover namespace e carregar via loadXML ----
'
'  Por que isso é necessário?
'  O MSXML v6.0 (ao contrário do v3.0) respeita namespaces XML rigorosamente.
'  Arquivos NF-e possuem: xmlns="http://www.portalfiscal.inf.br/nfe"
'  Com esse namespace ativo, uma query XPath como "//det" não encontra nada
'  porque os elementos pertencem ao namespace da NF-e, não ao namespace vazio.
'  A solução mais prática (sem reescrever todos os XPaths) é remover a
'  declaração de namespace do XML antes de carregá-lo.
'
iFile = FreeFile
Open CAMINHO_ARQUIVO For Input As #iFile
sXML = Input(LOF(iFile), iFile)
Close #iFile

sXML = Replace(sXML, " xmlns=""http://www.portalfiscal.inf.br/nfe""", "")

' ---- [MELHORIA v6.0 - 5] Carregar e verificar erros de parse ----
If Not NFe.LoadXML(sXML) Then
    MsgBox "Erro ao carregar o XML:" & vbCrLf & _
           CAMINHO_ARQUIVO & vbCrLf & vbCrLf & _
           "Motivo: " & NFe.parseError.reason, vbCritical, "Erro de Leitura XML"
    GoTo CleanUp
End If

Set PRODUTOS = NFe.SelectNodes("//det")
Set CHAVES = NFe.SelectNodes("//infNFe")

If PRODUTOS.Length <> 0 Then

    For Each PRODUTO In PRODUTOS

        For Each CHAVE In CHAVES

            With RelatórioNF.Range("A" & Rows.Count).End(xlUp).Offset(1)

                'Passo 03: Coletar as informações da NF (nNF, dhEmi, chNFe)
                .Value = NFe.SelectSingleNode("//nNF").Text

                DT_EMISSÃO = Left(ValidarTag(CHAVE, "//dhEmi"), 10)

                ' ---- [CORREÇÃO CRÍTICA 2] Removido ".Text" indevido ----
                ' ValidarTag já retorna String; chamar .Text em String causa erro em runtime
                If DT_EMISSÃO = "-----------------------" Then DT_EMISSÃO = Left(ValidarTag(CHAVE, "//dEmi"), 10)

                .Offset(, 1).Value = DT_EMISSÃO
                .Offset(, 2).Value = Left(ValidarTag(CHAVE, "//dhRecbto"), 10)
                .Offset(, 3).Value = "'" & Right(NFe.SelectSingleNode("//@Id").Text, 44)
                .Offset(, 4).Value = ValidarTag(PRODUTO, "@nItem")

                If NFe.SelectSingleNode("//mod").Text = 55 Then

                    .Offset(, 5).Value = "55 (NF-e)"

                ElseIf NFe.SelectSingleNode("//mod").Text = 65 Then

                    .Offset(, 5).Value = "65 (NFC-e)"

                End If

                .Offset(, 6).Value = NFe.SelectSingleNode("//cUF").Text
                .Offset(, 7).Value = UCase(NFe.SelectSingleNode("//natOp").Text)

                If NFe.SelectSingleNode("//finNFe").Text = 1 Then

                    .Offset(, 8).Value = "1 - NFe Normal"

                ElseIf NFe.SelectSingleNode("//finNFe").Text = 2 Then

                    .Offset(, 8).Value = "2 - NFe Complementar"

                ElseIf NFe.SelectSingleNode("//finNFe").Text = 3 Then

                    .Offset(, 8).Value = "3 - NFe de Ajuste"

                ElseIf NFe.SelectSingleNode("//finNFe").Text = 4 Then

                    .Offset(, 8).Value = "4 - Devolução/Retorno"

                End If

                .Offset(, 9).Value = "'" & Format(NFe.SelectSingleNode("//emit/CNPJ").Text, "00\.000\.000\/0000-00")
                .Offset(, 10).Value = UCase(NFe.SelectSingleNode("//emit/xNome").Text)
                .Offset(, 11).Value = "'" & ValidarTag(CHAVE, "emit/IE")

                If NFe.SelectSingleNode("//emit/CRT").Text = 1 Then

                    .Offset(, 12).Value = "1 - Simples Nacional"

                ElseIf NFe.SelectSingleNode("//emit/CRT").Text = 2 Then

                    .Offset(, 12).Value = "2 - Simples Nacional - Excesso de Sublimite de Receita Bruta"

                ElseIf NFe.SelectSingleNode("//emit/CRT").Text = 3 Then

                    .Offset(, 12).Value = "3 - Regime Normal"

                End If

                .Offset(, 13).Value = "'" & Format(ValidarTag(CHAVE, "dest/CNPJ"), "00\.000\.000\/0000-00")
                .Offset(, 14).Value = UCase(NFe.SelectSingleNode("//dest/xNome").Text)
                .Offset(, 15).Value = "'" & ValidarTag(CHAVE, "dest/IE")


                'Passo 04: Coletar as informações dos Produtos
                .Offset(, 16).Value = "'" & PRODUTO.SelectSingleNode("prod/xProd").Text
                .Offset(, 17).Value = PRODUTO.SelectSingleNode("prod/cProd").Text
                .Offset(, 18).Value = Format(PRODUTO.SelectSingleNode("prod/NCM").Text, "0000\.00\.00")
                .Offset(, 19).Value = Format(ValidarTag(PRODUTO, "prod/CEST"), "00\.000\.00")
                .Offset(, 20).Value = ValidarTag(PRODUTO, "prod/CFOP")
                .Offset(, 21).Value = ValidarValores(PRODUTO, "prod/vProd")
                .Offset(, 22).Value = ValidarValores(PRODUTO, "prod/qCom")
                .Offset(, 23).Value = "'" & ValidarTag(PRODUTO, "prod/uCom")
                .Offset(, 24).Value = "'" & CST_ICMS(PRODUTO)
                .Offset(, 25).Value = ValidarValores(PRODUTO, "imposto/ICMS//vBC")
                .Offset(, 26).Value = ValidarAliquota(PRODUTO, "imposto/ICMS//pICMS")
                .Offset(, 27).Value = ValidarValores(PRODUTO, "imposto/ICMS//vICMS")
                .Offset(, 28).Value = ValidarTag(PRODUTO, "imposto/IPI/cEnq")

                If ValidarTag(PRODUTO, "imposto/IPI/IPITrib/CST") = "00" Then

                    .Offset(, 29).Value = "00 - Entrada com Recuperação de Crédito"

                ElseIf ValidarTag(PRODUTO, "imposto/IPI/IPITrib/CST") = "49" Then

                    .Offset(, 29).Value = "49 - Outras Entradas"

                ElseIf ValidarTag(PRODUTO, "imposto/IPI/IPITrib/CST") = "50" Then

                    .Offset(, 29).Value = "50 - Saída Tributada"

                ElseIf ValidarTag(PRODUTO, "imposto/IPI/IPITrib/CST") = "99" Then

                    .Offset(, 29).Value = "99 - Outras Saídas"

                Else

                    .Offset(, 29).Value = ValidarTag(PRODUTO, "imposto/IPI/IPITrib/CST")

                End If

                .Offset(, 30).Value = ValidarValores(PRODUTO, "imposto/IPI//vBC")
                .Offset(, 31).Value = ValidarAliquota(PRODUTO, "imposto/IPI//pIPI")
                .Offset(, 32).Value = ValidarValores(PRODUTO, "imposto/IPI/vIPI")

                If ValidarTag(PRODUTO, "imposto/PIS//CST") = "01" Then

                    .Offset(, 33).Value = "01 - Operação Tributável - Alíquota Normal"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "02" Then

                    .Offset(, 33).Value = "02 - Operação Tributável - Alíquota Diferenciada"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "03" Then

                    .Offset(, 33).Value = "03 - Operação Tributável - Base de Calculo = Quantidade Vendida x Alíquota por Unidade de Produto"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "04" Then

                    .Offset(, 33).Value = "04 - Operação Tributável - Tributação Monofásica"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "05" Then

                    .Offset(, 33).Value = "05 - Operação Tributável (ST)"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "06" Then

                    .Offset(, 33).Value = "06 - Operação Tributável - Alíquota Zero"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "07" Then

                    .Offset(, 33).Value = "07 - Operação Isenta da Contribuição"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "08" Then

                    .Offset(, 33).Value = "08 - Operação Sem Incidência da Contribuição"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "09" Then

                    .Offset(, 33).Value = "09 - Operação com Suspensão da Contribuição"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "49" Then

                    .Offset(, 33).Value = "49 - Outras Operações de Saída"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "50" Then

                    .Offset(, 33).Value = "50 - Operação com Direito a Crédito Tributada no Mercado Interno"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "51" Then

                    .Offset(, 33).Value = "51 - Operação com Direito a Crédito NÃO Tributada no Mercado Interno"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "52" Then

                    .Offset(, 33).Value = "52 - Operação com Direito a Crédito - Receita de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "53" Then

                    .Offset(, 33).Value = "53 - Operação com Direito a Crédito - Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "54" Then

                    .Offset(, 33).Value = "54 - Operação com Direito a Crédito - Vinculada a Receitas Tributadas no Mercado Interno e de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "55" Then

                    .Offset(, 33).Value = "55 - Operação com Direito a Crédito - Vinculada a Receitas Não-Tributadas no Mercado Interno e de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "56" Then

                    .Offset(, 33).Value = "56 - Operação com Direito a Crédito - Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno, e de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "60" Then

                    .Offset(, 33).Value = "60 - Crédito Presumido - Operação de Aquisição Vinculada Exclusivamente a Receita Tributada no Mercado Interno"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "61" Then

                    .Offset(, 33).Value = "61 - Crédito Presumido - Operação de Aquisição Vinculada Exclusivamente a Receita Não-Tributada no Mercado Interno"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "62" Then

                    .Offset(, 33).Value = "62 - Crédito Presumido - Operação de Aquisição Vinculada Exclusivamente a Receita de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "63" Then

                    .Offset(, 33).Value = "63 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "64" Then

                    .Offset(, 33).Value = "64 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Tributadas no Mercado Interno e de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "65" Then

                    .Offset(, 33).Value = "65 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Não-Tributadas no Mercado Interno e de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "66" Then

                    .Offset(, 33).Value = "66 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno, e de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "67" Then

                    .Offset(, 33).Value = "67 - Crédito Presumido - Outras Operações"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "70" Then

                    .Offset(, 33).Value = "70 - Operação de Aquisição sem Direito a Crédito"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "71" Then

                    .Offset(, 33).Value = "71 - Operação de Aquisição com Isenção"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "72" Then

                    .Offset(, 33).Value = "72 - Operação de Aquisição com Suspensão"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "73" Then

                    .Offset(, 33).Value = "73 - Operação de Aquisição a Alíquota Zero"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "74" Then

                    .Offset(, 33).Value = "74 - Operação de Aquisição sem Incidência da Contribuição"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "75" Then

                    .Offset(, 33).Value = "75 - Operação de Aquisição por Substituição Tributária"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "98" Then

                    .Offset(, 33).Value = "98 - Outras Operações de Entrada"

                ElseIf ValidarTag(PRODUTO, "imposto/PIS//CST") = "99" Then

                    .Offset(, 33).Value = "99 - Outras Operações"

                Else

                    .Offset(, 33).Value = ValidarTag(PRODUTO, "imposto/PIS//CST")

                End If

                .Offset(, 34).Value = ValidarValores(PRODUTO, "imposto/PIS//vBC")
                .Offset(, 35).Value = ValidarAliquota(PRODUTO, "imposto/PIS//pPIS")
                .Offset(, 36).Value = ValidarValores(PRODUTO, "imposto/PIS//vPIS")

                If ValidarTag(PRODUTO, "imposto/COFINS//CST") = "01" Then

                    .Offset(, 37).Value = "01 - Operação Tributável - Alíquota Normal"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "02" Then

                    .Offset(, 37).Value = "02 - Operação Tributável - Alíquota Diferenciada"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "03" Then

                    .Offset(, 37).Value = "03 - Operação Tributável - Base de Calculo = Quantidade Vendida x Alíquota por Unidade de Produto"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "04" Then

                    .Offset(, 37).Value = "04 - Operação Tributável - Tributação Monofásica"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "05" Then

                    .Offset(, 37).Value = "05 - Operação Tributável (ST)"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "06" Then

                    .Offset(, 37).Value = "06 - Operação Tributável - Alíquota Zero"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "07" Then

                    .Offset(, 37).Value = "07 - Operação Isenta da Contribuição"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "08" Then

                    .Offset(, 37).Value = "08 - Operação Sem Incidência da contribuição"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "09" Then

                    .Offset(, 37).Value = "09 - Operação com suspensão da contribuição"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "49" Then

                    .Offset(, 37).Value = "49 - Outras Operações de Saída"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "50" Then

                    .Offset(, 37).Value = "50 - Operação com Direito a Crédito Tributada no Mercado Interno"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "51" Then

                    .Offset(, 37).Value = "51 - Operação com Direito a Crédito NÃO Tributada no Mercado Interno"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "52" Then

                    .Offset(, 37).Value = "52 - Operação com Direito a Crédito - Receita de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "53" Then

                    .Offset(, 37).Value = "53 - Operação com Direito a Crédito - Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "54" Then

                    .Offset(, 37).Value = "54 - Operação com Direito a Crédito - Vinculada a Receitas Tributadas no Mercado Interno e de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "55" Then

                    .Offset(, 37).Value = "55 - Operação com Direito a Crédito - Vinculada a Receitas Não-Tributadas no Mercado Interno e de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "56" Then

                    .Offset(, 37).Value = "56 - Operação com Direito a Crédito - Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno, e de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "60" Then

                    .Offset(, 37).Value = "60 - Crédito Presumido - Operação de Aquisição Vinculada Exclusivamente a Receita Tributada no Mercado Interno"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "61" Then

                    .Offset(, 37).Value = "61 - Crédito Presumido - Operação de Aquisição Vinculada Exclusivamente a Receita Não-Tributada no Mercado Interno"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "62" Then

                    .Offset(, 37).Value = "62 - Crédito Presumido - Operação de Aquisição Vinculada Exclusivamente a Receita de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "63" Then

                    .Offset(, 37).Value = "63 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "64" Then

                    .Offset(, 37).Value = "64 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Tributadas no Mercado Interno e de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "65" Then

                    .Offset(, 37).Value = "65 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Não-Tributadas no Mercado Interno e de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "66" Then

                    .Offset(, 37).Value = "66 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno, e de Exportação"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "67" Then

                    .Offset(, 37).Value = "67 - Crédito Presumido - Outras Operações"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "70" Then

                    .Offset(, 37).Value = "70 - Operação de Aquisição sem Direito a Crédito"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "71" Then

                    .Offset(, 37).Value = "71 - Operação de Aquisição com Isenção"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "72" Then

                    .Offset(, 37).Value = "72 - Operação de Aquisição com Suspensão"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "73" Then

                    .Offset(, 37).Value = "73 - Operação de Aquisição a Alíquota Zero"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "74" Then

                    .Offset(, 37).Value = "74 - Operação de Aquisição sem Incidência da Contribuição"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "75" Then

                    .Offset(, 37).Value = "75 - Operação de Aquisição por Substituição Tributária"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "98" Then

                    .Offset(, 37).Value = "98 - Outras Operações de Entrada"

                ElseIf ValidarTag(PRODUTO, "imposto/COFINS//CST") = "99" Then

                    .Offset(, 37).Value = "99 - Outras Operações"

                Else

                    .Offset(, 37).Value = ValidarTag(PRODUTO, "imposto/COFINS//CST")

                End If

                .Offset(, 38).Value = ValidarValores(PRODUTO, "imposto/COFINS//vBC")
                .Offset(, 39).Value = ValidarAliquota(PRODUTO, "imposto/COFINS//pCOFINS")
                .Offset(, 40).Value = ValidarValores(PRODUTO, "imposto/COFINS//vCOFINS")
                .Offset(, 41).Value = NFe.SelectSingleNode("//ICMSTot/vBC").Text
                .Offset(, 42).Value = NFe.SelectSingleNode("//ICMSTot/vICMS").Text
                .Offset(, 43).Value = ValidarTag(CHAVE, "//ICMSTot/vICMSDeson")
                .Offset(, 44).Value = ValidarTag(CHAVE, "total/ICMSTot/vFCP")
                .Offset(, 45).Value = NFe.SelectSingleNode("//ICMSTot/vProd").Text
                .Offset(, 46).Value = NFe.SelectSingleNode("//ICMSTot/vFrete").Text
                .Offset(, 47).Value = NFe.SelectSingleNode("//ICMSTot/vSeg").Text
                .Offset(, 48).Value = NFe.SelectSingleNode("//ICMSTot/vDesc").Text
                .Offset(, 49).Value = NFe.SelectSingleNode("//ICMSTot/vII").Text
                .Offset(, 50).Value = NFe.SelectSingleNode("//ICMSTot/vIPI").Text
                .Offset(, 51).Value = NFe.SelectSingleNode("//ICMSTot/vPIS").Text
                .Offset(, 52).Value = NFe.SelectSingleNode("//ICMSTot/vCOFINS").Text
                .Offset(, 53).Value = NFe.SelectSingleNode("//ICMSTot/vNF").Text

                If NFe.SelectSingleNode("//modFrete").Text = 0 Then

                    .Offset(, 54).Value = "0- Contratação do Frete por Conta do Remetente (CIF)"

                ElseIf NFe.SelectSingleNode("//modFrete").Text = 1 Then

                    .Offset(, 54).Value = "1- Contratação do Frete por Conta do Destinatário/Remetente (FOB)"

                ElseIf NFe.SelectSingleNode("//modFrete").Text = 2 Then

                    .Offset(, 54).Value = "2- Contratação do Frete por Conta de Terceiros"

                ElseIf NFe.SelectSingleNode("//modFrete").Text = 3 Then

                    .Offset(, 54).Value = "3- Transporte Próprio por Conta do Remetente"

                ElseIf NFe.SelectSingleNode("//modFrete").Text = 4 Then

                    .Offset(, 54).Value = "4- Transporte Próprio por Conta do Destinatário"

                ElseIf NFe.SelectSingleNode("//modFrete").Text = 9 Then

                    .Offset(, 54).Value = "9- Sem Ocorrência de Transporte"

                End If

                .Offset(, 55).Value = ValidarTag(CHAVE, "//nProt")
                .Offset(, 56).Value = ValidarTag(CHAVE, "//cStat")
                .Offset(, 57).Value = ValidarTag(CHAVE, "//xMotivo")
                .Offset(, 58).Value = ValidarTag(CHAVE, "//vICMSDeson")
                .Offset(, 59).Value = ValidarTag(CHAVE, "//cBenef")

                If InStr(1, ValidarTag(CHAVE, "//infCpl"), "RATEIO", vbTextCompare) > 0 Then

                    .Offset(, 60).Value = "SIM"
                    .Offset(, 60).Interior.Color = RGB(221, 238, 165)

                Else

                    .Offset(, 60).Value = "NÃO"
                    .Offset(, 60).Interior.Color = RGB(255, 59, 59)

                End If

                If ValidarTag(CHAVE, "//tpAmb") = 1 Then

                    .Offset(, 61).Value = "1 - Produção"

                ElseIf ValidarTag(CHAVE, "//tpAmb") = 2 Then

                    .Offset(, 61).Value = "2 - Homologação"

                Else

                    .Offset(, 61).Value = ValidarTag(CHAVE, "//tpAmb")

                End If

                .Offset(, 62).Value = ValidarTag(CHAVE, "//DI/nDI")
                .Offset(, 63).Value = ValidarTag(CHAVE, "//DI/dDI")
                .Offset(, 64).Value = ValidarTag(CHAVE, "//DI/xLocDesemb")
                .Offset(, 65).Value = ValidarTag(CHAVE, "//DI/UFDesemb")
                .Offset(, 66).Value = ValidarTag(CHAVE, "//DI/dDesemb")

                If ValidarTag(CHAVE, "//DI/tpViaTransp") = 1 Then

                    .Offset(, 67).Value = "1 - Marítima"

                ElseIf ValidarTag(CHAVE, "//DI/tpViaTransp") = 2 Then

                    .Offset(, 67).Value = "2 - Fluvial"

                ElseIf ValidarTag(CHAVE, "//DI/tpViaTransp") = 3 Then

                    .Offset(, 67).Value = "3 - Lacustre"

                ElseIf ValidarTag(CHAVE, "//DI/tpViaTransp") = 4 Then

                    .Offset(, 67).Value = "4 - Aérea"

                ElseIf ValidarTag(CHAVE, "//DI/tpViaTransp") = 5 Then

                    .Offset(, 67).Value = "5 - Postal"

                ElseIf ValidarTag(CHAVE, "//DI/tpViaTransp") = 6 Then

                    .Offset(, 67).Value = "6 - Ferroviaria"

                ElseIf ValidarTag(CHAVE, "//DI/tpViaTransp") = 7 Then

                    .Offset(, 67).Value = "7 - Rodoviária"

                ElseIf ValidarTag(CHAVE, "//DI/tpViaTransp") = 8 Then

                    .Offset(, 67).Value = "8 - Conduto / Rede Transmissão"

                ElseIf ValidarTag(CHAVE, "//DI/tpViaTransp") = 9 Then

                    .Offset(, 67).Value = "9 - Meios Próprios"

                ElseIf ValidarTag(CHAVE, "//DI/tpViaTransp") = 10 Then

                    .Offset(, 67).Value = "10 - Entrada / Saída Ficta"

                ElseIf ValidarTag(CHAVE, "//DI/tpViaTransp") = 11 Then

                    .Offset(, 67).Value = "11 - Courier"

                ElseIf ValidarTag(CHAVE, "//DI/tpViaTransp") = 12 Then

                    .Offset(, 67).Value = "12 - Em Mãos"

                ElseIf ValidarTag(CHAVE, "//DI/tpViaTransp") = 13 Then

                    .Offset(, 67).Value = "13 - Por Reboque"

                End If

                .Offset(, 68).Value = ValidarTag(CHAVE, "//DI/vAFRMM")

                If ValidarTag(CHAVE, "//DI/tpIntermedio") = 0 Then

                    .Offset(, 69).Value = "0 - Operação Sem Intermediador"

                ElseIf ValidarTag(CHAVE, "//DI/tpIntermedio") = 1 Then

                    .Offset(, 69).Value = "1 - Operação em Site ou Plataforma de Terceiros"

                ElseIf ValidarTag(CHAVE, "//DI/tpIntermedio") = 2 Then

                    .Offset(, 69).Value = "2 - Operação Não Presencial (INTERNET)"

                ElseIf ValidarTag(CHAVE, "//DI/tpIntermedio") = 3 Then

                    .Offset(, 69).Value = "3 - Operação Não Presencial (TELEATENDIMENTO)"

                ElseIf ValidarTag(CHAVE, "//DI/tpIntermedio") = 4 Then

                    .Offset(, 69).Value = "4 - NFC-e e Operação com Entrega em Domicílio"

                ElseIf ValidarTag(CHAVE, "//DI/tpIntermedio") = 9 Then

                    .Offset(, 69).Value = "9 - Operação Não Presencial (OUTROS)"

                End If

                .Offset(, 70).Value = ValidarTag(CHAVE, "//DI/CNPJ")
                .Offset(, 71).Value = ValidarTag(CHAVE, "//DI/cExportador")
                .Offset(, 72).Value = ValidarTag(CHAVE, "//adi/nAdicao")
                .Offset(, 73).Value = ValidarTag(CHAVE, "//adi/nSeqAdic")
                .Offset(, 74).Value = ValidarTag(CHAVE, "//adi/cFabricante")

                If ValidarTag(CHAVE, "//tpEmis") = 1 Then

                    .Offset(, 75).Value = "1 - Emissão Normal (não em contingência)"

                ElseIf ValidarTag(CHAVE, "//tpEmis") = 2 Then

                    .Offset(, 75).Value = "2 - Contingência FS-IA, com impressão do DANFE em formulário de segurança"

                ElseIf ValidarTag(CHAVE, "//tpEmis") = 3 Then

                    .Offset(, 75).Value = "3 - Contingência SCAN (Sistema de Contingência do Ambiente Nacional)"

                ElseIf ValidarTag(CHAVE, "//tpEmis") = 4 Then

                    .Offset(, 75).Value = "4 - Contingência DPEC (Declaração Prévia da Emissão em Contingência)"

                ElseIf ValidarTag(CHAVE, "//tpEmis") = 5 Then

                    .Offset(, 75).Value = "5 - Contingência FS-DA, com impressão do DANFE em formulário de segurança"

                ElseIf ValidarTag(CHAVE, "//tpEmis") = 6 Then

                    .Offset(, 75).Value = "6 - Contingência SVC-AN (SEFAZ Virtual de Contingência do AN)"

                ElseIf ValidarTag(CHAVE, "//tpEmis") = 7 Then

                    .Offset(, 75).Value = "7 - Contingência SVC-RS (SEFAZ Virtual de Contingência do RS)"

                End If

                .Offset(, 76).Value = ValidarTag(CHAVE, "//IBSCBS/CST")
                .Offset(, 77).Value = ValidarTag(CHAVE, "//IBSCBS/cClassTrib")
                .Offset(, 78).Value = ValidarTag(CHAVE, "//IBSCBS/gIBSCBS/vBC")
                .Offset(, 79).Value = ValidarTag(CHAVE, "//IBSCBS/gIBSCBS/gIBSUF/pIBSUF")
                .Offset(, 80).Value = ValidarTag(CHAVE, "//IBSCBS/gIBSCBS/gIBSUF/gDevTrib/vDevTrib")
                .Offset(, 81).Value = ValidarTag(CHAVE, "//IBSCBS/gIBSCBS/gIBSUF/vIBSUF")
                .Offset(, 82).Value = ValidarTag(CHAVE, "//IBSCBS/gIBSCBS/gIBSMun/pIBSMun")
                .Offset(, 83).Value = ValidarTag(CHAVE, "//IBSCBS/gIBSCBS/gIBSMun/gDevTrib/vDevTrib")
                .Offset(, 84).Value = ValidarTag(CHAVE, "//IBSCBS/gIBSCBS/gIBSMun/vIBSMun")
                .Offset(, 85).Value = ValidarTag(CHAVE, "//IBSCBS/gIBSCBS/vIBS")
                .Offset(, 86).Value = ValidarTag(CHAVE, "//IBSCBS/gIBSCBS/gCBS/pCBS")
                .Offset(, 87).Value = ValidarTag(CHAVE, "//IBSCBS/gIBSCBS/gCBS/gDevTrib/vDevTrib")
                .Offset(, 88).Value = ValidarTag(CHAVE, "//IBSCBS/gIBSCBS/gCBS/vCBS")

                .Offset(, 89).Value = ValidarTag(CHAVE, "//IBSCBSTot/vBCIBSCBS")
                .Offset(, 90).Value = ValidarTag(CHAVE, "//IBSCBSTot/gIBS/gIBSUF/vDif")
                .Offset(, 91).Value = ValidarTag(CHAVE, "//IBSCBSTot/gIBS/gIBSUF/vDevTrib")
                .Offset(, 92).Value = ValidarTag(CHAVE, "//IBSCBSTot/gIBS/gIBSUF/vIBSUF")
                .Offset(, 93).Value = ValidarTag(CHAVE, "//IBSCBSTot/gIBS/gIBSMun/vDif")
                .Offset(, 94).Value = ValidarTag(CHAVE, "//IBSCBSTot/gIBS/gIBSMun/vDevTrib")
                .Offset(, 95).Value = ValidarTag(CHAVE, "//IBSCBSTot/gIBS/gIBSMun/vIBSMun")
                .Offset(, 96).Value = ValidarTag(CHAVE, "//IBSCBSTot/gIBS/vIBS")
                .Offset(, 97).Value = ValidarTag(CHAVE, "//IBSCBSTot/gIBS/vCredPres")
                .Offset(, 98).Value = ValidarTag(CHAVE, "//IBSCBSTot/gIBS/vCredPresCondSus")
                .Offset(, 99).Value = ValidarTag(CHAVE, "//IBSCBSTot/gCBS/vDif")
                .Offset(, 100).Value = ValidarTag(CHAVE, "//IBSCBSTot/gCBS/vDevTrib")
                .Offset(, 101).Value = ValidarTag(CHAVE, "//IBSCBSTot/gCBS/vCBS")
                .Offset(, 102).Value = ValidarTag(CHAVE, "//IBSCBSTot/gCBS/vCredPres")
                .Offset(, 103).Value = ValidarTag(CHAVE, "//IBSCBSTot/gCBS/vCredPresCondSus")

                ' ---- [CORREÇÃO CRÍTICA 3] infAdFisco e infCpl ambos gravavam em .Offset(,104) ----
                ' O segundo sobrescrevia o primeiro. Corrigido: infCpl agora vai para .Offset(,105)
                .Offset(, 104).Value = ValidarTag(CHAVE, "//infAdic/infAdFisco")
                .Offset(, 105).Value = ValidarTag(CHAVE, "//infAdic/infCpl")

            End With

        Next CHAVE

    Next PRODUTO

End If

CleanUp:

' ---- [MELHORIA v6.0 - 7] Liberar o objeto da memória ----
Set NFe = Nothing

End Sub


Private Sub FORMATAR_PLANILHA()

If RelatórioNF.AutoFilterMode = False Then RelatórioNF.Range("A2:DB" & Rows.Count).AutoFilter

RelatórioNF.Activate

'Formatar as colunas e alinhar o conteúdo das células.
RelatórioNF.Cells.Select
RelatórioNF.Cells.EntireColumn.AutoFit
    
    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
     
RelatórioNF.Activate
      
'Selecionar a célula A2.
RelatórioNF.Range("A2").Select
            
End Sub

