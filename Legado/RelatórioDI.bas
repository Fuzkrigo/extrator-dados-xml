Attribute VB_Name = "RelatórioDI"
Option Explicit

''D: Criar um relatório de destaque do ICMS com visão dos produtos.
'Public Sub RelatorioDI()
'
''Declaração de variáveis.
'Dim Arqs As Variant, Arq As Variant
'Dim DI As New DOMDocument
'Dim Declarações, DecImps As IXMLDOMNodeList
'Dim Declaração, DecImp As IXMLDOMNode
'Dim INI As Date
'Dim i As Long, I2 As Long
'
''Chama a macro para desativar elementos.
'Call DesativarElementos
'Call Desbloquear
'
''Tratamento de erros.
'On Error GoTo erro:
'
'    'Passo 01: Listar os endereços dos XML.
'    Arqs = Application.GetOpenFilename("Arquivos XML (*.xml), *.xml", , "Selecione os arquivos XML", , True)
'
'    'Guarda o tempo inicial que a macro começou a rodar.
'    INI = Now
'
'    'Passo 02: Abrir o arquivo XML.
'    For Each Arq In Arqs
'
'        'Faz a contagem de arquivos inportados.
'        i = i + 1
'
'        DI.Load (Arq)
'
'        Set Declarações = DI.SelectNodes("//ListaDeclaracoes")
'        Set DecImps = DI.SelectNodes("//declaracaoImportacao")
'
'            If DecImps.Length <> 0 Then
'
'                I2 = I2 + 1
'
'                                          'ValidarTag(DecImps, "
'
'                        For Each Declaração In Declarações
'
'                            With RelatórioD.Range("A" & Rows.Count).End(xlUp).Offset(1)
'
'                                'Passo 03: Coletar as informações da NF (nNF, dhEmi, chNFe)
'
'
'                                relacaoCompradorVendedor = ValidarTag(Declaração, "//codigoRelacaoCompradorVendedor")
'
'                                    If relacaoCompradorVendedor = 1 Then
'
'                                        .Value = "O Fabricante/Produtor é o Exportador"
'
'                                    ElseIf relacaoCompradorVendedor = 2 Then
'
'                                        .Value = "O Fabricante/Produtor não é o Exportador"
'
'                                    ElseIf relacaoCompradorVendedor = 3 Then
'
'                                        .Value = "O Fabricante/Produtor não é Desconhecido"
'
'                                    End If
'
'                                .Offset(, 1).Value = ValidarTag(Declaração, "//codigoVinculoCompradorVendedor")
'                                .Offset(, 2).Value = ValidarAliquota(Declaração, "//cofinsAliquotaAdValorem") / 100
'                                .Offset(, 3).Value = ValidarTag(Declaração, "//condicaoVendaIncoterm")
'                                .Offset(, 4).Value = UCase(ValidarTag(Declaração, "//condicaoVendaLocal"))
'                                .Offset(, 5).Value = UCase(ValidarTag(Declaração, "//condicaoVendaMoedaNome"))
'
'                                    Dolar = ValidarValores(Declaração, "//condicaoVendaValorMoeda") * 10 / 1000
'
'                                .Offset(, 6).Value = Dolar
'
'                                    Real = ValidarValores(Declaração, "//condicaoVendaValorReais") * 10 / 1000
'
'                                .Offset(, 7).Value = Real
'                                .Offset(, 8).Value = Real / Dolar
'                                .Offset(, 9).Value = ValidarTag(Declaração, "//dadosMercadoriaAplicacao")
'                                .Offset(, 10).Value = "'" & Format(ValidarTag(Declaração, "//dadosMercadoriaCodigoNcm"), "0000\.00\.00")
'                                .Offset(, 11).Value = "'" & ValidarTag(Declaração, "//dadosMercadoriaCondicao")
'                                .Offset(, 12).Value = "'" & Format(ValidarValores(Declaração, "//dadosMercadoriaMedidaEstatisticaQuantidade"), "0000000\,00000")
'                                .Offset(, 13).Value = UCase(ValidarTag(Declaração, "//dadosMercadoriaMedidaEstatisticaUnidade"))
'                                .Offset(, 14).Value = "'" & UCase(ValidarTag(Declaração, "//dadosMercadoriaNomeNcm"))
'                                .Offset(, 15).Value = "'" & Format(ValidarValores(Declaração, "//dadosMercadoriaPesoLiquido"), "0000000\,00000")
'                                .Offset(, 16).Value = UCase(ValidarTag(Declaração, "//fabricanteCidade"))
'                                .Offset(, 17).Value = UCase(ValidarTag(Declaração, "//fabricanteEstado"))
'                                .Offset(, 18).Value = UCase(ValidarTag(Declaração, "//fabricanteNome"))
'                                .Offset(, 19).Value = UCase(ValidarTag(Declaração, "//fornecedorCidade"))
'                                .Offset(, 20).Value = UCase(ValidarTag(Declaração, "//fornecedorEstado"))
'                                .Offset(, 21).Value = UCase(ValidarTag(Declaração, "//fornecedorNome"))
'                                .Offset(, 22).Value = Format(ValidarValores(Declaração, "//freteValorMoedaNegociada"), "000\.000\.000\,00")
'                                .Offset(, 23).Value = ValidarValores(Declaração, "//freteValorReais") * 10 / 1000
'
'                                TipoAcordo = ValidarTag(Declaração, "//iiAcordoTarifarioTipoCodigo")
'
'                                    If TipoAcordo = 2 Then
'
'                                        .Offset(, 24).Value = "2 - ALADI - Associação Latino-Americana de Integração"
'
'                                    ElseIf TipoAcordo = 3 Then
'
'                                        .Offset(, 24).Value = "3 - OMC / GATT - Organização Mundial de Comércio"
'
'                                    ElseIf TipoAcordo = 4 Then
'
'                                        .Offset(, 24).Value = "4 - SGPC - Sistema Global de Preferências Comerciais"
'
'                                    Else
'
'                                       .Offset(, 24).Value = ValidarTag(Declaração, "//iiAcordoTarifarioTipoCodigo")
'
'                                    End If
'
'                                .Offset(, 25).Value = ValidarAliquota(Declaração, "//iiAliquotaAcordo") / 100
'                                .Offset(, 26).Value = ValidarAliquota(Declaração, "//iiAliquotaAdValorem") / 100
'                                .Offset(, 27).Value = ValidarAliquota(Declaração, "//iiAliquotaPercentualReducao") / 100
'                                .Offset(, 28).Value = ValidarAliquota(Declaração, "//iiAliquotaReduzida") / 100
'                                .Offset(, 29).Value = ValidarAliquota(Declaração, "//iiAliquotaValorCalculado")
'                                .Offset(, 30).Value = ValidarAliquota(Declaração, "//iiAliquotaValorDevido")
'                                .Offset(, 31).Value = ValidarAliquota(Declaração, "//iiAliquotaValorRecolher")
'                                .Offset(, 32).Value = ValidarAliquota(Declaração, "//iiAliquotaValorReduzido")
'                                .Offset(, 33).Value = ValidarValores(Declaração, "//iiBaseCalculo") / 100
'                                .Offset(, 34).Value = "'" & ValidarTag(Declaração, "//iiFundamentoLegalCodigo")
'                                .Offset(, 35).Value = "'" & ValidarTag(Declaração, "//iiMotivoAdmissaoTemporariaCodigo")
'                                .Offset(, 36).Value = "'" & ValidarTag(Declaração, "//iiRegimeTributacaoCodigo")
'                                .Offset(, 37).Value = "'" & ValidarTag(Declaração, "//iiRegimeTributacaoNome")
'                                .Offset(, 38).Value = ValidarTag(Declaração, "//ipiAliquotaAdValorem") / 100
'                                .Offset(, 39).Value = ValidarTag(Declaração, "//ipiAliquotaReduzida") / 100
'                                .Offset(, 40).Value = ValidarTag(Declaração, "//ipiAliquotaValorDevido")
'                                .Offset(, 41).Value = ValidarTag(Declaração, "//ipiAliquotaValorRecolher")
'
'                                If ValidarTag(Declaração, "//ipiRegimeTributacaoCodigo") = "1" Then
'
'                                    .Offset(, 42).Value = "1-Isenção"
'
'                                ElseIf ValidarTag(Declaração, "//ipiRegimeTributacaoCodigo") = "2" Then
'
'                                    .Offset(, 42).Value = "2-Redução"
'
'                                ElseIf ValidarTag(Declaração, "//ipiRegimeTributacaoCodigo") = "3" Then
'
'                                    .Offset(, 42).Value = "3-Não Tributável"
'
'                                ElseIf ValidarTag(Declaração, "//ipiRegimeTributacaoCodigo") = "4" Then
'
'                                    .Offset(, 42).Value = "4-Integral (Sem Benefício)"
'
'                                ElseIf ValidarTag(Declaração, "//ipiRegimeTributacaoCodigo") = "5" Then
'
'                                    .Offset(, 42).Value = "Suspensão"
'
'                                End If
'
'                                .Offset(, 43).Value = UCase(ValidarTag(Declaração, "//ipiRegimeTributacaoNome"))
'                                .Offset(, 44).Value = ValidarTag(Declaração, "//descricaoMercadoria")
'                                .Offset(, 45).Value = "'" & ValidarTag(Declaração, "//numeroSequencialItem")
'                                .Offset(, 46).Value = "'" & Format(ValidarTag(Declaração, "//quantidade"), "0000\,00000")
'                                .Offset(, 47).Value = UCase(ValidarTag(Declaração, "//unidadeMedida"))
'                                .Offset(, 48).Value = ValidarTag(Declaração, "//valorUnitario") / 10000000
'                                .Offset(, 49).Value = ValidarTag(Declaração, "//numeroAdicao")
'                                .Offset(, 50).Value = "'" & Format(ValidarTag(Declaração, "//numeroDI"), "00\/0000000\-0")
'                                .Offset(, 51).Value = "'" & Format(ValidarTag(Declaração, "//numeroLI"), "00\/0000000\-0")
'                                .Offset(, 52).Value = "'" & ValidarTag(Declaração, "//paisAquisicaoMercadoriaNome")
'                                .Offset(, 53).Value = "'" & ValidarTag(Declaração, "//paisOrigemMercadoriaNome")
'                                .Offset(, 54).Value = ValidarAliquota(Declaração, "//pisCofinsBaseCalculoAliquotaICMS") / 100
'                                .Offset(, 55).Value = "'" & ValidarTag(Declaração, "//pisCofinsBaseCalculoFundamentoLegalNome")
'                                .Offset(, 56).Value = ValidarAliquota(Declaração, "//pisCofinsBaseCalculoPercentualReducao") / 100
'                                .Offset(, 57).Value = ValidarValores(Declaração, "//pisCofinsBaseCalculoValor") / 100
'                                .Offset(, 58).Value = "'" & ValidarTag(Declaração, "//pisCofinsRegimeTributacaoNome")
'                                .Offset(, 59).Value = ValidarAliquota(Declaração, "//pisPasepAliquotaAdValorem") / 100
'                                .Offset(, 60).Value = ValidarAliquota(Declaração, "//pisPasepAliquotaValorDevido")
'                                .Offset(, 61).Value = ValidarAliquota(Declaração, "//pisPasepAliquotaValorRecolher")
'                                .Offset(, 62).Value = ValidarValores(Declaração, "//seguroValorReais") / 100
'                                .Offset(, 63).Value = "'" & ValidarTag(Declaração, "//sequencialRetificacao")
'                                .Offset(, 64).Value = ValidarValores(Declaração, "//valorMultaARecolher")
'                                .Offset(, 65).Value = ValidarValores(Declaração, "//valorMultaARecolherAjustado")
'                                .Offset(, 66).Value = ValidarValores(Declaração, "//valorReaisFreteInternacional") / 100
'                                .Offset(, 67).Value = ValidarValores(Declaração, "//valorReaisSeguroInternacional") / 100
'                                .Offset(, 68).Value = ValidarTag(Declaração, "//valorTotalCondicaoVenda") / 10000000
'                                .Offset(, 69).Value = "'" & ValidarTag(Declaração, "//armazenamentoRecintoAduaneiroNome")
'                                .Offset(, 70).Value = ValidarTag(Declaração, "//caracterizacaoOperacaoCodigoTipo")
'                                .Offset(, 71).Value = "'" & UCase(ValidarTag(Declaração, "//caracterizacaoOperacaoDescricaoTipo"))
'                                .Offset(, 72).Value = "'" & Format(ValidarValores(Declaração, "//cargaPesoBruto"), "0000000\,00000")
'                                .Offset(, 73).Value = "'" & Format(ValidarValores(Declaração, "//cargaPesoLiquido"), "0000000\,00000")
'                                .Offset(, 74).Value = Format(ValidarTag(Declaração, "//cargaUrfEntradaNome"), "0000\/00\/00")
'                                .Offset(, 75).Value = "'" & Format(ValidarTag(Declaração, "//conhecimentoCargaEmbarqueData"), "0000\/00\/00")
'                                .Offset(, 76).Value = "'" & Format(ValidarTag(Declaração, "//dataRegistro"), "0000\/00\/00")
'                                .Offset(, 77).Value = "'" & ValidarTag(Declaração, "//nomeDocumentoDespacho")
'                                .Offset(, 78).Value = "'" & ValidarTag(Declaração, "//numeroDocumentoDespacho")
'                                .Offset(, 79).Value = "'" & ValidarTag(Declaração, "//nomeEmbalagem")
'                                .Offset(, 80).Value = Format(ValidarTag(Declaração, "//freteTotalMoeda"), "000\.000\,00")
'                                .Offset(, 81).Value = ValidarValores(Declaração, "//freteTotalReais") / 100
'                                .Offset(, 82).Value = ValidarTag(Declaração, "//importadorNome")
'                                .Offset(, 83).Value = "'" & Format(ValidarTag(Declaração, "//importadorNumero"), "00\.000\.000\/0000\-00")
'                                .Offset(, 84).Value = ValidarValores(Declaração, "//localDescargaTotalDolares") / 100
'                                .Offset(, 85).Value = ValidarValores(Declaração, "//localDescargaTotalReais") / 100
'                                .Offset(, 86).Value = ValidarValores(Declaração, "//localEmbarqueTotalDolares") / 100
'                                .Offset(, 87).Value = ValidarValores(Declaração, "//localEmbarqueTotalReais") / 100
'                                .Offset(, 88).Value = "'" & UCase(ValidarTag(Declaração, "//modalidadeDespachoNome"))
'                                .Offset(, 89).Value = "'" & Format(ValidarTag(Declaração, "//numeroDI"), "00\/0000000\-0")
'                                .Offset(, 90).Value = ValidarTag(Declaração, "//numeroRetificacao")
'                                .Offset(, 91).Value = ValidarValores(Declaração, "//valorJurosEncargos")
'                                .Offset(, 92).Value = ValidarValores(Declaração, "//valorMulta")
'                                .Offset(, 93).Value = ValidarValores(Declaração, "//valorReceita") / 100
'                                .Offset(, 94).Value = "'" & UCase(ValidarTag(Declaração, "//seguroMoedaNegociadaNome"))
'                                .Offset(, 95).Value = ValidarValores(Declaração, "//seguroTotalDolares") / 100
'                                .Offset(, 96).Value = Format(ValidarValores(Declaração, "//seguroTotalMoedaNegociada"), "000\,00")
'                                .Offset(, 97).Value = ValidarValores(Declaração, "//seguroTotalReais") / 100
'                                .Offset(, 98).Value = "'" & UCase(ValidarTag(Declaração, "//tipoDeclaracaoNome"))
'                                .Offset(, 99).Value = "'" & (ValidarTag(Declaração, "//totalAdicoes"))
'                                .Offset(, 100).Value = "'" & UCase(ValidarTag(Declaração, "//urfDespachoNome"))
'                                .Offset(, 101).Value = ValidarValores(Declaração, "//valorTotalMultaARecolherAjustado")
'                                .Offset(, 102).Value = "'" & UCase(ValidarTag(Declaração, "//viaTransporteNome"))
'                                .Offset(, 103).Value = "'" & UCase(ValidarTag(Declaração, "//viaTransporteNomeTransportador"))
'                                .Offset(, 104).Value = "'" & UCase(ValidarTag(Declaração, "//viaTransporteNomeVeiculo"))
'                                .Offset(, 105).Value = "'" & UCase(ValidarTag(Declaração, "//viaTransportePaisTransportadorNome"))
'
'                            End With
'
'                        Next Declaração
'            End If
'
'    'Passo 06: Repetir os passos 2 a 4.
'    Next Arq
'
'If RelatórioD.AutoFilterMode = False Then RelatórioD.Range("A2:DB" & Rows.Count).AutoFilter
'
'RelatórioD.Activate
'
''Formata as colunas e alinha o conteúdo das células.
'RelatórioD.Cells.Select
'RelatórioD.Cells.EntireColumn.AutoFit
'
'    With Selection
'        .HorizontalAlignment = xlCenter
'        .VerticalAlignment = xlCenter
'    End With
'
'RelatórioD.Activate
'
''Seleciona a célula A3.
'Range("A2").Select
'
''Exibe mesnagem ao usuário, informando tempo de execução e quantidade de arquivos processados.
'MsgBox "Foram processados: " & I2 & " de " & i & " Arquivos XML" & vbCrLf & _
'        "Tempo de processamento: " & Format(Now - INI, "ttttt"), _
'        vbInformation, "Processamento concluído com sucesso!"
'
''Chama macro para reativar elementos.
'Call Bloquear
'Call ReativarElementos
'
'Exit Sub
'
'erro:
'
'MsgBox "                                   ERRO!!!" & vbCrLf & vbCrLf & _
'       "Por gentileza, tente importar os arquivos novamente.", vbCritical, "ERRO NO PROCESSAMENTO DE DADOS!!!"
'
''Protege a planilha.
'Call Bloquear
'Call ReativarElementos
'
'    Range("A2").Select
'
'End Sub



'----------------------------


' ============================================================
'  RelatorioDI - Adaptado para Microsoft XML, v6.0
'  Biblioteca: MSXML2.DOMDocument60
' ============================================================
'
'  RESUMO DAS CORREÇÕES E MELHORIAS:
'
'  [CORREÇÃO CRÍTICA 1] "Dim DI As New DOMDocument" usava a classe sem prefixo MSXML2
'                        e misturava declaração com instanciação (padrão v3.0 problemático).
'                        Corrigido para declaração + instanciação explícita separadas.
'
'  [CORREÇÃO CRÍTICA 2] "Dim Declarações, DecImps As IXMLDOMNodeList" e
'                        "Dim Declaração, DecImp As IXMLDOMNode":
'                        Em VBA, apenas o último nome de uma Dim em cadeia recebe o tipo.
'                        "Declarações" e "Declaração" eram implicitamente Variant.
'                        Cada variável agora tem seu próprio Dim com tipo explícito.
'
'  [CORREÇÃO CRÍTICA 3] "relacaoCompradorVendedor", "Dolar", "Real" e "TipoAcordo"
'                        eram usadas sem declaração (Variant implícito).
'                        Declaradas explicitamente com tipos corretos.
'
'  [MELHORIA v6.0 - 1]  DI.async = False          -> carregamento síncrono garantido
'  [MELHORIA v6.0 - 2]  DI.validateOnParse = False -> evita falhas em XMLs sem schema local
'  [MELHORIA v6.0 - 3]  setProperty "SelectionLanguage","XPath" -> força XPath explícito
'
'  [MELHORIA v6.0 - 4]  Detecção automática de codificação sem leitura binária.
'                        Lê o arquivo inteiro com ISO-8859-1 (charset que preserva
'                        todos os bytes 1-para-1). Como a declaração <?xml encoding="...">
'                        é sempre ASCII puro, a detecção é confiável. Se detectar UTF-8,
'                        relê com UTF-8. Resolve BOM e erros de "Caractere inválido"
'                        causados por charset errado. Elimina a leitura binária com
'                        ADODB.Stream.Read() que causava erro em arquivos pequenos.
'
'  [MELHORIA v6.0 - 5]  Remoção de caracteres de controle inválidos para XML 1.0.
'                        O padrão XML 1.0 proíbe os intervalos 0x00-0x08, 0x0B, 0x0C
'                        e 0x0E-0x1F. Campos de texto livre (ex.: <informacaoComplementar>)
'                        podem conter Vertical Tab (0x0B) inserido por usuários no Siscomex.
'                        Substituídos por espaço via RegExp antes do loadXML.
'
'  [MELHORIA v6.0 - 6]  Remoção de conteúdo espúrio antes do <?xml.
'                        Arquivos baixados de sistemas com erros (ex.: PHP) podem conter
'                        HTML de mensagens de erro antes do XML real.
'
'  [MELHORIA v6.0 - 7]  Tratamento de namespace via Replace + loop de fallback genérico.
'                        O MSXML v6.0 é namespace-aware: sem remoção do xmlns,
'                        todos os XPaths retornam vazio silenciosamente.
'
'  [MELHORIA v6.0 - 8]  Verificação de erro pós-carga via DI.parseError.
'
'  [MELHORIA v6.0 - 9]  Tipos declarados com prefixo MSXML2 completo (Early Binding correto).
'
'  [MELHORIA v6.0 - 10] Set DI = Nothing a cada iteração — evita reuso de estado
'                        de parse anterior em caso de erro num arquivo subsequente.
' ============================================================

'D: Criar um relatório de destaque do ICMS com visão dos produtos.
Public Sub RelatorioDI()

    'Declaração de variáveis.
    Dim Arqs                        As Variant
    Dim Arq                         As Variant

    ' ---- [MELHORIA v6.0 - 9 / CORREÇÃO CRÍTICA 1] ----
    Dim DI                          As MSXML2.DOMDocument60

    ' ---- [CORREÇÃO CRÍTICA 2] ----
    Dim Declarações                 As MSXML2.IXMLDOMNodeList
    Dim DecImps                     As MSXML2.IXMLDOMNodeList
    Dim Declaração                  As MSXML2.IXMLDOMNode
    Dim DecImp                      As MSXML2.IXMLDOMNode

    ' ---- [CORREÇÃO CRÍTICA 3] ----
    Dim relacaoCompradorVendedor    As String
    Dim TipoAcordo                  As String
    Dim Dolar                       As Double
    Dim Real                        As Double

    ' ---- Variáveis para leitura, limpeza e parse do XML ----
    Dim sXML                        As String
    Dim oStream                     As Object
    Dim oRegEx                      As Object
    Dim sCharset                    As String
    Dim xmlStart                    As Long
    Dim posNS                       As Long
    Dim posNSEnd                    As Long

    Dim INI                         As Date
    Dim i                           As Long
    Dim I2                          As Long

    'Chama a macro para desativar elementos.
    Call DesativarElementos
    Call Desbloquear

    'Tratamento de erros.
    On Error GoTo erro

    'Passo 01: Listar os endereços dos XML.
    Arqs = Application.GetOpenFilename("Arquivos XML (*.xml), *.xml", , "Selecione os arquivos XML", , True)

    'Guarda o tempo inicial que a macro começou a rodar.
    INI = Now

    'Passo 02: Abrir o arquivo XML.
    For Each Arq In Arqs

        'Faz a contagem de arquivos importados.
        i = i + 1

        ' ---- [MELHORIA v6.0 - 10] Recriar o objeto a cada arquivo ----
        Set DI = New MSXML2.DOMDocument60
        DI.async = False
        DI.validateOnParse = False
        DI.SetProperty "SelectionLanguage", "XPath"

        ' ?? [MELHORIA v6.0 - 4] DETECÇÃO AUTOMÁTICA DE CODIFICAÇÃO ??????????????????
        '
        ' Passo A: Ler o arquivo inteiro com ISO-8859-1.
        ' Esse charset preserva todos os bytes 1-para-1, sem corromper nada.
        ' A declaração <?xml encoding="..."?> é sempre ASCII puro, então a
        ' detecção do encoding é confiável independente do charset real do arquivo.
        Set oStream = CreateObject("ADODB.Stream")
        oStream.Open
        oStream.Type = 2
        oStream.Charset = "ISO-8859-1"
        oStream.LoadFromFile Arq
        sXML = oStream.ReadText
        oStream.Close
        Set oStream = Nothing

        ' Passo B: Verificar se o arquivo declara UTF-8 nos primeiros 300 caracteres.
        sCharset = "ISO-8859-1"

        If InStr(1, Left(sXML, 300), "encoding=""UTF-8""", vbTextCompare) > 0 Or _
           InStr(1, Left(sXML, 300), "encoding='UTF-8'", vbTextCompare) > 0 Then
            sCharset = "UTF-8"
        End If

        ' Passo C: Se for UTF-8, reler o arquivo com a codificação correta.
        ' O ADODB.Stream remove o BOM UTF-8 automaticamente nesta etapa.
        If sCharset = "UTF-8" Then
            Set oStream = CreateObject("ADODB.Stream")
            oStream.Open
            oStream.Type = 2
            oStream.Charset = "UTF-8"
            oStream.LoadFromFile Arq
            sXML = oStream.ReadText
            oStream.Close
            Set oStream = Nothing
        End If
        ' ?????????????????????????????????????????????????????????????????????????????

        ' ?? [MELHORIA v6.0 - 5] REMOÇÃO DE CARACTERES DE CONTROLE INVÁLIDOS ?????????
        ' XML 1.0 proíbe: 0x00-0x08, 0x0B, 0x0C, 0x0E-0x1F.
        ' Campos de texto livre do Siscomex podem conter 0x0B (Vertical Tab).
        ' Substituídos por espaço para preservar legibilidade.
        Set oRegEx = CreateObject("VBScript.RegExp")
        oRegEx.Pattern = "[\x00-\x08\x0B\x0C\x0E-\x1F]"
        oRegEx.Global = True
        sXML = oRegEx.Replace(sXML, " ")
        Set oRegEx = Nothing
        ' ?????????????????????????????????????????????????????????????????????????????

        ' ---- [MELHORIA v6.0 - 6] Descartar conteúdo antes do <?xml ----
        xmlStart = InStr(1, sXML, "<?xml", vbTextCompare)

        If xmlStart = 0 Then
            MsgBox "O arquivo abaixo não contém XML válido e será ignorado:" & vbCrLf & vbCrLf & _
                   Arq, vbExclamation, "Arquivo Ignorado"
            GoTo LimparEProximo
        End If

        If xmlStart > 1 Then
            sXML = Mid(sXML, xmlStart)
        End If

        ' ---- [MELHORIA v6.0 - 7] Remover namespace ----
        sXML = Replace(sXML, " xmlns=""http://www.receita.fazenda.gov.br/DefinicaoDeServicos/Importacao/SI/v01/resultadoConsultarDI""", "")

        posNS = InStr(1, sXML, " xmlns=""", vbBinaryCompare)
        Do While posNS > 0
            posNSEnd = InStr(posNS + 8, sXML, """", vbBinaryCompare)
            If posNSEnd > 0 Then
                sXML = Left(sXML, posNS - 1) & Mid(sXML, posNSEnd + 1)
            End If
            posNS = InStr(1, sXML, " xmlns=""", vbBinaryCompare)
        Loop

        ' ---- [MELHORIA v6.0 - 8] Carregar e verificar erros de parse ----
        If Not DI.LoadXML(sXML) Then
            MsgBox "Erro ao carregar o XML:" & vbCrLf & _
                   Arq & vbCrLf & vbCrLf & _
                   "Motivo: " & DI.parseError.reason, vbCritical, "Erro de Leitura XML"
            GoTo LimparEProximo
        End If

        Set Declarações = DI.SelectNodes("//ListaDeclaracoes")
        Set DecImps = DI.SelectNodes("//declaracaoImportacao")

        If DecImps.Length <> 0 Then

            I2 = I2 + 1

            For Each Declaração In Declarações

                With RelatórioD.Range("A" & Rows.Count).End(xlUp).Offset(1)

                    'Passo 03: Coletar as informações da Declaração de Importação

                    relacaoCompradorVendedor = ValidarTag(Declaração, "//codigoRelacaoCompradorVendedor")

                    If relacaoCompradorVendedor = 1 Then

                        .Value = "O Fabricante/Produtor é o Exportador"

                    ElseIf relacaoCompradorVendedor = 2 Then

                        .Value = "O Fabricante/Produtor não é o Exportador"

                    ElseIf relacaoCompradorVendedor = 3 Then

                        .Value = "O Fabricante/Produtor não é Desconhecido"

                    End If

                    .Offset(, 1).Value = ValidarTag(Declaração, "//codigoVinculoCompradorVendedor")
                    .Offset(, 2).Value = ValidarAliquota(Declaração, "//cofinsAliquotaAdValorem") / 100
                    .Offset(, 3).Value = ValidarTag(Declaração, "//condicaoVendaIncoterm")
                    .Offset(, 4).Value = UCase(ValidarTag(Declaração, "//condicaoVendaLocal"))
                    .Offset(, 5).Value = UCase(ValidarTag(Declaração, "//condicaoVendaMoedaNome"))

                    Dolar = ValidarValores(Declaração, "//condicaoVendaValorMoeda") * 10 / 1000

                    .Offset(, 6).Value = Dolar

                    Real = ValidarValores(Declaração, "//condicaoVendaValorReais") * 10 / 1000

                    .Offset(, 7).Value = Real
                    .Offset(, 8).Value = Real / Dolar
                    .Offset(, 9).Value = ValidarTag(Declaração, "//dadosMercadoriaAplicacao")
                    .Offset(, 10).Value = "'" & Format(ValidarTag(Declaração, "//dadosMercadoriaCodigoNcm"), "0000\.00\.00")
                    .Offset(, 11).Value = "'" & ValidarTag(Declaração, "//dadosMercadoriaCondicao")
                    .Offset(, 12).Value = "'" & Format(ValidarValores(Declaração, "//dadosMercadoriaMedidaEstatisticaQuantidade"), "0000000\,00000")
                    .Offset(, 13).Value = UCase(ValidarTag(Declaração, "//dadosMercadoriaMedidaEstatisticaUnidade"))
                    .Offset(, 14).Value = "'" & UCase(ValidarTag(Declaração, "//dadosMercadoriaNomeNcm"))
                    .Offset(, 15).Value = "'" & Format(ValidarValores(Declaração, "//dadosMercadoriaPesoLiquido"), "0000000\,00000")
                    .Offset(, 16).Value = UCase(ValidarTag(Declaração, "//fabricanteCidade"))
                    .Offset(, 17).Value = UCase(ValidarTag(Declaração, "//fabricanteEstado"))
                    .Offset(, 18).Value = UCase(ValidarTag(Declaração, "//fabricanteNome"))
                    .Offset(, 19).Value = UCase(ValidarTag(Declaração, "//fornecedorCidade"))
                    .Offset(, 20).Value = UCase(ValidarTag(Declaração, "//fornecedorEstado"))
                    .Offset(, 21).Value = UCase(ValidarTag(Declaração, "//fornecedorNome"))
                    .Offset(, 22).Value = Format(ValidarValores(Declaração, "//freteValorMoedaNegociada"), "000\.000\.000\,00")
                    .Offset(, 23).Value = ValidarValores(Declaração, "//freteValorReais") * 10 / 1000

                    TipoAcordo = ValidarTag(Declaração, "//iiAcordoTarifarioTipoCodigo")

                    If TipoAcordo = 2 Then

                        .Offset(, 24).Value = "2 - ALADI - Associação Latino-Americana de Integração"

                    ElseIf TipoAcordo = 3 Then

                        .Offset(, 24).Value = "3 - OMC / GATT - Organização Mundial de Comércio"

                    ElseIf TipoAcordo = 4 Then

                        .Offset(, 24).Value = "4 - SGPC - Sistema Global de Preferências Comerciais"

                    Else

                        .Offset(, 24).Value = TipoAcordo

                    End If

                    .Offset(, 25).Value = ValidarAliquota(Declaração, "//iiAliquotaAcordo") / 100
                    .Offset(, 26).Value = ValidarAliquota(Declaração, "//iiAliquotaAdValorem") / 100
                    .Offset(, 27).Value = ValidarAliquota(Declaração, "//iiAliquotaPercentualReducao") / 100
                    .Offset(, 28).Value = ValidarAliquota(Declaração, "//iiAliquotaReduzida") / 100
                    .Offset(, 29).Value = ValidarAliquota(Declaração, "//iiAliquotaValorCalculado")
                    .Offset(, 30).Value = ValidarAliquota(Declaração, "//iiAliquotaValorDevido")
                    .Offset(, 31).Value = ValidarAliquota(Declaração, "//iiAliquotaValorRecolher")
                    .Offset(, 32).Value = ValidarAliquota(Declaração, "//iiAliquotaValorReduzido")
                    .Offset(, 33).Value = ValidarValores(Declaração, "//iiBaseCalculo") / 100
                    .Offset(, 34).Value = "'" & ValidarTag(Declaração, "//iiFundamentoLegalCodigo")
                    .Offset(, 35).Value = "'" & ValidarTag(Declaração, "//iiMotivoAdmissaoTemporariaCodigo")
                    .Offset(, 36).Value = "'" & ValidarTag(Declaração, "//iiRegimeTributacaoCodigo")
                    .Offset(, 37).Value = "'" & ValidarTag(Declaração, "//iiRegimeTributacaoNome")
                    .Offset(, 38).Value = ValidarTag(Declaração, "//ipiAliquotaAdValorem") / 100
                    .Offset(, 39).Value = ValidarTag(Declaração, "//ipiAliquotaReduzida") / 100
                    .Offset(, 40).Value = ValidarTag(Declaração, "//ipiAliquotaValorDevido")
                    .Offset(, 41).Value = ValidarTag(Declaração, "//ipiAliquotaValorRecolher")

                    If ValidarTag(Declaração, "//ipiRegimeTributacaoCodigo") = "1" Then

                        .Offset(, 42).Value = "1-Isenção"

                    ElseIf ValidarTag(Declaração, "//ipiRegimeTributacaoCodigo") = "2" Then

                        .Offset(, 42).Value = "2-Redução"

                    ElseIf ValidarTag(Declaração, "//ipiRegimeTributacaoCodigo") = "3" Then

                        .Offset(, 42).Value = "3-Não Tributável"

                    ElseIf ValidarTag(Declaração, "//ipiRegimeTributacaoCodigo") = "4" Then

                        .Offset(, 42).Value = "4-Integral (Sem Benefício)"

                    ElseIf ValidarTag(Declaração, "//ipiRegimeTributacaoCodigo") = "5" Then

                        .Offset(, 42).Value = "Suspensão"

                    End If

                    .Offset(, 43).Value = UCase(ValidarTag(Declaração, "//ipiRegimeTributacaoNome"))
                    .Offset(, 44).Value = ValidarTag(Declaração, "//descricaoMercadoria")
                    .Offset(, 45).Value = "'" & ValidarTag(Declaração, "//numeroSequencialItem")
                    .Offset(, 46).Value = "'" & Format(ValidarTag(Declaração, "//quantidade"), "0000\,00000")
                    .Offset(, 47).Value = UCase(ValidarTag(Declaração, "//unidadeMedida"))
                    .Offset(, 48).Value = ValidarTag(Declaração, "//valorUnitario") / 10000000
                    .Offset(, 49).Value = ValidarTag(Declaração, "//numeroAdicao")
                    .Offset(, 50).Value = "'" & Format(ValidarTag(Declaração, "//numeroDI"), "00\/0000000\-0")
                    .Offset(, 51).Value = "'" & Format(ValidarTag(Declaração, "//numeroLI"), "00\/0000000\-0")
                    .Offset(, 52).Value = "'" & ValidarTag(Declaração, "//paisAquisicaoMercadoriaNome")
                    .Offset(, 53).Value = "'" & ValidarTag(Declaração, "//paisOrigemMercadoriaNome")
                    .Offset(, 54).Value = ValidarAliquota(Declaração, "//pisCofinsBaseCalculoAliquotaICMS") / 100
                    .Offset(, 55).Value = "'" & ValidarTag(Declaração, "//pisCofinsBaseCalculoFundamentoLegalNome")
                    .Offset(, 56).Value = ValidarAliquota(Declaração, "//pisCofinsBaseCalculoPercentualReducao") / 100
                    .Offset(, 57).Value = ValidarValores(Declaração, "//pisCofinsBaseCalculoValor") / 100
                    .Offset(, 58).Value = "'" & ValidarTag(Declaração, "//pisCofinsRegimeTributacaoNome")
                    .Offset(, 59).Value = ValidarAliquota(Declaração, "//pisPasepAliquotaAdValorem") / 100
                    .Offset(, 60).Value = ValidarAliquota(Declaração, "//pisPasepAliquotaValorDevido")
                    .Offset(, 61).Value = ValidarAliquota(Declaração, "//pisPasepAliquotaValorRecolher")
                    .Offset(, 62).Value = ValidarValores(Declaração, "//seguroValorReais") / 100
                    .Offset(, 63).Value = "'" & ValidarTag(Declaração, "//sequencialRetificacao")
                    .Offset(, 64).Value = ValidarValores(Declaração, "//valorMultaARecolher")
                    .Offset(, 65).Value = ValidarValores(Declaração, "//valorMultaARecolherAjustado")
                    .Offset(, 66).Value = ValidarValores(Declaração, "//valorReaisFreteInternacional") / 100
                    .Offset(, 67).Value = ValidarValores(Declaração, "//valorReaisSeguroInternacional") / 100
                    .Offset(, 68).Value = ValidarTag(Declaração, "//valorTotalCondicaoVenda") / 10000000
                    .Offset(, 69).Value = "'" & ValidarTag(Declaração, "//armazenamentoRecintoAduaneiroNome")
                    .Offset(, 70).Value = ValidarTag(Declaração, "//caracterizacaoOperacaoCodigoTipo")
                    .Offset(, 71).Value = "'" & UCase(ValidarTag(Declaração, "//caracterizacaoOperacaoDescricaoTipo"))
                    .Offset(, 72).Value = "'" & Format(ValidarValores(Declaração, "//cargaPesoBruto"), "0000000\,00000")
                    .Offset(, 73).Value = "'" & Format(ValidarValores(Declaração, "//cargaPesoLiquido"), "0000000\,00000")
                    .Offset(, 74).Value = Format(ValidarTag(Declaração, "//cargaUrfEntradaNome"), "0000\/00\/00")
                    .Offset(, 75).Value = "'" & Format(ValidarTag(Declaração, "//conhecimentoCargaEmbarqueData"), "0000\/00\/00")
                    .Offset(, 76).Value = "'" & Format(ValidarTag(Declaração, "//dataRegistro"), "0000\/00\/00")
                    .Offset(, 77).Value = "'" & ValidarTag(Declaração, "//nomeDocumentoDespacho")
                    .Offset(, 78).Value = "'" & ValidarTag(Declaração, "//numeroDocumentoDespacho")
                    .Offset(, 79).Value = "'" & ValidarTag(Declaração, "//nomeEmbalagem")
                    .Offset(, 80).Value = Format(ValidarTag(Declaração, "//freteTotalMoeda"), "000\.000\,00")
                    .Offset(, 81).Value = ValidarValores(Declaração, "//freteTotalReais") / 100
                    .Offset(, 82).Value = ValidarTag(Declaração, "//importadorNome")
                    .Offset(, 83).Value = "'" & Format(ValidarTag(Declaração, "//importadorNumero"), "00\.000\.000\/0000\-00")
                    .Offset(, 84).Value = ValidarValores(Declaração, "//localDescargaTotalDolares") / 100
                    .Offset(, 85).Value = ValidarValores(Declaração, "//localDescargaTotalReais") / 100
                    .Offset(, 86).Value = ValidarValores(Declaração, "//localEmbarqueTotalDolares") / 100
                    .Offset(, 87).Value = ValidarValores(Declaração, "//localEmbarqueTotalReais") / 100
                    .Offset(, 88).Value = "'" & UCase(ValidarTag(Declaração, "//modalidadeDespachoNome"))
                    .Offset(, 89).Value = "'" & Format(ValidarTag(Declaração, "//numeroDI"), "00\/0000000\-0")
                    .Offset(, 90).Value = ValidarTag(Declaração, "//numeroRetificacao")
                    .Offset(, 91).Value = ValidarValores(Declaração, "//valorJurosEncargos")
                    .Offset(, 92).Value = ValidarValores(Declaração, "//valorMulta")
                    .Offset(, 93).Value = ValidarValores(Declaração, "//valorReceita") / 100
                    .Offset(, 94).Value = "'" & UCase(ValidarTag(Declaração, "//seguroMoedaNegociadaNome"))
                    .Offset(, 95).Value = ValidarValores(Declaração, "//seguroTotalDolares") / 100
                    .Offset(, 96).Value = Format(ValidarValores(Declaração, "//seguroTotalMoedaNegociada"), "000\,00")
                    .Offset(, 97).Value = ValidarValores(Declaração, "//seguroTotalReais") / 100
                    .Offset(, 98).Value = "'" & UCase(ValidarTag(Declaração, "//tipoDeclaracaoNome"))
                    .Offset(, 99).Value = "'" & (ValidarTag(Declaração, "//totalAdicoes"))
                    .Offset(, 100).Value = "'" & UCase(ValidarTag(Declaração, "//urfDespachoNome"))
                    .Offset(, 101).Value = ValidarValores(Declaração, "//valorTotalMultaARecolherAjustado")
                    .Offset(, 102).Value = "'" & UCase(ValidarTag(Declaração, "//viaTransporteNome"))
                    .Offset(, 103).Value = "'" & UCase(ValidarTag(Declaração, "//viaTransporteNomeTransportador"))
                    .Offset(, 104).Value = "'" & UCase(ValidarTag(Declaração, "//viaTransporteNomeVeiculo"))
                    .Offset(, 105).Value = "'" & UCase(ValidarTag(Declaração, "//viaTransportePaisTransportadorNome"))

                End With

            Next Declaração

        End If

LimparEProximo:
        ' ---- [MELHORIA v6.0 - 10] Liberar o objeto ao final de cada arquivo ----
        Set DI = Nothing

    'Passo 06: Repetir os passos 2 a 4.
    Next Arq

    If RelatórioD.AutoFilterMode = False Then RelatórioD.Range("A2:DB" & Rows.Count).AutoFilter

    RelatórioD.Activate

    'Formata as colunas e alinha o conteúdo das células.
    RelatórioD.Cells.Select
    RelatórioD.Cells.EntireColumn.AutoFit

    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    RelatórioD.Activate

    'Seleciona a célula A2.
    Range("A2").Select

    'Exibe mensagem ao usuário, informando tempo de execução e quantidade de arquivos processados.
    MsgBox "Foram processados: " & I2 & " de " & i & " Arquivos XML" & vbCrLf & _
            "Tempo de processamento: " & Format(Now - INI, "ttttt"), _
            vbInformation, "Processamento concluído com sucesso!"

    'Chama macro para reativar elementos.
    Call Bloquear
    Call ReativarElementos

Exit Sub

erro:

    MsgBox "                                   ERRO!!!" & vbCrLf & vbCrLf & _
           "Por gentileza, tente importar os arquivos novamente.", vbCritical, "ERRO NO PROCESSAMENTO DE DADOS!!!"

    'Protege a planilha.
    Call Bloquear
    Call ReativarElementos

    Range("A2").Select

End Sub


