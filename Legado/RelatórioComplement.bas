Attribute VB_Name = "RelatórioComplement"
Option Explicit

'D: Criar um relatório de destaque do ICMS com visão dos produtos.
Public Sub RelatorioCTEComplementar()

'Declaração de variáveis.
Dim Arqs As Variant, Arq As Variant
Dim CTe As New DOMDocument
Dim CHAVES, Cts As IXMLDOMNodeList
Dim CHAVE, Ct As IXMLDOMNode
Dim INI As Date
Dim i As Long, I2 As Long, UL As Long, INICIO As Long

'Chama a macro para desativar elementos.
Call DesativarElementos
Call Desbloquear

'Tratamento de erros.
'On Error GoTo erro:

    'Passo 01: Listar os endereços dos XML.
    Arqs = Application.GetOpenFilename("Arquivos XML (*.xml), *.xml", , "Selecione os arquivos XML", , True)
    
    'Guarda o tempo inicial que a macro começou a rodar.
    INI = Now
    
    'Passo 02: Abrir o arquivo XML.
    For Each Arq In Arqs
        
        'Faz a contagem de arquivos inportados.
        i = i + 1
        
        CTe.Load (Arq)
        
        Set CHAVES = CTe.SelectNodes("//infNFe")
        Set Cts = CTe.SelectNodes("//infCte")
        
            If Cts.Length <> 0 Then
                
                I2 = I2 + 1
                               
                If CHAVES.Length = 0 Then
                                                                                           
                        For Each Ct In Cts
                                                                                           
                            With RelatórioComplementar.Range("A" & Rows.Count).End(xlUp).Offset(1)
                            
                                'Passo 03: Coletar as informações da NF (nNF, dhEmi, chNFe)
                                .Value = "'" & Right(CTe.SelectSingleNode("//@Id").Text, 44)
                                .Offset(, 1).Value = "'" & ValidarTag(Ct, "infCteComp/chCTe")
                                
                            End With
                                                                       
                        Next Ct
                                                                       
                Else
                          
                    For Each CHAVE In CHAVES
                                                                        
                        For Each Ct In Cts
                                                                                                
                            With RelatórioComplementar.Range("A" & Rows.Count).End(xlUp).Offset(1)
                            
                                'Passo 03: Coletar as informações da NF (nNF, dhEmi, chNFe)
                                .Value = "'" & Right(CTe.SelectSingleNode("//@Id").Text, 44)
                                .Offset(, 1).Value = "'" & ValidarTag(Ct, "infCteComp/chCTe")
                                
                            End With
                                                
                        Next Ct
                                                
                'Passo 05: Repetir o passo 3 e 4.
                    Next CHAVE
                                
                End If
                                             
            End If
      
    'Passo 06: Repetir os passos 2 a 4.
    Next Arq
        
If RelatórioComplementar.AutoFilterMode = False Then RelatórioComplementar.Range("A2:C" & Rows.Count).AutoFilter

UL = RelatórioComplementar.Cells(Cells.Rows.Count, 1).End(xlUp).Row

For INICIO = 3 To UL

    RelatórioComplementar.Cells(INICIO, 3) = Application.WorksheetFunction.XLookup(Right(RelatórioComplementar.Cells(INICIO, 2), 20), RelatórioCTE.Range("AC:AC"), RelatórioCTE.Range("AB:AB"), "Chave Não Encontrada")

Next INICIO

'Formata as colunas e alinha o conteúdo das células.
RelatórioComplementar.Activate
RelatórioComplementar.Cells.Select
RelatórioComplementar.Cells.EntireColumn.AutoFit
    
    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

RelatórioComplementar.Activate

'Seleciona a célula A3.
Range("A2").Select
        
'Exibe mesnagem ao usuário, informando tempo de execução e quantidade de arquivos processados.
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

