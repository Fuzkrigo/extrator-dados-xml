Attribute VB_Name = "RelatórioCT"
Option Explicit

'D: Criar um relatório de destaque do ICMS com visão dos produtos.
Public Sub RelatorioCTE()

'Declaração de variáveis.
Dim Arqs As Variant, Arq As Variant
Dim CTe As New DOMDocument
Dim CHAVES, Cts As IXMLDOMNodeList
Dim CHAVE, Ct As IXMLDOMNode
Dim INI As Date
Dim i As Long, I2 As Long

'Chama a macro para desativar elementos.
Call DesativarElementos
Call Desbloquear

'Tratamento de erros.
On Error GoTo erro:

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
                                                                                           
                            With RelatórioCTE.Range("A" & Rows.Count).End(xlUp).Offset(1)
                            
                                'Passo 03: Coletar as informações da NF (nNF, dhEmi, chNFe)
                                .Value = CTe.SelectSingleNode("//nCT").Text
                                .Offset(, 1).Value = Left(CTe.SelectSingleNode("//dhEmi").Text, 10)
                                .Offset(, 2).Value = Left(CTe.SelectSingleNode("//dhRecbto").Text, 10)
                                .Offset(, 3).Value = "'" & Right(CTe.SelectSingleNode("//@Id").Text, 44)
                                
                                    If CTe.SelectSingleNode("//modal").Text = "01" Then
                                    
                                            .Offset(, 4).Value = "01 - Rodoviário"
                                        
                                        ElseIf CTe.SelectSingleNode("//modal").Text = "02" Then
                                        
                                            .Offset(, 4).Value = "02 - Aéreo"
                                    
                                        ElseIf CTe.SelectSingleNode("//modal").Text = "03" Then
                                            
                                            .Offset(, 4).Value = "03 - Aquaviário"
                                            
                                        ElseIf CTe.SelectSingleNode("//modal").Text = "04" Then
                                        
                                            .Offset(, 4).Value = "04 - Ferroviário"
                                            
                                        ElseIf CTe.SelectSingleNode("//modal").Text = "05" Then
                                        
                                            .Offset(, 4).Value = "05 - Dutoviário"
                                            
                                        ElseIf CTe.SelectSingleNode("//modal").Text = "06" Then
                                        
                                            .Offset(, 4).Value = "06 - Multimodal"
                                        
                                        Else
                                        
                                            .Offset(, 4).Value = CTe.SelectSingleNode("//modal").Text
                                    
                                    End If
                                    
                                    If CTe.SelectSingleNode("//tpServ").Text = 0 Then
                                        
                                            .Offset(, 5).Value = "0 - Normal"
                                        
                                        ElseIf CTe.SelectSingleNode("//tpServ").Text = 1 Then
                                            
                                            .Offset(, 5).Value = "1 - Subcontratação"
                                        
                                        ElseIf CTe.SelectSingleNode("//tpServ").Text = 2 Then
                                        
                                            .Offset(, 5).Value = "2 - Redespacho"
                                        
                                        ElseIf CTe.SelectSingleNode("//tpServ").Text = 3 Then
                                            
                                            .Offset(, 5).Value = "3 - Redespacho Intermediário"
                                        
                                        ElseIf CTe.SelectSingleNode("//tpServ").Text = 4 Then
                                        
                                            .Offset(, 5).Value = "4 - Serviço Vinculado a Multimodal"
                                        
                                        Else
                                            
                                            .Offset(, 5).Value = CTe.SelectSingleNode("//tpServ").Text
                                    
                                    End If
                                
                                    If CTe.SelectSingleNode("//toma").Text = 0 Then
                                    
                                            .Offset(, 6).Value = "Remetente"
                                        
                                        ElseIf CTe.SelectSingleNode("//toma").Text = 1 Then
                                        
                                            .Offset(, 6).Value = "Expedidor"
                                        
                                        ElseIf CTe.SelectSingleNode("//toma").Text = 2 Then
                                        
                                            .Offset(, 6).Value = "Recebedor"
                                    
                                        ElseIf CTe.SelectSingleNode("//toma").Text = 3 Then
                                        
                                            .Offset(, 6).Value = "Destinatário"
                                        
                                        Else
                                        
                                            .Offset(, 6).Value = CTe.SelectSingleNode("//toma").Text
                                    
                                    End If
                                                                    
                                .Offset(, 7).Value = "'" & UCase(ValidarTag(Ct, "emit/xNome"))
                                .Offset(, 8).Value = "'" & Format(ValidarTag(Ct, "emit/CNPJ"), "00\.000\.000\/0000-00")
                                .Offset(, 9).Value = "'" & ValidarTag(Ct, "emit/IE")
                                .Offset(, 10).Value = "'" & UCase(ValidarTag(Ct, "rem/xNome"))
                                .Offset(, 11).Value = "'" & Format(ValidarTag(Ct, "rem/CNPJ"), "00\.000\.000\/0000-00")
                                .Offset(, 12).Value = "'" & ValidarTag(Ct, "rem/IE")
                                .Offset(, 13).Value = "'" & UCase(ValidarTag(Ct, "dest/xNome"))
                                .Offset(, 14).Value = "'" & Format(ValidarTag(Ct, "dest/CNPJ"), "00\.000\.000\/0000-00")
                                .Offset(, 15).Value = "'" & ValidarTag(Ct, "dest/IE")
                                .Offset(, 16).Value = "'" & UCase(ValidarTag(Ct, "exped/xNome"))
                                .Offset(, 17).Value = "'" & Format(ValidarTag(Ct, "exped/CNPJ"), "00\.000\.000\/0000-00")
                                .Offset(, 18).Value = "'" & ValidarTag(Ct, "exped/IE")
                                .Offset(, 19).Value = "'" & UCase(ValidarTag(Ct, "receb/xNome"))
                                .Offset(, 20).Value = "'" & Format(ValidarTag(Ct, "receb/CNPJ"), "00\.000\.000\/0000-00")
                                .Offset(, 21).Value = "'" & ValidarTag(Ct, "receb/IE")
                                .Offset(, 22).Value = ValidarValores(Ct, "vPrest/vTPrest")
                                .Offset(, 23).Value = "'" & ValidarTag(Ct, "imp//CST")
                                .Offset(, 24).Value = ValidarValores(Ct, "imp//vBC")
                                .Offset(, 25).Value = ValidarAliquota(Ct, "imp//pICMS")
                                .Offset(, 26).Value = ValidarValores(Ct, "imp//vICMS")
                                .Offset(, 27).Value = "'-----------------------------"
                                .Offset(, 28).Value = "'" & Right(CTe.SelectSingleNode("//@Id").Text, 20)
                                .Offset(, 29).Value = ValidarValores(Ct, "imp//ICMSUFFim/vBCUFFim")
                                .Offset(, 30).Value = ValidarValores(Ct, "imp//ICMSUFFim/pFCPUFFim")
                                .Offset(, 31).Value = ValidarValores(Ct, "imp//ICMSUFFim/vFCPUFFim")
                                
                            End With
                                                                       
                        Next Ct
                                                                       
                    Else
                          
                    For Each CHAVE In CHAVES
                                                                        
                        For Each Ct In Cts
                                                                                                
                            With RelatórioCTE.Range("A" & Rows.Count).End(xlUp).Offset(1)
                            
                                'Passo 03: Coletar as informações da NF (nNF, dhEmi, chNFe)
                                .Value = CTe.SelectSingleNode("//nCT").Text
                                .Offset(, 1).Value = Left(CTe.SelectSingleNode("//dhEmi").Text, 10)
                                .Offset(, 2).Value = Left(CTe.SelectSingleNode("//dhRecbto").Text, 10)
                                .Offset(, 3).Value = "'" & Right(CTe.SelectSingleNode("//@Id").Text, 44)
                                
                                    If CTe.SelectSingleNode("//modal").Text = "01" Then
                                    
                                            .Offset(, 4).Value = "01 - Rodoviário"
                                        
                                        ElseIf CTe.SelectSingleNode("//modal").Text = "02" Then
                                        
                                            .Offset(, 4).Value = "02 - Aéreo"
                                    
                                        ElseIf CTe.SelectSingleNode("//modal").Text = "03" Then
                                            
                                            .Offset(, 4).Value = "03 - Aquaviário"
                                            
                                        ElseIf CTe.SelectSingleNode("//modal").Text = "04" Then
                                        
                                            .Offset(, 4).Value = "04 - Ferroviário"
                                            
                                        ElseIf CTe.SelectSingleNode("//modal").Text = "05" Then
                                        
                                            .Offset(, 4).Value = "05 - Dutoviário"
                                            
                                        ElseIf CTe.SelectSingleNode("//modal").Text = "06" Then
                                        
                                            .Offset(, 4).Value = "06 - Multimodal"
                                        
                                        Else
                                        
                                            .Offset(, 4).Value = CTe.SelectSingleNode("//modal").Text
                                    
                                    End If
                                    
                                    If CTe.SelectSingleNode("//tpServ").Text = 0 Then
                                        
                                            .Offset(, 5).Value = "0 - Normal"
                                        
                                        ElseIf CTe.SelectSingleNode("//tpServ").Text = 1 Then
                                            
                                            .Offset(, 5).Value = "1 - Subcontratação"
                                        
                                        ElseIf CTe.SelectSingleNode("//tpServ").Text = 2 Then
                                        
                                            .Offset(, 5).Value = "2 - Redespacho"
                                        
                                        ElseIf CTe.SelectSingleNode("//tpServ").Text = 3 Then
                                            
                                            .Offset(, 5).Value = "3 - Redespacho Intermediário"
                                        
                                        ElseIf CTe.SelectSingleNode("//tpServ").Text = 4 Then
                                        
                                            .Offset(, 5).Value = "4 - Serviço Vinculado a Multimodal"
                                        
                                        Else
                                            
                                            .Offset(, 5).Value = CTe.SelectSingleNode("//tpServ").Text
                                    
                                    End If
                                
                                    If CTe.SelectSingleNode("//toma").Text = 0 Then
                                    
                                            .Offset(, 6).Value = "Remetente"
                                        
                                        ElseIf CTe.SelectSingleNode("//toma").Text = 1 Then
                                        
                                            .Offset(, 6).Value = "Expedidor"
                                        
                                        ElseIf CTe.SelectSingleNode("//toma").Text = 2 Then
                                        
                                            .Offset(, 6).Value = "Recebedor"
                                    
                                        ElseIf CTe.SelectSingleNode("//toma").Text = 3 Then
                                        
                                            .Offset(, 6).Value = "Destinatário"
                                        
                                        Else
                                        
                                            .Offset(, 6).Value = CTe.SelectSingleNode("//toma").Text
                                    
                                    End If
                                                                    
                                .Offset(, 7).Value = "'" & UCase(ValidarTag(Ct, "emit/xNome"))
                                .Offset(, 8).Value = "'" & Format(ValidarTag(Ct, "emit/CNPJ"), "00\.000\.000\/0000-00")
                                .Offset(, 9).Value = "'" & ValidarTag(Ct, "emit/IE")
                                .Offset(, 10).Value = "'" & UCase(ValidarTag(Ct, "rem/xNome"))
                                .Offset(, 11).Value = "'" & Format(ValidarTag(Ct, "rem/CNPJ"), "00\.000\.000\/0000-00")
                                .Offset(, 12).Value = "'" & ValidarTag(Ct, "rem/IE")
                                .Offset(, 13).Value = "'" & UCase(ValidarTag(Ct, "dest/xNome"))
                                .Offset(, 14).Value = "'" & Format(ValidarTag(Ct, "dest/CNPJ"), "00\.000\.000\/0000-00")
                                .Offset(, 15).Value = "'" & ValidarTag(Ct, "dest/IE")
                                .Offset(, 16).Value = "'" & UCase(ValidarTag(Ct, "exped/xNome"))
                                .Offset(, 17).Value = "'" & Format(ValidarTag(Ct, "exped/CNPJ"), "00\.000\.000\/0000-00")
                                .Offset(, 18).Value = "'" & ValidarTag(Ct, "exped/IE")
                                .Offset(, 19).Value = "'" & UCase(ValidarTag(Ct, "receb/xNome"))
                                .Offset(, 20).Value = "'" & Format(ValidarTag(Ct, "receb/CNPJ"), "00\.000\.000\/0000-00")
                                .Offset(, 21).Value = "'" & ValidarTag(Ct, "receb/IE")
                                .Offset(, 22).Value = ValidarValores(Ct, "vPrest/vTPrest")
                                .Offset(, 23).Value = "'" & ValidarTag(Ct, "imp//CST")
                                .Offset(, 24).Value = ValidarValores(Ct, "imp//vBC")
                                .Offset(, 25).Value = ValidarAliquota(Ct, "imp//pICMS")
                                .Offset(, 26).Value = ValidarValores(Ct, "imp//vICMS")
                                .Offset(, 27).Value = "'" & ValidarTag(CHAVE, "chave")
                                .Offset(, 28).Value = "'" & Right(CTe.SelectSingleNode("//@Id").Text, 20)
                                .Offset(, 29).Value = ValidarValores(Ct, "ICMSUFFim//vBCUFFim")
                                .Offset(, 30).Value = ValidarValores(Ct, "ICMSUFFim//pFCPUFFim")
                                .Offset(, 31).Value = ValidarValores(Ct, "ICMSUFFim//vFCPUFFim")
                                
                            End With
                                                
                        Next Ct
                                                
                'Passo 05: Repetir o passo 3 e 4.
                    Next CHAVE
                                
                End If
                                             
            End If
      
    'Passo 06: Repetir os passos 2 a 4.
    Next Arq
    
If RelatórioCTE.AutoFilterMode = False Then RelatórioCTE.Range("A2:AF" & Rows.Count).AutoFilter

RelatórioCTE.Activate

'Formata as colunas e alinha o conteúdo das células.
RelatórioCTE.Cells.Select
RelatórioCTE.Cells.EntireColumn.AutoFit
    
    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
        
RelatórioCTE.Activate
        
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

