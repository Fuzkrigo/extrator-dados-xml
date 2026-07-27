Attribute VB_Name = "Relatorio_REINF_PF"
Option Explicit

' ==========================================================
'  FUNÇÃO PRINCIPAL
' ==========================================================
Sub Importar_REINF_PF_R4010()

Dim pasta                               As String
Dim f                                   As String
Dim ns                                  As String

Dim WS                                  As Worksheet

Dim linha                               As Long
Dim qtdIde                              As Long

Dim xml                                 As MSXML2.DOMDocument60

Dim ideList                             As MSXML2.IXMLDOMNodeList

Dim ide                                 As IXMLDOMNode

Dim dictBase                            As Object
Dim dictLinha                           As Object

Dim cabecalhoCriado                     As Boolean

Call DesativarElementos
Call Desbloquear

' Seleciona pasta
With Application.FileDialog(msoFileDialogFolderPicker)
    .Title = "Selecione a pasta com os XML (R-4010 - PF)"
    If .Show <> -1 Then Exit Sub
    pasta = .SelectedItems(1) & "\"
End With

' Planilha destino
'Set ws = ThisWorkbook.Sheets(1)
Set WS = RelatorioPF
WS.Cells.Clear
linha = 2
cabecalhoCriado = False

' Itera arquivos XML
f = Dir(pasta & "*.xml")

RelatorioPF.Columns("J:J").NumberFormat = "@"
RelatorioPF.Columns("M:N").NumberFormat = "@"

Do While f <> ""

    Set xml = New MSXML2.DOMDocument60
    xml.async = False
    xml.validateOnParse = False
    
    If xml.Load(pasta & f) Then
    
        ' Checagem: é R-4010 PF? (tolerante a namespace)
        If Not xml.SelectSingleNode("//*[local-name()='evtRetPF']") Is Nothing Then
            
            ' Namespace do R-4010 (ajuste se vier outra versão no seu XML)
            ns = "xmlns:r='http://www.reinf.esocial.gov.br/schemas/evt4010PagtoBeneficiarioPF/v2_01_02'"
            xml.SetProperty "SelectionLanguage", "XPath"
            xml.SetProperty "SelectionNamespaces", ns
            
            ' Dicionário base com todas as chaves e defaults
            Set dictBase = CriarDicionarioTags()
            dictBase("Arquivo_Origem") = f
            
            ' Preenche os CAMPOS GERAIS (que NÃO mudam por idePgto)
            PreencherCamposGerais xml, dictBase
            
            ' Lista de <idePgto>
            Set ideList = xml.SelectNodes("//r:evtRetPF//r:idePgto")
            qtdIde = ideList.Length
            
            ' Cabeçalho (uma única vez, na primeira linha válida)
            If Not cabecalhoCriado Then
            
                EscreverCabecalho WS, dictBase, linha
                linha = linha + 1
                cabecalhoCriado = True
                
            End If
            
            If qtdIde > 0 Then
            
                ' Para cada idePgto -> 1 linha
                For Each ide In ideList
                
                    Set dictLinha = CloneDict(dictBase)
                    PreencherCamposIdePgto ide, dictLinha
                    dictLinha("Qtd_Pagamentos_Agregados") = qtdIde
                    EscreverLinha WS, dictLinha, linha
                    linha = linha + 1
                    
                Next ide
                
            Else
            
                ' Sem idePgto: registra 1 linha com campos gerais
                dictBase("Qtd_Pagamentos_Agregados") = 0
                EscreverLinha WS, dictBase, linha
                linha = linha + 1
                
            End If
            
        End If
        
    End If
    
    f = Dir()
    
Loop

Call FormatarPlanilha_REINF(RelatorioPF, RelatorioPF.Cells(RelatorioPF.Rows.Count, 2).End(xlUp).Row, RelatorioPF.Cells(2, RelatorioPF.Columns.Count).End(xlToLeft).Column)

Call Bloquear
Call ReativarElementos

MsgBox "Importação concluída!", vbInformation

End Sub


' ==========================================================
'  CRIA O DICIONÁRIO COM TODAS AS KEYS (COM PADRÕES)
' ==========================================================
Function CriarDicionarioTags() As Object

Dim d                                   As Object

Set d = CreateObject("Scripting.Dictionary")

' ---- SUAS CHAVES (mantidas) ----
d.Add "Arquivo_Origem", "----------"
d.Add "ID_Evento", "----------"
d.Add "Ind_Retificacao", "----------"
d.Add "Nr_Recibo_Anterior", "----------"
d.Add "Periodo_Apuracao", "----------"
d.Add "Tipo_Ambiente", "----------"
d.Add "Processo_Emissao", "----------"
d.Add "Versao_Processo", "----------"
d.Add "Tipo_Insc_Contrib", "----------"
d.Add "Nr_Insc_Contrib", "----------"
d.Add "Nat_Juridica", "----------"
d.Add "Tipo_Insc_Estab", "----------"
d.Add "Nr_Insc_Estab", "----------"
d.Add "CPF_Beneficiario", "----------"
d.Add "Nome_Beneficiario", "----------"
d.Add "Benef_Dep_CPF1", "----------"
d.Add "Benef_Dep_Relacao1", "----------"
d.Add "Benef_Dep_Descricao1", "----------"
d.Add "Natureza_Rendimento", "----------"
d.Add "Observacoes", "----------"
d.Add "Data_Fato_Gerador", "----------"
d.Add "Competencia_FG", "----------"
d.Add "Ind_13_Salario", "----------"
d.Add "Valor_Bruto_TOTAL", "----------"
d.Add "Valor_Base_IR_TOTAL", "----------"
d.Add "Valor_IR_Retido_TOTAL", "----------"
d.Add "Ind_RRA", "----------"
d.Add "Ind_FCI_SCP", "----------"
d.Add "FundoSCP_Nr_Inscricao", "----------"
d.Add "Perc_SCP", "----------"
d.Add "Ind_Decisao_Judicial", "----------"
d.Add "Exterior_Pais_Resid", "----------"
d.Add "Ded_Tipo1", "----------"
d.Add "Ded_Valor1", "----------"
d.Add "Ded_Info_Entid1", "----------"
d.Add "PensaoAlim_CPF1", "----------"
d.Add "PensaoAlim_Valor1", "----------"
d.Add "PensaoAlim_CPF2", "----------"
d.Add "PensaoAlim_Valor2", "----------"
d.Add "PrevCompl_CNPJ1", "----------"
d.Add "PrevCompl_Valor1", "----------"
d.Add "PrevCompl_CNPJ2", "----------"
d.Add "PrevCompl_Valor2", "----------"
d.Add "RendIsento_Indicativo", "----------"
d.Add "RendIsento_Valor", "----------"
d.Add "RendIsento_Descricao", "----------"
d.Add "IR_Data_Laudo", "----------"
d.Add "IR_Proc_Tipo1", "----------"
d.Add "IR_Proc_Numero1", "----------"
d.Add "IR_Proc_CodSusp1", "----------"
d.Add "IR_Proc_Vlr_NRetido1", "----------"
d.Add "IR_Proc_Vlr_DepJud1", "----------"
d.Add "IR_Proc_Vlr_CmpAnoCal1", "----------"
d.Add "IR_Proc_Vlr_CmpAnoAnt1", "----------"
d.Add "IR_Proc_Vlr_RendSusp1", "----------"
d.Add "IR_Proc_Ded_Tipo1", "----------"
d.Add "IR_Proc_Ded_Valor1", "----------"
d.Add "IR_Proc_Ded_CPF1", "----------"
d.Add "IR_Proc_Ded_VlrDep1", "----------"
d.Add "IR_Proc_Tipo2", "----------"
d.Add "IR_Proc_Numero2", "----------"
d.Add "IR_Proc_CodSusp2", "----------"
d.Add "IR_Proc_Vlr_NRetido2", "----------"
d.Add "IR_Proc_Vlr_DepJud2", "----------"
d.Add "IR_Proc_Vlr_CmpAnoCal2", "----------"
d.Add "IR_Proc_Vlr_CmpAnoAnt2", "----------"
d.Add "IR_Proc_Vlr_RendSusp2", "----------"
d.Add "IR_Proc_Ded_Tipo2", "----------"
d.Add "IR_Proc_Ded_Valor2", "----------"
d.Add "IR_Proc_Ded_CPF2", "----------"
d.Add "IR_Proc_Ded_VlrDep2", "----------"
d.Add "RRA_Tipo_Processo", "----------"
d.Add "RRA_Nr_Processo", "----------"
d.Add "RRA_Descricao", "----------"
d.Add "RRA_Qtd_Meses", "----------"
d.Add "RRA_Origem_Recursos", "----------"
d.Add "RRA_CNPJ_Origem", "----------"
d.Add "RRA_Desp_Custas", "----------"
d.Add "RRA_Desp_Advogados", "----------"
d.Add "RRA_Tipo_Insc_Adv1", "----------"
d.Add "RRA_Nr_Insc_Adv1", "----------"
d.Add "RRA_Valor_Adv1", "----------"
d.Add "RRA_Tipo_Insc_Adv2", "----------"
d.Add "RRA_Nr_Insc_Adv2", "----------"
d.Add "RRA_Valor_Adv2", "----------"
d.Add "ProcJud_Numero1", "----------"
d.Add "ProcJud_IndOrigem1", "----------"
d.Add "ProcJud_CNPJ_Origem1", "----------"
d.Add "ProcJud_Descricao1", "----------"
d.Add "ProcJud_Desp_Custas1", "----------"
d.Add "ProcJud_Desp_Adv1", "----------"
d.Add "ProcJud_Adv1_TipoInsc", "----------"
d.Add "ProcJud_Adv1_NrInsc", "----------"
d.Add "ProcJud_Adv1_Valor", "----------"
d.Add "ProcJud_Numero2", "----------"
d.Add "ProcJud_IndOrigem2", "----------"
d.Add "ProcJud_CNPJ_Origem2", "----------"
d.Add "ProcJud_Descricao2", "----------"
d.Add "ProcJud_Desp_Custas2", "----------"
d.Add "ProcJud_Desp_Adv2", "----------"
d.Add "ProcJud_Adv2_TipoInsc", "----------"
d.Add "ProcJud_Adv2_NrInsc", "----------"
d.Add "ProcJud_Adv2_Valor", "----------"
d.Add "Exterior_Ind_NIF", "----------"
d.Add "Exterior_NIF_Benef", "----------"
d.Add "Exterior_Relac_Fonte", "----------"
d.Add "Exterior_Forma_Tribut", "----------"
d.Add "Exterior_End_Lograd", "----------"
d.Add "Exterior_End_Numero", "----------"
d.Add "Exterior_End_Compl", "----------"
d.Add "Exterior_End_Bairro", "----------"
d.Add "Exterior_End_Cidade", "----------"
d.Add "Exterior_End_Estado", "----------"
d.Add "Exterior_End_CodPostal", "----------"
d.Add "Exterior_End_Telefone", "----------"
d.Add "PlanSaude_CNPJ_Oper1", "----------"
d.Add "PlanSaude_Reg_ANS1", "----------"
d.Add "PlanSaude_Vlr_Titular1", "----------"
d.Add "PlanSaude_CPF_Dep1", "----------"
d.Add "PlanSaude_Nome_Dep1", "----------"
d.Add "PlanSaude_DtNasc_Dep1", "----------"
d.Add "PlanSaude_Vlr_Dep1", "----------"
d.Add "PlanSaude_Reemb_Tit_Tipo1", "----------"
d.Add "PlanSaude_Reemb_Tit_Insc1", "----------"
d.Add "PlanSaude_Reemb_Tit_Comp1", "----------"
d.Add "PlanSaude_Reemb_Tit_Ant1", "----------"
d.Add "PlanSaude_Reemb_Dep_Tipo1", "----------"
d.Add "PlanSaude_Reemb_Dep_Insc1", "----------"
d.Add "PlanSaude_Reemb_Dep_Comp1", "----------"
d.Add "PlanSaude_Reemb_Dep_Ant1", "----------"
d.Add "PlanSaude_CNPJ_Oper2", "----------"
d.Add "PlanSaude_Reg_ANS2", "----------"
d.Add "PlanSaude_Vlr_Titular2", "----------"
d.Add "Qtd_Pagamentos_Agregados", "----------"

Set CriarDicionarioTags = d

End Function

' ==========================================================
'  UTILITÁRIOS DE XPATH
' ==========================================================
Function GetXML(doc As MSXML2.DOMDocument60, ByVal xpath As String) As String
' Para XPaths absolutos (no documento)

Dim n                                   As IXMLDOMNode
Dim v                                   As String

Set n = doc.SelectSingleNode(xpath)

If n Is Nothing Then

    v = "----------"
    
Else

    v = Trim(n.Text)
    
    If v = "" Then v = "----------"
    
End If

GetXML = v

End Function

Function GetXMLFrom(ctx As IXMLDOMNode, ByVal relXPath As String) As String
' Para XPaths relativos (a partir de um nó, ex.: idePgto)

Dim n                                   As IXMLDOMNode
Dim v                                   As String

Set n = ctx.SelectSingleNode(relXPath)

If n Is Nothing Then

    v = "----------"
    
Else

    v = Trim(n.Text)
    
    If v = "" Then v = "----------"
    
End If

GetXMLFrom = v

End Function

Function GetCount(doc As MSXML2.DOMDocument60, ByVal xpath As String) As Long

    GetCount = doc.SelectNodes(xpath).Length
    
End Function

' ==========================================================
'  PREENCHE CAMPOS GERAIS (independentes de idePgto)
' ==========================================================
Sub PreencherCamposGerais(doc As MSXML2.DOMDocument60, d As Object)

' ideEvento
d("ID_Evento") = GetXML(doc, "//r:evtRetPF/@id")
d("Ind_Retificacao") = GetXML(doc, "//r:evtRetPF/r:ideEvento/r:indRetif")
d("Nr_Recibo_Anterior") = GetXML(doc, "//r:evtRetPF/r:ideEvento/r:nrRecibo")
d("Periodo_Apuracao") = GetXML(doc, "//r:evtRetPF/r:ideEvento/r:perApur")
d("Tipo_Ambiente") = GetXML(doc, "//r:evtRetPF/r:ideEvento/r:tpAmb")
d("Processo_Emissao") = GetXML(doc, "//r:evtRetPF/r:ideEvento/r:procEmi")
d("Versao_Processo") = GetXML(doc, "//r:evtRetPF/r:ideEvento/r:verProc")

' ideContri
d("Tipo_Insc_Contrib") = GetXML(doc, "//r:evtRetPF/r:ideContri/r:tpInsc")
d("Nr_Insc_Contrib") = GetXML(doc, "//r:evtRetPF/r:ideContri/r:nrInsc")
d("Nat_Juridica") = GetXML(doc, "//r:evtRetPF/r:ideContri/r:infoComplContri/r:natJur")

' ideEstab
d("Tipo_Insc_Estab") = GetXML(doc, "//r:evtRetPF/r:ideEstab/r:tpInscEstab")
d("Nr_Insc_Estab") = GetXML(doc, "//r:evtRetPF/r:ideEstab/r:nrInscEstab")

' ideBenef (gerais)
d("CPF_Beneficiario") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:cpfBenef")
d("Nome_Beneficiario") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:nmBenef")

' Dependente 1 (se houver)
d("Benef_Dep_CPF1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideDep[1]/r:cpfDep")
d("Benef_Dep_Relacao1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideDep[1]/r:relDep")
d("Benef_Dep_Descricao1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideDep[1]/r:descrDep")

' Plano de saúde (ficam no beneficiário, logo são gerais)
d("PlanSaude_CNPJ_Oper1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[1]/r:nrInsc")
d("PlanSaude_Reg_ANS1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[1]/r:regANS")
d("PlanSaude_Vlr_Titular1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[1]/r:vlrSaude")
d("PlanSaude_CPF_Dep1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[1]/r:infoDependPl/r:cpfDep")
d("PlanSaude_Vlr_Dep1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[1]/r:infoDependPl/r:vlrSaude")
d("PlanSaude_Reemb_Tit_Tipo1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[1]/r:infoReemb/r:tpInsc")
d("PlanSaude_Reemb_Tit_Insc1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[1]/r:infoReemb/r:nrInsc")
d("PlanSaude_Reemb_Tit_Comp1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[1]/r:infoReemb/r:vlrReemb")
d("PlanSaude_Reemb_Tit_Ant1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[1]/r:infoReemb/r:vlrReembAnt")
d("PlanSaude_Reemb_Dep_Tipo1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[1]/r:infoDependPl/r:infoReembDep/r:tpInsc")
d("PlanSaude_Reemb_Dep_Insc1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[1]/r:infoDependPl/r:infoReembDep/r:nrInsc")
d("PlanSaude_Reemb_Dep_Comp1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[1]/r:infoDependPl/r:infoReembDep/r:vlrReemb")
d("PlanSaude_Reemb_Dep_Ant1") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[1]/r:infoDependPl/r:infoReembDep/r:vlrReembAnt")
d("PlanSaude_CNPJ_Oper2") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[2]/r:nrInsc")
d("PlanSaude_Reg_ANS2") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[2]/r:regANS")
d("PlanSaude_Vlr_Titular2") = GetXML(doc, "//r:evtRetPF//r:ideBenef/r:ideOpSaude[2]/r:vlrSaude")

End Sub

' ==========================================================
'  PREENCHE CAMPOS ESPECÍFICOS DE UM idePgto (1 linha)
' ==========================================================
Sub PreencherCamposIdePgto(idePgto As IXMLDOMNode, d As Object)

' idePgto - cabeçalho
d("Natureza_Rendimento") = GetXMLFrom(idePgto, "r:natRend")
d("Observacoes") = GetXMLFrom(idePgto, "r:observ")

' infoPgto (dentro do idePgto)
d("Data_Fato_Gerador") = GetXMLFrom(idePgto, "r:infoPgto/r:dtFG")
d("Competencia_FG") = GetXMLFrom(idePgto, "r:infoPgto/r:compFP")
d("Ind_13_Salario") = GetXMLFrom(idePgto, "r:infoPgto/r:indDecTerc")
d("Valor_Bruto_TOTAL") = GetXMLFrom(idePgto, "r:infoPgto/r:vlrRendBruto")
d("Valor_Base_IR_TOTAL") = GetXMLFrom(idePgto, "r:infoPgto/r:vlrRendTrib")
d("Valor_IR_Retido_TOTAL") = GetXMLFrom(idePgto, "r:infoPgto/r:vlrIR")
d("Ind_RRA") = GetXMLFrom(idePgto, "r:infoPgto/r:indRRA")
d("Ind_FCI_SCP") = GetXMLFrom(idePgto, "r:infoPgto/r:indFciScp")
d("FundoSCP_Nr_Inscricao") = GetXMLFrom(idePgto, "r:infoPgto/r:nrInscFciScp")
d("Perc_SCP") = GetXMLFrom(idePgto, "r:infoPgto/r:percSCP")
d("Ind_Decisao_Judicial") = GetXMLFrom(idePgto, "r:infoPgto/r:indJud")
d("Exterior_Pais_Resid") = GetXMLFrom(idePgto, "r:infoPgto/r:paisResidExt")

' detDed (primeiro)
d("Ded_Tipo1") = GetXMLFrom(idePgto, "r:infoPgto/r:detDed[1]/r:indTpDeducao")
d("Ded_Valor1") = GetXMLFrom(idePgto, "r:infoPgto/r:detDed[1]/r:vlrDeducao")
d("Ded_Info_Entid1") = GetXMLFrom(idePgto, "r:infoPgto/r:detDed[1]/r:infoEntid")

' Pensões/dependentes dentro da dedução (primeiros 2)
d("PensaoAlim_CPF1") = GetXMLFrom(idePgto, "r:infoPgto/r:detDed[1]/r:benefPen[1]/r:cpfDep")
d("PensaoAlim_Valor1") = GetXMLFrom(idePgto, "r:infoPgto/r:detDed[1]/r:benefPen[1]/r:vlrDepen")
d("PensaoAlim_CPF2") = GetXMLFrom(idePgto, "r:infoPgto/r:detDed[1]/r:benefPen[2]/r:cpfDep")
d("PensaoAlim_Valor2") = GetXMLFrom(idePgto, "r:infoPgto/r:detDed[1]/r:benefPen[2]/r:vlrDepen")

' Previdência complementar (1ª ocorrência)
d("PrevCompl_CNPJ1") = GetXMLFrom(idePgto, "r:infoPgto/r:detDed[1]/r:nrInscPrevComp")
d("PrevCompl_Valor1") = GetXMLFrom(idePgto, "r:infoPgto/r:detDed[1]/r:vlrPatrocFunp")
' Segunda ocorrência (se necessário, deixar como padrão, pois estamos mapeando somente a 1ª)
' d("PrevCompl_CNPJ2")   = ...
' d("PrevCompl_Valor2")  = ...

' Rendimentos isentos (1º)
d("RendIsento_Indicativo") = GetXMLFrom(idePgto, "r:infoPgto/r:rendIsento[1]/r:tpIsencao")
d("RendIsento_Valor") = GetXMLFrom(idePgto, "r:infoPgto/r:rendIsento[1]/r:vlrIsento")
d("RendIsento_Descricao") = GetXMLFrom(idePgto, "r:infoPgto/r:rendIsento[1]/r:descRendimento")
d("IR_Data_Laudo") = GetXMLFrom(idePgto, "r:infoPgto/r:rendIsento[1]/r:dtLaudo")

' Processos relacionados a não retenção / depósito (infoProcRet 1 e 2)
' Processo 1
d("IR_Proc_Tipo1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:tpProcRet")
d("IR_Proc_Numero1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:nrProcRet")
d("IR_Proc_CodSusp1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:codSusp")
d("IR_Proc_Vlr_NRetido1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrNRetido")
d("IR_Proc_Vlr_DepJud1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrDepJud")
d("IR_Proc_Vlr_CmpAnoCal1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrCmpAnoCal")
d("IR_Proc_Vlr_CmpAnoAnt1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrCmpAnoAnt")
d("IR_Proc_Vlr_RendSusp1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrRendSusp")
d("IR_Proc_Ded_Tipo1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:dedSusp/r:indTpDeducao")
d("IR_Proc_Ded_Valor1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:dedSusp/r:vlrDedSusp")
d("IR_Proc_Ded_CPF1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:dedSusp/r:benefPen/r:cpfDep")
d("IR_Proc_Ded_VlrDep1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:dedSusp/r:benefPen/r:vlrDepenSusp")

' Processo 2
d("IR_Proc_Tipo2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:tpProcRet")
d("IR_Proc_Numero2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:nrProcRet")
d("IR_Proc_CodSusp2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:codSusp")
d("IR_Proc_Vlr_NRetido2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrNRetido")
d("IR_Proc_Vlr_DepJud2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrDepJud")
d("IR_Proc_Vlr_CmpAnoCal2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrCmpAnoCal")
d("IR_Proc_Vlr_CmpAnoAnt2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrCmpAnoAnt")
d("IR_Proc_Vlr_RendSusp2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrRendSusp")
d("IR_Proc_Ded_Tipo2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:dedSusp/r:indTpDeducao")
d("IR_Proc_Ded_Valor2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:dedSusp/r:vlrDedSusp")
d("IR_Proc_Ded_CPF2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:dedSusp/r:benefPen/r:cpfDep")
d("IR_Proc_Ded_VlrDep2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:dedSusp/r:benefPen/r:vlrDepenSusp")

' RRA (se existir neste idePgto)
d("RRA_Tipo_Processo") = GetXMLFrom(idePgto, "r:infoPgto/r:infoRRA/r:tpProcRRA")
d("RRA_Nr_Processo") = GetXMLFrom(idePgto, "r:infoPgto/r:infoRRA/r:nrProcRRA")
d("RRA_Descricao") = GetXMLFrom(idePgto, "r:infoPgto/r:infoRRA/r:descRRA")
d("RRA_Qtd_Meses") = GetXMLFrom(idePgto, "r:infoPgto/r:infoRRA/r:qtdMesesRRA")
d("RRA_Origem_Recursos") = GetXMLFrom(idePgto, "r:infoPgto/r:infoRRA/r:indOrigRec")
d("RRA_CNPJ_Origem") = GetXMLFrom(idePgto, "r:infoPgto/r:infoRRA/r:cnpjOrigRecurso")
d("RRA_Desp_Custas") = GetXMLFrom(idePgto, "r:infoPgto/r:infoRRA/r:despProcJud/r:vlrDespCustas")
d("RRA_Desp_Advogados") = GetXMLFrom(idePgto, "r:infoPgto/r:infoRRA/r:despProcJud/r:vlrDespAdvogados")
d("RRA_Tipo_Insc_Adv1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoRRA/r:despProcJud/r:ideAdv[1]/r:tpInscAdv")
d("RRA_Nr_Insc_Adv1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoRRA/r:despProcJud/r:ideAdv[1]/r:nrInscAdv")
d("RRA_Valor_Adv1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoRRA/r:despProcJud/r:ideAdv[1]/r:vlrAdv")
d("RRA_Tipo_Insc_Adv2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoRRA/r:despProcJud/r:ideAdv[2]/r:tpInscAdv")
d("RRA_Nr_Insc_Adv2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoRRA/r:despProcJud/r:ideAdv[2]/r:nrInscAdv")
d("RRA_Valor_Adv2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoRRA/r:despProcJud/r:ideAdv[2]/r:vlrAdv")

' ProcJud (decisão judicial) — 1 e 2
d("ProcJud_Numero1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:nrProc")
d("ProcJud_IndOrigem1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:indOrigRec")
d("ProcJud_CNPJ_Origem1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:cnpjOrigRecurso")
d("ProcJud_Descricao1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:desc")
d("ProcJud_Desp_Custas1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:despProcJud/r:vlrDespCustas")
d("ProcJud_Desp_Adv1") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:despProcJud/r:vlrDespAdvogados")
d("ProcJud_Adv1_TipoInsc") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:despProcJud/r:ideAdv[1]/r:tpInscAdv")
d("ProcJud_Adv1_NrInsc") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:despProcJud/r:ideAdv[1]/r:nrInscAdv")
d("ProcJud_Adv1_Valor") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:despProcJud/r:ideAdv[1]/r:vlrAdv")

d("ProcJud_Numero2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:nrProc")
d("ProcJud_IndOrigem2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:indOrigRec")
d("ProcJud_CNPJ_Origem2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:cnpjOrigRecurso")
d("ProcJud_Descricao2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:desc")
d("ProcJud_Desp_Custas2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:despProcJud/r:vlrDespCustas")
d("ProcJud_Desp_Adv2") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:despProcJud/r:vlrDespAdvogados")
d("ProcJud_Adv2_TipoInsc") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:despProcJud/r:ideAdv[1]/r:tpInscAdv")
d("ProcJud_Adv2_NrInsc") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:despProcJud/r:ideAdv[1]/r:nrInscAdv")
d("ProcJud_Adv2_Valor") = GetXMLFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:despProcJud/r:ideAdv[1]/r:vlrAdv")

' infoPgtoExt (pagamento ao exterior) dentro de infoPgto
d("Exterior_Ind_NIF") = GetXMLFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:indNIF")
d("Exterior_NIF_Benef") = GetXMLFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:nifBenef")
d("Exterior_Relac_Fonte") = GetXMLFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:relFontPag")
d("Exterior_Forma_Tribut") = GetXMLFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:frmTribut")
d("Exterior_End_Lograd") = GetXMLFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:dscLograd")
d("Exterior_End_Numero") = GetXMLFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:nrLograd")
d("Exterior_End_Compl") = GetXMLFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:complem")
d("Exterior_End_Bairro") = GetXMLFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:bairro")
d("Exterior_End_Cidade") = GetXMLFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:cidade")
d("Exterior_End_Estado") = GetXMLFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:estado")
d("Exterior_End_CodPostal") = GetXMLFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:codPostal")
d("Exterior_End_Telefone") = GetXMLFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:telef")

End Sub

' ==========================================================
'  CLONAR DICIONÁRIO (mantém ordem de chaves)
' ==========================================================
Function CloneDict(src As Object) As Object

Dim d                                   As Object
Dim k                                   As Variant

Set d = CreateObject("Scripting.Dictionary")

For Each k In src.Keys

    d.Add k, src(k)
    
Next k

Set CloneDict = d

End Function

' ==========================================================
'  ESCREVER CABEÇALHO
' ==========================================================
Sub EscreverCabecalho(WS As Worksheet, d As Object, ByVal linha As Long)

Dim i                                   As Long
Dim k                                   As Variant

i = 1

For Each k In d.Keys

    WS.Cells(linha, i).Value = k
    
    i = i + 1
    
Next k

End Sub

' ==========================================================
'  ESCREVER LINHA DE RESULTADOS
' ==========================================================
Sub EscreverLinha(WS As Worksheet, d As Object, ByVal linha As Long)

Dim i                                   As Long
Dim k                                   As Variant

i = 1

For Each k In d.Keys

    WS.Cells(linha, i).Value = d(k)
    
    i = i + 1
    
Next k

End Sub
