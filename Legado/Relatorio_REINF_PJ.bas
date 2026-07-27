Attribute VB_Name = "Relatorio_REINF_PJ"
Option Explicit

' ============================================
' ENTRADA PRINCIPAL
' ============================================
Sub Importar_REINF_PJ_R4020()

Dim pasta                               As String
Dim f                                   As String
Dim nsURI                               As String

Dim WS                                  As Worksheet

Dim xml                                 As MSXML2.DOMDocument60

Dim ideList                             As MSXML2.IXMLDOMNodeList

Dim ide                                 As IXMLDOMNode

Dim linha                               As Long

Dim dictBase                            As Object
Dim dictLinha                           As Object

Dim cabecalhoCriado                     As Boolean

Call DesativarElementos
Call Desbloquear

' Seleciona a pasta
With Application.FileDialog(msoFileDialogFolderPicker)
    .Title = "Selecione a pasta com os XML (R-4020 - PJ)"
    If .Show <> -1 Then Exit Sub
    pasta = .SelectedItems(1) & "\"
End With

' Planilha de destino
Set WS = RelatorioPJ
WS.Cells.Clear
linha = 2
cabecalhoCriado = False

' Itera XMLs
f = Dir(pasta & "*.xml")

RelatorioPJ.Columns("J:J").NumberFormat = "@"
RelatorioPJ.Columns("M:N").NumberFormat = "@"

Do While f <> ""

    Set xml = New MSXML2.DOMDocument60
    xml.async = False
    xml.validateOnParse = False
    
    If xml.Load(pasta & f) Then
    
        ' Verifica se é R-4020 PJ (tolerante a namespace)
        If Not xml.SelectSingleNode("//*[local-name()='evtRetPJ']") Is Nothing Then
            
            ' Descobre o namespace exato do arquivo (v2_01_01, v2_01_02, etc.)
            nsURI = xml.DocumentElement.NamespaceURI
            xml.SetProperty "SelectionLanguage", "XPath"
            xml.SetProperty "SelectionNamespaces", "xmlns:r='" & nsURI & "'"
            
            ' Dicionário base: chaves + default "----------"
            Set dictBase = CriarDicionarioR4020()
            dictBase("Arquivo_Origem") = f
            
            ' Preenche campos GERAIS (fora do idePgto)
            PreencherCamposGerais_R4020 xml, dictBase
            
            ' Lista de <idePgto> (1 linha por pagamento/natureza)
            Set ideList = xml.SelectNodes("//r:evtRetPJ//r:idePgto")
            
            If Not cabecalhoCriado Then
            
                EscreverCabecalho WS, dictBase, linha
                linha = linha + 1
                cabecalhoCriado = True
                
            End If
            
            If ideList.Length > 0 Then
            
                Dim qtd As Long: qtd = ideList.Length
                
                For Each ide In ideList
                
                    Set dictLinha = CloneDict(dictBase)
                    PreencherCamposIdePgto_R4020 ide, dictLinha
                    dictLinha("Qtd_Pagamentos_Agregados") = CStr(qtd)
                    EscreverLinha WS, dictLinha, linha
                    linha = linha + 1
                    
                Next ide
                
            Else
            
                ' Sem idePgto: escreve 1 linha com os gerais
                dictBase("Qtd_Pagamentos_Agregados") = "0"
                EscreverLinha WS, dictBase, linha
                linha = linha + 1
                
            End If
            
        End If
        
    End If
    
    f = Dir()
    
Loop

Call FormatarPlanilha_REINF(RelatorioPJ, RelatorioPJ.Cells(RelatorioPJ.Rows.Count, 2).End(xlUp).Row, RelatorioPJ.Cells(2, RelatorioPJ.Columns.Count).End(xlToLeft).Column)

Call Bloquear
Call ReativarElementos

MsgBox "Importação R-4020 concluída!", vbInformation

End Sub


' ============================================
' DICIONÁRIO: TODAS AS CHAVES (DEFAULT = "----------")
' ============================================
Function CriarDicionarioR4020() As Object

Dim d                                   As Object: Set d = CreateObject("Scripting.Dictionary")
Dim defv                                As String: defv = "----------"

' Arquivo / Evento
d.Add "Arquivo_Origem", defv
d.Add "ID_Evento", defv
d.Add "Ind_Retificacao", defv
d.Add "Nr_Recibo_Anterior", defv
d.Add "Periodo_Apuracao", defv
d.Add "Tipo_Ambiente", defv
d.Add "Processo_Emissao", defv
d.Add "Versao_Processo", defv

' Contribuinte / Estabelecimento
d.Add "Tipo_Insc_Contrib", defv
d.Add "Nr_Insc_Contrib", defv
d.Add "Nat_Juridica", defv
d.Add "Tipo_Insc_Estab", defv
d.Add "Nr_Insc_Estab", defv

' Beneficiário PJ
d.Add "CNPJ_Beneficiario", defv
d.Add "Nome_Beneficiario", defv      ' aparece quando não há CNPJ (exterior), mas mantemos a coluna
d.Add "Isencao_Imunidade", defv      ' isenImun

' idePgto (uma linha por ocorrência)
d.Add "Natureza_Rendimento", defv    ' natRend
d.Add "Observacoes", defv            ' observ

' infoPgto (dentro do idePgto)
d.Add "Data_Fato_Gerador", defv      ' dtFG
d.Add "Valor_Bruto", defv            ' vlrBruto
d.Add "Ind_FCI_SCP", defv            ' indFciScp
d.Add "FundoSCP_Nr_Inscricao", defv  ' nrInscFciScp
d.Add "Perc_SCP", defv               ' percSCP
d.Add "Ind_Decisao_Judicial", defv   ' indJud
d.Add "Exterior_Pais_Resid", defv    ' paisResidExt

' retencoes (dentro de infoPgto)
d.Add "Base_IR", defv                 ' vlrBaseIR
d.Add "IR_Retido", defv               ' vlrIR
d.Add "Base_Agregada", defv           ' vlrBaseAgreg
d.Add "Agregado_Retido", defv         ' vlrAgreg
d.Add "Base_CSLL", defv               ' vlrBaseCSLL
d.Add "CSLL_Retida", defv             ' vlrCSLL
d.Add "Base_COFINS", defv             ' vlrBaseCofins
d.Add "COFINS_Retida", defv           ' vlrCofins
d.Add "Base_PIS", defv                ' vlrBasePP
d.Add "PIS_Retido", defv              ' vlrPP

' infoProcRet (1 e 2)
Dim i As Long

For i = 1 To 2

    d.Add "ProcRet_Tipo" & i, defv         ' tpProcRet
    d.Add "ProcRet_Numero" & i, defv       ' nrProcRet
    d.Add "ProcRet_Cod_Susp" & i, defv     ' codSusp
    
    d.Add "ProcRet_Base_IR_Susp" & i, defv     ' vlrBaseSuspIR
    d.Add "ProcRet_IR_Nao_Retido" & i, defv    ' vlrNIR
    d.Add "ProcRet_Dep_IR" & i, defv           ' vlrDepIR
    
    d.Add "ProcRet_Base_CSLL_Susp" & i, defv   ' vlrBaseSuspCSLL
    d.Add "ProcRet_CSLL_Nao_Retida" & i, defv  ' vlrNCSLL
    d.Add "ProcRet_Dep_CSLL" & i, defv         ' vlrDepCSLL
    
    d.Add "ProcRet_Base_COFINS_Susp" & i, defv ' vlrBaseSuspCofins
    d.Add "ProcRet_COFINS_Nao_Retida" & i, defv ' vlrNCofins
    d.Add "ProcRet_Dep_COFINS" & i, defv       ' vlrDepCofins
    
    d.Add "ProcRet_Base_PIS_Susp" & i, defv    ' vlrBaseSuspPP
    d.Add "ProcRet_PIS_Nao_Retido" & i, defv   ' vlrNPP
    d.Add "ProcRet_Dep_PIS" & i, defv          ' vlrDepPP
    
Next i

' infoProcJud (1 e 2)
For i = 1 To 2

    d.Add "ProcJud_Numero" & i, defv          ' nrProc
    d.Add "ProcJud_IndOrigem" & i, defv       ' indOrigRec
    d.Add "ProcJud_CNPJ_Origem" & i, defv     ' cnpjOrigRecurso
    d.Add "ProcJud_Descricao" & i, defv       ' desc
    d.Add "ProcJud_Desp_Custas" & i, defv     ' vlrDespCustas
    d.Add "ProcJud_Desp_Adv" & i, defv        ' vlrDespAdvogados
    d.Add "ProcJud_Adv_TipoInsc" & i, defv    ' tpInscAdv (1º advogado)
    d.Add "ProcJud_Adv_NrInsc" & i, defv      ' nrInscAdv
    d.Add "ProcJud_Adv_Valor" & i, defv       ' vlrAdv
    
Next i

' infoPgtoExt (pagamento ao exterior)
d.Add "Exterior_Ind_NIF", defv         ' indNIF
d.Add "Exterior_NIF_Benef", defv       ' nifBenef
d.Add "Exterior_Relac_Fonte", defv     ' relFontPag
d.Add "Exterior_Forma_Tribut", defv    ' frmTribut

' Endereço exterior
d.Add "Exterior_End_Lograd", defv      ' dscLograd
d.Add "Exterior_End_Numero", defv      ' nrLograd
d.Add "Exterior_End_Compl", defv       ' complem
d.Add "Exterior_End_Bairro", defv      ' bairro
d.Add "Exterior_End_Cidade", defv      ' cidade
d.Add "Exterior_End_Estado", defv      ' estado
d.Add "Exterior_End_CodPostal", defv   ' codPostal
d.Add "Exterior_End_Telefone", defv    ' telef

' Agregados
d.Add "Qtd_Pagamentos_Agregados", defv

Set CriarDicionarioR4020 = d

End Function

' ============================================
' HELPERS DE XPATH
' ============================================
Private Function XGet(doc As MSXML2.DOMDocument60, ByVal xp As String) As String

Dim n                                   As IXMLDOMNode

Set n = doc.SelectSingleNode(xp)

If n Is Nothing Then

    XGet = "----------"
    
Else

    XGet = Trim(n.Text)
    
    If XGet = "" Then XGet = "----------"
    
End If

End Function

Private Function XGetFrom(ctx As IXMLDOMNode, ByVal xp As String) As String

Dim n                                   As IXMLDOMNode

Set n = ctx.SelectSingleNode(xp)

If n Is Nothing Then

    XGetFrom = "----------"
    
Else

    XGetFrom = Trim(n.Text)
    
    If XGetFrom = "" Then XGetFrom = "----------"
    
End If

End Function

Private Function CloneDict(src As Object) As Object

Dim d                                   As Object
Dim k                                   As Variant

Set d = CreateObject("Scripting.Dictionary")

For Each k In src.Keys

    d.Add k, src(k)
    
Next k

Set CloneDict = d

End Function

' ============================================
' CAMPOS GERAIS (fora do idePgto)
' ============================================
Private Sub PreencherCamposGerais_R4020(doc As MSXML2.DOMDocument60, d As Object)

' ideEvento
d("ID_Evento") = XGet(doc, "//r:evtRetPJ/@id")
d("Ind_Retificacao") = XGet(doc, "//r:evtRetPJ/r:ideEvento/r:indRetif")
d("Nr_Recibo_Anterior") = XGet(doc, "//r:evtRetPJ/r:ideEvento/r:nrRecibo")
d("Periodo_Apuracao") = XGet(doc, "//r:evtRetPJ/r:ideEvento/r:perApur")
d("Tipo_Ambiente") = XGet(doc, "//r:evtRetPJ/r:ideEvento/r:tpAmb")
d("Processo_Emissao") = XGet(doc, "//r:evtRetPJ/r:ideEvento/r:procEmi")
d("Versao_Processo") = XGet(doc, "//r:evtRetPJ/r:ideEvento/r:verProc")

' ideContri
d("Tipo_Insc_Contrib") = XGet(doc, "//r:evtRetPJ/r:ideContri/r:tpInsc")
d("Nr_Insc_Contrib") = XGet(doc, "//r:evtRetPJ/r:ideContri/r:nrInsc")
d("Nat_Juridica") = XGet(doc, "//r:evtRetPJ/r:ideContri/r:infoComplContri/r:natJur")

' ideEstab
d("Tipo_Insc_Estab") = XGet(doc, "//r:evtRetPJ/r:ideEstab/r:tpInscEstab")
d("Nr_Insc_Estab") = XGet(doc, "//r:evtRetPJ/r:ideEstab/r:nrInscEstab")

' ideBenef (geral)
d("CNPJ_Beneficiario") = XGet(doc, "//r:evtRetPJ//r:ideBenef/r:cnpjBenef")
d("Nome_Beneficiario") = XGet(doc, "//r:evtRetPJ//r:ideBenef/r:nmBenef")
d("Isencao_Imunidade") = XGet(doc, "//r:evtRetPJ//r:ideBenef/r:isenImun")
    
End Sub

' ============================================
' CAMPOS ESPECÍFICOS DE UM idePgto (1 linha)
' ============================================
Private Sub PreencherCamposIdePgto_R4020(idePgto As IXMLDOMNode, d As Object)

' Cabeçalho do idePgto
d("Natureza_Rendimento") = XGetFrom(idePgto, "r:natRend")
d("Observacoes") = XGetFrom(idePgto, "r:observ")

' infoPgto
d("Data_Fato_Gerador") = XGetFrom(idePgto, "r:infoPgto/r:dtFG")
d("Valor_Bruto") = XGetFrom(idePgto, "r:infoPgto/r:vlrBruto")
d("Ind_FCI_SCP") = XGetFrom(idePgto, "r:infoPgto/r:indFciScp")
d("FundoSCP_Nr_Inscricao") = XGetFrom(idePgto, "r:infoPgto/r:nrInscFciScp")
d("Perc_SCP") = XGetFrom(idePgto, "r:infoPgto/r:percSCP")
d("Ind_Decisao_Judicial") = XGetFrom(idePgto, "r:infoPgto/r:indJud")
d("Exterior_Pais_Resid") = XGetFrom(idePgto, "r:infoPgto/r:paisResidExt")

' retencoes
d("Base_IR") = XGetFrom(idePgto, "r:infoPgto/r:retencoes/r:vlrBaseIR")
d("IR_Retido") = XGetFrom(idePgto, "r:infoPgto/r:retencoes/r:vlrIR")
d("Base_Agregada") = XGetFrom(idePgto, "r:infoPgto/r:retencoes/r:vlrBaseAgreg")
d("Agregado_Retido") = XGetFrom(idePgto, "r:infoPgto/r:retencoes/r:vlrAgreg")
d("Base_CSLL") = XGetFrom(idePgto, "r:infoPgto/r:retencoes/r:vlrBaseCSLL")
d("CSLL_Retida") = XGetFrom(idePgto, "r:infoPgto/r:retencoes/r:vlrCSLL")
d("Base_COFINS") = XGetFrom(idePgto, "r:infoPgto/r:retencoes/r:vlrBaseCofins")
d("COFINS_Retida") = XGetFrom(idePgto, "r:infoPgto/r:retencoes/r:vlrCofins")
d("Base_PIS") = XGetFrom(idePgto, "r:infoPgto/r:retencoes/r:vlrBasePP")
d("PIS_Retido") = XGetFrom(idePgto, "r:infoPgto/r:retencoes/r:vlrPP")

' infoProcRet (1)
d("ProcRet_Tipo1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:tpProcRet")
d("ProcRet_Numero1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:nrProcRet")
d("ProcRet_Cod_Susp1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:codSusp")
d("ProcRet_Base_IR_Susp1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrBaseSuspIR")
d("ProcRet_IR_Nao_Retido1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrNIR")
d("ProcRet_Dep_IR1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrDepIR")
d("ProcRet_Base_CSLL_Susp1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrBaseSuspCSLL")
d("ProcRet_CSLL_Nao_Retida1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrNCSLL")
d("ProcRet_Dep_CSLL1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrDepCSLL")
d("ProcRet_Base_COFINS_Susp1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrBaseSuspCofins")
d("ProcRet_COFINS_Nao_Retida1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrNCofins")
d("ProcRet_Dep_COFINS1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrDepCofins")
d("ProcRet_Base_PIS_Susp1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrBaseSuspPP")
d("ProcRet_PIS_Nao_Retido1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrNPP")
d("ProcRet_Dep_PIS1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[1]/r:vlrDepPP")

' infoProcRet (2)
d("ProcRet_Tipo2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:tpProcRet")
d("ProcRet_Numero2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:nrProcRet")
d("ProcRet_Cod_Susp2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:codSusp")
d("ProcRet_Base_IR_Susp2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrBaseSuspIR")
d("ProcRet_IR_Nao_Retido2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrNIR")
d("ProcRet_Dep_IR2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrDepIR")
d("ProcRet_Base_CSLL_Susp2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrBaseSuspCSLL")
d("ProcRet_CSLL_Nao_Retida2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrNCSLL")
d("ProcRet_Dep_CSLL2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrDepCSLL")
d("ProcRet_Base_COFINS_Susp2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrBaseSuspCofins")
d("ProcRet_COFINS_Nao_Retida2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrNCofins")
d("ProcRet_Dep_COFINS2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrDepCofins")
d("ProcRet_Base_PIS_Susp2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrBaseSuspPP")
d("ProcRet_PIS_Nao_Retido2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrNPP")
d("ProcRet_Dep_PIS2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcRet[2]/r:vlrDepPP")

' infoProcJud (1)
d("ProcJud_Numero1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:nrProc")
d("ProcJud_IndOrigem1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:indOrigRec")
d("ProcJud_CNPJ_Origem1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:cnpjOrigRecurso")
d("ProcJud_Descricao1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:desc")
d("ProcJud_Desp_Custas1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:despProcJud/r:vlrDespCustas")
d("ProcJud_Desp_Adv1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:despProcJud/r:vlrDespAdvogados")
d("ProcJud_Adv_TipoInsc1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:despProcJud/r:ideAdv[1]/r:tpInscAdv")
d("ProcJud_Adv_NrInsc1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:despProcJud/r:ideAdv[1]/r:nrInscAdv")
d("ProcJud_Adv_Valor1") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[1]/r:despProcJud/r:ideAdv[1]/r:vlrAdv")

' infoProcJud (2)
d("ProcJud_Numero2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:nrProc")
d("ProcJud_IndOrigem2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:indOrigRec")
d("ProcJud_CNPJ_Origem2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:cnpjOrigRecurso")
d("ProcJud_Descricao2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:desc")
d("ProcJud_Desp_Custas2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:despProcJud/r:vlrDespCustas")
d("ProcJud_Desp_Adv2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:despProcJud/r:vlrDespAdvogados")
d("ProcJud_Adv_TipoInsc2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:despProcJud/r:ideAdv[1]/r:tpInscAdv")
d("ProcJud_Adv_NrInsc2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:despProcJud/r:ideAdv[1]/r:nrInscAdv")
d("ProcJud_Adv_Valor2") = XGetFrom(idePgto, "r:infoPgto/r:infoProcJud[2]/r:despProcJud/r:ideAdv[1]/r:vlrAdv")

' infoPgtoExt (pagamento ao exterior)
d("Exterior_Ind_NIF") = XGetFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:indNIF")
d("Exterior_NIF_Benef") = XGetFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:nifBenef")
d("Exterior_Relac_Fonte") = XGetFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:relFontPag")
d("Exterior_Forma_Tribut") = XGetFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:frmTribut")

' Endereço exterior
d("Exterior_End_Lograd") = XGetFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:dscLograd")
d("Exterior_End_Numero") = XGetFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:nrLograd")
d("Exterior_End_Compl") = XGetFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:complem")
d("Exterior_End_Bairro") = XGetFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:bairro")
d("Exterior_End_Cidade") = XGetFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:cidade")
d("Exterior_End_Estado") = XGetFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:estado")
d("Exterior_End_CodPostal") = XGetFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:codPostal")
d("Exterior_End_Telefone") = XGetFrom(idePgto, "r:infoPgto/r:infoPgtoExt/r:endExt/r:telef")

End Sub

' ============================================
' SAÍDA PARA A PLANILHA
' ============================================
Private Sub EscreverCabecalho(WS As Worksheet, d As Object, ByVal linha As Long)

Dim i                                   As Long
Dim k                                   As Variant

i = 1

For Each k In d.Keys

    WS.Cells(linha, i).Value = k
    
    i = i + 1
    
Next k
    
End Sub

Private Sub EscreverLinha(WS As Worksheet, d As Object, ByVal linha As Long)

Dim i                                   As Long
Dim k                                   As Variant

i = 1

For Each k In d.Keys

    WS.Cells(linha, i).Value = d(k)
    
    i = i + 1
    
Next k

End Sub

