"""Constantes e tabelas de lookup do projeto.
Project constants and lookup tables.

Centraliza:
- Default para tags XML ausentes (MISSING)
- Lista ordenada das 106 colunas NFE (NFE_COLUMNS)
- 11 lookup tables de códigos fiscais (CST PIS/COFINS/IPI, modalidades, etc)
- Helper `lookup()` que aplica fallback ao valor cru se código não-mapeado.
"""

# ─────────────────────────────────────────────────────────────────────
# Default value for missing XML tags
# Valor padrão para tags XML ausentes
# ─────────────────────────────────────────────────────────────────────
MISSING = "-----------------------"


# ─────────────────────────────────────────────────────────────────────
# NFE columns — order matches VBA legado offsets 0..105
# Colunas NFE — ordem corresponde aos offsets 0..105 do VBA legado
# ─────────────────────────────────────────────────────────────────────
NFE_COLUMNS: list[str] = [
    # 0..15 — Identificação, emitente, destinatário
    "nNF",
    "dhEmi",
    "dhRecbto",
    "chNFe",
    "nItem",
    "mod",
    "cUF",
    "natOp",
    "finNFe",
    "emitCNPJ",
    "emitxNome",
    "emitIE",
    "emitCRT",
    "destCNPJ",
    "destxNome",
    "destIE",
    # 16..23 — Produto
    "xProd",
    "cProd",
    "NCM",
    "CEST",
    "CFOP",
    "vProd",
    "qCom",
    "uCom",
    # 24..27 — ICMS
    "CST_ICMS",
    "vBC_ICMS",
    "pICMS",
    "vICMS",
    # 28..32 — IPI
    "cEnq",
    "CST_IPI",
    "vBC_IPI",
    "pIPI",
    "vIPI",
    # 33..36 — PIS
    "CST_PIS",
    "vBC_PIS",
    "pPIS",
    "vPIS",
    # 37..40 — COFINS
    "CST_COFINS",
    "vBC_COFINS",
    "pCOFINS",
    "vCOFINS",
    # 41..53 — Totais
    "vBCTot",
    "vICMSTot",
    "vICMSDeson",
    "vFCP",
    "vProdTot",
    "vFrete",
    "vSeg",
    "vDesc",
    "vII",
    "vIPITot",
    "vPISTot",
    "vCOFINSTot",
    "vNF",
    # 54..61 — Transporte e protocolo
    "modFrete",
    "nProt",
    "cStat",
    "xMotivo",
    "vICMSDeson_det",
    "cBenef",
    "RATEIO",
    "tpAmb",
    # 62..74 — Declaração de Importação (DI)
    "nDI",
    "dDI",
    "xLocDesemb",
    "UFDesemb",
    "dDesemb",
    "tpViaTransp",
    "vAFRMM",
    "tpIntermedio",
    "DI_CNPJ",
    "cExportador",
    "nAdicao",
    "nSeqAdic",
    "cFabricante",
    # 75 — Tipo de emissão
    "tpEmis",
    # 76..88 — IBS/CBS por item (reforma tributária)
    "IBSCBS_CST",
    "IBSCBS_cClassTrib",
    "IBSCBS_vBC",
    "IBSCBS_pIBSUF",
    "IBSCBS_vDevTribUF",
    "IBSCBS_vIBSUF",
    "IBSCBS_pIBSMun",
    "IBSCBS_vDevTribMun",
    "IBSCBS_vIBSMun",
    "IBSCBS_vIBS",
    "IBSCBS_pCBS",
    "IBSCBS_vDevTribCBS",
    "IBSCBS_vCBS",
    # 89..103 — IBS/CBS totalizadores
    "IBSCBSTot_vBCIBSCBS",
    "IBSCBSTot_vDifUF",
    "IBSCBSTot_vDevTribUF",
    "IBSCBSTot_vIBSUF",
    "IBSCBSTot_vDifMun",
    "IBSCBSTot_vDevTribMun",
    "IBSCBSTot_vIBSMun",
    "IBSCBSTot_vIBS",
    "IBSCBSTot_vCredPresIBS",
    "IBSCBSTot_vCredPresCondSusIBS",
    "IBSCBSTot_vDifCBS",
    "IBSCBSTot_vDevTribCBS",
    "IBSCBSTot_vCBS",
    "IBSCBSTot_vCredPresCBS",
    "IBSCBSTot_vCredPresCondSusCBS",
    # 104..105 — Informações adicionais
    "infAdFisco",
    "infCpl",
]
assert len(NFE_COLUMNS) == 106, f"NFE_COLUMNS deve ter 106 itens, tem {len(NFE_COLUMNS)}"


# ─────────────────────────────────────────────────────────────────────
# Lookup tables — replace VBA if/elseif chains
# Tabelas de lookup — substituem cadeias if/elseif do VBA
# ─────────────────────────────────────────────────────────────────────

MOD_LOOKUP: dict[str, str] = {
    "55": "55 (NF-e)",
    "65": "65 (NFC-e)",
}

FIN_NFE_LOOKUP: dict[str, str] = {
    "1": "1 - NFe Normal",
    "2": "2 - NFe Complementar",
    "3": "3 - NFe de Ajuste",
    "4": "4 - Devolução/Retorno",
}

CRT_LOOKUP: dict[str, str] = {
    "1": "1 - Simples Nacional",
    "2": "2 - Simples Nacional - Excesso de Sublimite de Receita Bruta",
    "3": "3 - Regime Normal",
}

CST_IPI_LOOKUP: dict[str, str] = {
    "00": "00 - Entrada com Recuperação de Crédito",
    "49": "49 - Outras Entradas",
    "50": "50 - Saída Tributada",
    "99": "99 - Outras Saídas",
}

# CST PIS — 30 códigos não-contíguos. CST COFINS usa exatamente as mesmas descrições.
# CST PIS — 30 non-contiguous codes. CST COFINS uses identical descriptions.
CST_PIS_LOOKUP: dict[str, str] = {
    "01": "01 - Operação Tributável - Alíquota Normal",
    "02": "02 - Operação Tributável - Alíquota Diferenciada",
    "03": "03 - Operação Tributável - Base de Calculo = Quantidade Vendida x Alíquota por Unidade de Produto",
    "04": "04 - Operação Tributável - Tributação Monofásica",
    "05": "05 - Operação Tributável (ST)",
    "06": "06 - Operação Tributável - Alíquota Zero",
    "07": "07 - Operação Isenta da Contribuição",
    "08": "08 - Operação Sem Incidência da Contribuição",
    "09": "09 - Operação com Suspensão da Contribuição",
    "49": "49 - Outras Operações de Saída",
    "50": "50 - Operação com Direito a Crédito Tributada no Mercado Interno",
    "51": "51 - Operação com Direito a Crédito NÃO Tributada no Mercado Interno",
    "52": "52 - Operação com Direito a Crédito - Receita de Exportação",
    "53": "53 - Operação com Direito a Crédito - Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno",
    "54": "54 - Operação com Direito a Crédito - Vinculada a Receitas Tributadas no Mercado Interno e de Exportação",
    "55": "55 - Operação com Direito a Crédito - Vinculada a Receitas Não-Tributadas no Mercado Interno e de Exportação",
    "56": "56 - Operação com Direito a Crédito - Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno, e de Exportação",
    "60": "60 - Crédito Presumido - Operação de Aquisição Vinculada Exclusivamente a Receita Tributada no Mercado Interno",
    "61": "61 - Crédito Presumido - Operação de Aquisição Vinculada Exclusivamente a Receita Não-Tributada no Mercado Interno",
    "62": "62 - Crédito Presumido - Operação de Aquisição Vinculada Exclusivamente a Receita de Exportação",
    "63": "63 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno",
    "64": "64 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Tributadas no Mercado Interno e de Exportação",
    "65": "65 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Não-Tributadas no Mercado Interno e de Exportação",
    "66": "66 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno, e de Exportação",
    "67": "67 - Crédito Presumido - Outras Operações",
    "70": "70 - Operação de Aquisição sem Direito a Crédito",
    "71": "71 - Operação de Aquisição com Isenção",
    "72": "72 - Operação de Aquisição com Suspensão",
    "73": "73 - Operação de Aquisição a Alíquota Zero",
    "74": "74 - Operação de Aquisição sem Incidência da Contribuição",
    "75": "75 - Operação de Aquisição por Substituição Tributária",
    "98": "98 - Outras Operações de Entrada",
    "99": "99 - Outras Operações",
}

# CST COFINS — quase idêntico ao PIS, mas o VBA legado tem 2 typos genuínos
# que devem ser preservados para paridade exata: CST 08 e 09 com "contribuição"
# em minúsculo (e CST 09 com "suspensão" minúsculo).
# CST COFINS — almost identical to PIS, but legacy VBA has 2 genuine typos
# that must be preserved for exact parity: CST 08 and 09 with lowercase
# "contribuição" (and CST 09 with lowercase "suspensão").
CST_COFINS_LOOKUP: dict[str, str] = {
    **CST_PIS_LOOKUP,
    "08": "08 - Operação Sem Incidência da contribuição",
    "09": "09 - Operação com suspensão da contribuição",
}

MOD_FRETE_LOOKUP: dict[str, str] = {
    "0": "0- Contratação do Frete por Conta do Remetente (CIF)",
    "1": "1- Contratação do Frete por Conta do Destinatário/Remetente (FOB)",
    "2": "2- Contratação do Frete por Conta de Terceiros",
    "3": "3- Transporte Próprio por Conta do Remetente",
    "4": "4- Transporte Próprio por Conta do Destinatário",
    "9": "9- Sem Ocorrência de Transporte",
}

TP_AMB_LOOKUP: dict[str, str] = {
    "1": "1 - Produção",
    "2": "2 - Homologação",
}

TP_VIA_TRANSP_LOOKUP: dict[str, str] = {
    "1": "1 - Marítima",
    "2": "2 - Fluvial",
    "3": "3 - Lacustre",
    "4": "4 - Aérea",
    "5": "5 - Postal",
    "6": "6 - Ferroviaria",
    "7": "7 - Rodoviária",
    "8": "8 - Conduto / Rede Transmissão",
    "9": "9 - Meios Próprios",
    "10": "10 - Entrada / Saída Ficta",
    "11": "11 - Courier",
    "12": "12 - Em Mãos",
    "13": "13 - Por Reboque",
}

TP_INTERMEDIO_LOOKUP: dict[str, str] = {
    "0": "0 - Operação Sem Intermediador",
    "1": "1 - Operação em Site ou Plataforma de Terceiros",
    "2": "2 - Operação Não Presencial (INTERNET)",
    "3": "3 - Operação Não Presencial (TELEATENDIMENTO)",
    "4": "4 - NFC-e e Operação com Entrega em Domicílio",
    "9": "9 - Operação Não Presencial (OUTROS)",
}

TP_EMIS_LOOKUP: dict[str, str] = {
    "1": "1 - Emissão Normal (não em contingência)",
    "2": "2 - Contingência FS-IA, com impressão do DANFE em formulário de segurança",
    "3": "3 - Contingência SCAN (Sistema de Contingência do Ambiente Nacional)",
    "4": "4 - Contingência DPEC (Declaração Prévia da Emissão em Contingência)",
    "5": "5 - Contingência FS-DA, com impressão do DANFE em formulário de segurança",
    "6": "6 - Contingência SVC-AN (SEFAZ Virtual de Contingência do AN)",
    "7": "7 - Contingência SVC-RS (SEFAZ Virtual de Contingência do RS)",
}


# ─────────────────────────────────────────────────────────────────────
# Mapeamento técnico → label PT-BR usado no header do .xlsx final
# Technical key → PT-BR label used in final .xlsx header
#
# Os labels foram extraídos do output VBA legado e devem ser preservados
# EXATAMENTE como estão (incluindo typos como "Destinatério", espaços
# extras, e "vCredpress") para manter paridade visual com o sistema atual.
# ─────────────────────────────────────────────────────────────────────
COLUMN_LABELS: dict[str, str] = {
    "nNF": "Número da NF",
    "dhEmi": "Data de Emissão",
    "dhRecbto": "Data de Recebimento",
    "chNFe": "Chave de Acesso",
    "nItem": "Número do Item",
    "mod": "Cód Modelo da Nfe",
    "cUF": "Código da UF",
    "natOp": "Natureza da Operação",
    "finNFe": "Finalidade da Emissão da Nfe",
    "emitCNPJ": "CNPJ Emitente",
    "emitxNome": "Razão Social Emitente",
    "emitIE": "IE Emitente",
    "emitCRT": "CRT Emitente",
    "destCNPJ": "CNPJ Destinatário",
    "destxNome": "Razão Social Destinatério",  # typo herdado do VBA
    "destIE": "IE Destinatário",
    "xProd": "Descrição do Produto",
    "cProd": "Código do Produto",
    "NCM": "NCM",
    "CEST": "CEST",
    "CFOP": "CFOP",
    "vProd": "Valor do Produto",
    "qCom": "Quantidade Comercial ",  # espaço extra herdado do VBA
    "uCom": "Unidade de Medida",
    "CST_ICMS": "CST ICMS",
    "vBC_ICMS": "Base de Cálculo ICMS (Produto)",
    "pICMS": "Alíquota ICMS (Produto)",
    "vICMS": "Valor ICMS (Produto)",
    "cEnq": "Código de Enquadramento Legal do IPI",
    "CST_IPI": "CST_IPI",
    "vBC_IPI": "Base de Cálculo IPI (Produto)",
    "pIPI": "Alíquota IPI (Produto)",
    "vIPI": "Valor IPI (Produto)",
    "CST_PIS": "CST_PIS",
    "vBC_PIS": "Base de Cálculo PIS (Produto)",
    "pPIS": "Alíquota PIS (Produto)",
    "vPIS": "Valor PIS (Produto)",
    "CST_COFINS": "CST_COFINS",
    "vBC_COFINS": "Base de Cálculo COFINS (Produto)",
    "pCOFINS": "Alíquota COFINS (Produto)",
    "vCOFINS": "Valor COFINS (Produto)",
    "vBCTot": "Base de Cálculo ICMS TOTAL da Nfe",
    "vICMSTot": "Valor ICMS TOTAL da NFe",
    "vICMSDeson": "Valor ICMS Desoneração",
    "vFCP": "Valor ICMS FCP",
    "vProdTot": "Valor TOTAL dos Produtos",
    "vFrete": "Valor do Frete",
    "vSeg": "Valor TOTAL do Seguro",
    "vDesc": "Valor do Desconto",
    "vII": "Valor do Imposto de Importação",
    "vIPITot": "Valor TOTAL do IPI",
    "vPISTot": "Valor TOTAL do PIS",
    "vCOFINSTot": "Valor TOTAL COFINS",
    "vNF": "Valor TOTAL da NFe",
    "modFrete": "Modalidade do Frete",
    "nProt": "Número do Protocolo da NFe",
    "cStat": "Código do Status da Mensagem Enviada",
    "xMotivo": "Descrição do Status do Serviço Solicitado",
    "vICMSDeson_det": "Valor do ICMS de Desoneração",
    "cBenef": "Código do Benefício Fiscal",
    "RATEIO": "Rateio de Navio?",
    "tpAmb": "Ambiente de Transmissão",
    "nDI": "Num. DI",
    "dDI": "Data DI",
    "xLocDesemb": "Local Desembarque",
    "UFDesemb": "UF Desembarque",
    "dDesemb": "Data Desembarque",
    "tpViaTransp": "Via de Transporte",
    "vAFRMM": "Valor AFRMM",
    "tpIntermedio": "Intermediador",
    "DI_CNPJ": "CNPJ",
    "cExportador": "Código do Exportador",
    "nAdicao": "Num. Adição",
    "nSeqAdic": "Num. Seq. Adicional",
    "cFabricante": "Código do Fabricante Estrangeiro",
    "tpEmis": "Tipo Emissão",
    "IBSCBS_CST": "CST (IBS)",
    "IBSCBS_cClassTrib": "Class. Tributo (IBS)",
    "IBSCBS_vBC": "Base de Cálculo (IBS)",
    "IBSCBS_pIBSUF": "Pibsuf - IBS UF (IBS)",
    "IBSCBS_vDevTribUF": "vDevTrib - IBS UF(IBS)",
    "IBSCBS_vIBSUF": "vIBSUF - IBS UF (IBS)",
    "IBSCBS_pIBSMun": "pIBSMun - IBS MUN (IBS)",
    "IBSCBS_vDevTribMun": "vDevTrib - IBS MUN (IBS)",
    "IBSCBS_vIBSMun": "vIBSmun - IBS MUN (IBS)",
    "IBSCBS_vIBS": "vIBS (IBS)",
    "IBSCBS_pCBS": "pCBS (CBS)",
    "IBSCBS_vDevTribCBS": "vDevTrib (CBS)",
    "IBSCBS_vCBS": "vCBS (CBS)",
    "IBSCBSTot_vBCIBSCBS": "vBCICSCBS (IBS TOT)",  # typo herdado
    "IBSCBSTot_vDifUF": "vDIF - IBS UF (IBS TOT)",
    "IBSCBSTot_vDevTribUF": "vDevTrib - IBS UF (IBS TOT)",
    "IBSCBSTot_vIBSUF": "vIBSUF - IBS UF (IBS TOT)",
    "IBSCBSTot_vDifMun": "vDif (IBS TOT)",
    "IBSCBSTot_vDevTribMun": "vDevTrib - IBS MUN (IBS TOT)",
    "IBSCBSTot_vIBSMun": "vIBSMun - IBS MUN (IBS TOT)",
    "IBSCBSTot_vIBS": "vIBS (IBS TOT)",
    "IBSCBSTot_vCredPresIBS": "vCredPres (IBS TOT)",
    "IBSCBSTot_vCredPresCondSusIBS": "vCredPresCondSus (IBS TOT)",
    "IBSCBSTot_vDifCBS": "vDif - CBS (IBS TOT)",
    "IBSCBSTot_vDevTribCBS": "vDevTrib - CBS (IBS TOT)",
    "IBSCBSTot_vCBS": "vCBS - CBS (IBS TOT)",
    "IBSCBSTot_vCredPresCBS": "vCredpres - CBS (IBS TOT)",  # case inconsistente herdado
    "IBSCBSTot_vCredPresCondSusCBS": "vCredPressCondSus - CBS (IBS TOT)",  # typo herdado
    "infAdFisco": "Informações Adicionais de Interesse do Fisco da NF-e",
    "infCpl": "Informações Complementares de Interesse do Contribuinte. ",  # espaço extra herdado
}
assert len(COLUMN_LABELS) == 106, f"COLUMN_LABELS deve ter 106 itens, tem {len(COLUMN_LABELS)}"
assert set(COLUMN_LABELS.keys()) == set(NFE_COLUMNS), "COLUMN_LABELS não cobre todas as NFE_COLUMNS"


# ─────────────────────────────────────────────────────────────────────
# Helper / Auxiliar
# ─────────────────────────────────────────────────────────────────────
def lookup(table: dict[str, str], value: str, default: str | None = None) -> str:
    """Retorna o valor mapeado em `table`. Comportamento configurável quando não mapeado.
    Returns mapped value from `table`. Configurable behavior when unmapped.

    Args:
        table: dicionário de mapeamento código → descrição
        value: código a procurar
        default: o que retornar se não mapeado.
            - `None` (padrão) → retorna o próprio `value` cru (VBA com `Else` final)
            - `""` ou outra string → retorna a string fornecida (VBA sem `Else` final;
              "bug-by-design" do legado em campos como mod, finNFe, modFrete, etc.)

    Preserva paridade exata com o VBA legado por campo.
    Preserves exact parity with legacy VBA per field.
    """
    if value is None:
        return default if default is not None else ""
    s = str(value)
    if default is None:
        return table.get(s, s)
    return table.get(s, default)
