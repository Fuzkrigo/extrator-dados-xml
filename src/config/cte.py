"""Constantes e tabelas de lookup específicas do CT-e.
CT-e specific constants and lookup tables.

Contém:
- Lista ordenada das 32 colunas do output CTE (CTE_COLUMNS)
- Mapeamento chave técnica → label PT-BR do header do xlsx (CTE_LABELS)
- 3 lookup tables de códigos fiscais (modal, tipo de serviço, tomador)

Símbolos compartilhados por todos os tipos de documento (MISSING, helper
`lookup()`) estão em `src.config.common`.
"""

# ─────────────────────────────────────────────────────────────────────
# CTE columns — order matches VBA legado offsets 0..31
# Colunas CTE — ordem corresponde aos offsets 0..31 do VBA legado
# ─────────────────────────────────────────────────────────────────────
CTE_COLUMNS: list[str] = [
    # 0..3 — Identificação do CT-e
    "nCT",
    "dhEmi",
    "dhRecbto",
    "chCTe",
    # 4..6 — Classificações (com lookup)
    "modal",
    "tpServ",
    "toma",
    # 7..9 — Emitente
    "emit_xNome",
    "emit_CNPJ",
    "emit_IE",
    # 10..12 — Remetente
    "rem_xNome",
    "rem_CNPJ",
    "rem_IE",
    # 13..15 — Destinatário
    "dest_xNome",
    "dest_CNPJ",
    "dest_IE",
    # 16..18 — Expedidor
    "exped_xNome",
    "exped_CNPJ",
    "exped_IE",
    # 19..21 — Recebedor
    "receb_xNome",
    "receb_CNPJ",
    "receb_IE",
    # 22..26 — Valor da prestação e ICMS
    "vTPrest",
    "CST",
    "vBC",
    "pICMS",
    "vICMS",
    # 27..28 — Referência a NFe (bifurcação: chNFe_ref preenchida no parser)
    "chNFe_ref",
    "chCTe_sufixo",
    # 29..31 — ICMS UF de Destino / FCP
    "vBCUFFim",
    "pFCPUFFim",
    "vFCPUFFim",
]
assert len(CTE_COLUMNS) == 32, f"CTE_COLUMNS deve ter 32 itens, tem {len(CTE_COLUMNS)}"


# ─────────────────────────────────────────────────────────────────────
# Lookup tables — replace VBA if/elseif chains
# Tabelas de lookup — substituem cadeias if/elseif do VBA
# ─────────────────────────────────────────────────────────────────────

MODAL_LOOKUP: dict[str, str] = {
    "01": "01 - Rodoviário",
    "02": "02 - Aéreo",
    "03": "03 - Aquaviário",
    "04": "04 - Ferroviário",
    "05": "05 - Dutoviário",
    "06": "06 - Multimodal",
}

TPSERV_LOOKUP: dict[str, str] = {
    "0": "0 - Normal",
    "1": "1 - Subcontratação",
    "2": "2 - Redespacho",
    "3": "3 - Redespacho Intermediário",
    "4": "4 - Serviço Vinculado a Multimodal",
}

# TOMA_LOOKUP diverge do VBA legado em duas dimensões (decisão consciente):
# - VBA retorna sem prefixo ("Remetente"); aqui prefixamos ("0 - Remetente")
#   para consistência com MODAL_LOOKUP e TPSERV_LOOKUP.
# - Código "4" mapeado para "Outros" (VBA cai no Else, retornando valor cru).
# TOMA_LOOKUP diverges from legacy VBA on two dimensions (intentional):
# - VBA returns without prefix ("Remetente"); here we prefix ("0 - Remetente")
#   for consistency with MODAL_LOOKUP and TPSERV_LOOKUP.
# - Code "4" mapped to "Outros" (VBA falls into Else, returning raw value).
TOMA_LOOKUP: dict[str, str] = {
    "0": "0 - Remetente",
    "1": "1 - Expedidor",
    "2": "2 - Recebedor",
    "3": "3 - Destinatário",
    "4": "4 - Outros",
}


# ─────────────────────────────────────────────────────────────────────
# Mapeamento técnico → label PT-BR usado no header do .xlsx final
# Technical key → PT-BR label used in final .xlsx header
# ─────────────────────────────────────────────────────────────────────
CTE_LABELS: dict[str, str] = {
    "nCT": "Número do CT-e",
    "dhEmi": "Data de Emissão",
    "dhRecbto": "Data de Recebimento",
    "chCTe": "Chave de Acesso do CT-e",
    "modal": "Modal",
    "tpServ": "Tipo de Serviço",
    "toma": "Tomador",
    "emit_xNome": "Nome do Emitente",
    "emit_CNPJ": "CNPJ do Emitente",
    "emit_IE": "IE do Emitente",
    "rem_xNome": "Nome do Remetente",
    "rem_CNPJ": "CNPJ do Remetente",
    "rem_IE": "IE do Remetente",
    "dest_xNome": "Nome do Destinatário",
    "dest_CNPJ": "CNPJ do Destinatário",
    "dest_IE": "IE do Destinatário",
    "exped_xNome": "Nome do Expedidor",
    "exped_CNPJ": "CNPJ do Expedidor",
    "exped_IE": "IE do Expedidor",
    "receb_xNome": "Nome do Recebedor",
    "receb_CNPJ": "CNPJ do Recebedor",
    "receb_IE": "IE do Recebedor",
    "vTPrest": "Valor Total da Prestação",
    "CST": "CST do ICMS",
    "vBC": "Base de Cálculo do ICMS",
    "pICMS": "Alíquota do ICMS",
    "vICMS": "Valor do ICMS",
    "chNFe_ref": "Chave da NF-e Referenciada",
    "chCTe_sufixo": "ID do CT-e (Direita 20)",
    "vBCUFFim": "Base de Cálculo do ICMS UF Destino",
    "pFCPUFFim": "Alíquota do Fundo de Combate à Pobreza UF Destino",
    "vFCPUFFim": "Valor do Fundo de Combate à Pobreza UF Destino",
}
assert len(CTE_LABELS) == 32, f"CTE_LABELS deve ter 32 itens, tem {len(CTE_LABELS)}"
assert set(CTE_LABELS.keys()) == set(CTE_COLUMNS), "CTE_LABELS não cobre todas as CTE_COLUMNS"
