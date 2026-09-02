"""Testes do módulo 'src.parsers.cte_parser'.
Tests for 'src.parsers.cte_parser' module.

Cobre: parser_single_file, parse_folder, bifurcação por <infNFe>, lookups (modal/tpServ/toma), robustez a tags ausentes.
"""
from datetime import datetime
from pathlib import Path

import pytest

from src.config.common import MISSING
from src.config.cte import CTE_COLUMNS
from src.parsers.cte_parser import parse_folder, parse_single_file

FIXTURES = Path(__file__).parent / "fixtures"


# ───────── parse_single_file - contrato básico ─────────
def test_parse_single_file_retorna_lista_de_dicts():
    """Fixture simples (sem <infNFe>) → Retorno é (list[dict], none)."""
    rows, error = parse_single_file(FIXTURES / "cte_simple.xml")
    assert error is None
    assert isinstance(rows, list)
    assert len (rows) == 1
    assert isinstance(rows[0], dict)


def test_parse_single_file_dict_tem_todas_as_32_colunas():
    """Cada linha do output deve conter exatamente as 32 chaves de CTE_COLUMNS"""
    rows, _ = parse_single_file(FIXTURES / "cte_simple.xml")
    assert set(rows[0].keys()) == set(CTE_COLUMNS)


# --------- parse_single_file - extração de campos simples ---------
def test_extrai_nCT_e_chaves():
    """nCT sai como strings; chCTe = 44 chars (Id sem prefixo 'CTe'):
    chCTe_sufixo = últimos 20 chars da chave (pariedade VBA - Right 20)."""
    rows, _ = parse_single_file(FIXTURES / "cte_simple.xml")
    row = rows[0]
    assert row["nCT"] == "1"
    assert row["chCTe"] == "35240100000000000100570010000000011000000012"
    assert len(row["chCTe"]) == 44
    assert row["chCTe_sufixo"] == "10000000011000000012"
    assert len(row["chCTe_sufixo"]) == 20


def test_extrai_datas_como_datetime():
    """dhEmi e dhRecbto devem virar datetime (Excel reconhece como data real)."""
    rows, _ = parse_single_file(FIXTURES / "cte_simple.xml")
    row = rows[0]

    assert isinstance(row["dhEmi"], datetime)
    assert row["dhEmi"].year == 2024
    assert row["dhEmi"].month == 1
    assert row["dhEmi"].day == 15

    assert isinstance(row["dhRecbto"], datetime)
    assert row["dhRecbto"].year == 2024


def test_extrai_vTPrest_como_float():
    """vTPrest deve ser convertido para float (via safe_float do xml_utils)."""
    rows, _ = parse_single_file(FIXTURES / "cte_simple.xml")
    assert rows[0]["vTPrest"] == 1500.00
    assert isinstance(rows[0]["vTPrest"], float)

# -------- parse_single_file - lookups (modal/tpServ/toma) --------
def test_modal_lookup_aplicado():
    """XML tem <modal>01</modal> → output deve trazer '01 - Rodoviário'
    (aplication de MODAL_LOOKUP, não o valor cru)."""
    rows, _ = parse_single_file(FIXTURES / "cte_simple.xml")
    assert rows[0]["modal"] == "01 - Rodoviário"


def test_tpServ_lookup_aplicado():
    """XML tem <tpServ>0</tpServ> → output deve trazer '0 - Normal'."""
    rows, _ = parse_single_file(FIXTURES / "cte_simple.xml")
    assert rows[0]['tpServ'] == '0 - Normal'


def test_toma_lookup_com_prefixo():
    """XML tem <toma3><toma>3</toma></toma3> → output deve trazer '3 - Destinatário'
    (com prefixo - divergência intencional do VBA)."""
    rows, _ = parse_single_file(FIXTURES / "cte_com_infNFe.xml")
    assert rows[0]['toma'] == '3 - Destinatário'


# --------- parse_sinlge_file - participantes (nomes UCASE + CNPJs mascarados) ---------
def test_extrai_todos_participantes_com_nomes_em_ucase():
    """fixture com 5 participantes: emit, rem, dest, exped, receb.
    Todos os xNome devem sair em UPPER CASE (pariedade VBA - UCsae())."""
    rows, _ = parse_single_file(FIXTURES / "cte_com_infNFe.xml")
    row = rows[0]

    assert row["emit_xNome"] == "TRANSPORTADORA FICTICIA LTDA"
    assert row["rem_xNome"] == "REMETENTE FICTICIO LTDA"
    assert row["dest_xNome"] == "DESTINATARIO FICTICIO LTDA"
    assert row["exped_xNome"] == "EXPEDIDOR FICTICIO LTDA"
    assert row["receb_xNome"] == "RECEBEDOR FICTICIO LTDA"


def test_extrai_cnpjs_com_mascara():
    """CNPJ dos 5 participantes deve sair com máscara 00.000.000/0000-00
    (via format_cnpj do xml_utils, mesma função usada pelo NFe parser)."""
    rows, _ = parse_single_file(FIXTURES / "cte_com_infNFe.xml")
    row = rows[0]

    assert row['emit_CNPJ'] == "12.345.678/0001-95"
    assert row['rem_CNPJ'] == "98.765.432/0001-12"
    assert row['dest_CNPJ'] == "11.223.344/0001-55"
    assert row['exped_CNPJ'] == "55.667.788/0001-33"
    assert row['receb_CNPJ'] == "44.556.677/0001-22"


# --------- parse_single_file - bifurcação por <infNFe> ---------
def test_sem_infNFe_gera_uma_linha_com_MISSING_no_chNFe_ref():
    """Fixture sem <InfNFe> -> 1 linha; chNFe_ref = MISSING (pariedade VBA:
    quando não há NF-e referenciada, o VBA legado deixava a coluna vazia;
    aqui usamos MISSING para explicitar 'ausência' analiticamente)."""
    rows, _ = parse_single_file(FIXTURES / "cte_simple.xml")
    assert len(rows) == 1
    assert rows[0]['chNFe_ref'] == MISSING


def test_dois_infNFe_gera_duas_linhas_com_chNFe_diferente():
    """Fixture com 2 <infNFe> -> 2 linhas, Regra: cada linha traz uma chave
    diferente em chNFe_ref, mas os outros 31 campos devem ser  IDÊNTICOS
    entre as linhas (bifurcação: mesmo CT-e, apenas a NFe referenciada muda)."""
    rows, _ = parse_single_file(FIXTURES / "cte_com_infNFe.xml")
    assert len(rows) == 2

    #chNFe_ref diferentes entre linhas
    #chNFe_ref differs between rows
    assert rows[0]["chNFe_ref"] == "35240100000000000100550010000000011000000019"
    assert rows[1]["chNFe_ref"] == "35240100000000000100550010000000021000000026"
    assert rows[0]["chNFe_ref"] != rows[1]["chNFe_ref"]

    #Os outros 31 campos devem ser idênticos
    #The others 31 fields must be identical
    row0_sem_ref = {k: v for k, v in rows[0].items() if k != "chNFe_ref"}
    row1_sem_ref = {k: v for k, v in rows[1].items() if k != "chNFe_ref"}
    assert row0_sem_ref == row1_sem_ref


# ───────── parse_single_file — robustez (tags ausentes → MISSING) ─────────

def test_missing_tags_ausentes_retornam_MISSING():
    """CT-e mínimo (só ide/emit/vPrest/imp) deve gerar 1 linha em que todos
    os campos derivados de tags ausentes viram MISSING — nunca lançar exceção
    nem quebrar o output."""
    rows, error = parse_single_file(FIXTURES / "cte_missing_tags.xml")
    assert error is None
    assert len(rows) == 1
    row = rows[0]

    # Participantes ausentes → MISSING em todos os 12 campos
    # Absent participants → MISSING in all 12 fields
    for prefix in ("rem", "dest", "exped", "receb"):
        assert row[f"{prefix}_xNome"] == MISSING, f"{prefix}_xNome deveria ser MISSING"
        assert row[f"{prefix}_CNPJ"] == MISSING, f"{prefix}_CNPJ deveria ser MISSING"
        assert row[f"{prefix}_IE"] == MISSING, f"{prefix}_IE deveria ser MISSING"

    # ICMS UF Destino ausente → MISSING
    # ICMS destination-UF absent → MISSING
    assert row["vBCUFFim"] == MISSING
    assert row["pFCPUFFim"] == MISSING
    assert row["vFCPUFFim"] == MISSING

    # Sem infNFe → chNFe_ref = MISSING (mesma regra do Bloco 5)
    # No infNFe → chNFe_ref = MISSING (same rule as Block 5)
    assert row["chNFe_ref"] == MISSING

    # Emit parcial (sem IE) → apenas o IE é MISSING
    # Partial emit (no IE) → only IE is MISSING
    assert row["emit_IE"] == MISSING


def test_missing_tags_campos_presentes_ainda_extraidos():
    """Guarda: mesmo com muitos MISSING no output, os campos que EXISTEM
    no XML devem ser extraídos corretamente — protege contra bug 'parser
    paranóico retornando MISSING pra tudo'."""
    rows, _ = parse_single_file(FIXTURES / "cte_missing_tags.xml")
    row = rows[0]

    assert row["nCT"] == "3"
    assert row["chCTe"] == "35240300000000000300570010000000031000000036"
    assert row["modal"] == "01 - Rodoviário"
    assert row["tpServ"] == "0 - Normal"
    assert row["toma"] == "2 - Recebedor"
    assert row["emit_xNome"] == "TRANSPORTADORA MINIMA"
    assert row["emit_CNPJ"] == "12.345.678/0001-95"
    assert row["vTPrest"] == 500.00

    # ───────── parse_single_file — valores de ICMS ─────────

def test_extrai_valores_icms():
    """CST/vBC/pICMS/vICMS extraídos do grupo ICMS (aqui ICMS00).
    O XPath usa `imp//` para absorver a variante do grupo (ICMS00, ICMS20,
    ICMS45, ICMSSN...), espelhando o VBA legado."""
    rows, _ = parse_single_file(FIXTURES / "cte_simple.xml")
    row = rows[0]

    assert row["CST"] == "00"
    assert row["vBC"] == 1500.00
    assert row["vICMS"] == 180.00

    # pICMS sai como valor CRU (12.0), não fração (0.12) — safe_aliquota não
    # divide por 100. Divergência intencional do VBA `ValidarAliquota`.
    # pICMS is RAW (12.0), not a fraction — safe_aliquota does not divide.
    assert row["pICMS"] == 12.00


def test_extrai_icmsuffim_quando_presente():
    """CT-e interestadual traz <ICMSUFFim> — os 3 campos saem como float.
    Complementa test_missing_tags_ausentes_retornam_MISSING, que cobre o
    caso oposto (bloco ausente → MISSING)."""
    rows, _ = parse_single_file(FIXTURES / "cte_com_infNFe.xml")
    row = rows[0]

    assert row["vBCUFFim"] == 2500.00
    assert row["pFCPUFFim"] == 2.00
    assert row["vFCPUFFim"] == 50.00
