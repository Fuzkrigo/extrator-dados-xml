"""Testes do módulo `src.parsers.nfe_parser`.
Tests for `src.parsers.nfe_parser` module.

Cobre: parse_single_file, parse_folder.
"""
import shutil
from datetime import datetime
from pathlib import Path

import pytest

from src.config.common import MISSING
from src.config.nfe import NFE_COLUMNS
from src.parsers.nfe_parser import parse_folder, parse_single_file

FIXTURES = Path(__file__).parent / "fixtures"


# ───────── parse_single_file ─────────

def test_parse_single_file_simple_retorna_uma_linha():
    """Fixture com 1 produto → 1 linha de output."""
    rows, error = parse_single_file(FIXTURES / "nfe_mod55_simple.xml")
    assert error is None
    assert len(rows) == 1


def test_parse_single_file_simple_campos_obrigatorios():
    """Linha contém os campos críticos com valores corretos."""
    rows, _ = parse_single_file(FIXTURES / "nfe_mod55_simple.xml")
    row = rows[0]
    assert row["nNF"] == "123"
    assert row["chNFe"] == "35240112345678000100550010000001231234567890"
    assert row["nItem"] == "1"
    assert row["xProd"] == "FERTILIZANTE NPK 04-14-08"
    assert row["cProd"] == "PRD001"
    # NCM com máscara 0000.00.00 (paridade VBA)
    # NCM with mask 0000.00.00 (VBA parity)
    assert row["NCM"] == "3105.20.00"
    assert row["CFOP"] == "5102"


def test_parse_single_file_simple_cnpj_formatado():
    """CNPJ deve sair com máscara 00.000.000/0000-00 (paridade VBA)."""
    rows, _ = parse_single_file(FIXTURES / "nfe_mod55_simple.xml")
    row = rows[0]
    assert row["emitCNPJ"] == "12.345.678/0001-00"
    assert row["destCNPJ"] == "98.765.432/0001-99"


def test_parse_single_file_simple_data_e_datetime():
    """dhEmi/dhRecbto devem ser objetos datetime (Excel reconhece como data)."""
    rows, _ = parse_single_file(FIXTURES / "nfe_mod55_simple.xml")
    row = rows[0]
    assert isinstance(row["dhEmi"], datetime)
    assert row["dhEmi"].year == 2024
    assert row["dhEmi"].month == 1
    assert row["dhEmi"].day == 15
    assert isinstance(row["dhRecbto"], datetime)


def test_parse_single_file_simple_cest_formatado():
    """CEST deve sair com máscara 00.000.00 (paridade VBA)."""
    rows, _ = parse_single_file(FIXTURES / "nfe_mod55_simple.xml")
    row = rows[0]
    assert row["CEST"] == "01.001.00"


def test_parse_single_file_simple_aplica_lookups():
    """Mod 55 deve virar '55 (NF-e)', CST PIS 01 a descrição completa."""
    rows, _ = parse_single_file(FIXTURES / "nfe_mod55_simple.xml")
    row = rows[0]
    assert row["mod"] == "55 (NF-e)"
    assert row["finNFe"] == "1 - NFe Normal"
    assert row["emitCRT"] == "3 - Regime Normal"
    assert "Alíquota Normal" in row["CST_PIS"]


def test_parse_single_file_simple_valores_numericos():
    rows, _ = parse_single_file(FIXTURES / "nfe_mod55_simple.xml")
    row = rows[0]
    assert row["vProd"] == 5000.00
    assert row["qCom"] == 1000.0
    assert row["vNF"] == 5450.00
    # ICMS 18% retorna 18.0 (valor cru do XML — sem divisão)
    # ICMS 18% returns 18.0 (raw XML value — no division)
    assert row["pICMS"] == pytest.approx(18.0)


def test_parse_single_file_simple_rateio_nao():
    """Fixture simple não tem RATEIO em infCpl → 'NÃO'."""
    rows, _ = parse_single_file(FIXTURES / "nfe_mod55_simple.xml")
    assert rows[0]["RATEIO"] == "NÃO"


def test_parse_single_file_multi_products_retorna_tres_linhas():
    """Fixture com 3 produtos → 3 linhas."""
    rows, error = parse_single_file(FIXTURES / "nfe_multi_products.xml")
    assert error is None
    assert len(rows) == 3


def test_parse_single_file_multi_products_csts_diferentes():
    rows, _ = parse_single_file(FIXTURES / "nfe_multi_products.xml")
    # Produto 1: ICMS00 com CST 00 → "000"
    # Produto 3: ICMSSN102 com CSOSN 102 → "0102"
    assert rows[0]["CST_ICMS"] == "000"
    assert rows[2]["CST_ICMS"] == "0102"


def test_parse_single_file_multi_products_rateio_sim():
    """Multi products tem 'RATEIO DE FRETE' em infCpl → 'SIM'."""
    rows, _ = parse_single_file(FIXTURES / "nfe_multi_products.xml")
    # Todos os 3 produtos compartilham o mesmo infCpl
    # All 3 products share the same infCpl
    for row in rows:
        assert row["RATEIO"] == "SIM"


def test_parse_single_file_multi_products_doc_level_compartilhado():
    """Campos de documento (nNF, chNFe, totais) são iguais em todas as linhas."""
    rows, _ = parse_single_file(FIXTURES / "nfe_multi_products.xml")
    nNFs = {r["nNF"] for r in rows}
    chaves = {r["chNFe"] for r in rows}
    vNFs = {r["vNF"] for r in rows}
    assert len(nNFs) == 1
    assert len(chaves) == 1
    assert len(vNFs) == 1


def test_parse_single_file_missing_tags_aplica_defaults():
    """Tags ausentes (IE do emit, infAdic) devem retornar MISSING."""
    rows, error = parse_single_file(FIXTURES / "nfe_missing_tags.xml")
    assert error is None
    row = rows[0]
    assert row["emitIE"] == MISSING
    assert row["infAdFisco"] == MISSING
    assert row["infCpl"] == MISSING


def test_parse_single_file_missing_tags_finNFe_devolucao():
    """finNFe = 3 deve mapear para '3 - NFe de Ajuste'."""
    rows, _ = parse_single_file(FIXTURES / "nfe_missing_tags.xml")
    assert rows[0]["finNFe"] == "3 - NFe de Ajuste"


def test_parse_single_file_arquivo_inexistente_retorna_erro():
    rows, error = parse_single_file(FIXTURES / "nao_existe.xml")
    assert rows == []
    assert error is not None


def test_parse_single_file_xml_invalido_retorna_erro(tmp_path: Path):
    bad = tmp_path / "broken.xml"
    bad.write_text("<<isso nao eh xml")
    rows, error = parse_single_file(bad)
    assert rows == []
    assert error is not None


def test_parse_single_file_todas_colunas_presentes():
    """Cada linha deve ter exatamente as 106 chaves de NFE_COLUMNS."""
    rows, _ = parse_single_file(FIXTURES / "nfe_mod55_simple.xml")
    assert set(rows[0].keys()) == set(NFE_COLUMNS)


# ───────── parse_folder ─────────

def test_parse_folder_processa_todas_fixtures(tmp_path: Path):
    """Pasta com 3 fixtures válidos → 1 + 3 + 1 = 5 rows."""
    # Copia fixtures para pasta temporária para isolar o teste
    # Copy fixtures to temp folder to isolate the test
    for name in ["nfe_mod55_simple.xml", "nfe_multi_products.xml", "nfe_missing_tags.xml"]:
        shutil.copy(FIXTURES / name, tmp_path / name)

    rows, stats = parse_folder(tmp_path)
    assert len(rows) == 5
    assert stats["files_total"] == 3
    assert stats["files_processed"] == 3
    assert stats["files_failed"] == 0


def test_parse_folder_pasta_vazia(tmp_path: Path):
    rows, stats = parse_folder(tmp_path)
    assert rows == []
    assert stats["files_total"] == 0


def test_parse_folder_recursivo(tmp_path: Path):
    """parse_folder deve descer em subpastas (rglob)."""
    sub = tmp_path / "sub" / "deeper"
    sub.mkdir(parents=True)
    shutil.copy(FIXTURES / "nfe_mod55_simple.xml", sub / "nfe.xml")

    rows, stats = parse_folder(tmp_path)
    assert len(rows) == 1
    assert stats["files_total"] == 1


def test_parse_folder_pula_xml_invalido(tmp_path: Path):
    """XML quebrado é pulado, contado em files_failed, mas não derruba o lote."""
    shutil.copy(FIXTURES / "nfe_mod55_simple.xml", tmp_path / "ok.xml")
    (tmp_path / "broken.xml").write_text("<<isso nao eh xml")

    rows, stats = parse_folder(tmp_path)
    assert len(rows) == 1  # Só do válido / Only from valid
    assert stats["files_total"] == 2
    assert stats["files_processed"] == 1
    assert stats["files_failed"] == 1
    assert "broken.xml" in stats["error_files"][0]
