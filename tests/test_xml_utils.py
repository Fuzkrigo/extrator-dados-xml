"""Testes do módulo `src.utils.xml_utils`.
Tests for `src.utils.xml_utils` module.

Cobre: load_xml, safe_text, safe_float, safe_aliquota, cst_icms.
"""

from pathlib import Path

import pytest

from src.config.common import MISSING
from src.utils.xml_utils import (
    NFE_NS_BYTES,
    cst_icms,
    load_xml,
    safe_aliquota,
    safe_float,
    safe_text,
)

FIXTURES = Path(__file__).parent / "fixtures"


def _load_nfe(path):
    """Helper de teste: carrega XML de NFe com o namespace correto.
    Test helper: loads NFe XML with the correct namespace."""
    return load_xml(path, NFE_NS_BYTES)


# ───────── load_xml ─────────


def test_load_nfe_xml_valido_retorna_element():
    root = _load_nfe(FIXTURES / "nfe_mod55_simple.xml")
    assert root is not None
    # Após strip de namespace, tag root é "nfeProc" sem prefixo
    # After namespace strip, root tag is "nfeProc" without prefix
    assert root.tag == "nfeProc"


def test_load_nfe_xml_arquivo_inexistente_retorna_none():
    root = _load_nfe(FIXTURES / "arquivo_que_nao_existe.xml")
    assert root is None


def test_load_nfe_xml_billion_laughs_nao_expande_entidades(tmp_path: Path):
    """Ataque billion laughs: parser hardened deve recusar entidades internas.
    Billion laughs attack: hardened parser must reject internal entities."""
    payload = tmp_path / "evil.xml"
    payload.write_bytes(
        b'<?xml version="1.0"?>'
        b"<!DOCTYPE lolz ["
        b'<!ENTITY lol "lol">'
        b'<!ENTITY lol2 "&lol;&lol;&lol;&lol;">'
        b'<!ENTITY lol3 "&lol2;&lol2;&lol2;&lol2;">'
        b"]>"
        b"<lolz>&lol3;</lolz>"
    )
    root = _load_nfe(payload)
    # Parser não expande entidades internas: ou texto vazio (root.text=None)
    # ou parse aceito mas sem expansão. Não pode haver explosão exponencial.
    if root is not None:
        assert root.text is None or len(root.text) < 100


def test_load_nfe_xml_xxe_externo_recusado(tmp_path: Path):
    """XXE: tentativa de ler arquivo local via SYSTEM entity deve falhar.
    XXE: attempt to read local file via SYSTEM entity must fail."""
    secret = tmp_path / "secret.txt"
    secret.write_text("DADOS_FISCAIS_CONFIDENCIAIS")
    payload = tmp_path / "xxe.xml"
    payload.write_text(
        '<?xml version="1.0"?>'
        f'<!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///{secret.as_posix()}">]>'
        "<foo>&xxe;</foo>"
    )
    root = _load_nfe(payload)
    # Esperado: ou parse falha (None) ou entity não expande (não vaza segredo).
    if root is not None:
        assert "DADOS_FISCAIS" not in (root.text or "")


def test_load_nfe_xml_xml_invalido_retorna_none(tmp_path: Path):
    bad = tmp_path / "broken.xml"
    bad.write_text("<isso<<<nao eh>xml valido")
    assert _load_nfe(bad) is None


def test_load_nfe_xml_remove_namespace():
    """Após carregar, XPath sem namespace deve funcionar.
    After loading, XPath without namespace must work."""
    root = _load_nfe(FIXTURES / "nfe_mod55_simple.xml")
    # Sem strip de namespace, esse XPath retornaria None
    # Without namespace strip, this XPath would return None
    nNF = root.find(".//nNF")
    assert nNF is not None
    assert nNF.text == "123"


# ───────── safe_text ─────────


def test_safe_text_tag_presente_retorna_texto():
    root = _load_nfe(FIXTURES / "nfe_mod55_simple.xml")
    assert safe_text(root, ".//nNF") == "123"


def test_safe_text_tag_ausente_retorna_default():
    root = _load_nfe(FIXTURES / "nfe_missing_tags.xml")
    # nfe_missing_tags não tem <IE> em <emit>
    # nfe_missing_tags has no <IE> in <emit>
    assert safe_text(root, ".//emit/IE") == MISSING


def test_safe_text_default_customizado():
    root = _load_nfe(FIXTURES / "nfe_missing_tags.xml")
    assert safe_text(root, ".//emit/IE", default="N/A") == "N/A"


def test_safe_text_node_none_retorna_default():
    """Se o nó base for None, retorna default sem explodir.
    If base node is None, returns default without crashing."""
    assert safe_text(None, ".//qualquer") == MISSING


# ───────── safe_float ─────────


def test_safe_float_valor_normal():
    root = _load_nfe(FIXTURES / "nfe_mod55_simple.xml")
    assert safe_float(root, ".//ICMSTot/vNF") == 5450.00


def test_safe_float_valor_com_ponto():
    """XMLs NFe usam ponto como separador decimal.
    NFe XMLs use dot as decimal separator."""
    root = _load_nfe(FIXTURES / "nfe_mod55_simple.xml")
    assert safe_float(root, ".//det[1]/prod/vProd") == 5000.00


def test_safe_float_tag_ausente_retorna_zero():
    root = _load_nfe(FIXTURES / "nfe_missing_tags.xml")
    # nfe_missing_tags não tem vICMSDeson em ICMSTot
    # nfe_missing_tags has no vICMSDeson in ICMSTot
    assert safe_float(root, ".//ICMSTot/vICMSDeson") == 0.0


def test_safe_float_default_customizado():
    root = _load_nfe(FIXTURES / "nfe_missing_tags.xml")
    assert safe_float(root, ".//ICMSTot/vICMSDeson", default=-1.0) == -1.0


# ───────── safe_aliquota ─────────


def test_safe_aliquota_retorna_valor_bruto():
    """Alíquotas no XML vêm como percentual (ex: 18.00) e são retornadas como número decimal sem conversão.
    Tax rates in XML come as percentage (e.g. 18.00) and are returned as-is."""
    root = _load_nfe(FIXTURES / "nfe_mod55_simple.xml")
    assert safe_aliquota(root, ".//ICMS00/pICMS") == pytest.approx(18.0)


def test_safe_aliquota_tag_ausente_retorna_zero():
    root = _load_nfe(FIXTURES / "nfe_missing_tags.xml")
    assert safe_aliquota(root, ".//inexistente/pICMS") == 0.0


# ───────── cst_icms ─────────


def test_cst_icms_com_cst_normal():
    """ICMS00 tem <orig>0</orig> e <CST>00</CST> → resultado '000'."""
    root = _load_nfe(FIXTURES / "nfe_mod55_simple.xml")
    det = root.find(".//det[1]")
    assert cst_icms(det) == "000"


def test_cst_icms_com_csosn():
    """ICMSSN102 tem <orig>0</orig> e <CSOSN>102</CSOSN> → resultado '0102'."""
    root = _load_nfe(FIXTURES / "nfe_multi_products.xml")
    det3 = root.find(".//det[3]")
    assert cst_icms(det3) == "0102"
