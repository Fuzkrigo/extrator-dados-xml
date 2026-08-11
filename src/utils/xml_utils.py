"""Utilitários de parsing XML — equivalentes Python das funções VBA legadas.
XML parsing utilities — Python equivalents of legacy VBA functions.

Mapeamento VBA → Python:
- ValidarTag(node, xpath)       → safe_text(node, xpath)
- ValidarValores(node, xpath)   → safe_float(node, xpath)
- ValidarAliquota(node, xpath)  → safe_aliquota(node, xpath)
- CST_ICMS(node)                → cst_icms(node)
- (LoadXML + Replace namespace) → load_xml(filepath, namespace_bytes)
"""

from __future__ import annotations

import logging
from datetime import datetime
from pathlib import Path
from typing import Callable

from lxml import etree

from src.config.common import MISSING, lookup

log = logging.getLogger(__name__)

# Namespace padrão da NF-e v4.00. Removido antes do parse para que XPath sem
# prefixo funcione (mesmo padrão usado pelo VBA legado).
# NF-e v4.00 default namespace. Stripped before parse so prefix-less XPath
# works (same approach used by legacy VBA).
NFE_NS_BYTES = b' xmlns="http://www.portalfiscal.inf.br/nfe"'

# Namespace padrão da CT-e v4.00. Removido antes do parse para que XPath sem
# prefixo funcione (mesmo padrão usado pelo VBA legado).
# CT-e v4.00 default namespace. Stripped before parse so prefix-less XPath
# works (same approach used by legacy VBA).
CTE_NS_BYTES = b' xmlns="http://www.portalfiscal.inf.br/cte"'

# Parser hardened contra ataques XML (XXE, billion laughs / quadratic blowup).
# Hardened parser against XML attacks (XXE, billion laughs / quadratic blowup).
#
# Defesas / Defenses:
# - resolve_entities=False → bloqueia expansão de entidades internas (billion laughs)
#                          → blocks internal entity expansion (billion laughs)
# - no_network=True       → bloqueia fetch de DTD/entidade externa via http(s)
#                          → blocks external DTD/entity fetch via http(s)
# - load_dtd=False        → não carrega DTD declarado externamente
#                          → does not load externally declared DTD
# - dtd_validation=False  → não valida contra DTD (NFe usa XSD, não DTD)
#                          → does not validate against DTD (NFe uses XSD, not DTD)
# - huge_tree=False       → limita árvore para evitar DoS por memória
#                          → limits tree size to prevent memory DoS
#
# NFe v4.00 não usa entidades internas nem DTD externo, então essas restrições
# não afetam parsing de XMLs legítimos (validado por testes de regressão).
# NFe v4.00 does not use internal entities or external DTD, so these restrictions
# do not affect parsing of legitimate XMLs (validated by regression tests).
_SAFE_PARSER = etree.XMLParser(
    resolve_entities=False,
    no_network=True,
    load_dtd=False,
    dtd_validation=False,
    huge_tree=False,
)


def load_xml(filepath: Path, namespace_bytes: bytes) -> etree._Element | None:
    """Carrega um arquivo XML fiscal e retorna o elemento raiz (ou None em falha).
    Loads a fiscal XML file and returns the root element (or None on failure).

    Args:
        filepath: caminho do arquivo .xml
        namespace_bytes: namespace padrão removido antes do parse (ex.:
            NFE_NS_BYTES, CTE_NS_BYTES) para que XPath sem prefixo funcione

    Falhas tratadas:
    - Arquivo inexistente / IO error → None + log warning
    - XML malformado / sintaxe inválida → None + log warning
    - XML com entidades maliciosas (XXE/billion laughs) → recusado pelo parser
    - XML with malicious entities (XXE/billion laughs) → rejected by parser
    """
    try:
        raw = filepath.read_bytes()
    except OSError as exc:
        log.warning("Erro ao ler %s: %s", filepath.name, exc)
        return None

    # Strip do namespace padrão para que XPath relativos sem prefixo funcionem.
    # Strip default namespace so prefix-less relative XPath queries work.
    raw = raw.replace(namespace_bytes, b"")

    try:
        return etree.fromstring(raw, _SAFE_PARSER)
    except etree.XMLSyntaxError as exc:
        log.warning("XML inválido %s: %s", filepath.name, exc)
        return None


def safe_text(
    node: etree._Element | None,
    xpath: str,
    default: str = MISSING,
) -> str:
    """Retorna texto da tag em `xpath` relativo a `node`.
    Returns text of tag at `xpath` relative to `node`.

    Comportamento alinhado ao VBA `ValidarTag` (paridade exata):
    - Tag AUSENTE (find retorna None) → retorna `default` (geralmente MISSING)
    - Tag PRESENTE mas com texto vazio (`<X></X>` ou `<X/>`) → retorna `""`
    - Tag PRESENTE com texto → retorna o texto

    Behavior aligned with VBA `ValidarTag` (exact parity):
    - ABSENT tag → returns `default` (usually MISSING)
    - PRESENT tag but empty text → returns `""`
    - PRESENT tag with text → returns the text
    """
    if node is None:
        return default
    el = node.find(xpath)
    if el is None:
        return default
    # Tag existe mas vazia → "" (VBA .Text retorna "" nesse caso)
    # Tag exists but empty → "" (VBA .Text returns "" in this case)
    if el.text is None:
        return ""
    return el.text


def safe_float(
    node: etree._Element | None,
    xpath: str,
    default=0.0,
):
    """Retorna o valor numérico da tag, ou `default` se ausente/inválido.
    Returns numeric value of tag, or `default` if missing/invalid.

    Aceita vírgula ou ponto como separador decimal (VBA serializa com vírgula
    em alguns contextos; XMLs canônicos usam ponto).
    Accepts comma or dot as decimal separator (VBA serializes with comma in
    some contexts; canonical XMLs use dot).

    Equivalente a VBA `ValidarValores`.
    """
    text = safe_text(node, xpath, "")
    if not text:
        return default
    try:
        return float(text.replace(",", "."))
    except (ValueError, AttributeError):
        return default


def safe_aliquota(node, xpath, default: float = 0.0) -> float:
    """Lê a alíquota como valor cru, sem dividir por 100.
    Reads the tax rate as a raw value, without dividing by 100.

    Alias semântico de `safe_float` com corpo idêntico. Sinaliza a divergência
    intencional do VBA `ValidarAliquota` (que dividia por 100); o sufixo "%" é
    aplicado só na formatação (writer.py PERCENT_FORMAT), não no valor.
    Semantic alias of `safe_float` with identical body. Marks the deliberate
    divergence from VBA `ValidarAliquota` (which divided by 100).
    """
    return safe_float(node, xpath, default)


def safe_float_or_missing(node, xpath, default=MISSING):
    """Como `safe_float`, mas devolve a string MISSING quando a tag está ausente.
    Like `safe_float`, but returns the MISSING string when the tag is absent.

    Muda apenas o contrato de retorno pelo default: MISSING (string) em vez de
    0.0 numérico quando a tag não existe.
    Only the default changes the return contract: MISSING string instead of
    numeric 0.0 when the tag does not exist.
    """
    return safe_float(node, xpath, default)


def lookup_text(
    node: etree._Element | None,
    xpath: str,
    table: dict,
    vba_default: str | None = None,
) -> str:
    """Combina `safe_text` + `config.lookup`.
    Combines `safe_text` + `config.lookup`.

    `vba_default` controla o que retornar quando o código não está mapeado
    OU quando a tag está ausente (caso em que `safe_text` devolve `MISSING`,
    que tipicamente não está em `table`):
    - `None` (padrão) → valor cru (paridade VBA com `Else` final — ex: `tpAmb`,
                        CST_PIS, CST_COFINS, CST_IPI)
    - `MISSING` → string `MISSING` (divergente do VBA, decisão consciente —
                        usado nas 7 colunas: mod, finNFe, emitCRT, modFrete,
                        tpEmis, tpViaTransp, tpIntermedio)
    - `""` → string vazia (paridade VBA "bug-by-design": NÃO usado mais
                        no projeto; mantido por flexibilidade)

    `vba_default` controls the value when the code is unmapped OR the tag
    is absent (in which case `safe_text` returns `MISSING`, typically not
    a key in `table`):
    - `None` (default) → raw value (VBA parity with final `Else`)
    - `MISSING` → returns `MISSING` string (deliberate VBA divergence)
    - `""` → empty string (legacy VBA "bug-by-design" — not used anymore)
    """
    return lookup(table, safe_text(node, xpath, MISSING), default=vba_default)


# ─────────────────────────────────────────────────────────────────────
# Formatadores — preservam aparência do output VBA legado
# Formatters — preserve legacy VBA output appearance
#
# Genéricos: úteis em todos os parsers (NFE, CTE, DI, REINF) que precisem
# formatar CNPJ/NCM/CEST ou converter datas para datetime do Excel.
# Generic: useful for all parsers that format CNPJ/NCM/CEST or convert
# dates to Excel datetime.
# ─────────────────────────────────────────────────────────────────────


def _format_digits(
    value: str,
    expected_len: int,
    mask: Callable[[str], str],
) -> str:
    """Aplica `mask` sobre os dígitos de `value` se tiver o comprimento esperado.
    Applies `mask` to `value`'s digits if it matches expected length.

    Preserva o valor cru (incluindo `MISSING` / não-string) sem transformar —
    mantém o contrato dos formatadores por-máscara.
    Preserves raw value (including `MISSING` / non-string) untransformed —
    keeps per-mask formatter contracts intact.
    """
    if not value or value == MISSING or not isinstance(value, str):
        return value
    digits = "".join(c for c in value if c.isdigit())
    if len(digits) != expected_len:
        return value
    return mask(digits)


def format_cnpj(value: str) -> str:
    """Aplica máscara `00.000.000/0000-00` ao CNPJ (14 dígitos).
    Applies mask `00.000.000/0000-00` to CNPJ (14 digits)."""
    return _format_digits(
        value,
        14,
        lambda d: f"{d[0:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:14]}",
    )


def format_ncm(value: str) -> str:
    """Aplica máscara `0000.00.00` ao NCM (8 dígitos).
    Applies mask `0000.00.00` to NCM (8 digits)."""
    return _format_digits(
        value,
        8,
        lambda d: f"{d[0:4]}.{d[4:6]}.{d[6:8]}",
    )


def format_cest(value: str) -> str:
    """Aplica máscara `00.000.00` ao CEST (7 dígitos).
    Applies mask `00.000.00` to CEST (7 digits)."""
    return _format_digits(
        value,
        7,
        lambda d: f"{d[0:2]}.{d[2:5]}.{d[5:7]}",
    )


def parse_date(value: str):
    """Converte string ISO/data em `datetime` (Excel reconhece como data real).
    Converts ISO/date string to `datetime` (Excel recognizes as real date).
    Retorna MISSING se valor ausente/inválido — mantém contrato com VBA."""
    if not value or value == MISSING:
        return MISSING
    try:
        # Aceita "YYYY-MM-DD" puro ou ISO completo "YYYY-MM-DDTHH:MM:SS-03:00"
        # Accepts pure "YYYY-MM-DD" or full ISO "YYYY-MM-DDTHH:MM:SS-03:00"
        return datetime.strptime(value[:10], "%Y-%m-%d")
    except (ValueError, TypeError):
        return MISSING


def cst_icms(det_node: etree._Element | None) -> str:
    """Concatena `<orig>` + (`<CST>` ou `<CSOSN>`) do nó `<det>`.
    Concatenates `<orig>` + (`<CST>` or `<CSOSN>`) from `<det>` node.

    NFe normais usam `<CST>`. Simples Nacional (Regime Normal Simplificado)
    usa `<CSOSN>`. Apenas um deles está presente por nó.
    Standard NFe uses `<CST>`. Simples Nacional uses `<CSOSN>`. Only one is
    present per node.

    Equivalente a VBA `CST_ICMS`.
    """
    if det_node is None:
        return ""
    orig = safe_text(det_node, ".//imposto/ICMS//orig", "")
    cst = safe_text(det_node, ".//imposto/ICMS//CST", "")
    if not cst:
        cst = safe_text(det_node, ".//imposto/ICMS//CSOSN", "")
    return orig + cst
