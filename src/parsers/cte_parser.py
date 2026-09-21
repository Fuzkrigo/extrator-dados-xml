"""Parser de XMLs CT-e (Conhecimento de Transporte Eletrônico) — v4.00.
CT-e XML parser (Electronic Bill of Lading) — v4.00.

Expõe:
- `parse_single_file(filepath)` → (rows, error_msg)  ← unidade de paralelização
- `parse_folder(folder, workers)` → (rows, stats)

Cada `<infNFe>` referenciada gera UMA linha. CT-e sem infNFe → 1 linha com
`chNFe_ref = MISSING`.
Each referenced `<infNFe>` yields ONE row. CT-e without infNFe → 1 row with
`chNFe_ref = MISSING`.
"""

from __future__ import annotations

from pathlib import Path

from lxml import etree

from src.config.common import MISSING
from src.config.cte import (
    CTE_COLUMNS,
    MODAL_LOOKUP,
    TOMA_LOOKUP,
    TPSERV_LOOKUP,
)
from src.utils.batch import parse_folder_with
from src.utils.xml_utils import (
    CTE_NS_BYTES,
    format_cnpj,
    load_xml,
    lookup_text,
    parse_date,
    safe_aliquota,
    safe_float,
    safe_float_or_missing,
    safe_text,
)


def _extract_chave(root: etree._Element) -> str:
    """Chave de acesso: Últimos 44 caracteres do atributo ID do infCte.
    Access key: last 44 chars of the infCte Id attribute.
    """
    info = root.find(".//infCte")
    if info is None:
        return ""
    id_attr = info.get("Id", "")
    return id_attr[-44:] if len(id_attr) >= 44 else id_attr


def _extract_identification(root: etree._Element) -> dict:
    """Identificação do CT-e — nCT, chaves, datas, valor total da prestação.
    CT-e identification — nCT, keys, dates, total service value."""
    chave= _extract_chave(root)
    return {
        "nCT": safe_text(root, ".//nCT"),
        "chCTe": chave,
        "chCTe_sufixo": chave[-20:] if chave else "",
        "dhEmi": parse_date(safe_text(root, ".//dhEmi")),
        "dhRecbto": parse_date(safe_text(root,".//dhRecbto")),
        "vTPrest": safe_float(root, ".//vPrest/vTPrest"),
        "modal": lookup_text(root, ".//modal", MODAL_LOOKUP),
        "tpServ": lookup_text(root, ".//tpServ", TPSERV_LOOKUP),
        "toma": lookup_text(root, ".//toma", TOMA_LOOKUP),
        }


def _extract_participantes(root: etree._Element) -> dict:
    """Os 5 participantes do CT-e - 3 campos cada (xNome, CNPJ, IE).
    The 5 CT-e parties - 3 fields each (xNome, CNPJ, IE).

    xNome em UPER CASE e CNPJ mascarado: pariedade com o VBA legado
    ('UCase(ValidarTag(...)))' + 'Format(..., "00\\.000\\.000\\/000-00")').
    xNome uppercased and CNPJ masked: party with legacy VBA.
    """
    fields = {}
    for prefix in ("emit", "rem", "dest", "exped", "receb"):
        fields[f"{prefix}_xNome"] = (safe_text(root,f".//{prefix}/xNome") or "").upper()
        fields[f"{prefix}_CNPJ"] = format_cnpj(safe_text(root,f".//{prefix}/CNPJ"))
        fields[f"{prefix}_IE"] = safe_text(root,f".//{prefix}/IE")
    return fields


def _extract_valores_icms(root: etree._Element) -> dict:
    """ICMS da prestação + ICMS da UF de destino (partilha interestadual).
    Service ICMS + destination-UF ICMS (interstate split).

    XPaths espelham o VBA legado (`imp//CST`, `imp//vBC`, ...): o `//`
    absorve a variante do grupo ICMS (ICMS00, ICMS20, ICMS45, ICMSSN...).
    XPaths mirror legacy VBA: `//` absorbs the ICMS group variant.
    """
    return {
        "CST": safe_text(root, ".//imp//CST"),
        "vBC": safe_float(root, ".//imp//vBC"),
        "pICMS": safe_aliquota(root, ".//imp//pICMS"),
        "vICMS": safe_float(root, ".//imp//vICMS"),
        # ICMSUFFim só existe em CT-e interestadual — ausente vira MISSING
        # (divergência consciente do VBA, que devolvia 0 via ValidarValores).
        # ICMSUFFim only exists in interstate CT-e — absent becomes MISSING
        # (deliberate divergence from VBA, which returned 0 via ValidarValores).
        "vBCUFFim": safe_float_or_missing(root, ".//imp//ICMSUFFim/vBCUFFim"),
        "pFCPUFFim": safe_float_or_missing(root, ".//imp//ICMSUFFim/pFCPUFFim"),
        "vFCPUFFim": safe_float_or_missing(root, ".//imp//ICMSUFFim/vFCPUFFim"),
    }


def _extract_doc_fields(root: etree._Element) -> dict:
    """Agrega os campos de nível de documento (Compartilhados por todas as linhas).
    Aggregates document-level fields (Shared by all rows).
    """
    return {
        **_extract_identification(root),
        **_extract_participantes(root),
        **_extract_valores_icms(root),
    }


def _empty_row() -> dict:
    """Linha com todas as 32 colunas vazias - usada para garantir contrato.
    Row with all 32 columns empty - ensures column contract.
    """
    return {col: "" for col in CTE_COLUMNS}


def parse_single_file(filepath: Path) -> tuple[list[dict], str | None]:
    """Faz parsing de um único arquivo XML de CT-e.
    Parses a single CT-e XML file.

    Args:
        filepath: caminho do arquivo .xml

    Returns:
        (rows, error_msg):
            rows: lista de dicts (1 por NFe referenciada; 1 com MISSING
                  no `chNFe_ref` quando o CT-e não referencia NFes).
                  Vazia apenas em falha.
            error_msg: None em sucesso; string descritiva em falha.

    Esta função é o **ponto de paralelização** — ela é chamada por
    `multiprocessing.Pool.map()`. DEVE permanecer pura (sem state global,
    sem efeitos colaterais persistentes).
    """
    filepath = Path(filepath)

    root = load_xml(filepath, CTE_NS_BYTES)
    if root is None:
        return [], f"Falha carregar XML: {filepath.name}"

    # Validação Fail Fast - ver CLAUDE.md do projeto seção 2.1
    # Fail Fast validation - see project CLAUDE.md section 2.1
    if root.find(".//infCte") is None:
        return [], f"Tag crítica ausente (infCte): {filepath.name}"

    doc_fields = _extract_doc_fields(root)

    #Bifurcação: cada <infNFe> referenciada vira uma linha
    #Sem referencias, ainda geramos UMA linha, com chNFe_ref = MISSING
    #Bifurcation: each referenced <infNFe> becomes one row.
    #With no references, we still emit ONE row, with chNFe_ref = MISSING.
    chaves = [el.text for el in root.findall(".//infNFe/chave")] or [MISSING]

    rows = []
    for chave_ref in chaves:
        row = _empty_row()
        row.update(doc_fields)
        row["chNFe_ref"] = chave_ref
        rows.append(row)

    return rows, None


def parse_folder(folder: Path, workers: int = 0) -> tuple[list[dict], dict]:
    """Varre `folder` com o parser de CT-e. Orquestração em `src.utils.batch`.
    Scans `folder` with the CT-e parser. Orchestration lives in `src.utils.batch`."""
    return parse_folder_with(folder, parse_single_file, workers)
