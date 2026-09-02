"""Parser de XMLs CT-e (Conhecimento de Transporte Eletrônico) — v4.00.
CT-e XML parser (Electronic Bill of Lading) — v4.00.

Expõe:
- `parse_single_file(filepath)` → (rows, error_msg)  ← unidade de paralelização
- `parse_folder(folder, workers)` → (rows, stats)     ← stub até a Subfase 1.7

Cada `<infNFe>` referenciada gera UMA linha. CT-e sem infNFe → 1 linha com
`chNFe_ref = MISSING` (bifurcação implementada na Subfase 1.5).
Each referenced `<infNFe>` yields ONE row. CT-e without infNFe → 1 row with
`chNFe_ref = MISSING` (bifurcation implemented in Subphase 1.5).
"""
from __future__ import annotations

import logging
import multiprocessing
from multiprocessing.pool import Pool
from pathlib import Path
from src.config.common import MISSING
from pathlib import Path
from src.config.cte import (
    CTE_COLUMNS,
    MODAL_LOOKUP,
    TOMA_LOOKUP,
    TPSERV_LOOKUP,
)

from lxml import etree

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

log = logging.getLogger(__name__)

# Threshold abaixo do qual processamos sequencialmente (overhead de spawn não compensa).
# Threshold below which we run sequentially (process spawn overhead not worth it).
PARALLEL_THRESHOLD = 50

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


def parse_folder(
    folder: Path,
    workers: int = 0,
) -> tuple[list[dict], dict]:
    """Faz parsing de todos os XMLs de CT-e em uma pasta (recursivo).
    Parses all CT-e XMLs in a folder (recursive).

    Args:
        folder: pasta raiz a varrer (subpastas incluídas via rglob)
        workers: 0 = auto (cpu_count - 1), 1 = sequencial, >1 = paralelo

    Returns:
        (rows, stats):
            rows: lista de todos os dicts agregados
            stats: {
                'files_total': total de XMLs encontrados,
                'files_processed': processados com sucesso,
                'files_failed': falharam (pulados),
                'error_files': lista de "nome.xml: motivo" (limitado a 50)
            }
    """
    folder = Path(folder)
    xml_files = sorted(folder.rglob("*.xml"))

    stats = {
        "files_total": len(xml_files),
        "files_processed": 0,
        "files_failed": 0,
        "error_files": [],
    }

    if not xml_files:
        return [], stats

    # Decidir modo de execução / Decide execution mode
    if workers == 0:
        workers = max(1, multiprocessing.cpu_count() - 1)

    sequential = workers == 1 or len(xml_files) < PARALLEL_THRESHOLD

    if sequential:
        results = [parse_single_file(f) for f in xml_files]
    else:
        with Pool(processes=workers) as pool:
            results = pool.map(parse_single_file, xml_files)

    all_rows: list[dict] = []
    for filepath, (rows, error) in zip(xml_files, results):
        if error is not None:
            stats["files_failed"] += 1
            if len(stats["error_files"]) < 50:
                stats["error_files"].append(f"{filepath.name}: {error}")
            log.warning("%s: %s", filepath.name, error)
        else:
            stats["files_processed"] += 1
            all_rows.extend(rows)

    return all_rows, stats
