"""Parser de NFe — equivalente Python do módulo VBA `RelatórioNFE.bas`.
NFe parser — Python equivalent of VBA module `RelatórioNFE.bas`.

Expõe:
- `parse_single_file(filepath)` → (rows, error_msg)  ← unidade de paralelização
- `parse_folder(folder, workers)` → (rows, stats)

Cada `<det>` (produto) gera UMA linha. Campos document-level são extraídos
uma vez e mesclados em todas as linhas (otimização vs. loop aninhado do VBA).
Each `<det>` (product) yields ONE row. Document-level fields are extracted
once and merged into every row (optimization vs. VBA's nested loop).
"""

from __future__ import annotations

import logging
import multiprocessing
from multiprocessing.pool import Pool
from pathlib import Path

from lxml import etree

from src.config.common import MISSING
from src.config.nfe import (
    CRT_LOOKUP,
    CST_COFINS_LOOKUP,
    CST_IPI_LOOKUP,
    CST_PIS_LOOKUP,
    FIN_NFE_LOOKUP,
    MOD_FRETE_LOOKUP,
    MOD_LOOKUP,
    NFE_COLUMNS,
    TP_AMB_LOOKUP,
    TP_EMIS_LOOKUP,
    TP_INTERMEDIO_LOOKUP,
    TP_VIA_TRANSP_LOOKUP,
)
from src.utils.xml_utils import (
    NFE_NS_BYTES,
    cst_icms,
    format_cest,
    format_cnpj,
    format_ncm,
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


# ─────────────────────────────────────────────────────────────────────
# Extração — helpers privados
# Extraction — private helpers
# ─────────────────────────────────────────────────────────────────────


def _extract_chave(root: etree._Element) -> str:
    """Chave de acesso: últimos 44 caracteres do atributo Id do infNFe.
    Access key: last 44 chars of the infNFe Id attribute."""
    info = root.find(".//infNFe")
    if info is None:
        return ""
    id_attr = info.get("Id", "")
    return id_attr[-44:] if len(id_attr) >= 44 else id_attr


def _extract_dh_emi(root: etree._Element) -> str:
    """Data de emissão (NFe antigas usam <dEmi>, novas usam <dhEmi>).
    Issue date (legacy NFe use <dEmi>, new ones use <dhEmi>)."""
    dh = safe_text(root, ".//dhEmi")
    return dh if dh != MISSING else safe_text(root, ".//dEmi")


def _derive_rateio(root: etree._Element) -> str:
    """SIM se 'RATEIO' aparece em infCpl (case-insensitive), NÃO caso contrário.
    SIM if 'RATEIO' appears in infCpl (case-insensitive), otherwise NÃO."""
    infCpl = safe_text(root, ".//infAdic/infCpl", "")
    return "SIM" if "RATEIO" in (infCpl or "").upper() else "NÃO"


def _extract_identification(root: etree._Element) -> dict:
    """Identificação + emitente + destinatário + protocolo + flags derivadas.
    Identification + issuer + recipient + protocol + derived flags."""
    return {
        "nNF": safe_text(root, ".//nNF"),
        "dhEmi": parse_date(_extract_dh_emi(root)),
        "dhRecbto": parse_date(safe_text(root, ".//dhRecbto")),
        "chNFe": _extract_chave(root),
        "mod": lookup_text(root, ".//mod", MOD_LOOKUP, vba_default=MISSING),
        "cUF": safe_text(root, ".//cUF"),
        "natOp": (safe_text(root, ".//natOp") or "").upper(),
        "finNFe": lookup_text(root, ".//finNFe", FIN_NFE_LOOKUP, vba_default=MISSING),
        "emitCNPJ": format_cnpj(safe_text(root, ".//emit/CNPJ")),
        "emitxNome": (safe_text(root, ".//emit/xNome") or "").upper(),
        "emitIE": safe_text(root, ".//emit/IE"),
        "emitCRT": lookup_text(root, ".//emit/CRT", CRT_LOOKUP, vba_default=MISSING),
        "destCNPJ": format_cnpj(safe_text(root, ".//dest/CNPJ")),
        "destxNome": (safe_text(root, ".//dest/xNome") or "").upper(),
        "destIE": safe_text(root, ".//dest/IE"),
        "modFrete": lookup_text(
            root, ".//modFrete", MOD_FRETE_LOOKUP, vba_default=MISSING
        ),
        "nProt": safe_text(root, ".//nProt"),
        "cStat": safe_text(root, ".//cStat"),
        "xMotivo": safe_text(root, ".//xMotivo"),
        "vICMSDeson_det": safe_float_or_missing(root, ".//vICMSDeson"),
        "cBenef": safe_text(root, ".//cBenef"),
        "RATEIO": _derive_rateio(root),
        # tpAmb tem `Else` final no VBA → não-mapeado retorna valor cru.
        # tpAmb has final `Else` in VBA → unmapped returns raw value.
        "tpAmb": lookup_text(root, ".//tpAmb", TP_AMB_LOOKUP),
        "tpEmis": lookup_text(root, ".//tpEmis", TP_EMIS_LOOKUP, vba_default=MISSING),
        "infAdFisco": safe_text(root, ".//infAdic/infAdFisco"),
        "infCpl": safe_text(root, ".//infAdic/infCpl"),
    }


def _extract_totals(root: etree._Element) -> dict:
    """Totais fiscais do documento (bloco <ICMSTot>).
    Document-level tax totals (<ICMSTot> block).

    vICMSDeson e vFCP usam ValidarTag no VBA (número quando presente,
    MISSING quando ausente); demais retornam 0.0 em ausência.
    vICMSDeson and vFCP use VBA's ValidarTag (numeric when present,
    MISSING when absent); the others return 0.0 on absence.
    """
    return {
        "vBCTot": safe_float(root, ".//ICMSTot/vBC"),
        "vICMSTot": safe_float(root, ".//ICMSTot/vICMS"),
        "vICMSDeson": safe_float_or_missing(root, ".//ICMSTot/vICMSDeson"),
        "vFCP": safe_float_or_missing(root, ".//ICMSTot/vFCP"),
        "vProdTot": safe_float(root, ".//ICMSTot/vProd"),
        "vFrete": safe_float(root, ".//ICMSTot/vFrete"),
        "vSeg": safe_float(root, ".//ICMSTot/vSeg"),
        "vDesc": safe_float(root, ".//ICMSTot/vDesc"),
        "vII": safe_float(root, ".//ICMSTot/vII"),
        "vIPITot": safe_float(root, ".//ICMSTot/vIPI"),
        "vPISTot": safe_float(root, ".//ICMSTot/vPIS"),
        "vCOFINSTot": safe_float(root, ".//ICMSTot/vCOFINS"),
        "vNF": safe_float(root, ".//ICMSTot/vNF"),
    }


def _extract_di(root: etree._Element) -> dict:
    """Declaração de Importação (bloco <DI>) — presente só em NF-e de importação.
    Import Declaration (<DI> block) — present only in import NF-e."""
    return {
        "nDI": safe_text(root, ".//DI/nDI"),
        "dDI": parse_date(safe_text(root, ".//DI/dDI")),
        "xLocDesemb": safe_text(root, ".//DI/xLocDesemb"),
        "UFDesemb": safe_text(root, ".//DI/UFDesemb"),
        "dDesemb": parse_date(safe_text(root, ".//DI/dDesemb")),
        "tpViaTransp": lookup_text(
            root, ".//DI/tpViaTransp", TP_VIA_TRANSP_LOOKUP, vba_default=MISSING
        ),
        "vAFRMM": safe_float_or_missing(root, ".//DI/vAFRMM"),
        "tpIntermedio": lookup_text(
            root, ".//DI/tpIntermedio", TP_INTERMEDIO_LOOKUP, vba_default=MISSING
        ),
        "DI_CNPJ": format_cnpj(safe_text(root, ".//DI/CNPJ")),
        "cExportador": safe_text(root, ".//DI/cExportador"),
        "nAdicao": safe_text(root, ".//adi/nAdicao"),
        "nSeqAdic": safe_text(root, ".//adi/nSeqAdic"),
        "cFabricante": safe_text(root, ".//adi/cFabricante"),
    }


def _extract_ibscbs(root: etree._Element) -> dict:
    """Reforma tributária IBS/CBS — por item + totalizadores.
    Tax reform IBS/CBS — per-item + totals.

    Geralmente ausente em NF-e v4.00 atuais; campos numéricos usam
    ValidarTag (MISSING quando ausente). CST/cClassTrib são textuais.
    Usually absent in current v4.00 NF-e; numeric fields use ValidarTag
    (MISSING when absent). CST/cClassTrib are textual codes.
    """
    return {
        "IBSCBS_CST": safe_text(root, ".//IBSCBS/CST"),
        "IBSCBS_cClassTrib": safe_text(root, ".//IBSCBS/cClassTrib"),
        "IBSCBS_vBC": safe_float_or_missing(root, ".//IBSCBS/gIBSCBS/vBC"),
        "IBSCBS_pIBSUF": safe_float_or_missing(root, ".//IBSCBS/gIBSCBS/gIBSUF/pIBSUF"),
        "IBSCBS_vDevTribUF": safe_float_or_missing(
            root, ".//IBSCBS/gIBSCBS/gIBSUF/gDevTrib/vDevTrib"
        ),
        "IBSCBS_vIBSUF": safe_float_or_missing(root, ".//IBSCBS/gIBSCBS/gIBSUF/vIBSUF"),
        "IBSCBS_pIBSMun": safe_float_or_missing(
            root, ".//IBSCBS/gIBSCBS/gIBSMun/pIBSMun"
        ),
        "IBSCBS_vDevTribMun": safe_float_or_missing(
            root, ".//IBSCBS/gIBSCBS/gIBSMun/gDevTrib/vDevTrib"
        ),
        "IBSCBS_vIBSMun": safe_float_or_missing(
            root, ".//IBSCBS/gIBSCBS/gIBSMun/vIBSMun"
        ),
        "IBSCBS_vIBS": safe_float_or_missing(root, ".//IBSCBS/gIBSCBS/vIBS"),
        "IBSCBS_pCBS": safe_float_or_missing(root, ".//IBSCBS/gIBSCBS/gCBS/pCBS"),
        "IBSCBS_vDevTribCBS": safe_float_or_missing(
            root, ".//IBSCBS/gIBSCBS/gCBS/gDevTrib/vDevTrib"
        ),
        "IBSCBS_vCBS": safe_float_or_missing(root, ".//IBSCBS/gIBSCBS/gCBS/vCBS"),
        "IBSCBSTot_vBCIBSCBS": safe_float_or_missing(root, ".//IBSCBSTot/vBCIBSCBS"),
        "IBSCBSTot_vDifUF": safe_float_or_missing(
            root, ".//IBSCBSTot/gIBS/gIBSUF/vDif"
        ),
        "IBSCBSTot_vDevTribUF": safe_float_or_missing(
            root, ".//IBSCBSTot/gIBS/gIBSUF/vDevTrib"
        ),
        "IBSCBSTot_vIBSUF": safe_float_or_missing(
            root, ".//IBSCBSTot/gIBS/gIBSUF/vIBSUF"
        ),
        "IBSCBSTot_vDifMun": safe_float_or_missing(
            root, ".//IBSCBSTot/gIBS/gIBSMun/vDif"
        ),
        "IBSCBSTot_vDevTribMun": safe_float_or_missing(
            root, ".//IBSCBSTot/gIBS/gIBSMun/vDevTrib"
        ),
        "IBSCBSTot_vIBSMun": safe_float_or_missing(
            root, ".//IBSCBSTot/gIBS/gIBSMun/vIBSMun"
        ),
        "IBSCBSTot_vIBS": safe_float_or_missing(root, ".//IBSCBSTot/gIBS/vIBS"),
        "IBSCBSTot_vCredPresIBS": safe_float_or_missing(
            root, ".//IBSCBSTot/gIBS/vCredPres"
        ),
        "IBSCBSTot_vCredPresCondSusIBS": safe_float_or_missing(
            root, ".//IBSCBSTot/gIBS/vCredPresCondSus"
        ),
        "IBSCBSTot_vDifCBS": safe_float_or_missing(root, ".//IBSCBSTot/gCBS/vDif"),
        "IBSCBSTot_vDevTribCBS": safe_float_or_missing(
            root, ".//IBSCBSTot/gCBS/vDevTrib"
        ),
        "IBSCBSTot_vCBS": safe_float_or_missing(root, ".//IBSCBSTot/gCBS/vCBS"),
        "IBSCBSTot_vCredPresCBS": safe_float_or_missing(
            root, ".//IBSCBSTot/gCBS/vCredPres"
        ),
        "IBSCBSTot_vCredPresCondSusCBS": safe_float_or_missing(
            root, ".//IBSCBSTot/gCBS/vCredPresCondSus"
        ),
    }


def _extract_doc_fields(root: etree._Element) -> dict:
    """Extrai campos document-level (compartilhados por todos os produtos).
    Extracts document-level fields (shared by all products).

    Composição de 4 dimensões independentes — cada helper responde por
    uma seção coesa da NF-e (identificação, totais, importação, IBS/CBS).
    """
    return {
        **_extract_identification(root),
        **_extract_totals(root),
        **_extract_di(root),
        **_extract_ibscbs(root),
    }


def _extract_product_fields(det: etree._Element) -> dict:
    """Extrai campos do nível do produto (`<det>`).
    Extracts product-level fields (`<det>`)."""
    return {
        "nItem": det.get("nItem", ""),
        "xProd": safe_text(det, "prod/xProd"),
        "cProd": safe_text(det, "prod/cProd"),
        "NCM": format_ncm(safe_text(det, "prod/NCM")),
        "CEST": format_cest(safe_text(det, "prod/CEST")),
        "CFOP": safe_text(det, "prod/CFOP"),
        "uCom": safe_text(det, "prod/uCom"),
        "qCom": safe_float(det, "prod/qCom"),
        "vProd": safe_float(det, "prod/vProd"),
        # NOTA: xProd preserva case original (VBA legado também não aplica UCase).
        # NOTE: xProd preserves original case (legacy VBA also does not apply UCase).
        # ICMS
        "CST_ICMS": cst_icms(det),
        "vBC_ICMS": safe_float(det, ".//imposto/ICMS//vBC"),
        "pICMS": safe_aliquota(det, ".//imposto/ICMS//pICMS"),
        "vICMS": safe_float(det, ".//imposto/ICMS//vICMS"),
        # IPI
        "cEnq": safe_text(det, "imposto/IPI/cEnq"),
        "CST_IPI": lookup_text(det, "imposto/IPI/IPITrib/CST", CST_IPI_LOOKUP),
        "vBC_IPI": safe_float(det, ".//imposto/IPI//vBC"),
        "pIPI": safe_aliquota(det, ".//imposto/IPI//pIPI"),
        "vIPI": safe_float(det, "imposto/IPI//vIPI"),
        # PIS
        "CST_PIS": lookup_text(det, ".//imposto/PIS//CST", CST_PIS_LOOKUP),
        "vBC_PIS": safe_float(det, ".//imposto/PIS//vBC"),
        "pPIS": safe_aliquota(det, ".//imposto/PIS//pPIS"),
        "vPIS": safe_float(det, ".//imposto/PIS//vPIS"),
        # COFINS
        "CST_COFINS": lookup_text(det, ".//imposto/COFINS//CST", CST_COFINS_LOOKUP),
        "vBC_COFINS": safe_float(det, ".//imposto/COFINS//vBC"),
        "pCOFINS": safe_aliquota(det, ".//imposto/COFINS//pCOFINS"),
        "vCOFINS": safe_float(det, ".//imposto/COFINS//vCOFINS"),
    }


def _empty_row() -> dict:
    """Linha com todas as 106 colunas vazias — usada para garantir contrato.
    Row with all 106 columns empty — ensures column contract."""
    return {col: "" for col in NFE_COLUMNS}


# ─────────────────────────────────────────────────────────────────────
# API pública
# Public API
# ─────────────────────────────────────────────────────────────────────


def parse_single_file(filepath: Path) -> tuple[list[dict], str | None]:
    """Faz parsing de um único arquivo XML de NFe.
    Parses a single NFe XML file.

    Args:
        filepath: caminho do arquivo .xml

    Returns:
        (rows, error_msg):
            rows: lista de dicts (1 por produto). Vazia se erro.
            error_msg: None em sucesso; string descritiva em falha.

    Esta função é o **ponto de paralelização** — ela é chamada por
    `multiprocessing.Pool.map()`. DEVE permanecer pura (sem state global,
    sem efeitos colaterais persistentes).
    """
    filepath = Path(filepath)

    root = load_xml(filepath, NFE_NS_BYTES)
    if root is None:
        return [], f"Falha ao carregar XML: {filepath.name}"

    # Validação Fail Fast — ver CLAUDE.md do projeto seção 2.1
    # Fail Fast validation — see project CLAUDE.md section 2.1
    if root.find(".//nNF") is None:
        return [], f"Tag crítica ausente (nNF): {filepath.name}"

    dets = root.findall(".//det")
    if not dets:
        return [], f"Nenhum produto (<det>) encontrado: {filepath.name}"

    doc_fields = _extract_doc_fields(root)
    rows = []
    for det in dets:
        row = _empty_row()
        row.update(doc_fields)
        row.update(_extract_product_fields(det))
        rows.append(row)

    return rows, None


def parse_folder(
    folder: Path,
    workers: int = 0,
) -> tuple[list[dict], dict]:
    """Faz parsing de todos os XMLs de NFe em uma pasta (recursivo).
    Parses all NFe XMLs in a folder (recursive).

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
