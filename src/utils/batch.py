"""Orquestração de lote - varre pastas, paraleliza e agrega resultados.
Batch orchestration - scan folders, parallelize, aggregate results.

Independente do tipo de documento: recebe a função de parsing de um arquivo
e cuida do resto (rglob, thershold sequencial/paralelo, stats).
Document-type agnostic: recives the single-file parse function and handles
the rest (rglob, sequential/parallel threshold, stats).
"""

from __future__ import annotations

import logging
import multiprocessing
from collections.abc import Callable
from multiprocessing.pool import Pool
from pathlib import Path

log = logging.getLogger(__name__)

# Threshold abaixo do qual processamos sequencialmente (overhead de spawn não compensa).
# Threshold below which we run sequentialy (process spawn overhead not worth it).
PARALLEL_THRESHOLD = 50

# Limite de nomes em error_files - o stats vira JSON no stodout lido pelo VBA.
# Cap on names in error_files - stats becomes a JSON on stadout read by VBA.
MAX_ERROR_FILES = 50

ParseFn = Callable[[Path], tuple[list[dict], str | None]]


def parse_folder_with(
    folder: Path,
    parse_fn: ParseFn,
    workers: int = 0,
) -> tuple[list[dict], dict]:
    """Aplica 'parse_fn' a todos os XMLs de 'folder' (recursivo) e agrega.
    Applies 'parse_fn' to every XML under 'folder' (recursive) and aggregates.

    Args:
        folder: pasta raiz a varrer (subpastas incluidas via rglob)
        parse_fn: função (Path) -> (rows, error_msg): deve ser função de módulo
                (pickeble) porque 'Pool.map' a envia a aoutros processos
        workers: 0 = auto (cpu_count -1), 1 = sequencial, >1 = paralelo

    Returns:
        (rows, stats):
            rows: lista de todos os dicts agregados, na ordem dos arquivos
            stats: {'files_total', 'files_processed', 'files_failed',
                    'error_files' (lista "nome.xml: motivo", máx. 50)}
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

    if workers == 0:
        workers = max(1, multiprocessing.cpu_count() - 1)

    sequential = workers == 1 or len(xml_files) < PARALLEL_THRESHOLD

    if sequential:
        results = [parse_fn(f) for f in xml_files]
    else:
        with Pool(processes=workers) as pool:
            results = pool.map(parse_fn, xml_files)

    all_rows: list[dict] = []
    for filepath, (rows, error) in zip(xml_files, results):
        if error is not None:
            stats["files_failed"] += 1
            if len(stats["error_files"]) < MAX_ERROR_FILES:
                stats["error_files"].append(f"{filepath.name}: {error}")
                log.warning("%s: %s", filepath.name, error)
        else:
            stats["files_processed"] += 1
            all_rows.extend(rows)

    return all_rows, stats
