"""Entry point CLI do extrator de XMLs.
CLI entry point of the XML extractor.

Uso:
    extrator-xmls.exe --doc-type nfe \\
                      --input-folder "C:\\caminho\\xmls" \\
                      --output-file "C:\\saida\\relatorio.xlsx" \\
                      [--workers N]

Saída:
    - Linha JSON única no stdout com status, contagens e tempo decorrido.
    - Logs detalhados em arquivo (path condicional dev/prod).
    - Exit code 0 (sucesso, mesmo com files_failed > 0) ou 1 (falha total).
"""
from __future__ import annotations

import argparse
import json
import logging
import multiprocessing
import os
import sys
import time
from pathlib import Path

from src.config.nfe import NFE_COLUMNS
from src.config.cte import CTE_COLUMNS
from src.parsers.nfe_parser import parse_folder as parse_nfe_folder
from src.parsers.cte_parser import parse_folder as parse_cte_folder
from src.writer import write_xlsx

# ─────────────────────────────────────────────────────────────────────
# Logging — path condicional dev/prod (skill pipeline-corporativo)
# Logging — conditional dev/prod path (pipeline-corporativo skill)
# ─────────────────────────────────────────────────────────────────────
PROJECT_NAME = "extrator-xmls"
DEV_USER = "bruno.krieger"
LOG_ROOT_NETWORK = (
    r"S:\CONTROL\FISCAL_REPORTS\10_INTELIGENCIA DE DADOS\1 - Desenvolvimento"
    r"\0 - Claude\2 - Logs"
)


def _setup_logging() -> str:
    """Configura logging com path dev local ou prod em rede.
    Configures logging with dev (local) or prod (network) path.

    Returns:
        Caminho do arquivo de log usado.
    """
    current_user = os.getenv("USERNAME", "desconhecido")
    venv_present = Path(".venv").exists()

    if current_user == DEV_USER and venv_present:
        log_path = f"{PROJECT_NAME}.log"  # dev local
    else:
        log_dir = Path(LOG_ROOT_NETWORK) / PROJECT_NAME / current_user
        try:
            log_dir.mkdir(parents=True, exist_ok=True)
            log_path = str(log_dir / f"{PROJECT_NAME}.log")
        except OSError:
            # Falha de rede / permissão → fallback local na pasta do .exe
            # Network/permission failure → fallback to local folder
            log_path = f"{PROJECT_NAME}.log"

    logging.basicConfig(
        filename=log_path,
        level=logging.INFO,
        format="%(asctime)s - %(levelname)s - %(name)s - %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
        encoding="utf-8",
        force=True,
    )
    return log_path


# ─────────────────────────────────────────────────────────────────────
# Dispatch — preparado para futuros tipos de documento
# Dispatch — ready for future document types
# ─────────────────────────────────────────────────────────────────────
PARSERS = {
    "nfe": (parse_nfe_folder, NFE_COLUMNS),
    "cte": (parse_cte_folder, CTE_COLUMNS),
    # Futuros / Future:
    # "cte_comp": (parse_cte_comp_folder, CTE_COMP_COLUMNS),
    # "di": (parse_di_folder, DI_COLUMNS),
    # "reinf_pf": (parse_reinf_pf_folder, REINF_PF_COLUMNS),
    # "reinf_pj": (parse_reinf_pj_folder, REINF_PJ_COLUMNS),
}


# ─────────────────────────────────────────────────────────────────────
# Saída JSON — protocolo VBA ↔ Python
# JSON output — VBA ↔ Python protocol
# ─────────────────────────────────────────────────────────────────────

# Global setado em `main()` antes dos primeiros emits.
# Global set in `main()` before first emits.
_RESULT_FILE: Path | None = None


def _emit_json(payload: dict) -> None:
    """Emite JSON com o resultado em duas vias:
    1. Stdout (build `--console` / desenvolvimento)
    2. Arquivo apontado por `--result-file` (build `--windowed`, onde stdout some)

    Emits result JSON via two channels:
    1. Stdout (--console / dev builds)
    2. File pointed to by `--result-file` (--windowed builds, where stdout is null)
    """
    text = json.dumps(payload, ensure_ascii=False)
    try:
        print(text)
    except (OSError, ValueError) as exc:
        # Stdout indisponível (build --windowed) — arquivo cobre; registra p/ diagnóstico.
        # Stdout unavailable (--windowed build) — file covers; log for diagnostics.
        logging.debug("Falha ao escrever no stdout: %s", exc)
    if _RESULT_FILE is not None:
        try:
            _RESULT_FILE.parent.mkdir(parents=True, exist_ok=True)
            _RESULT_FILE.write_text(text, encoding="utf-8")
        except OSError as exc:
            logging.error("Falha ao gravar result-file %s: %s", _RESULT_FILE, exc)


def _emit_error(code: str, message: str) -> int:
    """Emite JSON de erro fatal e retorna exit code 1.
    Emits fatal error JSON and returns exit code 1."""
    logging.error("%s: %s", code, message)
    _emit_json({"status": "error", "code": code, "message": message})
    return 1


# ─────────────────────────────────────────────────────────────────────
# CLI / argparse
# ─────────────────────────────────────────────────────────────────────

def _build_parser() -> argparse.ArgumentParser:
    """Monta o parser argparse com os argumentos da CLI.
    Builds the argparse parser with the CLI arguments."""
    parser = argparse.ArgumentParser(
        prog="extrator-xmls",
        description="Extrator de dados de XMLs fiscais brasileiros para .xlsx",
    )
    parser.add_argument(
        "--doc-type",
        required=True,
        choices=sorted(PARSERS.keys()),
        help="Tipo de documento a processar (nfe, cte)",
    )
    parser.add_argument(
        "--input-folder",
        required=True,
        type=Path,
        help="Pasta contendo XMLs (escaneada recursivamente)",
    )
    parser.add_argument(
        "--output-file",
        required=True,
        type=Path,
        help="Caminho do .xlsx de saída",
    )
    parser.add_argument(
        "--workers",
        type=int,
        default=0,
        help="Workers paralelos. 0 = auto (cpu_count - 1); 1 = sequencial.",
    )
    parser.add_argument(
        "--result-file",
        type=Path,
        default=None,
        help="Caminho onde gravar JSON com resultado (necessário em build --windowed onde stdout vai a /dev/null). Se omitido, JSON sai apenas no stdout.",
    )
    return parser


# ─────────────────────────────────────────────────────────────────────
# Main
# ─────────────────────────────────────────────────────────────────────

def main(argv: list[str] | None = None) -> int:
    """Orquestra a execução: parse de args, extração, escrita e emissão do JSON.
    Orchestrates the run: arg parsing, extraction, writing and JSON emission.

    Args:
        argv: lista de argumentos CLI; `None` usa `sys.argv`.

    Returns:
        Exit code: 0 em sucesso (mesmo com `files_failed` > 0); 1 em falha fatal.
    """
    global _RESULT_FILE
    log_path = _setup_logging()
    logging.info("=== Início da execução ===")

    args = _build_parser().parse_args(argv)
    _RESULT_FILE = args.result_file
    logging.info(
        "doc-type=%s input=%s output=%s workers=%s",
        args.doc_type, args.input_folder, args.output_file, args.workers,
    )

    # Validação da pasta de entrada / Input folder validation
    if not args.input_folder.exists():
        return _emit_error("INPUT_FOLDER_NOT_FOUND",
                           f"Pasta não encontrada: {args.input_folder}")
    if not args.input_folder.is_dir():
        return _emit_error("INPUT_NOT_FOLDER",
                           f"Path não é diretório: {args.input_folder}")

    parse_fn, columns = PARSERS[args.doc_type]

    # Parsing
    t0 = time.perf_counter()
    rows, stats = parse_fn(args.input_folder, workers=args.workers)
    elapsed_parse = time.perf_counter() - t0

    if stats["files_total"] == 0:
        return _emit_error("NO_FILES",
                           f"Nenhum .xml encontrado em {args.input_folder}")

    # Escrita / Writing
    try:
        t0 = time.perf_counter()
        rows_written = write_xlsx(rows, args.output_file, columns, doc_type=args.doc_type)
        elapsed_write = time.perf_counter() - t0
    except PermissionError as exc:
        return _emit_error("OUTPUT_PERMISSION",
                           f"Sem permissão para escrever {args.output_file}: {exc}")
    except OSError as exc:
        return _emit_error("OUTPUT_IO_ERROR",
                           f"Erro de IO ao escrever {args.output_file}: {exc}")

    elapsed_total = elapsed_parse + elapsed_write
    logging.info(
        "Concluído: %d arquivos processados, %d falhas, %d linhas em %.2fs",
        stats["files_processed"], stats["files_failed"], rows_written, elapsed_total,
    )

    _emit_json({
        "status": "ok",
        "doc_type": args.doc_type,
        "files_total": stats["files_total"],
        "files_processed": stats["files_processed"],
        "files_failed": stats["files_failed"],
        "error_files": stats["error_files"],
        "rows_written": rows_written,
        "elapsed_seconds": round(elapsed_total, 2),
        "output": str(args.output_file),
        "log": log_path,
    })
    return 0


if __name__ == "__main__":
    # CRÍTICO no Windows: sem isso, cada worker do multiprocessing re-executa
    # o .exe inteiro como programa principal → fork bomb infinita.
    # CRITICAL on Windows: without this, every multiprocessing worker re-runs
    # the entire .exe as main program → infinite fork bomb.
    multiprocessing.freeze_support()
    sys.exit(main())
