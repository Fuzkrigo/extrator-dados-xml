"""Parser de XMLs CT-e (Conhecimento de Transporte Eletrônico) — v4.00.
CT-e XML parser (Electronic Bill of Lading) — v4.00.

Stub inicial (fase RED do TDD). Implementação virá na E2.
Initial stub (TDD RED phase). Implementation will come in E2.
"""
from pathlib import Path


def parse_single_file(path: Path) -> tuple[list[dict], str | None]:
    """Parse a single CT-e XML file. RED stub — not implemented yet."""
    raise NotImplementedError("cte_parser.parse_single_file — E2")


def parse_folder(folder: Path) -> tuple[list[dict], list[str]]:
    """Parse all CT-e XMLs in a folder. RED stub — not implemented yet."""
    raise NotImplementedError("cte_parser.parse_folder — E2")
