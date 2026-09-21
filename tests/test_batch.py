"""Testesdo módulo 'src.utils.batch'.
tests from 'src.utils.batch' module.

Cobre: parse_before_with - varredura, agregação, contagem de falhas,
ordem, limite de error_file, modo sequencial.
"""

from pathlib import Path

from src.utils.batch import parse_folder_with

# --------- parse_fn falsa ---------
def _fake_parse(filepath: Path) -> tuple[list[dict], str | None]:
    """Sucesso -> 1 linha com o nome do arquivo; nome começando com 'bad' -> erro.
    success -> 1 row with the filename; name starting with 'bad' -> error. """
    if filepath.name.startswith("bad"):
        return [], "motivo simulado"
    return[{"arquivo": filepath.name}], None


def _touch(folder: Path, *names: str) -> None:
    """Cria arquivos .xml vazios (o conteúdo não importa - a parse_fn é falsa).
    Creates empty .xml file (content is irrelevant - parse_fn is fake). """
    for n in names:
        (folder / n).write_text("")


# --------- Contrato Básico ---------
def test_pasta_vazia_retorna_stats_zerados(tmp_path: Path):
    rows, stats = parse_folder_with(tmp_path, _fake_parse)
    assert rows ==[]
    assert stats == {
        "files_total": 0, "files_processed": 0, "files_failed": 0, "error_files": [],
    }

def test_agrega_linhas_de_todos_os_arquivos(tmp_path: Path):
    _touch(tmp_path, "a.xml", "b.xml", "c.xml")
    rows, stats = parse_folder_with(tmp_path, _fake_parse)
    assert len(rows) == 3
    assert stats["files_total"] == 3
    assert stats["files_processed"] == 3
    assert stats["files_failed"] == 0


# --------- Falhas ---------
def test_falha_e_contada_e_nao_derruba_o_lote(tmp_path: Path):
    _touch(tmp_path, "ok1.xml", "bad.xml", "ok2.xml")
    rows, stats = parse_folder_with(tmp_path, _fake_parse)
    assert len(rows) == 2
    assert stats["files_processed"] == 2
    assert stats["files_failed"] == 1
    assert stats["error_files"] == ["bad.xml: motivo simulado"]

def test_error_files_limitado_a_50_mas_contador_exato(tmp_path: Path):
    """Lote com 60 falhas: files_failed conta todas, error_files guarda só 50
    (Protege o JSON de saída de explodir num ote de 10k arquivos ruins). """
    _touch(tmp_path, *[f"bad{i:02d}.xml" for i in range(60)])
    _, stats = parse_folder_with(tmp_path, _fake_parse, workers=1)
    assert stats["files_failed"] == 60
    assert len(stats["error_files"]) == 50


# --------- Ordem e Varredura ---------
def test_ordem_das_linhas_segue_ordem_dos_arquivos(tmp_path: Path):
    """rglob ordenado + zip(results) -> linhas na ordem alfabética dos arquivos. """
    _touch(tmp_path, "c.xml", "a.xml", "b.xml")
    rows, _ = parse_folder_with(tmp_path, _fake_parse)
    assert [r["arquivo"] for r in rows] == ["a.xml", "b.xml", "c.xml"]

def test_varredura_e_recursiva(tmp_path: Path):
    sub = tmp_path / "sub"/ "deeper"
    sub.mkdir(parents=True)
    _touch(tmp_path, "raiz.xml")
    _touch(sub, "fundo.xml")
    rows, stats = parse_folder_with(tmp_path, _fake_parse)
    assert stats["files_total"] == 2
    assert {r["arquivo"] for r in rows} == {"raiz.xml", "fundo.xml"}

def test_falha_gera_warning_no_log(tmp_path: Path, caplog):
    _touch(tmp_path, "bad.xml")
    with caplog.at_level("WARNING", logger="src.utils.batch"):
        parse_folder_with(tmp_path, _fake_parse)
    assert "bad.xml: motivo simulado" in caplog.text
