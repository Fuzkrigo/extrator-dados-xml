"""Testes do módulo `src.writer`.
Tests for `src.writer` module.

Cobre: write_xlsx (criação, headers, contagem, RATEIO coloring).
"""
from src.config.cte import CTE_COLUMNS, CTE_LABELS
from src.config.nfe import NFE_COLUMNS, NFE_LABELS
from pathlib import Path

from openpyxl import load_workbook

from src.config.nfe import NFE_COLUMNS, NFE_LABELS
from src.writer import ACCOUNTING_FORMAT, PERCENT_FORMAT, write_xlsx


# ───────── Helpers ─────────

def _make_row(nNF: str, rateio: str = "NÃO", **overrides) -> dict:
    """Cria uma linha sintética com todas as 106 colunas preenchidas.
    Creates a synthetic row with all 106 columns filled."""
    row = {col: "" for col in NFE_COLUMNS}
    row["nNF"] = nNF
    row["RATEIO"] = rateio
    row.update(overrides)
    return row


def _make_cte_row(nCT: str, **overrides) -> dict:
    """Cria uma linha sintetica com todas as 32 colunas do CT-e.
    Creates a synthetic row with all 32 CT-e columns.
    """
    row = {col: "" for col in CTE_COLUMNS}
    row["nCT"] = nCT
    row.update(overrides)
    return row


# ───────── Criação e estrutura ─────────

def test_write_xlsx_arquivo_criado(tmp_path: Path):
    output = tmp_path / "test.xlsx"
    rows = [_make_row("1"), _make_row("2")]
    write_xlsx(rows, output, NFE_COLUMNS, doc_type="nfe")
    assert output.exists()
    assert output.stat().st_size > 0


def test_write_xlsx_retorna_numero_de_linhas_escritas(tmp_path: Path):
    output = tmp_path / "test.xlsx"
    rows = [_make_row("1"), _make_row("2"), _make_row("3")]
    n = write_xlsx(rows, output, NFE_COLUMNS, doc_type="nfe")
    assert n == 3


def test_write_xlsx_lista_vazia(tmp_path: Path):
    """Lista vazia gera arquivo só com headers, n=0."""
    output = tmp_path / "empty.xlsx"
    n = write_xlsx([], output, NFE_COLUMNS, doc_type="nfe")
    assert n == 0
    assert output.exists()


# ───────── Headers e dados ─────────

def test_write_xlsx_headers_em_pt_br(tmp_path: Path):
    """Headers escritos devem ser os labels PT-BR (paridade VBA), não os técnicos."""
    output = tmp_path / "test.xlsx"
    write_xlsx([_make_row("1")], output, NFE_COLUMNS, doc_type="nfe")
    wb = load_workbook(output)
    ws = wb.active
    # Headers ficam na linha 2 (linha 1 reservada para banner/título)
    # Headers go on row 2 (row 1 reserved for banner/title)
    headers = [ws.cell(row=2, column=i + 1).value for i in range(len(NFE_COLUMNS))]
    expected = [NFE_LABELS[col] for col in NFE_COLUMNS]
    assert headers == expected
    # Sanity: alguns labels críticos devem estar lá
    # Sanity: a few critical labels must be present
    assert "Número da NF" in headers
    assert "Chave de Acesso" in headers
    assert "Rateio de Navio?" in headers


def test_write_xlsx_dados_a_partir_da_linha_3(tmp_path: Path):
    output = tmp_path / "test.xlsx"
    rows = [_make_row("100"), _make_row("200")]
    write_xlsx(rows, output, NFE_COLUMNS, doc_type="nfe")
    wb = load_workbook(output)
    ws = wb.active
    # Coluna 1 = nNF
    # Column 1 = nNF
    assert ws.cell(row=3, column=1).value == "100"
    assert ws.cell(row=4, column=1).value == "200"


# ───────── RATEIO coloring ─────────

def test_write_xlsx_rateio_sim_recebe_cor_verde(tmp_path: Path):
    """Linha com RATEIO=SIM → célula com fundo verde claro RGB(221,238,165)."""
    output = tmp_path / "test.xlsx"
    write_xlsx([_make_row("1", rateio="SIM")], output, NFE_COLUMNS, doc_type="nfe")
    wb = load_workbook(output)
    ws = wb.active
    rateio_col_idx = NFE_COLUMNS.index("RATEIO") + 1
    cell = ws.cell(row=3, column=rateio_col_idx)
    fill = cell.fill
    # openpyxl prefixa com 'FF' (alpha) ao ler de volta — RGB hex é DDEEA5
    # openpyxl prefixes with 'FF' (alpha) on read back — RGB hex is DDEEA5
    assert fill.fgColor.rgb is not None
    assert fill.fgColor.rgb.upper().endswith("DDEEA5")


def test_write_xlsx_rateio_nao_recebe_cor_vermelha(tmp_path: Path):
    """Linha com RATEIO=NÃO → célula com fundo vermelho RGB(255,59,59)."""
    output = tmp_path / "test.xlsx"
    write_xlsx([_make_row("1", rateio="NÃO")], output, NFE_COLUMNS, doc_type="nfe")
    wb = load_workbook(output)
    ws = wb.active
    rateio_col_idx = NFE_COLUMNS.index("RATEIO") + 1
    cell = ws.cell(row=3, column=rateio_col_idx)
    fill = cell.fill
    assert fill.fgColor.rgb is not None
    assert fill.fgColor.rgb.upper().endswith("FF3B3B")


# ───────── Formatação geral ─────────

def test_write_xlsx_freeze_panes_em_a3(tmp_path: Path):
    """Painel congelado em A3 (header fica visível ao rolar)."""
    output = tmp_path / "test.xlsx"
    write_xlsx([_make_row("1")], output, NFE_COLUMNS, doc_type="nfe")
    wb = load_workbook(output)
    ws = wb.active
    assert ws.freeze_panes == "A3"


def test_write_xlsx_autofilter_ativo(tmp_path: Path):
    output = tmp_path / "test.xlsx"
    write_xlsx([_make_row("1"), _make_row("2")], output, NFE_COLUMNS, doc_type="nfe")
    wb = load_workbook(output)
    ws = wb.active
    assert ws.auto_filter.ref is not None


#--------- CT-e Labels e Formatação ---------
def test_write_xlsx_cte_headers_usam_cte_labels(tmp_path: Path):
    output = tmp_path / "cte_test.xlsx"
    write_xlsx([_make_cte_row("1")], output, CTE_COLUMNS, doc_type="cte")
    wb = load_workbook(output)
    ws = wb.active

    headers = [ws.cell(row=2, column=i + 1).value for i in range(len(CTE_COLUMNS))]
    expected = [CTE_LABELS[col] for col in CTE_COLUMNS]
    assert headers == expected
    assert "Número do CT-e" in headers
    assert "Chave da NF-e Referenciada" in headers


def test_write_xlsx_cte_colunas_monetarias_formatadas(tmp_path: Path):
    """Valores monetários do CT-e recebem formato contábil BR. """
    output = tmp_path / "cte.xlsx"
    row = _make_cte_row(
        "1", vTPrest = 1500.0, vBC=1500.0, vICMS=180.0, vBCUFFim=2500.0, vFCPUFFim=50.0
    )
    write_xlsx([row], output, CTE_COLUMNS, doc_type="cte")
    wb = load_workbook(output)
    ws = wb.active

    for col in ("vTPrest", "vBC", "vICMS", "vBCUFFim", "vFCPUFFim"):
        idx = CTE_COLUMNS.index(col) + 1
        assert ws.cell(row=3, column=idx).number_format == ACCOUNTING_FORMAT, col


def test_write_xlsx_cte_colunas_percentuais_formatadas(tmp_path: Path):
    """Aliquotas do CT-e recebem o formato com sufixo '%' lietral. """
    output = tmp_path / "cte.xlsx"
    row = _make_cte_row("1", pICMS=12.0, pFCPUFFim=2.0)
    write_xlsx([row], output, CTE_COLUMNS, doc_type="cte")
    wb = load_workbook(output)
    ws = wb.active

    for col in ("pICMS", "pFCPUFFim"):
        idx = CTE_COLUMNS.index(col) + 1
        assert ws.cell(row=3, column=idx).number_format == PERCENT_FORMAT, col
