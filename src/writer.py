"""Escrita de relatório `.xlsx` formatado via openpyxl.
Formatted `.xlsx` report writing via openpyxl.

Layout:
- Linha 1: banner reservado para título/identificação (preenchido futuramente)
- Linha 2: headers das colunas (negrito, fundo escuro, fonte branca)
- Linha 3..: dados (uma linha por produto)
- AutoFilter ativo, freeze panes em A3, autofit aproximado de largura
- Coluna RATEIO: cor de fundo verde (SIM) ou vermelha (NÃO) — herdado do VBA
"""

from __future__ import annotations

import logging
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from src.config.common import MISSING
from src.config.cte import CTE_LABELS
from src.config.nfe import NFE_LABELS

log = logging.getLogger(__name__)

#Labels PT-BR do header, por tipo de documento. Fallback vazio faz o writer
#cair na chave técnica em vez de quebrar - falha visivel, não silenciosa.
#PT-BR header labels, per document type. Empty fallback makes the writer fall
#back to the technical key instead of breaking - visible failure, not silent.
LABELS_BY_DOC_TYPE = {
    "nfe": NFE_LABELS,
    "cte": CTE_LABELS
}

# Cores RATEIO — preservam comportamento do VBA legado.
# RATEIO colors — preserve legacy VBA behavior.
RATEIO_COLOR_SIM = "DDEEA5"  # RGB(221, 238, 165) — verde claro / light green
RATEIO_COLOR_NAO = "FF3B3B"  # RGB(255,  59,  59) — vermelho / red

# Cores de header — alinhadas com paleta do projeto (verde escuro Fertipar).
# Header colors — aligned with project palette (Fertipar dark green).
HEADER_BG = "284734"  # Verde escuro
HEADER_FONT = "FFFFFF"  # Branco
BANNER_COLOR = "D8E4DF"  # Verde Claro

LOGO_PATH = Path(
    r"S:\CONTROL\FISCAL_REPORTS\15_LOGOS_GRUPO_FERTIPAR\GRUPO_FERTIPAR_FUNDO_CLARO.png"
)

# Limite de caracteres para autofit — evita colunas absurdamente largas.
# Char limit for autofit — prevents absurdly wide columns.
MAX_COL_WIDTH = 60

# Colunas que devem ser formatadas como data (DD/MM/AAAA) no Excel.
# Columns to be formatted as date (DD/MM/YYYY) in Excel.
DATE_COLUMNS = {"dhEmi", "dhRecbto", "dDI", "dDesemb"}

# Colunas que devem ser formatadas como moeda contábil BR no Excel.
# Columns to be formatted as Brazilian accounting currency in Excel.
MONETARY_COLUMNS = {
    "vBCTot",
    "vICMSTot",
    "vProdTot",
    "vFrete",
    "vSeg",
    "vDesc",
    "vII",
    "vIPITot",
    "vPISTot",
    "vCOFINSTot",
    "vNF",
    "vProd",
    "vBC_ICMS",
    "vICMS",
    "vBC_IPI",
    "vIPI",
    "vBC_PIS",
    "vPIS",
    "vBC_COFINS",
    "vCOFINS",
    "vICMSDeson",
    "vICMSDeson_det",
    "vFCP",
    "IBSCBSTot_vBCIBSCBS",
    "IBSCBSTot_vDifUF",
    "IBSCBSTot_vDevTribUF",
    "IBSCBSTot_vIBSUF",
    "IBSCBSTot_vDifMun",
    "IBSCBSTot_vDevTribMun",
    "IBSCBSTot_vIBSMun",
    "IBSCBSTot_vIBS",
    "IBSCBSTot_vCredPresIBS",
    "IBSCBSTot_vCredPresCondSusIBS",
    "IBSCBSTot_vDifCBS",
    "IBSCBSTot_vDevTribCBS",
    "IBSCBSTot_vCBS",
    "IBSCBSTot_vCredPresCBS",
    "IBSCBSTot_vCredPresCondSusCBS",
    "vTPrest",
    "vBC",
    "vBCUFFim",
    "vFCPUFFim",
}

# Colunas que devem ser formatadas como porcentagem no Excel.
# Columns to be formatted as percentage in Excel.
PERCENT_COLUMNS = {
    "pICMS",
    "pIPI",
    "pPIS",
    "pCOFINS",
    "IBSCBS_pCBS",
    "IBSCBS_pIBSUF",
    "IBSCBS_pIBSMun",
    "pFCPUFFim",
}

# Strings de formato Excel.
# Excel format strings.
DATE_FORMAT = "DD/MM/YYYY"
# Formato contábil brasileiro: "R$ 1.234,56" com alinhamento de centavos
# e parênteses para negativos. Equivale ao "Contábil" do Excel.
# Brazilian accounting format: "R$ 1,234.56" with aligned cents and
# parentheses for negatives. Equivalent to Excel's "Accounting".
ACCOUNTING_FORMAT = r'_-"R$" * #,##0.00_-;-"R$" * #,##0.00_-;_-"R$" * "-"??_-;_-@_-'

# Strings de formato percentual.
# Percentage format strings.
PERCENT_FORMAT = '0.0000"%"'


def write_xlsx(
    rows: list[dict],
    output_path: Path,
    columns: list[str],
    doc_type: str = "nfe",
) -> int:
    """Escreve `rows` em `output_path` como `.xlsx` formatado.
    Writes `rows` to `output_path` as formatted `.xlsx`.

    Args:
        rows: lista de dicts, uma linha cada (chaves devem cobrir `columns`)
        output_path: caminho do arquivo de saída
        columns: lista ordenada de nomes de coluna a escrever
        doc_type: seleciona os labels PT-BR do header ("nfe" | "cte") e ativa
                  a coloração condicional da coluna RATEIO (só "nfe")

    Returns:
        Número de linhas de dados escritas (excluindo headers).
    """
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = doc_type.upper()

    labels = LABELS_BY_DOC_TYPE.get(doc_type, {})

    _write_banner(ws, columns)
    _write_headers(ws, columns, labels)
    _write_data(ws, rows, columns)

    if doc_type == "nfe" and "RATEIO" in columns:
        _apply_rateio_coloring(ws, rows, columns)

    _apply_layout(ws, columns, rows, labels)



    wb.save(output_path)
    log.info("Arquivo gerado: %s (%d linhas)", output_path, len(rows))
    return len(rows)


# ─────────────────────────────────────────────────────────────────────
# Helpers internos / Internal helpers
# ─────────────────────────────────────────────────────────────────────


def _write_banner(ws, columns: list[str]) -> None:
    """Pinta a linha 1 (banner) e embute a logo em A1 quando disponível.
    Paints row 1 (banner) and embeds the logo at A1 when available.

    Banner = faixa colorida acima do header; logo entra sobreposta em A1.
    Banner = colored strip above the header; logo is overlaid at A1.
    """
    banner_fill = PatternFill(
        start_color=BANNER_COLOR, end_color=BANNER_COLOR, fill_type="solid"
    )
    ws.row_dimensions[1].height = 115

    for col_idx in range(1, len(columns) + 1):
        ws.cell(row=1, column=col_idx).fill = banner_fill

    if LOGO_PATH.exists():
        from openpyxl.drawing.image import Image

        img = Image(str(LOGO_PATH))
        img.width = 173
        img.height = 151
        ws.add_image(img, "A1")
    else:
        log.warning("Logo não encontrada em %s — relatório gerado sem logo", LOGO_PATH)


def _write_headers(ws, columns: list[str], labels: dict[str, str]) -> None:
    """Escreve os headers na linha 2 (labels PT-BR pareados com o VBA legado).
    Writes headers on row 2 (PT-BR labels paired with legacy VBA output).

    `labels` traduz chaves técnicas (ex: 'nNF' → 'Número da NF'); chave sem
    tradução cai no próprio nome técnico.
    `labels` translates technical keys; untranslated keys fall back to the key.
    """
    header_font = Font(name="Calibri", size=14, bold=True, color=HEADER_FONT)
    header_fill = PatternFill(
        start_color=HEADER_BG, end_color=HEADER_BG, fill_type="solid"
    )
    center = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[2].height = 35

    for col_idx, col_name in enumerate(columns, start=1):
        label = labels.get(col_name, col_name)
        cell = ws.cell(row=2, column=col_idx, value=label)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center


def _write_data(ws, rows: list[dict], columns: list[str]) -> None:
    """Escreve linhas de dados a partir da linha 3.
    Writes data rows starting at row 3."""
    center = Alignment(horizontal="center", vertical="center")

    data_font = Font(name="Calibri", size=10)

    # Pré-computa qual formato cada coluna recebe (evita lookup por célula).
    # Pre-compute format per column (avoids per-cell lookup).
    formats_per_col = [
        DATE_FORMAT
        if col in DATE_COLUMNS
        else ACCOUNTING_FORMAT
        if col in MONETARY_COLUMNS
        else PERCENT_FORMAT
        if col in PERCENT_COLUMNS
        else None
        for col in columns
    ]

    for row_offset, row_dict in enumerate(rows, start=3):
        for col_idx, col_name in enumerate(columns, start=1):
            value = row_dict.get(col_name, "")
            cell = ws.cell(row=row_offset, column=col_idx, value=value)
            cell.alignment = center
            cell.font = data_font
            fmt = formats_per_col[col_idx - 1]
            if fmt is not None:
                cell.number_format = fmt


def _apply_rateio_coloring(ws, rows: list[dict], columns: list[str]) -> None:
    """Aplica cor de fundo verde/vermelho na coluna RATEIO conforme valor.
    Applies green/red background to RATEIO column based on value."""
    rateio_col_idx = columns.index("RATEIO") + 1
    fill_sim = PatternFill(
        start_color=RATEIO_COLOR_SIM, end_color=RATEIO_COLOR_SIM, fill_type="solid"
    )
    fill_nao = PatternFill(
        start_color=RATEIO_COLOR_NAO, end_color=RATEIO_COLOR_NAO, fill_type="solid"
    )

    for row_offset, row_dict in enumerate(rows, start=3):
        cell = ws.cell(row=row_offset, column=rateio_col_idx)
        if row_dict.get("RATEIO") == "SIM":
            cell.fill = fill_sim
        else:
            cell.fill = fill_nao


def _apply_layout(ws, columns: list[str], rows: list[dict], labels: dict[str, str]) -> None:
    """Aplica AutoFilter, freeze panes, altura de linhas e largura aproximada.
    Applies AutoFilter, freeze panes, row height and approximate column width."""
    num_rows = len(rows)
    last_col_letter = get_column_letter(len(columns))
    last_row = max(2, num_rows + 2)

    ws.auto_filter.ref = f"A2:{last_col_letter}{last_row}"
    ws.freeze_panes = "A3"

    for row_idx in range(3, last_row + 1):
        ws.row_dimensions[row_idx].height = 20

    # Larguras constantes — não precisam varrer dados.
    # Constant widths — no data scan needed.
    DATE_WIDTH = 35  # "DD/MM/YYYY" (35) + margem
    PERCENT_WIDTH = 35  # "100.00%"  (35) + margem

    def _money_len(v):
        """Comprimento de v formatado como contábil BR, sem alocar string.
        Length of v as BR accounting, no string allocation."""
        if not isinstance(v, (int, float)):
            return len(str(v))
        abs_int = abs(int(v))
        digits = len(str(abs_int))
        seps = (digits - 1) // 3
        sign = 1 if v < 0 else 0
        return 5 + sign + digits + seps + 3  # "R$ " + sinal + dígitos + seps + ",XX"

    for col_idx, col_name in enumerate(columns, start=1):
        # Caminhos rápidos — largura fixa, sem varrer células.
        # Fast paths — fixed width, no cell scan.
        if col_name in DATE_COLUMNS:
            width = DATE_WIDTH
        elif col_name in PERCENT_COLUMNS:
            width = PERCENT_WIDTH
        else:
            # Caminho geral: maior entre label PT-BR e dados.
            # General path: max between PT-BR label and data.
            max_len = len(labels.get(col_name, col_name))
            is_money = col_name in MONETARY_COLUMNS
            for row_dict in rows:  # ← itera dict diretamente
                v = row_dict.get(col_name)
                if v is None or v == "" or v == MISSING:
                    continue
                length = _money_len(v) if is_money else len(str(v))
                if length > max_len:
                    max_len = length
            width = min(max_len + 10, MAX_COL_WIDTH)
        ws.column_dimensions[get_column_letter(col_idx)].width = width
