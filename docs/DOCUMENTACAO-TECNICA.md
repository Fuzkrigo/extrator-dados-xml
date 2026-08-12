# Documentação Técnica — Extrator de XMLs Fiscais

**Projeto:** Extrator de XMLs Fiscais (`extrator-xmls`)
**Audiência:** mantenedor único (Bruno Krieger) e qualquer sucessor técnico.

> Documento vivo. Descreve decisões técnicas, API pública, configuração e segurança. Os diagramas de arquitetura completos estão em `ARCHITECTURE.md` — aqui explicamos as decisões; lá se explica a estrutura. O passo a passo de uso (operador e integração VBA) está em `MANUAL.md`.

---

## 1. Stack e Decisões Técnicas

| Escolha | Papel | Motivo (resumo) |
| --- | --- | --- |
| Python 3.10+ | Núcleo de processamento | Performance, ecossistema de parsing, type hints. |
| `lxml` (libxml2) | Parsing XML | Compilado em C, 10-50x mais rápido que MSXML2, XPath 1.0 completo, encoding nativo. |
| `openpyxl` | Escrita `.xlsx` | Formatação rica (cores, AutoFilter, freeze, imagem) sem o peso do `pandas`. |
| `multiprocessing` | Paralelismo | Parsing é CPU-bound; o GIL inviabiliza `threading`. |
| PyInstaller (`--onefile --windowed`) | Distribuição | `.exe` standalone, sem Python na máquina do usuário. |
| VBA (`.xlsm`) | Front-end | Familiar ao time; chama o `.exe` por CLI. |

Justificativa completa e alternativas descartadas: `ARCHITECTURE.md` seção 6 e `ROADMAP.md` seção 3.

---

## 2. Estrutura de Módulos

```
src/
├── main.py                 CLI + logging condicional + dispatch + JSON
├── config.py               NFE_COLUMNS (106), COLUMN_LABELS, lookups, MISSING
├── parsers/
│   └── nfe_parser.py       parse_folder, parse_single_file
├── writer.py               write_xlsx (formatação openpyxl)
└── utils/
    └── xml_utils.py        load_xml, safe_*, lookup_text, formatadores, _SAFE_PARSER
```

---

## 3. API Pública por Módulo

### 3.1. `main.py` — Entry point CLI

Interface de linha de comando:

```
extrator-xmls.exe --doc-type nfe \
                  --input-folder "C:\caminho\com\xmls" \
                  --output-file "C:\saida\relatorio.xlsx" \
                  [--workers N] \
                  [--result-file "C:\temp\resultado.json"]
```

| Argumento | Obrigatório | Default | Descrição |
| --- | --- | --- | --- |
| `--doc-type` | sim | — | `nfe` (MVP). Valida contra as chaves de `PARSERS`. |
| `--input-folder` | sim | — | Pasta com `.xml`. **Escaneada recursivamente** (`rglob`). |
| `--output-file` | sim | — | Caminho do `.xlsx` a gerar. |
| `--workers` | não | `0` (auto) | `0` = `cpu_count() - 1`; `1` força sequencial. |
| `--result-file` | não | `None` | Onde gravar o JSON de resultado. **Necessário no build `--windowed`**, onde o stdout vai para `/dev/null`. |

O JSON de resultado é emitido em duas vias (`_emit_json`): stdout (builds `--console`/dev) e o arquivo de `--result-file` (builds `--windowed`).

**JSON de sucesso (stdout e/ou result-file):**

```json
{
  "status": "ok",
  "doc_type": "nfe",
  "files_total": 39793,
  "files_processed": 39780,
  "files_failed": 13,
  "error_files": ["nota_x.xml: Nenhum produto (<det>) encontrado: nota_x.xml"],
  "rows_written": 54856,
  "elapsed_seconds": 132.4,
  "output": "C:\\Users\\...\\Downloads\\extrator-xmls_nfe_2026-07-24_101500.xlsx",
  "log": "extrator-xmls.log"
}
```

**JSON de erro fatal:**

```json
{ "status": "error", "code": "NO_FILES", "message": "Nenhum .xml encontrado em ..." }
```

**Códigos de erro fatal (exit code 1):** `INPUT_FOLDER_NOT_FOUND`, `INPUT_NOT_FOLDER`, `NO_FILES`, `OUTPUT_PERMISSION`, `OUTPUT_IO_ERROR`. Exit code `0` mesmo com `files_failed > 0`, desde que a escrita tenha ocorrido.

O bloco `__main__` chama `multiprocessing.freeze_support()` **antes** de `main()` — obrigatório no Windows sob PyInstaller para evitar que cada worker re-execute o `.exe` (fork bomb).

### 3.2. `parsers/nfe_parser.py`

```python
def parse_single_file(filepath: Path) -> tuple[list[dict], str | None]:
    # rows (1 dict por <det>, 106 chaves) + error_msg (None em sucesso).
    # Ponto de paralelização — DEVE ser função pura.

def parse_folder(folder: Path, workers: int = 0) -> tuple[list[dict], dict]:
    # rows agregadas + stats:
    # { "files_total", "files_processed", "files_failed", "error_files" (<=50) }
```

Validação Fail Fast em `parse_single_file`: falha (pula + retorna motivo) se `load_xml` devolve `None`, se `nNF` está ausente, ou se não há nenhum `<det>`. Campos de nível de documento são extraídos uma vez (`_extract_doc_fields`) e mesclados a cada linha de produto (`_extract_product_fields`) — otimização frente ao loop aninhado do VBA. Threshold de paralelismo: `PARALLEL_THRESHOLD = 50` (abaixo disso, sequencial).

### 3.3. `utils/xml_utils.py`

| Função | Comportamento |
| --- | --- |
| `load_xml(filepath, namespace_bytes)` | Lê bytes, remove o namespace informado, faz parsing com o parser hardened. Retorna `etree._Element` ou `None`. Genérica (NFe usa `NFE_NS_BYTES`; CTe usará `CTE_NS_BYTES`). |
| `safe_text(node, xpath, default=MISSING)` | Tag ausente → `default`; presente e vazia → `""`; presente com texto → texto. Paridade com `ValidarTag`. |
| `safe_float(node, xpath, default=0.0)` | Converte para float (aceita vírgula ou ponto). |
| `safe_aliquota(node, xpath, default=0.0)` | Retorna a alíquota como **valor cru** (18.0 para "18.00"). **Não divide por 100** — divergência consciente do VBA; o Excel adiciona o "%" via formato. |
| `safe_float_or_missing(node, xpath, default=MISSING)` | Float se presente; string `MISSING` se ausente (campos onde o VBA usa `ValidarTag` sobre número). |
| `lookup_text(node, xpath, table, vba_default=None)` | `safe_text` + `lookup`. `vba_default=None` → valor cru (paridade `Else`); `=MISSING` → string `MISSING` (7 colunas). |
| `format_cnpj / format_ncm / format_cest` | Máscaras `00.000.000/0000-00`, `0000.00.00`, `00.000.00`; retornam o valor cru se não baterem os dígitos. |
| `parse_date(value)` | ISO/data → `datetime` (Excel reconhece como data real); `MISSING` se ausente/inválido. |
| `cst_icms(det_node)` | Concatena `<orig>` + (`<CST>` ou `<CSOSN>`). |

`_SAFE_PARSER` é um `etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, dtd_validation=False, huge_tree=False)` — ver seção 6.

### 3.4. `writer.py`

```python
def write_xlsx(rows: list[dict], output_path: Path, columns: list[str], doc_type: str = "nfe") -> int:
    # Retorna número de linhas de dados escritas (exclui headers).
```

Layout (detalhe em `MANUAL.md` seção de leitura do relatório):

- **Linha 1:** banner `D8E4DF` (altura 115pt); logo Fertipar embutida de `S:\...\15_LOGOS_GRUPO_FERTIPAR\...` quando o arquivo existe (senão, log de warning e relatório sem logo).
- **Linha 2:** headers com `COLUMN_LABELS` (PT-BR), Calibri 14 negrito branco, fundo `284734`, altura 35pt.
- **Linha 3+:** dados Calibri 10, altura 20pt, centralizados.
- `AutoFilter` em `A2:[lastcol][lastrow]`; freeze panes em `A3`.

Formatação por categoria de coluna (conjuntos em `writer.py`):

| Conjunto | Nº | Formato |
| --- | --- | --- |
| `DATE_COLUMNS` | 4 | `DD/MM/YYYY` |
| `MONETARY_COLUMNS` | 38 | Contábil BR (`_-"R$" * #,##0.00_-;...`) |
| `PERCENT_COLUMNS` | 7 | `'0.0000"%"'` (sufixo literal, valor cru) |

Coloração condicional da coluna `RATEIO`: verde `DDEEA5` para "SIM", vermelho `FF3B3B` para "NÃO". Autofit otimizado em `_apply_layout`: larguras fixas para datas e percentuais, cálculo matemático de largura monetária (`_money_len`), varredura de dicts em memória ignorando `MISSING`, cap em `MAX_COL_WIDTH = 60`.

### 3.5. `config/` (package)

Constantes divididas em módulos por tipo de documento, permitindo que cada parser cresça isoladamente sem estourar o limite de 500 linhas por arquivo.

- **`config/common.py`** — símbolos compartilhados por qualquer tipo de documento: `MISSING = "-------------------------"` (25 hifens, default para tag XML ausente) e helper `lookup(table, value, default=None)`.
- **`config/nfe.py`** — específicos da NFe: `NFE_COLUMNS` (106 colunas, ordem espelha os offsets 0..105 do VBA); `NFE_LABELS` (chave técnica → label PT-BR do header); 11 lookup tables (`MOD_LOOKUP`, `FIN_NFE_LOOKUP`, `CRT_LOOKUP`, `CST_IPI_LOOKUP`, `CST_PIS_LOOKUP`, `CST_COFINS_LOOKUP`, `MOD_FRETE_LOOKUP`, `TP_AMB_LOOKUP`, `TP_VIA_TRANSP_LOOKUP`, `TP_INTERMEDIO_LOOKUP`, `TP_EMIS_LOOKUP`).
- **Futuros:** `config/cte.py`, `config/di.py`, `config/reinf_pj.py`, `config/reinf_pf.py`, `config/cte_comp.py` — mesmo padrão.

---

## 4. Divergências Intencionais de Paridade (14 colunas)

Documentadas no `CLAUDE.md` do projeto (seções 2.5 e 2.5.1) e no `ROADMAP.md` (histórico 2026-05-07):

- **7 percentuais** (`pICMS`, `pIPI`, `pPIS`, `pCOFINS`, `IBSCBS_pCBS`, `IBSCBS_pIBSUF`, `IBSCBS_pIBSMun`): valor cru (18.0), não decimal (0.18). Visual idêntico no Excel.
- **7 lookups com `vba_default=MISSING`** (`mod`, `finNFe`, `emitCRT`, `modFrete`, `tpEmis`, `tpViaTransp`, `tpIntermedio`): tag ausente devolve `MISSING` em vez de célula vazia — mais informativo analiticamente, sobretudo em `tpViaTransp`/`tpIntermedio` (só presentes em NF-e de importação).

Único lookup mantendo paridade `Else`: `tpAmb` (`vba_default=None`).

---

## 5. Configuração e Build

### 5.1. Logging condicional dev/prod

`main._setup_logging()` decide o destino:

- **Dev** (`USERNAME == bruno.krieger` **e** `.venv` presente): `extrator-xmls.log` local.
- **Prod** (qualquer outro): `S:\...\2 - Logs\extrator-xmls\<usuario>\extrator-xmls.log`. Se a rede falhar (`OSError`), fallback local.
- Nível `INFO` (produção estável pode baixar para `ERROR`), `force=True` no `basicConfig`.

### 5.2. Setup de desenvolvimento

```bash
python -m venv .venv
source .venv/Scripts/activate
pip install -r requirements.txt
```

### 5.3. Testes

```bash
pytest -v --cov=src --cov-report=term-missing
```

Metas: 70% geral, 90% em parsers (override do `CLAUDE.md` de pasta). Atual: 94% geral. Fixtures sintéticas em `tests/fixtures/` (`nfe_mod55_simple.xml`, `nfe_multi_products.xml`, `nfe_missing_tags.xml`) — nunca XMLs reais; adicionais sob demanda (YAGNI).

### 5.4. Build do `.exe`

```bash
pyinstaller --onefile --windowed --name extrator-xmls src/main.py
```

`.exe` em `dist/extrator-xmls.exe` (~12 MB). Deploy: copiar para `S:\...\0 - Executáveis\`. No build `--windowed`, o VBA deve passar `--result-file` para receber o JSON (stdout é nulo).

---

## 6. Segurança

### 6.1. Dados fiscais sensíveis

- **Logs nunca contêm valores extraídos** (CNPJ, valores, nomes) — só `filepath.name`, tipo de erro e stack trace.
- Output `.xlsx` salvo em `%USERPROFILE%\Downloads` (local), nunca em `S:\` automaticamente.
- Debug com terceiros usa apenas fixtures sintéticas.

### 6.2. Defesa contra XMLs maliciosos (Fase 9)

`_SAFE_PARSER` em `xml_utils.py`:

- **XXE / DTD externo:** `no_network=True`, `load_dtd=False`, `dtd_validation=False`.
- **Billion laughs / quadratic blowup:** `resolve_entities=False` + `huge_tree=False`.

NFe v4.00 não usa entidades internas nem DTD externo — regressão zero validada por testes (hash MD5 idêntico em `sample_100`).

### 6.3. LGPD

MVP NFE tem baixa exposição direta (apenas CNPJ de PJ). A migração **REINF PF** (com CPF) exigirá revisão LGPD adicional na Fase 9 daquela iteração.

### 6.4. Superfície VBA

Path do `.exe` é constante hardcoded (não vem de input do usuário); `input-folder` vem do `FileDialog`; paths sempre entre aspas duplas na linha de comando; sem `Eval` nem shell expansion.

---

## 7. Tratamento de Erros

Princípio **falha local, sucesso global**: XML problemático é pulado, logado com motivo e contado em `files_failed`; o lote continua. **Proibido `except: pass`** — toda exceção capturada vai para `logging` com stack. `error_files` no JSON traz até 50 casos; a lista completa fica no `.log`.

| Categoria | Tratamento | Exit |
| --- | --- | --- |
| XML malformado / sem `<det>` / sem `nNF` / IO por arquivo | pula + log + continua | 0 (parcial) |
| Pasta inexistente / não é diretório / vazia | JSON de erro | 1 |
| `--output-file` sem permissão / IO | JSON de erro | 1 |

---

## 8. Convenções de Código

- Type hints em toda função pública; `snake_case` / `PascalCase` / `UPPER_SNAKE_CASE`.
- Identificadores em inglês; comentários e docstrings bilíngues (PT-BR + EN) onde o porquê não é óbvio.
- `black` (linha 100) + `ruff`; imports absolutos a partir de `src`.

---

## 9. Como adicionar um novo tipo de documento

1. Adicionar entrada em `PARSERS` (`main.py`).
2. Criar `src/parsers/<tipo>_parser.py` com `parse_folder` e `parse_single_file`.
3. Adicionar colunas, labels e lookups em `config/<tipo>.py` (novo módulo do package); namespace em `xml_utils.py` se necessário.
4. Fixtures sintéticas + testes (`tests/test_<tipo>_parser.py`), TDD.
5. Ajustar `writer.py` (novos conjuntos de formatação, se houver).
6. Atualizar o botão VBA correspondente.
7. Validar com amostra real, build e deploy.

Documentos históricos de apoio: `docs/04_plan-mode.md` (Plan Mode) e `docs/05_vba-instrucoes.md` (integração VBA).
