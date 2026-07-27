# Documento 2 — Documentação Técnica e Manual

**Projeto:** Extrator de XMLs Fiscais (`extrator-xmls`)
**Versão:** 1.0
**Data:** 2026-05-05
**Audiência:** Mantenedor único (Bruno Krieger) e qualquer sucessor técnico futuro

> **Documento vivo.** Atualizar quando a implementação introduzir comportamento que diverge do descrito aqui.

---

## 1. Visão Geral da Arquitetura

### 1.1. Diagrama de Componentes

```
┌──────────────────────────────────────────────────────────────────┐
│  USUÁRIO FINAL                                                   │
└──────────────────────────────┬───────────────────────────────────┘
                               │ clica botão
                               ▼
┌──────────────────────────────────────────────────────────────────┐
│  Excel .xlsm (front-end VBA)                                     │
│  ┌─────────────────────────────────────────────────────────────┐ │
│  │ ModProcessar.bas                                            │ │
│  │  - SelecionarPasta()                                        │ │
│  │  - ExecutarPython(docType, inputFolder, outputFile)         │ │
│  │  - InterpretarResultado(jsonStdout)                         │ │
│  │  - AbrirRelatorio(outputFile)                               │ │
│  └─────────────────────────────────────────────────────────────┘ │
└─────────────────────────────┬────────────────────────────────────┘
                              │ WScript.Shell.Run (CLI)
                              ▼
┌──────────────────────────────────────────────────────────────────┐
│  extrator-xmls.exe (PyInstaller bundle)                          │
│  ┌─────────────────────────────────────────────────────────────┐ │
│  │ src/main.py                                                 │ │
│  │   argparse → logging → dispatch parser → writer → JSON      │ │
│  ├─────────────────────────────────────────────────────────────┤ │
│  │ src/parsers/nfe_parser.py                                   │ │
│  │  parse_folder() → multiprocessing.Pool → parse_single_file()│ │
│  ├─────────────────────────────────────────────────────────────┤ │
│  │ src/utils/xml_utils.py     │ src/config.py                  │ │
│  │   load, safe_text, etc.    │   colunas + lookup tables      │ │
│  ├─────────────────────────────────────────────────────────────┤ │
│  │ src/writer.py                                               │ │
│  │   openpyxl: append rows + format                            │ │
│  └─────────────────────────────────────────────────────────────┘ │
└────────────────────────────┬─────────────────────────────────────┘
                             │ escreve
                             ▼
┌──────────────────────────────────────────────────────────────────┐
│  saida.xlsx (independente, formatado)                            │
│  + extrator-xmls.log (dev local | prod S:\)                      │
└──────────────────────────────────────────────────────────────────┘
```

### 1.2. Princípios de Design

1. **Isolamento estrito Excel ↔ Python.** Python nunca toca `.xlsm`. VBA nunca importa Python. Comunicação só por CLI.
2. **Cada XML é unidade independente.** Permite paralelização trivial e isolamento de falhas.
3. **Lookup tables substituem condicionais.** Toda cadeia `if/elseif` de mapeamento (CST, modFrete, tpEmis, etc.) vira `dict` em `config.py`.
4. **Defaults explícitos.** Tags ausentes retornam constante de "missing" (`"-----------------------"`), nunca `None` ou string vazia.
5. **Falha local, sucesso global.** Um XML quebrado não derruba o lote; é registrado e pulado.
6. **Output é produto final.** Layout do `.xlsx` otimizado para leitura humana, não para consumo programático downstream.

---

## 2. Estrutura de Diretórios

```
01 - Refatoração XMLs/
├── .venv/                         (ambiente virtual Python — não distribuir)
├── src/
│   ├── __init__.py
│   ├── main.py                    (CLI + logging + dispatch)
│   ├── config.py                  (colunas NFE + lookup tables + defaults)
│   ├── parsers/
│   │   ├── __init__.py
│   │   └── nfe_parser.py          (MVP)
│   ├── writer.py                  (escrita .xlsx formatada)
│   └── utils/
│       ├── __init__.py
│       └── xml_utils.py           (load, namespace strip, safe_*)
├── tests/
│   ├── __init__.py
│   ├── fixtures/                  (XMLs sintéticos)
│   ├── test_xml_utils.py
│   ├── test_nfe_parser.py
│   └── test_writer.py
├── dist/                          (saída do PyInstaller)
├── _backups/
│   └── vba/                       (exports .bas atualizados)
├── Legado/                        (xlsm original + .bas para referência)
├── docs/
│   ├── 01_resumo-executivo-e-roadmap.md
│   ├── 02_documentacao-tecnica-e-manual.md  (este)
│   └── 03_apresentacao.pptx
├── extrator-xmls.log              (log dev local)
├── extrator-xmls.spec             (PyInstaller config)
├── requirements.txt
├── ROADMAP.md
├── CHECKLIST.md
└── CLAUDE.md                      (instruções específicas do projeto)
```

---

## 3. Lógica Detalhada por Módulo

### 3.1. `src/main.py` — Entry Point

**Responsabilidades:**
- Parser de argumentos CLI.
- Configuração de logging com path condicional dev/prod.
- Dispatch para o parser correto baseado em `--doc-type`.
- Coordenação: parser → writer.
- Saída: JSON com resultado no `stdout`, exit code 0/1.

**Interface CLI:**
```
extrator-xmls.exe --doc-type nfe \
                  --input-folder "C:\caminho\com\xmls" \
                  --output-file "C:\saida\relatorio.xlsx" \
                  [--workers 0]
```

**Argumentos:**
| Argumento        | Obrigatório | Default    | Descrição                                           |
| ---------------- | ----------- | ---------- | --------------------------------------------------- |
| `--doc-type`     | sim         | —          | `nfe` (MVP). Futuros: `cte`, `di`, `reinf_pf`, etc. |
| `--input-folder` | sim         | —          | Pasta com `.xml`. Subpastas ignoradas.              |
| `--output-file`  | sim         | —          | Path do `.xlsx` a gerar.                            |
| `--workers`      | não         | `0` (auto) | `0` = `cpu_count() - 1`. `1` força sequencial.      |

**Saída JSON (stdout) em sucesso:**
```json
{
  "status": "ok",
  "doc_type": "nfe",
  "files_total": 10000,
  "files_processed": 9987,
  "files_failed": 13,
  "rows_written": 87423,
  "elapsed_seconds": 142.3,
  "output": "C:\\saida\\relatorio.xlsx"
}
```

**Saída JSON em falha total:**
```json
{
  "status": "error",
  "code": "NO_FILES",
  "message": "Nenhum arquivo .xml encontrado em C:\\caminho\\com\\xmls"
}
```

**Exit codes:**
- `0` = sucesso (mesmo com `files_failed > 0`, desde que `rows_written > 0`)
- `1` = falha total (sem arquivos, erro de IO no output, exceção não capturada)

### 3.2. `src/config.py` — Constantes

**Conteúdo:**
- `MISSING` — string default para tags XML ausentes (`"-----------------------"`)
- `NFE_COLUMNS` — lista ordenada das 106 colunas NFE
- Lookup tables: `MOD_LOOKUP`, `FIN_NFE_LOOKUP`, `CRT_LOOKUP`, `CST_IPI_LOOKUP`, `CST_PIS_LOOKUP`, `CST_COFINS_LOOKUP`, `MOD_FRETE_LOOKUP`, `TP_AMB_LOOKUP`, `TP_VIA_TRANSP_LOOKUP`, `TP_INTERMEDIO_LOOKUP`, `TP_EMIS_LOOKUP`
- Helper `lookup(table, value)` — retorna o valor mapeado ou o próprio valor cru se não houver mapping (preserva comportamento do VBA atual no branch `Else`).

**Decisão de design:** colunas e lookups ficam centralizados em um único arquivo. Quando outro tipo de documento for migrado (CTE, DI, etc.), adicionamos novas constantes ao mesmo arquivo (`CTE_COLUMNS`, `MODAL_CTE_LOOKUP`). Evita fragmentação.

### 3.3. `src/utils/xml_utils.py` — Helpers de Parsing

**Funções:**

| Função                                    | Substitui (VBA)                                   | Comportamento                                                                                                   |
| ----------------------------------------- | ------------------------------------------------- | --------------------------------------------------------------------------------------------------------------- |
| `load_nfe_xml(path)`                      | `MSXML2.DOMDocument60.Load` + `replace namespace` | Lê bytes, remove namespace NFe, parseia com `lxml`. Retorna `etree._Element` ou `None` em caso de XML inválido. |
| `safe_text(node, xpath, default=MISSING)` | `ValidarTag()`                                    | Retorna texto da tag ou default se ausente.                                                                     |
| `safe_float(node, xpath, default=0.0)`    | `ValidarValores()`                                | Converte para float (substitui vírgula por ponto). Default em ausência.                                         |
| `safe_aliquota(node, xpath, default=0.0)` | `ValidarAliquota()`                               | `safe_float / 100`. Default em ausência.                                                                        |
| `cst_icms(det_node)`                      | `CST_ICMS()`                                      | Concatena `orig` + (`CST` ou `CSOSN`).                                                                          |

**Decisão de design:** todas as funções aceitam `node` que pode ser `None` e retornam o default — evita verificações `if node is None` espalhadas pelos parsers.

### 3.4. `src/parsers/nfe_parser.py` — Parser NFE

**Funções públicas:**

```python
def parse_folder(
    folder: Path,
    workers: int = 0,
) -> tuple[list[dict], list[tuple[str, str]]]:
    """
    Returns:
        rows: lista de dicts (uma por <det>, contém 106 chaves)
        failures: lista de (filename, motivo) para arquivos pulados
    """

def parse_single_file(filepath: Path) -> tuple[list[dict], str | None]:
    """
    Returns:
        rows: lista de dicts (vazia se XML inválido)
        error: motivo se falhou, None se ok
    """
```

**Algoritmo `parse_single_file`:**

1. `load_nfe_xml(filepath)` — retorna `root` ou `None`.
2. Se `None`: retornar `([], "XML inválido: <motivo>")`.
3. Extrair **campos doc-level uma vez** (nNF, chNFe, emit, dest, totais, DI, IBS/CBS, infAdic). → `doc_fields: dict`
4. Iterar `root.findall(".//det")` → para cada `<det>`:
   - Extrair `prod` + `imposto` fields. → `product_fields: dict`
   - Merge: `row = {**doc_fields, **product_fields}` (uma linha por produto)
   - Append em `rows`
5. Retornar `(rows, None)`.

**Otimização vs VBA:** o VBA executa loop aninhado `For Each PRODUTO / For Each CHAVE`. Em XMLs reais `CHAVES` retorna 1 nó por arquivo, então o loop interno é degenerado. Em Python extraímos doc-level uma vez e iteramos só `<det>`, reduzindo XPath queries em ~90% por arquivo.

**Algoritmo `parse_folder`:**

1. `xml_files = sorted(folder.glob("*.xml"))`
2. Se `len(xml_files) < 50` ou `workers == 1`: rodar sequencial.
3. Senão: `multiprocessing.Pool(workers).map(parse_single_file, xml_files)`
4. Concatenar todos os `rows`. Acumular `failures` (filename, motivo).
5. Retornar `(rows, failures)`.

### 3.5. `src/writer.py` — Escrita Excel

**Função pública:**
```python
def write_xlsx(
    rows: list[dict],
    output_path: Path,
    columns: list[str],
    doc_type: str,
) -> int:
    """Returns: número de linhas escritas (excluindo header)."""
```

**Algoritmo:**
1. Criar `Workbook`, primeira `Worksheet` renomeada conforme `doc_type` (ex: `"NFE"`).
2. Linha 1: banner colorido (RGB 216,228,223 / hex `D8E4DF`), altura 115pt — reservado para título/identificação visual.
3. Linha 2: headers em negrito, fundo RGB(42,71,52) / hex `284734`, fonte branca Calibri 14, altura 35pt, centralizados.
4. A partir da linha 3: dados (uma linha por produto), Calibri 10 centralizado, altura fixa 20pt.
5. Formatação por tipo de coluna (aplicada via `cell.number_format` em `_write_data`):
   - **Datas** (`DATE_COLUMNS = {dhEmi, dhRecbto, dDI, dDesemb}`) → `"DD/MM/YYYY"`. `parse_date()` já retorna `datetime`, o Excel reconhece como data real (filtros por mês/ano funcionam).
   - **Monetárias** (`MONETARY_COLUMNS` — **38 colunas**: 14 totais clássicos `vBCTot, vICMSTot, vProdTot, vFrete, vSeg, vDesc, vII, vIPITot, vPISTot, vCOFINSTot, vNF, vICMSDeson, vICMSDeson_det, vFCP` + 9 por produto `vProd, vBC_ICMS, vICMS, vBC_IPI, vIPI, vBC_PIS, vPIS, vBC_COFINS, vCOFINS` + 15 IBS/CBS totais `IBSCBSTot_*`) → formato contábil BR `_-"R$" * #,##0.00_-;...`. Equivale ao "Contábil" do Excel.
   - **Percentuais** (`PERCENT_COLUMNS = {pICMS, pIPI, pPIS, pCOFINS, IBSCBS_pCBS, IBSCBS_pIBSUF, IBSCBS_pIBSMun}`) → `'0.0000"%"'` (sufixo literal, 4 casas decimais). ⚠️ Importante: `safe_aliquota` foi alterado para **não dividir por 100** (divergente do VBA legado). Valor armazenado é decimal cru (18.0 para 18%); o formato só adiciona o sufixo "%". Quebra paridade nas 7 colunas percentuais — comportamento intencional.
6. Aplicar formatação pós-escrita em `_apply_layout(ws, columns, rows)`:
   - `AutoFilter` em `A2:[lastcol][lastrow]`
   - Freeze panes em `A3` (header sempre visível)
   - Altura fixa de 20pt para linhas de dados
   - **Largura de coluna** (autofit otimizado):
     - `DATE_COLUMNS` e `PERCENT_COLUMNS` → largura fixa 35 (não varre dados)
     - `MONETARY_COLUMNS` → função `_money_len(v)` calcula matematicamente o tamanho de "R$ X.XXX,XX" sem alocar string (varre dicts em memória, ignora `MISSING`)
     - Demais colunas → piso = `len(COLUMN_LABELS[col])` (label PT-BR), varre dicts e mantém o maior; ignora `None`, `""` e `MISSING`
     - Margem `+10` aplicada no fim, capped em `MAX_COL_WIDTH = 60`
     - Performance: ~0.5s para 54k linhas (versão anterior com `ws.cell()` levava ~10s)
7. Coloração condicional na coluna RATEIO:
   - "SIM" → fundo RGB(221,238,165) / `DDEEA5` (verde claro)
   - "NÃO" → fundo RGB(255,59,59) / `FF3B3B` (vermelho)
8. `wb.save(output_path)`.

**Decisão de design:** formatação é aplicada **depois** da escrita de dados, não célula a célula durante append. Em testes preliminares com VBA, esta diferença sozinha responde por ~30x do speedup total.

### 3.6. VBA — `Legado/ModProcessar.bas` (novo módulo)

**Funções:**

```vba
Public Sub ImportarNFE()
    ' fluxo end-to-end disparado pelo botão
End Sub

Private Function ExecutarPython(docType$, inputFolder$, outputFile$) As Long
    ' chama .exe via WScript.Shell.Run, retorna exit code
End Function

Private Function LerStdoutJSON(tempFile$) As Object
    ' parseia JSON do .exe (via redirecionamento de stdout)
End Function

Private Function CaminhoExe() As String
    ' resolve path do .exe (S:\ ou local conforme config)
End Function
```

**Detalhe técnico — leitura de stdout:**
`WScript.Shell.Run` não captura stdout. Duas alternativas:

- **A (escolhida):** redirecionar stdout para arquivo temporário via `cmd /c "exe.exe args > temp.json"`. Após `Run` terminar, ler o `temp.json`. Funciona com janela oculta.
- **B (rejeitada):** `WScript.Shell.Exec` permite ler stdout direto, mas mostra janela do console mesmo com flag oculta em alguns Windows.

---

## 4. Fluxograma de Processamento

### 4.1. Fluxo End-to-End (Usuário → XLSX)

```
[Usuário clica "Importar NFE"]
            │
            ▼
[VBA: SelecionarPasta()] ──► cancelado ──► fim
            │
            ▼ (pasta válida)
[VBA: define output em %USERPROFILE%\Downloads\extrator-xmls_nfe_AAAA-MM-DD_HHMMSS.xlsx]
            │
            ▼
[VBA: monta cmd com redirecionamento de stdout para temp.json]
            │
            ▼
[VBA: WScript.Shell.Run(cmd, 0, True)]  ◄── janela oculta, aguarda término
            │
            ▼
[exe: argparse → log → multiprocessing.Pool]
            │
            ▼
[Pool: para cada xml → parse_single_file → list[dict]]
            │
            ▼
[exe: writer.write_xlsx(rows, output_path)]
            │
            ▼
[exe: print(json) → exit(0|1)]
            │
            ▼
[VBA: lê temp.json, parseia status]
            │
            ├── status="ok" ──► [VBA: abre output.xlsx em workbook separado]
            │                                     │
            │                                     ▼
            │                   [VBA: MsgBox com stats (rows, falhas, tempo)]
            │
            └── status="error" ──► [VBA: MsgBox com mensagem + dica de log]
```

### 4.2. Fluxo de Parsing de 1 XML

```
[parse_single_file(filepath)]
            │
            ▼
[load_nfe_xml(filepath)] -----┐
   │                          │
   │ (None)                   │ (root)
   ▼                          ▼
[return ([], err)] | [extract doc_fields (nNF, chNFe, emit, dest, totais, DI, IBSCBS, infAdic)]
                              │
                              ▼
                    [for det in root.findall(".//det"):]
                              │
                              ▼
                       [extract product_fields (prod + imposto)]
                              │
                              ▼
                       [row = {**doc_fields, **product_fields}]
                              │
                              ▼
                       [rows.append(row)]
                              │
                              ▼
                    [return (rows, None)]
```

### 4.3. Fluxo de Tratamento de Erro

```
[parse_folder] ──► loop sobre xml_files
            │
            ▼
[para cada arquivo: parse_single_file(f)]
            │
            ├── (rows, None) ───► acumula em rows_total
            │
            └── ([], "motivo") ─► acumula em failures.append((nome_arquivo, motivo))
                                            │
                                            ▼
                                  [logging.error("XML pulado: %s — %s", nome, motivo)]

[após o loop:]
            │
            ▼
[writer.write_xlsx(rows_total, ...)]
            │
            ▼
[print JSON com files_processed = total - len(failures)]
```

---

## 5. Segurança

### 5.1. Dados Fiscais Sensíveis

XMLs de NFE contêm CNPJ, valores, descrições de produtos, e podem indiretamente expor padrões de negócio. **Tratar como dados sensíveis em todas as camadas.**

**Regras:**
- **Logs nunca contêm valores extraídos** dos XMLs (CNPJ, valores, nomes). Apenas: nome do arquivo, tipo de erro, stack trace.
- **Logs em rede (`S:\`)** são lidos por colegas. Mesmo nome de arquivo deve evitar revelar negócio (ex: `nota_fornecedor_X_999999.xml` é problemático em log compartilhado). Mitigação: log em rede só registra o `basename`, não o path completo.
- **Output `.xlsx`** é salvo por padrão em `%USERPROFILE%\Downloads` (pasta Downloads local do usuário, visível e familiar), nunca em `S:\` automaticamente. Se o usuário quiser compartilhar, faz manualmente.
- **Nunca colar** XMLs ou outputs reais em prompts de IA, issues, e-mails fora da rede. Para debug com IA: usar fixtures sintéticos.

### 5.2. Defesa contra XMLs Maliciosos

XMLs externos são vetor potencial de ataque. Embora os XMLs aqui sejam emitidos pelo SEFAZ (assumidamente legítimos), aplicamos defesas em profundidade:

- **XXE (XML External Entity):** `lxml.etree.XMLParser(resolve_entities=False, no_network=True)`. Bloqueia inclusão de entidades externas e qualquer fetch de DTD remoto.
- **Billion Laughs (entity expansion):** mesmo `XMLParser(resolve_entities=False)` previne. Adicionalmente, `huge_tree=False` (default) limita profundidade.
- **DTD malicioso:** `XMLParser(load_dtd=False)`. DTDs locais nunca são carregados.
- **Tamanho de arquivo:** limite implícito de 100 MB por XML (acima disso, log + skip). NFE individual nunca passa de ~500 KB; arquivo gigante indica problema.

### 5.3. Proteção do Excel `.xlsm`

- Mantém senha de proteção atual (`ffpr2023`) nas worksheets.
- VBA não expõe nem grava credenciais. Senha é hardcoded apenas para proteção visual; não é segurança real.
- Atualização: senha atual será migrada para constante em VBA (`Const SHEET_PWD = "..."`) para facilitar troca futura. Alternativa em melhoria: senha em arquivo externo lido em runtime — fica para roadmap pós-MVP.

### 5.4. Proteção do Path do `.exe`

VBA monta a string de comando com path do `.exe` + argumentos do usuário. Mitigações:
- Path do `.exe` é constante hardcoded no módulo VBA (não vem de input do usuário).
- `inputFolder` vem do `FileDialog` do Excel — sempre uma string válida de path local. Mitigação adicional: aspas duplas ao redor de todos os paths para evitar interpretação errônea pelo `cmd.exe`.
- Nenhum input do usuário é interpolado em código (não há `Eval`, não há shell expansion).

### 5.5. Conformidade LGPD

XMLs podem conter:
- **CNPJ:** dado de pessoa jurídica, não pessoal — fora do escopo LGPD direto.
- **CPF (em REINF PF, futuras migrações):** dado pessoal sob LGPD. Tratamento sensível.
- **Nome de pessoa física:** mesmo escopo.

**Para o MVP NFE:** baixa exposição direta. Apenas CNPJ de emitente/destinatário. Documentar que **REINF PF** (próxima migração) exigirá revisão LGPD adicional na Fase 9 daquela iteração.

---

## 6. Logs e Monitoramento

### 6.1. Path Condicional Dev/Prod

Conforme template da skill `pipeline-corporativo`:

```python
import os
from pathlib import Path

PROJETO_NOME = "extrator-xmls"
DEV_USER = "bruno.krieger"
LOG_ROOT_REDE = r"S:\CONTROL\FISCAL_REPORTS\10_INTELIGENCIA DE DADOS\1 - Desenvolvimento\0 - Claude\2 - Logs"

usuario_atual = os.getenv("USERNAME", "desconhecido")

if usuario_atual == DEV_USER and Path(".venv").exists():
    LOG_PATH = f"{PROJETO_NOME}.log"  # dev local
else:
    log_dir = Path(LOG_ROOT_REDE) / PROJETO_NOME / usuario_atual
    log_dir.mkdir(parents=True, exist_ok=True)
    LOG_PATH = str(log_dir / f"{PROJETO_NOME}.log")  # prod rede
```

**Estrutura em rede:** `S:\...\2 - Logs\extrator-xmls\<usuario>\extrator-xmls.log`

Cada usuário tem seu log próprio na pasta de rede. Mantenedor (Bruno) pode consultar logs de qualquer colega para suporte.

### 6.2. Configuração

```python
import logging
logging.basicConfig(
    filename=LOG_PATH,
    level=logging.INFO,            # MVP: INFO. Produção estável: ERROR.
    format="%(asctime)s - %(levelname)s - %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    encoding="utf-8",
)
```

### 6.3. O Que Logar

| Nível      | Eventos                                                              |
| ---------- | -------------------------------------------------------------------- |
| `INFO`     | Início de execução (com `doc_type`, `input_folder`, `workers`)       |
| `INFO`     | Fim de execução (totais, tempo)                                      |
| `WARNING`  | Encoding suspeito, tag opcional ausente em XMLs onde geralmente está |
| `ERROR`    | XML que falhou no parse (nome do arquivo + motivo)                   |
| `CRITICAL` | Erros que abortam toda a execução (output sem permissão, OOM, etc.)  |

### 6.4. O Que NÃO Logar

- Conteúdo de tags XML (CNPJ, valores, nomes, descrições).
- Path completo dos arquivos quando logando em rede (apenas `basename`).
- Stack traces que vazem variáveis com dados fiscais.
- Senhas (não deveria existir nenhuma, mas regra explícita).

### 6.5. Retenção

Sem rotação automática no MVP. Logs locais são pequenos (texto). Logs de rede crescem por usuário, mas em volume baixo (alguns KB/MB por execução). Revisar em 6-12 meses se necessário.

### 6.6. Monitoramento

MVP não tem dashboard. Visibilidade vem de:
- JSON no stdout consumido pelo VBA (mostra stats ao usuário no MsgBox final).
- `extrator-xmls.log` na rede para consulta manual em caso de suporte.
- Lista de `files_failed` no JSON de retorno para análise pontual.

Roadmap pós-MVP: opcional dashboard `.xlsx` que consolida logs de todos os usuários (resolveria com um parser simples do próprio `.log`).

---

## 7. Tratamento de Erros

### 7.1. Princípio Geral

**Falha local, sucesso global.** Um XML com problema não pode derrubar o lote. Política aprovada no briefing: **pular + log + relatar**.

### 7.2. Categorias de Erro

| Categoria                         | Tratamento                                                  | Exit Code   |
| --------------------------------- | ----------------------------------------------------------- | ----------- |
| XML malformado (sintaxe inválida) | `parse_single_file` retorna `([], motivo)` → log → continua | 0 (parcial) |
| XML válido mas sem `<det>`        | Retorna `([], "sem produtos")` → log → continua             | 0 (parcial) |
| Encoding inválido                 | lxml lança `XMLSyntaxError` → tratado como acima            | 0 (parcial) |
| IO de arquivo (permissão, etc.)   | Capturado em `try` no `parse_single_file`                   | 0 (parcial) |
| `--input-folder` inexistente      | `main.py` valida antes do loop → JSON erro                  | 1           |
| Pasta vazia (zero `.xml`)         | `main.py` valida → JSON `code: NO_FILES`                    | 1           |
| `--output-file` sem permissão     | `writer.write_xlsx` propaga `PermissionError`               | 1           |
| Exceção não capturada             | `main.py` envolve tudo em `try/except Exception`            | 1           |

### 7.3. Mensagens de Erro

**Visíveis ao usuário (MsgBox VBA):**
- Linguagem natural, em português.
- Indicar próximo passo (ex: "Feche o arquivo antes de processar" para `PermissionError`).
- Apontar para o `.log` se for erro técnico.

**No `.log`:**
- Stack trace completo.
- Em PT-BR para mensagens próprias; mensagens nativas do Python/lxml ficam em EN.

### 7.4. Relatório de Falhas no JSON

```json
{
  "status": "ok",
  "files_failed": 13,
  "failures_sample": [
    ["nfe_corrupted_001.xml", "XMLSyntaxError: not well-formed"],
    ["nfe_empty.xml", "Sem produtos (<det> não encontrado)"]
  ]
}
```

`failures_sample` retorna **primeiros 50** para o JSON não ficar gigante. Lista completa fica no `.log`.

### 7.5. Não-Engolimento

Conforme regra inegociável do CLAUDE.md de pasta: **proibido `except: pass`**. Toda exceção capturada é registrada via `logging.exception()` (com stack completo) e contada nos `failures`.

---

## 8. Manual de Uso Preliminar

> Este manual é a versão inicial. Será revisado após o front-end VBA estar implementado.

### 8.1. Para o Usuário Final (operador no Excel)

#### Pré-requisitos
- Acesso ao `.xlsm` em `S:\...\0 - Executáveis\Relatório de dados XML.xlsm` (ou cópia local).
- Pasta com arquivos `.xml` de NFE (mesmo formato emitido pela SEFAZ).

#### Passo a passo

1. Abrir o `.xlsm` no Excel. Habilitar macros se solicitado.
2. Na aba inicial, clicar no botão **"Importar NFE"**.
3. No diálogo, selecionar a pasta com os XMLs. Confirmar.
4. Aguardar a barra de progresso. Excel permanece responsivo durante o processamento (você pode trabalhar em outra planilha).
5. Ao final, uma mensagem informa:
   - Quantos arquivos foram processados.
   - Quantos foram pulados (com indicação de onde ver o detalhe).
   - Tempo total.
6. O arquivo `.xlsx` resultado abre automaticamente em uma janela separada do Excel.

#### Em caso de erro
- Se a mensagem indicar "Verifique o log": abrir `S:\...\2 - Logs\extrator-xmls\<seu-usuário>\extrator-xmls.log`.
- Se XMLs específicos foram pulados: a lista parcial aparece na própria mensagem, lista completa no `.log`.
- Em caso de dúvida: contatar Bruno.

### 8.2. Para o Mantenedor (Bruno)

#### Setup do ambiente de desenvolvimento

```bash
cd "/c/Users/bruno.krieger/Desktop/FERTIPAR/0 - Claude/0 - Apps/01 - Refatoração XMLs"
python -m venv .venv
source .venv/Scripts/activate
pip install -r requirements.txt
```

#### Rodar testes

```bash
source .venv/Scripts/activate
pytest -v --cov=src --cov-report=term-missing
```

Cobertura mínima: 70% geral, 90% em parsers.

#### Rodar manualmente (sem Excel)

```bash
source .venv/Scripts/activate
python -m src.main \
    --doc-type nfe \
    --input-folder "C:\caminho\com\xmls" \
    --output-file "C:\saida\relatorio.xlsx"
```

#### Build do `.exe`

```bash
source .venv/Scripts/activate
pyinstaller --onefile --noconsole \
    --name extrator-xmls \
    src/main.py
```

`.exe` gerado em `dist/extrator-xmls.exe`. Copiar para `S:\...\0 - Executáveis\` para deploy.

#### Atualizar caminho do `.exe` no VBA

Após substituir o `.exe` na pasta de rede, conferir que a constante `Const EXE_PATH As String = "S:\..."` no `ModProcessar.bas` aponta para o caminho correto. Se o nome do arquivo mudou (ex: versionamento `extrator-xmls_v1.1.exe`), atualizar a constante.

#### Adicionar novo tipo de documento

1. Adicionar nome ao argumento `--doc-type` em `main.py`.
2. Criar `src/parsers/<tipo>_parser.py` com `parse_folder` e `parse_single_file`.
3. Adicionar colunas e lookups específicos em `src/config.py`.
4. Adicionar fixtures sintéticos em `tests/fixtures/`.
5. Escrever testes em `tests/test_<tipo>_parser.py`.
6. Implementar parser seguindo TDD.
7. Atualizar VBA com botão e função correspondente.
8. Validar com amostra real.
9. Build + deploy.

---

## 9. Convenções de Código

- **Tipo:** type hints em toda função pública (`def parse_folder(folder: Path) -> tuple[list[dict], list[tuple[str, str]]]`).
- **Naming:** funções e variáveis em `snake_case`, classes em `PascalCase`, constantes em `UPPER_SNAKE_CASE`.
- **Idioma:** identificadores em inglês; comentários e docstrings bilíngues (PT-BR + EN) quando necessários (default: sem comentários, só onde o porquê não é óbvio).
- **Estilo:** `black` formatter (linha 100), `ruff` para lint.
- **Imports:** absolutos a partir de `src` (`from src.utils.xml_utils import safe_text`).

---

## 10. Limitações Conhecidas e Roadmap de Melhorias

### 10.1. MVP (escopo atual)

- **Apenas NFE.** Outros 5 tipos virão na sequência decidida.
- **Sem dashboard de monitoramento.** Visibilidade só via JSON imediato + log.
- **`.xlsx` formatado uma única "aba" (worksheet).** Não há agregações, gráficos ou pivots.
- **Sem rotação de log.** Cresce indefinidamente (volume baixo justifica).
- **Sem versionamento automático do `.exe`.** Bruno atualiza manualmente quando novo build sai.

### 10.2. Pós-MVP — candidatos a evolução

- Outros 5 parsers (REINF PJ → PF → CTE → CTE Comp → DI).
- Verificação automática de versão do `.exe` ao abrir o `.xlsm`.
- Dashboard que consolida logs de todos os usuários.
- Testes E2E automatizados rodando o `.exe` real em fixtures.
- CI local via `pre-commit` hooks (sem CI de servidor — política corporativa).

---

## 11. Histórico de Revisões

| Data       | Versão | Autor         | Mudanças                                   |
| ---------- | ------ | ------------- | ------------------------------------------ |
| 2026-05-05 | 1.0    | Bruno Krieger | Criação inicial após Fase 2 (Documento 1). |
