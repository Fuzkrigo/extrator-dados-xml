# CLAUDE.md — Extrator de XMLs Fiscais

> Instruções específicas deste projeto. Complementa `~/.claude/CLAUDE.md` (global) e `0 - Apps/CLAUDE.md` (pasta).
> Em conflito, este vence por ser mais específico.

---

## 1. Objetivo do projeto

Refatorar a ferramenta VBA `Legado/3 - Relatório de dados XML.xlsm` para Python (compilado em `.exe` via PyInstaller) com Excel como front-end. Migra a extração de dados de 6 tipos de documentos fiscais XML brasileiros (NFE, CTE, CTE Comp, DI, REINF PF, REINF PJ). MVP focado em NFE (~10.000 arquivos por execução, criticidade fiscal). Critério: combinação equilibrada de performance, paridade de dados e confiabilidade.

Para contexto completo: ver [ROADMAP.md](docs/ROADMAP.md), [RESUMO-EXECUTIVO.md](docs/RESUMO-EXECUTIVO.md), [ARCHITECTURE.md](docs/ARCHITECTURE.md), [DOCUMENTACAO-TECNICA.md](docs/DOCUMENTACAO-TECNICA.md), [MANUAL.md](docs/MANUAL.md) e [docs/04_plan-mode.md](docs/04_plan-mode.md) (histórico do Plan Mode).

---

## 2. Regras de negócio específicas

### 2.1. REQUIRED_COLUMNS — NFE

Colunas obrigatórias no output `.xlsx`. Ordem e nomes definidos em `src/config/nfe.py` constante `NFE_COLUMNS` (106 itens). Mudanças aqui exigem atualizar fixtures e testes.

Validação Fail Fast no parser: se um XML não tiver as tags mínimas que mapeiam para colunas críticas (`nNF`, `chNFe`, `nItem`, `cProd`, `vProd`), o XML é considerado inválido — pulado e logado.

**Tags críticas (parser falha se ausentes):** `nNF`, `chNFe` (ou `infNFe/@Id`), pelo menos um `<det>` com `<prod>`.

### 2.2. RATEIO — coloração condicional

A coluna `RATEIO` (offset 60 no NFE_COLUMNS) é flag derivada:
- `"SIM"` se `infCpl` contém substring `"RATEIO"` (case-insensitive)
- `"NÃO"` caso contrário

No `.xlsx` de saída, células dessa coluna recebem cor de fundo:
- `RGB(221,238,165)` (verde claro) para `"SIM"`
- `RGB(255,59,59)` (vermelho) para `"NÃO"`

Comportamento herdado do VBA legado — preservado por compatibilidade analítica.

### 2.3. CST mapping

Códigos CST (Código de Situação Tributária) para PIS, COFINS, IPI, ICMS são traduzidos para descrição completa via lookup tables em `src/config/nfe.py`:
- `CST_PIS_LOOKUP` — 30 códigos (01-99 não-contíguos)
- `CST_COFINS_LOOKUP` — mesmos 30 códigos do PIS
- `CST_IPI_LOOKUP` — 4 códigos (00, 49, 50, 99)
- `CST_ICMS` — concatenação de `<orig>` + (`<CST>` ou `<CSOSN>`), via função `cst_icms()` em `xml_utils.py`

**Regra de fallback:** código CST não-mapeado retorna o próprio valor cru (não falha). Preserva comportamento do VBA atual no branch `Else`.

### 2.4. Versão NFe suportada

**Apenas v4.00** no MVP. Versões antigas (v3.10, v2.x) e futuras geram **warning no log** mas tentam parsing best-effort com `safe_text` retornando defaults para tags ausentes.

Tags da reforma tributária (IBS/CBS) já mapeadas mesmo que ausentes em XMLs atuais — defaults aplicados via `safe_text`.

### 2.5. Formatação Excel — categorias de coluna

Definidas como `set`s em `src/writer.py`. Para adicionar/remover colunas, edite o conjunto correspondente.

**`DATE_COLUMNS`** (formato `DD/MM/YYYY`):
- `dhEmi`, `dhRecbto`, `dDI`, `dDesemb`
- Valor armazenado: `datetime` (via `parse_date` em `xml_utils.py`). Excel reconhece como data real → filtros por mês/ano funcionam nativamente.

**`MONETARY_COLUMNS`** (formato contábil BR — `R$ 1.234,56` com alinhamento) — **38 colunas**:
- Totais clássicos: `vBCTot`, `vICMSTot`, `vProdTot`, `vFrete`, `vSeg`, `vDesc`, `vII`, `vIPITot`, `vPISTot`, `vCOFINSTot`, `vNF`, `vICMSDeson`, `vICMSDeson_det`, `vFCP`
- Por produto: `vProd`, `vBC_ICMS`, `vICMS`, `vBC_IPI`, `vIPI`, `vBC_PIS`, `vPIS`, `vBC_COFINS`, `vCOFINS`
- IBS/CBS totais (reforma tributária): `IBSCBSTot_vBCIBSCBS`, `IBSCBSTot_vDifUF`, `IBSCBSTot_vDevTribUF`, `IBSCBSTot_vIBSUF`, `IBSCBSTot_vDifMun`, `IBSCBSTot_vDevTribMun`, `IBSCBSTot_vIBSMun`, `IBSCBSTot_vIBS`, `IBSCBSTot_vCredPresIBS`, `IBSCBSTot_vCredPresCondSusIBS`, `IBSCBSTot_vDifCBS`, `IBSCBSTot_vDevTribCBS`, `IBSCBSTot_vCBS`, `IBSCBSTot_vCredPresCBS`, `IBSCBSTot_vCredPresCondSusCBS`
- Valor armazenado: `float` (via `safe_float`) ou string `MISSING` quando tag ausente (via `safe_float_or_missing`). Células com `MISSING` ignoram o `number_format` — aceitável e o cálculo de largura em `_apply_layout` ignora `MISSING` para não contaminar autofit.

**`PERCENT_COLUMNS`** (formato `'0.0000"%"'` — sufixo literal, 4 casas decimais):
- `pICMS`, `pIPI`, `pPIS`, `pCOFINS`, `IBSCBS_pCBS`, `IBSCBS_pIBSUF`, `IBSCBS_pIBSMun`
- ⚠️ Valor armazenado é **decimal cru** (18.0 para 18%) via `safe_aliquota` — `xml_utils.py` foi alterado para **não dividir** por 100 (divergente do VBA legado, decisão consciente). O formato `'0.0000"%"'` apenas adiciona o sufixo "%" literal — não multiplica.
- **Consequência:** quebra paridade VBA nas 7 colunas percentuais (`full_python.xlsx` deixa de bater hash MD5 nelas). Visual no Excel idêntico ao VBA, mas valor cru por trás difere. Comportamento intencional documentado no ROADMAP.md.

**`qCom` (Quantidade Comercializada) NÃO é monetário** — preservar sem formatação contábil (pode vir em Kg, L, UN etc.).

### 2.5.1. Lookups com `vba_default=MISSING`

7 colunas usam `lookup_text(..., vba_default=MISSING)` para garantir que tag ausente devolva a string `MISSING` em vez de célula vazia (divergência consciente do VBA legado, que tinha `If/ElseIf` sem `Else` final nesses campos):

| Coluna | Tag XML | Frequência de ausência |
|---|---|---|
| `mod` | `<mod>` | Rara (NF-e válida sempre tem) |
| `finNFe` | `<finNFe>` | Rara |
| `emitCRT` | `<emit><CRT>` | Rara |
| `modFrete` | `<modFrete>` | Rara |
| `tpEmis` | `<tpEmis>` | Rara |
| `tpViaTransp` | `<DI><tpViaTransp>` | **Comum — só presente em NF-e de importação** |
| `tpIntermedio` | `<DI><tpIntermedio>` | **Comum — só presente em NF-e de importação** |

**Único campo de lookup que NÃO usa `vba_default=MISSING`:** `tpAmb` (`.//tpAmb`) — tinha `Else` final no VBA legado, então retorna o valor cru quando não-mapeado (`vba_default=None`, default da função).

**Consequência:** quebra paridade VBA nessas 7 colunas. `validacao/full_python.xlsx` deixa de bater hash MD5 nelas. Comportamento intencional: o `MISSING` é mais informativo analiticamente do que célula vazia.

### 2.6. Layout visual do `.xlsx`

- **Linha 1:** banner verde claro `D8E4DF`, altura 115pt, reservado para título/identificação visual.
- **Linha 2:** headers em fundo verde escuro `284734`, fonte Calibri 14 negrito branca, altura 35pt, centralizado.
- **Linhas 3+:** dados em Calibri 10 centralizado, altura fixa 20pt.
- **AutoFilter** ativo em `A2:[lastcol][lastrow]`. **Freeze panes** em `A3`.

### 2.7. Política de erro

**Pular + log com motivo.** Princípio "falha local, sucesso global":
- XML malformado / sintaxe inválida → log + skip, continua o lote
- XML válido mas sem `<det>` → log + skip
- Encoding inválido → log + skip
- IO de arquivo (permissão) → log + skip
- Pasta inexistente / vazia → erro fatal (exit 1, JSON `code: NO_FILES`)
- `--output-file` sem permissão → erro fatal (exit 1)

**Proibido `except: pass`.** Toda exceção capturada vai para `logging.exception()` com stack completo.

### 2.8. CT-e — regras específicas

Colunas em `src/config/cte.py` constante `CTE_COLUMNS` (32 itens, espelhando os offsets 0..31 do VBA `RelatórioCT.bas`). Labels em `CTE_LABELS`.

**Tags críticas (Fail Fast — parser pula o arquivo se ausentes):** `infCte` (nó raiz do documento).

**Bifurcação por NFe referenciada.** Diferente da NFe (onde cada `<det>` vira uma linha), no CT-e a unidade de iteração é `<infNFe>` dentro de `<infCTeNorm><infDoc>`:
- N blocos `<infNFe>` → N linhas, idênticas em 31 campos, variando só `chNFe_ref`
- Zero blocos `<infNFe>` → **1 linha** com `chNFe_ref = MISSING`

O caso "zero" é legítimo (transporte sem nota referenciada) e o VBA legado também emitia linha, com string de hifens hardcoded no offset 27.

**Lookups (3):** `MODAL_LOOKUP`, `TPSERV_LOOKUP`, `TOMA_LOOKUP`. Todos usam `vba_default=None` (valor cru quando não-mapeado) — paridade com os `Else` finais do VBA. Tag ausente devolve `MISSING` automaticamente, via `safe_text` interno do `lookup_text`.

#### Divergências intencionais vs VBA legado

| Campo | VBA | Python | Motivo |
|---|---|---|---|
| `toma` | `"Remetente"` (sem prefixo) | `"0 - Remetente"` | Consistência com `MODAL_LOOKUP`/`TPSERV_LOOKUP` |
| `toma` código `4` | cai no `Else` (valor cru) | `"4 - Outros"` | Código previsto em schema, ausente do VBA |
| `vBCUFFim`, `pFCPUFFim`, `vFCPUFFim` | `0` (via `ValidarValores`) | `MISSING` (via `safe_float_or_missing`) | `ICMSUFFim` só existe em CT-e interestadual; `R$ 0,00` seria indistinguível de base realmente zero. Mesmo raciocínio dos 7 lookups da NFe (§ 2.5.1) |
| `pICMS` | dividido por 100 (`ValidarAliquota`) | valor cru (`safe_aliquota`) | Extensão ao CT-e da decisão já tomada na NFe (§ 2.5) |

Consequência: essas colunas não batem hash MD5 com o baseline VBA. Divergências cosméticas ou analiticamente superiores, aceitas conscientemente.

**Campos sem tradução:** `CST` do ICMS sai cru (`safe_text`) — o VBA usava `ValidarTag` sem tabela de lookup.

---

## 3. Convenções específicas do projeto

### 3.1. Defaults

- `MISSING = "-------------------------"` (25 hifens, constante em `src/config/common.py`) — string usada quando tag XML opcional está ausente. Fica em `common` porque é compartilhada por qualquer tipo de documento. Divergência intencional do VBA legado (que usava 23 hifens no `ValidarTag`) — decisão consciente para padronizar placeholders do projeto em múltiplos de 5. Consequência: quebra paridade byte-a-byte com o baseline VBA nas células com tag ausente.

### 3.2. Naming de testes

- `test_<modulo>.py` em `tests/`
- `test_<funcao>_<cenario>` para cada caso (ex: `test_safe_text_tag_ausente`, `test_safe_text_tag_presente_vazia`)

### 3.3. Fixtures

- Sintéticas em `tests/fixtures/` (nunca XMLs reais)
- 3 iniciais no MVP: `nfe_mod55_simple.xml`, `nfe_multi_products.xml`, `nfe_missing_tags.xml`
- Adicionais sob demanda (YAGNI) — ver `docs/04_plan-mode.md` seção 3.4

### 3.4. Output filename

Padrão: `extrator-xmls_nfe_AAAA-MM-DD_HHMMSS.xlsx` em `%USERPROFILE%\Downloads`. Nome construído pelo VBA antes de chamar o `.exe`.

### 3.5. Threshold de paralelismo

Pastas com `<50` arquivos rodam **sequencial** (overhead de spawn de processos não compensa). `>=50` arquivos usam `multiprocessing.Pool(cpu_count() - 1)` — configurável via `--workers`.

---

## 4. Arquivos críticos

| Arquivo                     | Responsabilidade                                             |
| --------------------------- | ------------------------------------------------------------ |
| `src/config/common.py`      | MISSING, helper `lookup()` — compartilhados por todos os tipos |
| `src/config/nfe.py`         | NFE_COLUMNS (106), NFE_LABELS, 11 lookup tables da NFe       |
| `src/config/cte.py`         | CTE_COLUMNS (32), CTE_LABELS, 3 lookup tables do CT-e        |
| `src/utils/xml_utils.py`    | safe_text, safe_float, safe_aliquota, cst_icms, load_nfe_xml |
| `src/parsers/nfe_parser.py` | parse_single_file, parse_folder                              |
| `src/parsers/cte_parser.py` | parse_single_file (bifurcação por infNFe), parse_folder      |
| `src/writer.py`             | write_xlsx (formatação rica via openpyxl)                    |
| `src/main.py`               | argparse + logging condicional + dispatch + JSON             |
| `tests/fixtures/`           | XMLs sintéticos                                              |
| `Legado/RelatórioNFE.bas`   | Referência do código VBA legado                              |
| `Legado/Funções.bas`        | Referência das funções utilitárias VBA                       |

---

## 5. Histórico de decisões

Não duplicar aqui. Decisões registradas em [ROADMAP.md](docs/ROADMAP.md) seção 7 ("Histórico de mudanças do plano") e [docs/04_plan-mode.md](docs/04_plan-mode.md).

---

## 6. Exceções a outros CLAUDE.md

Nenhuma. Este projeto segue integralmente:
- `~/.claude/CLAUDE.md` (global) — TDD, snippets cirúrgicos, anti-alucinação, code review humano
- `0 - Apps/CLAUDE.md` (pasta) — Arquitetura B, IPC via CLI, .xlsm separado, cobertura 70%/90%, fail fast, sem dados sensíveis em log
