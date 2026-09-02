# Walkthrough do módulo NFE — código explicado linha a linha

**Projeto:** Extrator de XMLs Fiscais (`extrator-xmls`)
**Escopo:** exclusivamente o fluxo NFE, concluído e validado em produção com 39.793 XMLs reais (54.856 linhas, 2min12s — números do `ROADMAP.md`, seção 5.1).
**Audiência:** o mantenedor do projeto, para estudo e domínio total do código.
**Estado do código descrito:** `main` do repositório na data desta redação, já com `src/config/` como package (PR #55) e `MISSING` em 25 hifens.

> Documento pedagógico, não normativo. Ele não substitui `ARCHITECTURE.md` (estrutura), `DOCUMENTACAO-TECNICA.md` (decisões e contratos) nem o `CLAUDE.md` do projeto (regras de negócio) — ele **explica o código** que aqueles documentos descrevem por fora.
>
> Todo bloco de código aqui foi copiado literalmente dos arquivos, com os números de linha originais no formato `NNN | código`. Onde uma afirmação depende de comportamento (e não de leitura), ela está marcada como "verificado em execução". Onde o código não deixa a intenção explícita, o texto diz isso em vez de supor.
>
> O módulo CT-e está em desenvolvimento e **não** é coberto aqui.

## Como ler

1. Comece pelo **mapa do fluxo** (seção 1) e pelo **glossário** (seção 2). Sem eles, os `MISSING`, `.//` e `vba_default` espalhados pelo código parecem arbitrários.
2. Siga as seções 3 a 9 na ordem: elas seguem o **caminho de execução**, do clique no Excel à célula salva, não a ordem alfabética dos arquivos.
3. A seção 10 percorre um XML de teste de ponta a ponta, com os valores que cada função devolveu na execução.
4. As seções 11 a 13 são referência: quem chama quem, o que acontece em cada caso de borda, e onde o Python divergiu do VBA de propósito.

---

## Índice

- [1. Mapa do fluxo](#1-mapa-do-fluxo)
- [2. Glossário de convenções](#2-glossário-de-convenções)
- [3. Origem dos argumentos: o front-end VBA](#3-origem-dos-argumentos-o-front-end-vba)
- [4. src/main.py — entry point, CLI e orquestração](#4-srcmainpy--entry-point-cli-e-orquestração)
    - [4.1. Docstring e imports](#41-docstring-e-imports)
    - [4.2. Constantes de logging](#42-constantes-de-logging)
    - [4.3. `_setup_logging` — onde o log vai parar](#43-_setup_logging--onde-o-log-vai-parar)
    - [4.4. `PARSERS` — a tabela de dispatch](#44-parsers--a-tabela-de-dispatch)
    - [4.5. Emissão de resultado: `_RESULT_FILE`, `_emit_json`, `_emit_error`](#45-emissão-de-resultado-_result_file-_emit_json-_emit_error)
    - [4.6. `_build_parser` — a CLI](#46-_build_parser--a-cli)
    - [4.7. `main` — a orquestração, linha a linha](#47-main--a-orquestração-linha-a-linha)
- [5. src/config/common.py — o que é compartilhado por todo tipo de documento](#5-srcconfigcommonpy--o-que-é-compartilhado-por-todo-tipo-de-documento)
- [6. src/config/nfe.py — o contrato de 106 colunas](#6-srcconfignfepy--o-contrato-de-106-colunas)
    - [6.1. Docstring](#61-docstring)
    - [6.2. `NFE_COLUMNS` — a ordem é o contrato](#62-nfe_columns--a-ordem-é-o-contrato)
    - [6.3. As onze lookup tables](#63-as-onze-lookup-tables)
    - [6.4. `NFE_LABELS` — os rótulos do header](#64-nfe_labels--os-rótulos-do-header)
- [7. src/utils/xml_utils.py — a camada de leitura segura](#7-srcutilsxml_utilspy--a-camada-de-leitura-segura)
    - [7.1. Docstring e imports](#71-docstring-e-imports)
    - [7.2. Os namespaces](#72-os-namespaces)
    - [7.3. `_SAFE_PARSER` — o parser endurecido](#73-_safe_parser--o-parser-endurecido)
    - [7.4. `load_xml` — do disco à árvore](#74-load_xml--do-disco-à-árvore)
    - [7.5. `safe_text` — o equivalente de `ValidarTag`](#75-safe_text--o-equivalente-de-validartag)
    - [7.6. `safe_float` — o equivalente de `ValidarValores`](#76-safe_float--o-equivalente-de-validarvalores)
    - [7.7. `safe_aliquota` e `safe_float_or_missing` — dois aliases com contratos diferentes](#77-safe_aliquota-e-safe_float_or_missing--dois-aliases-com-contratos-diferentes)
    - [7.8. `lookup_text` — texto + tradução em uma chamada](#78-lookup_text--texto--tradução-em-uma-chamada)
    - [7.9. Os formatadores de máscara](#79-os-formatadores-de-máscara)
    - [7.10. `parse_date`](#710-parse_date)
    - [7.11. `cst_icms`](#711-cst_icms)
- [8. src/parsers/nfe_parser.py — o núcleo da extração](#8-srcparsersnfe_parserpy--o-núcleo-da-extração)
    - [8.1. Docstring](#81-docstring)
    - [8.2. Imports](#82-imports)
    - [8.3. `_extract_chave` — a chave de acesso](#83-_extract_chave--a-chave-de-acesso)
    - [8.4. `_extract_dh_emi` — compatibilidade com NF-e antiga](#84-_extract_dh_emi--compatibilidade-com-nf-e-antiga)
    - [8.5. `_derive_rateio` — a única coluna calculada](#85-_derive_rateio--a-única-coluna-calculada)
    - [8.6. `_extract_identification` — 26 campos de documento](#86-_extract_identification--26-campos-de-documento)
    - [8.7. `_extract_totals` — o bloco `<ICMSTot>`](#87-_extract_totals--o-bloco-icmstot)
    - [8.8. `_extract_di` — Declaração de Importação](#88-_extract_di--declaração-de-importação)
    - [8.9. `_extract_ibscbs` — a reforma tributária](#89-_extract_ibscbs--a-reforma-tributária)
    - [8.10. `_extract_doc_fields` — a composição](#810-_extract_doc_fields--a-composição)
    - [8.11. `_extract_product_fields` — os campos do item](#811-_extract_product_fields--os-campos-do-item)
    - [8.12. `_empty_row` — o contrato de colunas](#812-_empty_row--o-contrato-de-colunas)
    - [8.13. `parse_single_file` — a unidade de paralelização](#813-parse_single_file--a-unidade-de-paralelização)
    - [8.14. `parse_folder` — varredura, paralelismo e estatísticas](#814-parse_folder--varredura-paralelismo-e-estatísticas)
- [9. src/writer.py — do dict à célula formatada](#9-srcwriterpy--do-dict-à-célula-formatada)
    - [9.1. Docstring e imports](#91-docstring-e-imports)
    - [9.2. Constantes de estilo](#92-constantes-de-estilo)
    - [9.3. As três categorias de coluna](#93-as-três-categorias-de-coluna)
    - [9.4. `write_xlsx` — a orquestração da escrita](#94-write_xlsx--a-orquestração-da-escrita)
    - [9.5. `_write_banner`](#95-_write_banner)
    - [9.6. `_write_headers`](#96-_write_headers)
    - [9.7. `_write_data` — o laço quente](#97-_write_data--o-laço-quente)
    - [9.8. `_apply_rateio_coloring`](#98-_apply_rateio_coloring)
    - [9.9. `_apply_layout` — filtro, painéis e larguras](#99-_apply_layout--filtro-painéis-e-larguras)
- [10. Trace concreto: um XML inteiro, do disco à célula](#10-trace-concreto-um-xml-inteiro-do-disco-à-célula)
    - [10.1. O XML de entrada](#101-o-xml-de-entrada)
    - [10.2. A sequência de chamadas, na ordem real](#102-a-sequência-de-chamadas-na-ordem-real)
    - [10.3. O que cada função devolveu (execução real)](#103-o-que-cada-função-devolveu-execução-real)
- [11. Tabela de rastreabilidade](#11-tabela-de-rastreabilidade)
- [12. Casos de borda e política de erro](#12-casos-de-borda-e-política-de-erro)
- [13. Divergências intencionais do VBA legado](#13-divergências-intencionais-do-vba-legado)
    - [13.1. As 7 colunas percentuais — valor cru em vez de decimal](#131-as-7-colunas-percentuais--valor-cru-em-vez-de-decimal)
    - [13.2. As 7 colunas de lookup com `vba_default=MISSING`](#132-as-7-colunas-de-lookup-com-vba_defaultmissing)
    - [13.3. `MISSING` com 25 hifens em vez de 23](#133-missing-com-25-hifens-em-vez-de-23)
    - [13.4. Divergências que existem no código mas não estão na lista das 14](#134-divergências-que-existem-no-código-mas-não-estão-na-lista-das-14)
- [14. Estado da suite de testes e como reproduzir o trace](#14-estado-da-suite-de-testes-e-como-reproduzir-o-trace)
- [15. Onde continuar a leitura](#15-onde-continuar-a-leitura)

---

## 1. Mapa do fluxo

O caminho completo de um XML, do clique do usuário no Excel até a célula formatada do `.xlsx`. Cada caixa é um bloco de código real; os números entre parênteses são as linhas onde a etapa começa.

```mermaid
flowchart TD
    U[Analista clica Importar NFE] --> VBA[ModProcessar.Btn_ImportarNFE<br/>FileDialog + monta linha de comando]
    VBA -->|CLI: doc-type, input-folder,<br/>output-file, result-file| EXE[extrator-xmls.exe]

    EXE --> M1[main.__main__ 253<br/>multiprocessing.freeze_support]
    M1 --> M2[main.main 180]
    M2 --> M3[_setup_logging 42<br/>define arquivo de log dev/prod]
    M3 --> M4[_build_parser 136<br/>argparse valida os 5 argumentos]
    M4 --> M5{input-folder existe<br/>e é diretório?}
    M5 -->|não| ERR1[_emit_error 124<br/>INPUT_FOLDER_NOT_FOUND<br/>INPUT_NOT_FOLDER → exit 1]
    M5 -->|sim| M6[PARSERS doc-type 79<br/>devolve parse_folder + NFE_COLUMNS]

    M6 --> P1[nfe_parser.parse_folder 358<br/>rglob *.xml + sorted]
    P1 --> P2{workers==1 ou<br/>menos de 50 arquivos?}
    P2 -->|sim| P3[list comprehension sequencial 399]
    P2 -->|não| P4[multiprocessing.Pool.map 401-402<br/>PONTO DE PARALELISMO]
    P3 --> PS[parse_single_file 316]
    P4 --> PS

    subgraph PSF [parse_single_file — executado 1x por XML, em processo próprio quando paralelo]
        PS --> X1[xml_utils.load_xml 65<br/>read_bytes + strip namespace + _SAFE_PARSER]
        X1 --> X2{root is None?}
        X2 -->|sim| E1[retorna rows vazio + motivo]
        X2 -->|não| X3{nNF ausente?}
        X3 -->|sim| E2[retorna rows vazio + motivo]
        X3 -->|não| X4{findall .//det vazio?}
        X4 -->|sim| E3[retorna rows vazio + motivo]
        X4 -->|não| X5[_extract_doc_fields 250<br/>identification + totals + di + ibscbs]
        X5 --> X6[para cada det:<br/>_empty_row 304 → update doc →<br/>update _extract_product_fields 265]
        X6 --> X7[retorna rows, None]
    end

    X7 --> P5[parse_folder agrega 404-415<br/>files_processed / files_failed / error_files]
    E1 --> P5
    E2 --> P5
    E3 --> P5

    P5 --> M7{files_total == 0?}
    M7 -->|sim| ERR2[_emit_error NO_FILES → exit 1]
    M7 -->|não| W1[writer.write_xlsx 118]

    subgraph WR [writer.py]
        W1 --> W2[_write_banner 162<br/>linha 1 + logo]
        W2 --> W3[_write_headers 188<br/>linha 2 com NFE_LABELS]
        W3 --> W4[_write_data 211<br/>linha 3+ com number_format]
        W4 --> W5[_apply_rateio_coloring 242<br/>verde SIM / vermelho NÃO]
        W5 --> W6[_apply_layout 261<br/>AutoFilter, freeze, larguras]
        W6 --> W7[wb.save]
    end

    W7 --> M8{PermissionError / OSError?}
    M8 -->|sim| ERR3[OUTPUT_PERMISSION / OUTPUT_IO_ERROR → exit 1]
    M8 -->|não| M9[_emit_json 100<br/>stdout + result-file]
    M9 --> M10[return 0]
    M10 --> VBA2[VBA lê o JSON, exibe MsgBox<br/>e abre o .xlsx]
```

Três observações que o diagrama esconde:

1. **O paralelismo é por arquivo, não por linha.** `parse_single_file` é a unidade de trabalho; ela nunca conhece as outras. Isso é o que permite `Pool.map` sem lock nenhum.
2. **`write_xlsx` é sempre sequencial e single-process.** Todo o resultado do parsing volta para a memória do processo principal antes da escrita.
3. **Não existe streaming.** As linhas de todos os XMLs ficam em RAM (lista de dicts) até o `wb.save`. O risco de memória está registrado como risco #3 no `ROADMAP.md`.

## 2. Glossário de convenções

Ler esta seção primeiro evita metade das dúvidas nas seções de código.

| Termo | O que significa neste projeto |
| --- | --- |
| `MISSING` | Constante em `src/config/common.py` linha 5: **25 hifens** (`"-------------------------"`). É o valor devolvido quando uma tag XML opcional não existe. Nunca `None`, nunca célula vazia silenciosa. |
| Paridade VBA | O output Python deve reproduzir o output da ferramenta VBA legada célula a célula (inclusive typos de rótulo), para que a validação possa comparar hash MD5 coluna por coluna. Onde se decidiu divergir, a divergência é explícita e registrada (seção 13). |
| `ValidarTag`, `ValidarValores`, `ValidarAliquota`, `CST_ICMS` | As quatro funções utilitárias do VBA legado (`Legado/Funções.bas`) que originaram, respectivamente, `safe_text`, `safe_float`, `safe_aliquota` e `cst_icms`. |
| Comentário bilíngue | Convenção do projeto: identificadores em inglês, explicação em PT-BR e EN quando o "porquê" não é óbvio. Vem do `CLAUDE.md` global (idioma) e do risco #9 do `ROADMAP.md` (mantenedor único). |
| Padrão `(rows, error)` | Toda função de parsing de arquivo devolve uma tupla: lista de linhas e mensagem de erro. Em sucesso: `(rows, None)`. Em falha: `([], "motivo")`. Nunca levanta exceção para o chamador — é isso que permite "falha local, sucesso global". |
| document-level | Campo que vale para a nota inteira (número, emitente, totais). Extraído **uma vez** por XML e repetido em todas as linhas daquele XML. |
| product-level | Campo que varia por item (`<det>`): produto, CFOP, impostos do item. Extraído uma vez por `<det>`. |
| offset | Índice 0-based da coluna. Herdado do VBA, que escrevia com `.Offset(, n)`. `NFE_COLUMNS[n]` é a coluna do offset `n` — a ordem da lista **é** o contrato de layout. |
| lookup table | `dict[str, str]` que substitui uma cadeia `If/ElseIf` do VBA: código fiscal → descrição. Onze delas em `src/config/nfe.py`. |
| Fail Fast | Se uma tag crítica não existe, o arquivo é recusado inteiro em vez de gerar linha parcial. No NFe: `nNF` ausente ou nenhum `<det>`. |
| Falha local, sucesso global | Um XML problemático é pulado, logado e contado em `files_failed`; o lote continua e o exit code final ainda é 0. |
| strip de namespace | A NF-e declara `xmlns="http://www.portalfiscal.inf.br/nfe"`. Esse texto é **removido dos bytes** antes do parse para que buscas sem prefixo funcionem. Mesma solução do VBA (`Legado/RelatórioNFE.bas` linha 219). |
| ElementPath (`.//`) | Os XPath do projeto são resolvidos por `_Element.find()`, que usa **ElementPath**, um subconjunto do XPath. Consequência verificada em execução: `find("//nNF")` levanta `SyntaxError: cannot use absolute path on element`; por isso todo caminho absoluto do VBA (`//nNF`) virou relativo com ponto (`.//nNF`). `//` no meio do caminho funciona e significa "em qualquer nível abaixo" — `find("imposto/IPI//vIPI")` encontra `imposto/IPI/IPITrib/vIPI`, enquanto `find("imposto/IPI/vIPI")` devolve `None`. |
| `<det>` | Elemento da NF-e que representa um item da nota. Um `<det>` = uma linha do relatório. |
| `<infNFe>` | Bloco que carrega o atributo `Id` de onde sai a chave de acesso de 44 dígitos. |
| `<protNFe>` / `<infProt>` | Bloco do protocolo de autorização (SEFAZ): `nProt`, `dhRecbto`, `cStat`, `xMotivo`. Vive fora de `<infNFe>` — é por isso que esses campos são buscados a partir da raiz. |

## 3. Origem dos argumentos: o front-end VBA

O `.exe` nunca é executado por humano. Quem monta a linha de comando é `ModProcessar.bas` (cópia versionada em `_backups/vba/ModProcessar.bas`; o original vive dentro do `.xlsm`). Entender esse arquivo é o que responde "de onde vem cada argumento".

```vb
19 | ' --- Caminho do executavel (atualizar quando migrar para nova versao) ---
20 | Private Const EXE_PATH As String = _
21 |     "S:\CONTROL\FISCAL_REPORTS\10_INTELIGENCIA DE DADOS\1 - Desenvolvimento\0 - Claude\0 - Executaveis\extrator-xmls.exe"
```

- **Linhas 19-21** — `EXE_PATH` é constante **hardcoded**, apontando para o drive de rede. Decisão de segurança: o caminho do executável nunca vem de input do usuário (`DOCUMENTACAO-TECNICA.md` seção 6.4).

```vb
37 | Public Sub Btn_ImportarNFE()
38 |     ProcessarDocumento dtNFE
39 | End Sub
```

- **Linhas 37-39** — o botão "Importar NFE" chama `ProcessarDocumento dtNFE`. Os outros cinco botões chamam `AvisoIndisponivel` (linhas 41-59), o que materializa a decisão de UX "6 botões, habilitação progressiva" (`ROADMAP.md` 3.10).

```vb
136 |     resultFile = Environ$("TEMP") & "\extrator-xmls_result_" & Format$(Now, "yyyymmddhhnnss") & ".json"
137 | 
138 |     cmd = """" & EXE_PATH & """" & _
139 |           " --doc-type " & docType & _
140 |           " --input-folder """ & inputFolder & """" & _
141 |           " --output-file """ & outputFile & """" & _
142 |           " --result-file """ & resultFile & """"
143 | 
144 |     On Error GoTo ExecErro
145 |     ' Run(cmd, 0, True) â janela oculta, aguarda tÃ©rmino. exitCode = 0/1.
146 |     exitCode = wsh.Run(cmd, 0, True)
```

Este é o trecho que produz literalmente os `sys.argv` que o Python vai receber:

- **Linha 136** — `resultFile` é criado em `%TEMP%` com timestamp. Existe porque o `.exe` é compilado `--windowed` (sem console): nesse modo o stdout do processo não tem para onde ir, então o JSON precisa de um segundo canal. É a origem de `--result-file`.
- **Linhas 138-142** — a montagem do comando. Cada path vai **entre aspas duplas** (`""`, escape do VBA) porque os caminhos corporativos têm espaços. Origem de cada argumento do `argparse`:
  - `--doc-type` ← `DocTypeToString(tipo)` (linhas 322-331), que mapeia o enum do botão para as strings `nfe`, `cte`, `cte_comp`, `di`, `reinf_pf`, `reinf_pj` — espelho exato das chaves de `PARSERS` no `main.py`.
  - `--input-folder` ← `SelecionarPastaXML` (linhas 178-188), o `FileDialog` de seleção de pasta. Se o usuário cancelar, o VBA sai antes de executar o `.exe`.
  - `--output-file` ← `MontarCaminhoSaida` (linhas 190-196): `%USERPROFILE%\Downloads\extrator-xmls_<doctype>_<yyyy-mm-dd_HHnnss>.xlsx`. **O nome do arquivo é decisão do VBA, não do Python** — o Python só recebe o caminho pronto (`CLAUDE.md` do projeto, seção 3.4).
  - `--result-file` ← o path temporário da linha 136.
  - `--workers` **não é passado** pelo VBA. O Python usa o default `0` (auto).
- **Linha 146** — `wsh.Run(cmd, 0, True)`: `0` = janela oculta, `True` = espera o término. O retorno é o exit code do Python (`0` ou `1`). Depois disso o VBA lê o JSON do arquivo (linha 149), interpreta com `JsonGet` (linhas 252-316), mostra o MsgBox (208-240) e abre o `.xlsx` (198-202).

Ou seja: o contrato entre os dois mundos é **linha de comando na ida, JSON na volta, exit code como sinal grosso**. Nenhum COM, nenhum `xlwings` — restrição do `CLAUDE.md` de pasta.

---

## 4. src/main.py — entry point, CLI e orquestração

Arquivo de 259 linhas. É o único módulo que conhece todos os outros; nenhum outro módulo importa `main.py`.

### 4.1. Docstring e imports

```python
 1 | """Entry point CLI do extrator de XMLs.
 2 | CLI entry point of the XML extractor.
 3 | 
 4 | Uso:
 5 |     extrator-xmls.exe --doc-type nfe \\
 6 |                       --input-folder "C:\\caminho\\xmls" \\
 7 |                       --output-file "C:\\saida\\relatorio.xlsx" \\
 8 |                       [--workers N]
 9 | 
10 | Saída:
11 |     - Linha JSON única no stdout com status, contagens e tempo decorrido.
12 |     - Logs detalhados em arquivo (path condicional dev/prod).
13 |     - Exit code 0 (sucesso, mesmo com files_failed > 0) ou 1 (falha total).
14 | """
15 | from __future__ import annotations
16 | 
17 | import argparse
18 | import json
19 | import logging
20 | import multiprocessing
21 | import os
22 | import sys
23 | import time
24 | from pathlib import Path
25 | 
26 | from src.config.nfe import NFE_COLUMNS
27 | from src.parsers.nfe_parser import parse_folder as parse_nfe_folder
28 | from src.writer import write_xlsx
```

- **Linhas 1-14** — docstring do módulo. Documenta o uso da CLI e as três formas de saída (JSON no stdout, log em arquivo, exit code). O `\\` dentro da docstring é escape de barra invertida para os paths Windows do exemplo.
- **Linha 15** — `from __future__ import annotations`: faz o Python tratar todas as anotações de tipo como strings (avaliação preguiçosa). É o que permite escrever `Path | None` e `list[str] | None` sem erro em Python 3.10 e sem `Optional`/`Union`.
- **Linha 17** — `argparse`: stdlib, monta a CLI. Usado em `_build_parser` (136).
- **Linha 18** — `json`: stdlib, serializa o dict de resultado em `_emit_json` (109).
- **Linha 19** — `logging`: stdlib, log em arquivo. Configurado em `_setup_logging` (64) e usado em `_emit_json`, `_emit_error` e `main`.
- **Linha 20** — `multiprocessing`: importado **só** por causa de `freeze_support()` na linha 258. O `Pool` propriamente dito é criado dentro do parser, não aqui.
- **Linha 21** — `os`: usado apenas em `os.getenv("USERNAME", ...)` (linha 49), para decidir dev x prod.
- **Linha 22** — `sys`: usado apenas em `sys.exit(main())` (linha 259).
- **Linha 23** — `time`: `time.perf_counter()` nas linhas 212, 214, 222, 224 — relógio monotônico de alta resolução, correto para medir duração (ao contrário de `time.time()`, que pode andar para trás com ajuste de horário).
- **Linha 24** — `Path` de `pathlib`: tipo dos argumentos de caminho. `argparse` recebe `type=Path` e já entrega objetos `Path`, não strings.
- **Linha 26** — `NFE_COLUMNS`: a lista ordenada de 106 colunas, importada de `src/config/nfe.py`. `main.py` não a usa diretamente para nada além de repassá-la ao writer via `PARSERS`.
- **Linha 27** — `parse_folder` é importado **com alias** `parse_nfe_folder`. O alias existe porque cada parser futuro (`cte_parser`, `di_parser`...) exporta uma função com o mesmo nome; sem alias haveria colisão no dicionário `PARSERS`.
- **Linha 28** — `write_xlsx`: única função pública do writer.

Os imports são **absolutos a partir de `src`** (`from src.config.nfe import ...`), não relativos. É convenção do projeto (`DOCUMENTACAO-TECNICA.md` seção 8) e é o que faz `pythonpath = .` no `pytest.ini` e `pathex` do PyInstaller funcionarem sem gambiarra de `sys.path`.

### 4.2. Constantes de logging

```python
30 | # ─────────────────────────────────────────────────────────────────────
31 | # Logging — path condicional dev/prod (skill pipeline-corporativo)
32 | # Logging — conditional dev/prod path (pipeline-corporativo skill)
33 | # ─────────────────────────────────────────────────────────────────────
34 | PROJECT_NAME = "extrator-xmls"
35 | DEV_USER = "bruno.krieger"
36 | LOG_ROOT_NETWORK = (
37 |     r"S:\CONTROL\FISCAL_REPORTS\10_INTELIGENCIA DE DADOS\1 - Desenvolvimento"
38 |     r"\0 - Claude\2 - Logs"
39 | )
```

- **Linha 34** — `PROJECT_NAME` é usado como nome do arquivo de log e como subpasta na rede.
- **Linha 35** — `DEV_USER` é o `USERNAME` do mantenedor. Constante de comparação, não de credencial.
- **Linhas 36-39** — raiz de logs na rede. Prefixo `r` (raw string) para que as barras invertidas do caminho UNC não sejam interpretadas como escapes. As duas strings adjacentes são concatenadas pelo compilador — é só quebra de linha para respeitar o limite de coluna.

### 4.3. `_setup_logging` — onde o log vai parar

```python
42 | def _setup_logging() -> str:
43 |     """Configura logging com path dev local ou prod em rede.
44 |     Configures logging with dev (local) or prod (network) path.
45 | 
46 |     Returns:
47 |         Caminho do arquivo de log usado.
48 |     """
49 |     current_user = os.getenv("USERNAME", "desconhecido")
50 |     venv_present = Path(".venv").exists()
51 | 
52 |     if current_user == DEV_USER and venv_present:
53 |         log_path = f"{PROJECT_NAME}.log"  # dev local
54 |     else:
55 |         log_dir = Path(LOG_ROOT_NETWORK) / PROJECT_NAME / current_user
56 |         try:
57 |             log_dir.mkdir(parents=True, exist_ok=True)
58 |             log_path = str(log_dir / f"{PROJECT_NAME}.log")
59 |         except OSError:
60 |             # Falha de rede / permissão → fallback local na pasta do .exe
61 |             # Network/permission failure → fallback to local folder
62 |             log_path = f"{PROJECT_NAME}.log"
63 | 
64 |     logging.basicConfig(
65 |         filename=log_path,
66 |         level=logging.INFO,
67 |         format="%(asctime)s - %(levelname)s - %(name)s - %(message)s",
68 |         datefmt="%Y-%m-%d %H:%M:%S",
69 |         encoding="utf-8",
70 |         force=True,
71 |     )
72 |     return log_path
```

Chamada por: `main()`, linha 191 — **antes de qualquer outra coisa**, para que até falha de argparse deixe rastro. Retorna: o caminho do log, que entra no JSON final (linha 248) para o usuário saber onde procurar.

- **Linha 49** — `os.getenv("USERNAME", "desconhecido")`: variável de ambiente do Windows. O default `"desconhecido"` evita `None` no `Path` da linha 55 (concatenar `None` levantaria `TypeError`).
- **Linha 50** — `Path(".venv").exists()`: heurística de ambiente de desenvolvimento. É avaliada **relativa ao diretório de trabalho atual**, não à pasta do script — só é verdadeira quando se roda do repositório.
- **Linhas 52-53** — dev: log local, no diretório corrente.
- **Linhas 55-58** — prod: `S:\...\2 - Logs\extrator-xmls\<usuario>\extrator-xmls.log`. Um diretório por usuário evita dois analistas escrevendo no mesmo arquivo. `mkdir(parents=True, exist_ok=True)` cria a árvore inteira e não reclama se já existe.
- **Linhas 59-62** — se a rede cair ou faltar permissão (`OSError` cobre `PermissionError`, `FileNotFoundError` de share indisponível etc.), o log volta a ser local. Nota: aqui **não** há `logging.error`, porque o logging ainda não está configurado — o `except` só troca o destino. É o único ponto do projeto em que uma exceção é absorvida sem log, e a razão é essa ordem de inicialização.
- **Linhas 64-71** — `basicConfig`:
  - `filename` → handler de arquivo (não há handler de console; em build `--windowed` não haveria console mesmo).
  - `level=logging.INFO` → decisão do `ROADMAP.md` 3.5 (INFO no MVP).
  - `format` inclui `%(name)s`, que é o logger do módulo (`src.parsers.nfe_parser`, `src.writer`...), permitindo saber a origem de cada linha.
  - `encoding="utf-8"` → sem isso, o Windows usaria cp1252 e mensagens com acento poderiam quebrar.
  - `force=True` → remove handlers já instalados antes de configurar. Importante em teste (onde `main` pode ser chamado várias vezes no mesmo processo) e sob PyInstaller.

### 4.4. `PARSERS` — a tabela de dispatch

```python
75 | # ─────────────────────────────────────────────────────────────────────
76 | # Dispatch — preparado para futuros tipos de documento
77 | # Dispatch — ready for future document types
78 | # ─────────────────────────────────────────────────────────────────────
79 | PARSERS = {
80 |     "nfe": (parse_nfe_folder, NFE_COLUMNS),
81 |     # Futuros / Future:
82 |     # "cte": (parse_cte_folder, CTE_COLUMNS),
83 |     # "cte_comp": (parse_cte_comp_folder, CTE_COMP_COLUMNS),
84 |     # "di": (parse_di_folder, DI_COLUMNS),
85 |     # "reinf_pf": (parse_reinf_pf_folder, REINF_PF_COLUMNS),
86 |     # "reinf_pj": (parse_reinf_pj_folder, REINF_PJ_COLUMNS),
87 | }
```

- **Linha 79-87** — dicionário `str → (função, lista de colunas)`. É consultado em dois lugares:
  1. **Linha 146**, `choices=sorted(PARSERS.keys())`: o argparse só aceita os tipos registrados aqui. Hoje isso significa que `--doc-type cte` é rejeitado com erro de uso e exit code 2 (comportamento padrão do argparse), sem chegar ao nosso código.
  2. **Linha 209**, `parse_fn, columns = PARSERS[args.doc_type]`: o desempacotamento da tupla. `parse_fn` é chamada na linha 213; `columns` é repassada ao writer na linha 223.
- As linhas 81-86 são comentário, não código. Documentam o formato esperado de cada entrada futura — adicionar um tipo é uma linha aqui mais os passos da seção 9 da `DOCUMENTACAO-TECNICA.md`.

Este dicionário é a razão de o `main.py` não ter nenhum `if doc_type == "nfe"`. Trocar `if/elif` por tabela é o mesmo princípio aplicado às lookup tables de CST.

### 4.5. Emissão de resultado: `_RESULT_FILE`, `_emit_json`, `_emit_error`

```python
 90 | # ─────────────────────────────────────────────────────────────────────
 91 | # Saída JSON — protocolo VBA ↔ Python
 92 | # JSON output — VBA ↔ Python protocol
 93 | # ─────────────────────────────────────────────────────────────────────
 94 | 
 95 | # Global setado em `main()` antes dos primeiros emits.
 96 | # Global set in `main()` before first emits.
 97 | _RESULT_FILE: Path | None = None
 98 | 
 99 | 
100 | def _emit_json(payload: dict) -> None:
101 |     """Emite JSON com o resultado em duas vias:
102 |     1. Stdout (build `--console` / desenvolvimento)
103 |     2. Arquivo apontado por `--result-file` (build `--windowed`, onde stdout some)
104 | 
105 |     Emits result JSON via two channels:
106 |     1. Stdout (--console / dev builds)
107 |     2. File pointed to by `--result-file` (--windowed builds, where stdout is null)
108 |     """
109 |     text = json.dumps(payload, ensure_ascii=False)
110 |     try:
111 |         print(text)
112 |     except (OSError, ValueError) as exc:
113 |         # Stdout indisponível (build --windowed) — arquivo cobre; registra p/ diagnóstico.
114 |         # Stdout unavailable (--windowed build) — file covers; log for diagnostics.
115 |         logging.debug("Falha ao escrever no stdout: %s", exc)
116 |     if _RESULT_FILE is not None:
117 |         try:
118 |             _RESULT_FILE.parent.mkdir(parents=True, exist_ok=True)
119 |             _RESULT_FILE.write_text(text, encoding="utf-8")
120 |         except OSError as exc:
121 |             logging.error("Falha ao gravar result-file %s: %s", _RESULT_FILE, exc)
122 | 
123 | 
124 | def _emit_error(code: str, message: str) -> int:
125 |     """Emite JSON de erro fatal e retorna exit code 1.
126 |     Emits fatal error JSON and returns exit code 1."""
127 |     logging.error("%s: %s", code, message)
128 |     _emit_json({"status": "error", "code": code, "message": message})
129 |     return 1
```

- **Linha 97** — `_RESULT_FILE` é estado global de módulo, inicializado como `None` e setado em `main()` (linha 195) a partir de `args.result_file`. É global porque `_emit_json` e `_emit_error` são chamadas de vários pontos e passar o path por parâmetro em todas as seis chamadas de erro seria ruído. O tipo `Path | None` só é válido como anotação por causa do `from __future__ import annotations` da linha 15.
- **Linha 109** — `json.dumps(payload, ensure_ascii=False)`: `ensure_ascii=False` mantém acentos legíveis (`"Pasta não encontrada"`) em vez de `\u00e3`. O VBA lê esse texto com `JsonGet`, que não decodifica escapes unicode — se fosse `True`, o MsgBox mostraria lixo.
- **Linhas 110-115** — via 1: `print`. O `try/except (OSError, ValueError)` cobre o caso `--windowed`, em que `sys.stdout` pode estar fechado/nulo e `print` levanta erro. Note que a exceção **é logada** (`logging.debug`) — nada de `except: pass`, proibido pelo `CLAUDE.md`.
- **Linhas 116-121** — via 2: arquivo. `mkdir(parents=True, exist_ok=True)` na pasta pai garante que o diretório existe (o VBA usa `%TEMP%`, que sempre existe, mas a função não depende disso). Falha aqui é `logging.error`, não exceção: se o JSON não puder ser gravado, o processo ainda termina com o exit code correto.
- **Linhas 124-129** — `_emit_error` faz três coisas em ordem: loga (`code: message`), emite o JSON de erro e **retorna 1**. O padrão de uso é `return _emit_error(...)` (linhas 203, 206, 217, 226, 229), o que faz o valor virar o exit code de `main` sem `raise` nenhum. O JSON de erro tem forma diferente do de sucesso: `status`, `code`, `message` — é o que o VBA espera em `ExibirRelatorioErro`.

### 4.6. `_build_parser` — a CLI

```python
132 | # ─────────────────────────────────────────────────────────────────────
133 | # CLI / argparse
134 | # ─────────────────────────────────────────────────────────────────────
135 | 
136 | def _build_parser() -> argparse.ArgumentParser:
137 |     """Monta o parser argparse com os argumentos da CLI.
138 |     Builds the argparse parser with the CLI arguments."""
139 |     parser = argparse.ArgumentParser(
140 |         prog="extrator-xmls",
141 |         description="Extrator de dados de XMLs fiscais brasileiros para .xlsx",
142 |     )
143 |     parser.add_argument(
144 |         "--doc-type",
145 |         required=True,
146 |         choices=sorted(PARSERS.keys()),
147 |         help="Tipo de documento a processar (MVP: nfe)",
148 |     )
149 |     parser.add_argument(
150 |         "--input-folder",
151 |         required=True,
152 |         type=Path,
153 |         help="Pasta contendo XMLs (escaneada recursivamente)",
154 |     )
155 |     parser.add_argument(
156 |         "--output-file",
157 |         required=True,
158 |         type=Path,
159 |         help="Caminho do .xlsx de saída",
160 |     )
161 |     parser.add_argument(
162 |         "--workers",
163 |         type=int,
164 |         default=0,
165 |         help="Workers paralelos. 0 = auto (cpu_count - 1); 1 = sequencial.",
166 |     )
167 |     parser.add_argument(
168 |         "--result-file",
169 |         type=Path,
170 |         default=None,
171 |         help="Caminho onde gravar JSON com resultado (necessário em build --windowed onde stdout vai a /dev/null). Se omitido, JSON sai apenas no stdout.",
172 |     )
173 |     return parser
```

Chamada por: `main()`, linha 194, na forma `_build_parser().parse_args(argv)`. Ter a construção do parser numa função separada (em vez de inline em `main`) é o que permite testar a CLI sem executar o pipeline.

Argumento por argumento:

- **Linhas 143-148 — `--doc-type`**: `required=True`; `choices=sorted(PARSERS.keys())` (hoje: `["nfe"]`). Origem: enum do botão VBA. Se vier valor fora da lista, o argparse aborta o processo com exit code 2 e mensagem de uso — antes de qualquer log nosso.
- **Linhas 149-154 — `--input-folder`**: `required=True`, `type=Path` (o argparse aplica `Path(valor)` e entrega um objeto pronto). Origem: `FileDialog` do VBA. O help documenta o comportamento que mais surpreende: a pasta é varrida **recursivamente** (decisão do Plan Mode, `docs/04_plan-mode.md`).
- **Linhas 155-160 — `--output-file`**: `required=True`, `type=Path`. Origem: `MontarCaminhoSaida` do VBA. O Python não inventa nome nem extensão; se vier um caminho sem pasta existente, quem cria é o writer (`output_path.parent.mkdir`, `writer.py` linha 137).
- **Linhas 161-166 — `--workers`**: opcional, `type=int`, `default=0`. Três faixas de valor, interpretadas em `parse_folder` (linhas 393-396): `0` = auto (`cpu_count() - 1`), `1` = força sequencial, `>1` = tamanho do pool. Não há validação de valor negativo aqui — `-5` chegaria a `parse_folder`, cairia em `sequential = workers == 1 or ...` como `False` e depois em `Pool(processes=-5)`, que levanta `ValueError`. Não está explícito no código nenhuma proteção contra isso; na prática o VBA nunca passa `--workers`.
- **Linhas 167-172 — `--result-file`**: opcional, `default=None`. Se omitido, `_RESULT_FILE` fica `None` e o JSON sai só no stdout. O help explica exatamente por que ele existe (build `--windowed`).

### 4.7. `main` — a orquestração, linha a linha

```python
180 | def main(argv: list[str] | None = None) -> int:
181 |     """Orquestra a execução: parse de args, extração, escrita e emissão do JSON.
182 |     Orchestrates the run: arg parsing, extraction, writing and JSON emission.
183 | 
184 |     Args:
185 |         argv: lista de argumentos CLI; `None` usa `sys.argv`.
186 | 
187 |     Returns:
188 |         Exit code: 0 em sucesso (mesmo com `files_failed` > 0); 1 em falha fatal.
189 |     """
190 |     global _RESULT_FILE
191 |     log_path = _setup_logging()
192 |     logging.info("=== Início da execução ===")
193 | 
194 |     args = _build_parser().parse_args(argv)
195 |     _RESULT_FILE = args.result_file
196 |     logging.info(
197 |         "doc-type=%s input=%s output=%s workers=%s",
198 |         args.doc_type, args.input_folder, args.output_file, args.workers,
199 |     )
```

- **Linha 180** — assinatura: `argv: list[str] | None = None`. Quando `None`, o `parse_args` usa `sys.argv[1:]`. O parâmetro existe para permitir chamada programática em teste (`main(["--doc-type", "nfe", ...])`).
- **Linha 190** — `global _RESULT_FILE`: declaração obrigatória para **atribuir** ao global na linha 195 (sem ela, o Python criaria uma variável local).
- **Linha 191** — configura o logging e guarda o caminho para o JSON final.
- **Linha 192** — marca o início no log. Serve de separador entre execuções, já que o arquivo é append.
- **Linha 194** — constrói o parser e faz o parse dos argumentos. Se algo estiver errado, o argparse encerra o processo aqui mesmo.
- **Linha 195** — publica o `--result-file` no global, **antes** de qualquer possível `_emit_error`. A ordem importa: se a validação da linha 202 falhar, o JSON de erro já tem para onde ir.
- **Linhas 196-199** — loga os parâmetros efetivos. Note o que **não** é logado: nada do conteúdo dos XMLs. A regra do `ROADMAP.md` 3.5 é "nome de arquivo e tipo de erro, nunca valor de tag".

```python
201 |     # Validação da pasta de entrada / Input folder validation
202 |     if not args.input_folder.exists():
203 |         return _emit_error("INPUT_FOLDER_NOT_FOUND",
204 |                            f"Pasta não encontrada: {args.input_folder}")
205 |     if not args.input_folder.is_dir():
206 |         return _emit_error("INPUT_NOT_FOLDER",
207 |                            f"Path não é diretório: {args.input_folder}")
208 | 
209 |     parse_fn, columns = PARSERS[args.doc_type]
210 | 
211 |     # Parsing
212 |     t0 = time.perf_counter()
213 |     rows, stats = parse_fn(args.input_folder, workers=args.workers)
214 |     elapsed_parse = time.perf_counter() - t0
215 | 
216 |     if stats["files_total"] == 0:
217 |         return _emit_error("NO_FILES",
218 |                            f"Nenhum .xml encontrado em {args.input_folder}")
```

- **Linhas 202-204** — a pasta não existe → `INPUT_FOLDER_NOT_FOUND`, exit 1. Acontece com `S:` desconectado ou pasta renomeada entre o `FileDialog` e a execução.
- **Linhas 205-207** — o caminho existe mas é arquivo, não diretório → `INPUT_NOT_FOLDER`. Só é alcançável por chamada manual da CLI; o `FileDialog` do VBA não permite selecionar arquivo.
- **Linha 209** — o dispatch. `parse_fn` = `parse_nfe_folder`; `columns` = `NFE_COLUMNS`.
- **Linha 212** — `t0` do parsing.
- **Linha 213** — **a chamada central do programa**. `args.input_folder` é um `Path`; `workers=args.workers` é o int do argparse. O retorno é a tupla `(rows, stats)`: `rows` é uma lista de dicts com 106 chaves cada; `stats` é o dicionário de contagens.
- **Linha 214** — duração do parsing.
- **Linhas 216-218** — `files_total == 0` significa que o `rglob` não achou nenhum `.xml`. É tratado como **erro fatal** (exit 1, `NO_FILES`), não como sucesso com zero linhas — decisão registrada no `CLAUDE.md` do projeto (seção 2.7): pasta vazia é erro do usuário, e gerar um `.xlsx` vazio seria pior que avisar. Note que essa checagem vem **depois** do parse: `parse_folder` já retorna cedo quando a lista é vazia (linhas 389-390), então não há custo.

```python
220 |     # Escrita / Writing
221 |     try:
222 |         t0 = time.perf_counter()
223 |         rows_written = write_xlsx(rows, args.output_file, columns, doc_type=args.doc_type)
224 |         elapsed_write = time.perf_counter() - t0
225 |     except PermissionError as exc:
226 |         return _emit_error("OUTPUT_PERMISSION",
227 |                            f"Sem permissão para escrever {args.output_file}: {exc}")
228 |     except OSError as exc:
229 |         return _emit_error("OUTPUT_IO_ERROR",
230 |                            f"Erro de IO ao escrever {args.output_file}: {exc}")
231 | 
232 |     elapsed_total = elapsed_parse + elapsed_write
233 |     logging.info(
234 |         "Concluído: %d arquivos processados, %d falhas, %d linhas em %.2fs",
235 |         stats["files_processed"], stats["files_failed"], rows_written, elapsed_total,
236 |     )
```

- **Linha 222** — `t0` da escrita, sobrescrevendo a variável. Não há problema porque `elapsed_parse` já foi calculado.
- **Linha 223** — `write_xlsx(rows, args.output_file, columns, doc_type=args.doc_type)`. Os quatro argumentos: as linhas extraídas, o caminho de saída vindo do VBA, a ordem de colunas vinda do `PARSERS`, e o tipo de documento — este último é usado pelo writer para nomear a aba (`ws.title = doc_type.upper()`) e para decidir se aplica a coloração de RATEIO. Retorna a contagem de linhas escritas.
- **Linhas 225-227** — `PermissionError` é o caso clássico: o `.xlsx` de uma execução anterior está aberto no Excel. Vira `OUTPUT_PERMISSION` com a mensagem original anexada, exit 1.
- **Linhas 228-230** — `OSError` cobre o resto (disco cheio, caminho inválido, share caído). A ordem importa: `PermissionError` é subclasse de `OSError`, então o `except` específico precisa vir antes — se estivesse depois, nunca seria alcançado.
- **Linha 232** — tempo total = parse + escrita. Não inclui o setup de logging nem o argparse.
- **Linhas 233-236** — log de conclusão com as quatro métricas.

```python
238 |     _emit_json({
239 |         "status": "ok",
240 |         "doc_type": args.doc_type,
241 |         "files_total": stats["files_total"],
242 |         "files_processed": stats["files_processed"],
243 |         "files_failed": stats["files_failed"],
244 |         "error_files": stats["error_files"],
245 |         "rows_written": rows_written,
246 |         "elapsed_seconds": round(elapsed_total, 2),
247 |         "output": str(args.output_file),
248 |         "log": log_path,
249 |     })
250 |     return 0
251 | 
252 | 
253 | if __name__ == "__main__":
254 |     # CRÍTICO no Windows: sem isso, cada worker do multiprocessing re-executa
255 |     # o .exe inteiro como programa principal → fork bomb infinita.
256 |     # CRITICAL on Windows: without this, every multiprocessing worker re-runs
257 |     # the entire .exe as main program → infinite fork bomb.
258 |     multiprocessing.freeze_support()
259 |     sys.exit(main())
```

- **Linhas 238-249** — o JSON de sucesso. Cada chave e quem a consome no VBA:
  - `status: "ok"` → `ProcessarDocumento` (linha 110 do .bas) decide entre sucesso e erro.
  - `doc_type`, `output`, `log` → exibidos/usados para abrir o arquivo.
  - `files_total`, `files_processed`, `files_failed` → vêm de `stats`, direto do parser; aparecem no MsgBox.
  - `error_files` → lista de até 50 strings `"nome.xml: motivo"`. É a única chave que é array; o `JsonGet` do VBA **não** trata arrays, e por isso ela não é exibida no MsgBox — fica para o log e para inspeção manual.
  - `rows_written` → retorno de `write_xlsx`, ou seja, `len(rows)`.
  - `elapsed_seconds` → arredondado em 2 casas com `round`.
- **Linha 250** — `return 0`. Este é o ponto crucial da política de erro: **exit 0 mesmo com `files_failed > 0`**. Um lote de 39.793 XMLs com 13 falhas é sucesso.
- **Linha 253** — `if __name__ == "__main__":` — só executa quando o módulo é o programa principal.
- **Linhas 254-258** — `multiprocessing.freeze_support()`. O comentário registra o porquê: no Windows, `multiprocessing` usa o método *spawn*, que reexecuta o executável para criar cada worker. Dentro de um `.exe` PyInstaller, sem `freeze_support()`, cada worker reexecutaria o programa inteiro do zero — fork bomb. O bug foi encontrado em validação real (`ROADMAP.md`, histórico 2026-05-06). Precisa estar **antes** de `main()`.
- **Linha 259** — `sys.exit(main())`: o valor de retorno de `main` vira o exit code que o `wsh.Run` do VBA recebe.

---

## 5. src/config/common.py — o que é compartilhado por todo tipo de documento

Arquivo de 31 linhas, sem imports. Contém exatamente dois símbolos, e a razão de existir é organizacional: quando `src/config.py` foi quebrado no package `src/config/` (PR #55), tudo que não é específico da NFe veio para cá, de modo que `cte.py`, `di.py` etc. possam reusar sem importar constantes da NFe.

```python
1 | # ─────────────────────────────────────────────────────────────────────
2 | # Default value for missing XML tags
3 | # Valor padrão para tags XML ausentes
4 | # ─────────────────────────────────────────────────────────────────────
5 | MISSING = "-------------------------"
```

- **Linha 5** — `MISSING = "-------------------------"`. **Exatamente 25 hifens** (verificado em execução: `len(MISSING) == 25`). O VBA legado usava 23 (`Legado/Funções.bas` linha 8); a mudança para 25 foi consciente, para padronizar placeholders do projeto em múltiplos de 5 (`CLAUDE.md` do projeto, seção 3.1; commit `92230dc`). Consequência: as células com tag ausente não batem byte a byte com o baseline VBA. Quem consome `MISSING`:
  - `xml_utils.safe_text` como `default` (linha 100)
  - `xml_utils.safe_float_or_missing` como `default` (linha 164)
  - `xml_utils.lookup_text`, tanto no `safe_text` interno quanto como valor de `vba_default` (linha 203)
  - `xml_utils._format_digits` e `parse_date`, como valor a **não** transformar (linhas 230 e 272)
  - `nfe_parser._extract_dh_emi`, como sentinela de "tenta a tag antiga" (linha 80)
  - `writer._apply_layout`, como valor a ignorar no cálculo de largura (linha 304)

```python
 7 | # ─────────────────────────────────────────────────────────────────────
 8 | # Helper / Auxiliar
 9 | # ─────────────────────────────────────────────────────────────────────
10 | def lookup(table: dict[str, str], value: str, default: str | None = None) -> str:
11 |     """Retorna o valor mapeado em `table`. Comportamento configurável quando não mapeado.
12 |     Returns mapped value from `table`. Configurable behavior when unmapped.
13 | 
14 |     Args:
15 |         table: dicionário de mapeamento código → descrição
16 |         value: código a procurar
17 |         default: o que retornar se não mapeado.
18 |             - `None` (padrão) → retorna o próprio `value` cru (VBA com `Else` final)
19 |             - `""` ou outra string → retorna a string fornecida (VBA sem `Else` final;
20 |               "bug-by-design" do legado em campos como mod, finNFe, modFrete, etc.)
21 | 
22 |     Preserva paridade exata com o VBA legado por campo.
23 |     Preserves exact parity with legacy VBA per field.
24 |     """
25 |     if value is None:
26 |         return default if default is not None else ""
27 |     s = str(value)
28 |     if default is None:
29 |         return table.get(s, s)
30 |     return table.get(s, default)
```

`lookup` é o coração da substituição das ~600 linhas de `If/ElseIf` do VBA. Chamada por: **apenas** `xml_utils.lookup_text` (linha 203) — nenhum parser a chama direto.

- **Linha 10** — assinatura. `table: dict[str, str]` é a lookup table (ex.: `CST_PIS_LOOKUP`); `value: str` é o código lido do XML; `default: str | None = None` é o comportamento de fallback.
- **Linhas 11-24** — a docstring explica o contrato de três estados do `default`, que é o que preserva paridade **por campo** com o VBA. Vale reler: no VBA, algumas cadeias `If/ElseIf` terminavam com `Else` (devolvendo o valor cru) e outras não (deixando a célula vazia). O parâmetro `default` reproduz essa diferença sem duplicar código.
- **Linhas 25-26** — `value is None`: guarda defensiva. Devolve `default` se ele foi informado, senão `""`. Na prática o `value` que chega de `lookup_text` nunca é `None` (o `safe_text` já garante string), mas a função é pública e o guarda evita `str(None) == "None"` virar chave de busca.
- **Linha 27** — `s = str(value)` normaliza para string. Necessário porque as chaves das tabelas são strings (`"55"`, `"01"`) e um chamador poderia passar int.
- **Linhas 28-29** — `default is None` → `table.get(s, s)`: código não mapeado **devolve a si mesmo**. É a tradução do `Else` final do VBA e a regra de fallback do `CLAUDE.md` seção 2.3 ("código CST não-mapeado retorna o próprio valor cru, não falha").
- **Linha 30** — com `default` informado → `table.get(s, default)`: código não mapeado devolve o default. Como o `lookup_text` passa `MISSING` como `value` quando a tag não existe, e `MISSING` nunca é chave de nenhuma tabela, essa mesma linha atende dois casos distintos: "tag ausente" e "código desconhecido".

O detalhe fino que costuma passar batido: `default=""` e `default=None` **não** são a mesma coisa aqui. `None` é "devolva o valor cru"; `""` é "devolva vazio". A checagem é `is None`, não truthiness — se fosse `if not default:`, a string vazia cairia no mesmo ramo do `None` e o comportamento "bug-by-design" do VBA seria impossível de reproduzir.

---

## 6. src/config/nfe.py — o contrato de 106 colunas

Arquivo de 389 linhas, também sem imports (é dado puro). Três blocos: a ordem das colunas, as onze lookup tables, e os rótulos PT-BR do header.

### 6.1. Docstring

```python
 1 | """Constantes e tabelas de lookup específicas da NFe.
 2 | NFe-specific constants and lookup tables.
 3 | 
 4 | Contém:
 5 | - Lista ordenada das 106 colunas do output NFE (NFE_COLUMNS)
 6 | - Mapeamento chave técnica → label PT-BR do header do xlsx (NFE_LABELS)
 7 | - 11 lookup tables de códigos fiscais (CST PIS/COFINS/IPI, modalidades, etc)
 8 | 
 9 | Símbolos compartilhados por todos os tipos de documento (MISSING, helper
10 | `lookup()`) estão em `src.config.common`.
11 | """
```

A última frase é a regra de organização do package: qualquer coisa compartilhada vai para `common.py`.

### 6.2. `NFE_COLUMNS` — a ordem é o contrato

A lista tem 106 strings e sua **ordem** define: (a) a ordem das colunas no `.xlsx`; (b) a correspondência com os `.Offset(, n)` do VBA legado. `NFE_COLUMNS[n]` é o offset `n` do VBA.

```python
13 | # ─────────────────────────────────────────────────────────────────────
14 | # NFE columns — order matches VBA legado offsets 0..105
15 | # Colunas NFE — ordem corresponde aos offsets 0..105 do VBA legado
16 | # ─────────────────────────────────────────────────────────────────────
17 | NFE_COLUMNS: list[str] = [
18 |     # 0..15 — Identificação, emitente, destinatário
19 |     "nNF",
20 |     "dhEmi",
21 |     "dhRecbto",
22 |     "chNFe",
23 |     "nItem",
24 |     "mod",
25 |     "cUF",
26 |     "natOp",
27 |     "finNFe",
28 |     "emitCNPJ",
29 |     "emitxNome",
30 |     "emitIE",
31 |     "emitCRT",
32 |     "destCNPJ",
33 |     "destxNome",
34 |     "destIE",
```

- **Linha 17** — `NFE_COLUMNS: list[str] = [`. Anotação explícita de tipo, apesar de óbvia — convenção do projeto.
- **Linha 18** — comentário de bloco marcando os offsets 0..15. Os comentários de faixa existem para que uma inserção acidental no meio da lista seja visível na revisão.
- **Linhas 19-34** — 16 colunas: identificação da nota (offsets 0-8), emitente (9-12), destinatário (13-15). Comparando com o VBA: `nNF` é `.Offset(, 0)` (linha 241 do `.bas`), `dhEmi` é `.Offset(, 1)` (249), `chNFe` é `.Offset(, 3)` (251), e assim por diante.

```python
35 |     # 16..23 — Produto
36 |     "xProd",
37 |     "cProd",
38 |     "NCM",
39 |     "CEST",
40 |     "CFOP",
41 |     "vProd",
42 |     "qCom",
43 |     "uCom",
44 |     # 24..27 — ICMS
45 |     "CST_ICMS",
46 |     "vBC_ICMS",
47 |     "pICMS",
48 |     "vICMS",
49 |     # 28..32 — IPI
50 |     "cEnq",
51 |     "CST_IPI",
52 |     "vBC_IPI",
53 |     "pIPI",
54 |     "vIPI",
55 |     # 33..36 — PIS
56 |     "CST_PIS",
57 |     "vBC_PIS",
58 |     "pPIS",
59 |     "vPIS",
60 |     # 37..40 — COFINS
61 |     "CST_COFINS",
62 |     "vBC_COFINS",
63 |     "pCOFINS",
64 |     "vCOFINS",
```

- **Linhas 36-43** — produto (offsets 16-23): descrição, código, NCM, CEST, CFOP, valor, quantidade, unidade.
- **Linhas 45-48** — ICMS do item (24-27).
- **Linhas 50-54** — IPI do item (28-32). `cEnq` (código de enquadramento legal) abre o bloco.
- **Linhas 56-59** — PIS do item (33-36).
- **Linhas 61-64** — COFINS do item (37-40).

Note o padrão repetido em ICMS/IPI/PIS/COFINS: CST, base de cálculo, alíquota, valor. Essa regularidade é o que permite as três categorias de formatação do writer cobrirem todos eles com poucos conjuntos.

```python
65 |     # 41..53 — Totais
66 |     "vBCTot",
67 |     "vICMSTot",
68 |     "vICMSDeson",
69 |     "vFCP",
70 |     "vProdTot",
71 |     "vFrete",
72 |     "vSeg",
73 |     "vDesc",
74 |     "vII",
75 |     "vIPITot",
76 |     "vPISTot",
77 |     "vCOFINSTot",
78 |     "vNF",
79 |     # 54..61 — Transporte e protocolo
80 |     "modFrete",
81 |     "nProt",
82 |     "cStat",
83 |     "xMotivo",
84 |     "vICMSDeson_det",
85 |     "cBenef",
86 |     "RATEIO",
87 |     "tpAmb",
```

- **Linhas 66-78** — totais do documento (offsets 41-53), todos vindos do bloco `<total><ICMSTot>`. Repare no sufixo `Tot` para desambiguar do campo homônimo do item: `vICMSTot` (offset 42, total) x `vICMS` (offset 27, do item).
- **Linhas 80-87** — transporte e protocolo (54-61): `modFrete`, os quatro campos do protocolo SEFAZ, `vICMSDeson_det`, `cBenef`, `RATEIO` e `tpAmb`. `RATEIO` é a única coluna **derivada** (não existe tag equivalente no XML) e está no offset 60, exatamente como no VBA (linha 680 do `.bas`).

```python
 88 |     # 62..74 — Declaração de Importação (DI)
 89 |     "nDI",
 90 |     "dDI",
 91 |     "xLocDesemb",
 92 |     "UFDesemb",
 93 |     "dDesemb",
 94 |     "tpViaTransp",
 95 |     "vAFRMM",
 96 |     "tpIntermedio",
 97 |     "DI_CNPJ",
 98 |     "cExportador",
 99 |     "nAdicao",
100 |     "nSeqAdic",
101 |     "cFabricante",
102 |     # 75 — Tipo de emissão
103 |     "tpEmis",
```

- **Linhas 89-101** — Declaração de Importação (offsets 62-74). Só é preenchido em NF-e de importação; nas demais, todos os 13 campos vêm `MISSING`.
- **Linha 103** — `tpEmis` (offset 75), sozinho no seu bloco porque é onde o VBA o colocou (linha 798 do `.bas`), entre a DI e o IBS/CBS. A ordem é herança, não escolha de design.

```python
104 |     # 76..88 — IBS/CBS por item (reforma tributária)
105 |     "IBSCBS_CST",
106 |     "IBSCBS_cClassTrib",
107 |     "IBSCBS_vBC",
108 |     "IBSCBS_pIBSUF",
109 |     "IBSCBS_vDevTribUF",
110 |     "IBSCBS_vIBSUF",
111 |     "IBSCBS_pIBSMun",
112 |     "IBSCBS_vDevTribMun",
113 |     "IBSCBS_vIBSMun",
114 |     "IBSCBS_vIBS",
115 |     "IBSCBS_pCBS",
116 |     "IBSCBS_vDevTribCBS",
117 |     "IBSCBS_vCBS",
118 |     # 89..103 — IBS/CBS totalizadores
119 |     "IBSCBSTot_vBCIBSCBS",
120 |     "IBSCBSTot_vDifUF",
121 |     "IBSCBSTot_vDevTribUF",
122 |     "IBSCBSTot_vIBSUF",
123 |     "IBSCBSTot_vDifMun",
124 |     "IBSCBSTot_vDevTribMun",
125 |     "IBSCBSTot_vIBSMun",
126 |     "IBSCBSTot_vIBS",
127 |     "IBSCBSTot_vCredPresIBS",
128 |     "IBSCBSTot_vCredPresCondSusIBS",
129 |     "IBSCBSTot_vDifCBS",
130 |     "IBSCBSTot_vDevTribCBS",
131 |     "IBSCBSTot_vCBS",
132 |     "IBSCBSTot_vCredPresCBS",
133 |     "IBSCBSTot_vCredPresCondSusCBS",
134 |     # 104..105 — Informações adicionais
135 |     "infAdFisco",
136 |     "infCpl",
137 | ]
```

- **Linhas 105-117** — IBS/CBS por item (offsets 76-88) — campos da reforma tributária.
- **Linhas 119-133** — IBS/CBS totalizadores (offsets 89-103).
- **Linhas 135-136** — informações adicionais (104-105). Este par é o alvo da `[CORREÇÃO CRÍTICA 3]` documentada no VBA (linhas 858-861 do `.bas`): as duas gravavam no offset 104 e a segunda sobrescrevia a primeira.

```python
138 | assert len(NFE_COLUMNS) == 106, f"NFE_COLUMNS deve ter 106 itens, tem {len(NFE_COLUMNS)}"
```

- **Linha 138** — `assert len(NFE_COLUMNS) == 106`. Uma asserção em tempo de import: se alguém adicionar ou remover uma coluna sem atualizar o número, o programa **não sobe**. É teste de contrato barato, e a mensagem já diz quantos itens foram encontrados. Vale notar que `python -O` desabilitaria asserts; o projeto não usa `-O` (o `.spec` do PyInstaller tem `optimize=0`).

### 6.3. As onze lookup tables

Cada uma substitui uma cadeia `If/ElseIf` do VBA. A regra geral: chave é **string** (mesmo quando o código é numérico no XML), valor é a descrição exatamente como o VBA a escrevia.

```python
141 | # ─────────────────────────────────────────────────────────────────────
142 | # Lookup tables — replace VBA if/elseif chains
143 | # Tabelas de lookup — substituem cadeias if/elseif do VBA
144 | # ─────────────────────────────────────────────────────────────────────
145 | 
146 | MOD_LOOKUP: dict[str, str] = {
147 |     "55": "55 (NF-e)",
148 |     "65": "65 (NFC-e)",
149 | }
150 | 
151 | FIN_NFE_LOOKUP: dict[str, str] = {
152 |     "1": "1 - NFe Normal",
153 |     "2": "2 - NFe Complementar",
154 |     "3": "3 - NFe de Ajuste",
155 |     "4": "4 - Devolução/Retorno",
156 | }
157 | 
158 | CRT_LOOKUP: dict[str, str] = {
159 |     "1": "1 - Simples Nacional",
160 |     "2": "2 - Simples Nacional - Excesso de Sublimite de Receita Bruta",
161 |     "3": "3 - Regime Normal",
162 | }
163 | 
164 | CST_IPI_LOOKUP: dict[str, str] = {
165 |     "00": "00 - Entrada com Recuperação de Crédito",
166 |     "49": "49 - Outras Entradas",
167 |     "50": "50 - Saída Tributada",
168 |     "99": "99 - Outras Saídas",
169 | }
```

- **Linhas 146-149** — `MOD_LOOKUP`: modelo do documento. Equivale às linhas 254-262 do `.bas`, que comparavam `.Text = 55` (comparação numérica implícita do VBA). Aqui a chave é `"55"` string, porque `safe_text` devolve string. Consumida em `nfe_parser` linha 98.
- **Linhas 151-156** — `FIN_NFE_LOOKUP`: finalidade da emissão. VBA linhas 267-283. Consumida em `nfe_parser` linha 101.
- **Linhas 158-162** — `CRT_LOOKUP`: regime tributário do emitente. VBA 289-301. Consumida em `nfe_parser` linha 105.
- **Linhas 164-169** — `CST_IPI_LOOKUP`: quatro códigos apenas. VBA 323-343 — e essa cadeia **tinha** `Else` final (linha 341 do `.bas`), razão pela qual `nfe_parser` linha 287 a chama **sem** `vba_default`.

```python
171 | # CST PIS — 30 códigos não-contíguos. CST COFINS usa exatamente as mesmas descrições.
172 | # CST PIS — 30 non-contiguous codes. CST COFINS uses identical descriptions.
173 | CST_PIS_LOOKUP: dict[str, str] = {
174 |     "01": "01 - Operação Tributável - Alíquota Normal",
175 |     "02": "02 - Operação Tributável - Alíquota Diferenciada",
176 |     "03": "03 - Operação Tributável - Base de Calculo = Quantidade Vendida x Alíquota por Unidade de Produto",
177 |     "04": "04 - Operação Tributável - Tributação Monofásica",
178 |     "05": "05 - Operação Tributável (ST)",
179 |     "06": "06 - Operação Tributável - Alíquota Zero",
180 |     "07": "07 - Operação Isenta da Contribuição",
181 |     "08": "08 - Operação Sem Incidência da Contribuição",
182 |     "09": "09 - Operação com Suspensão da Contribuição",
183 |     "49": "49 - Outras Operações de Saída",
184 |     "50": "50 - Operação com Direito a Crédito Tributada no Mercado Interno",
185 |     "51": "51 - Operação com Direito a Crédito NÃO Tributada no Mercado Interno",
186 |     "52": "52 - Operação com Direito a Crédito - Receita de Exportação",
187 |     "53": "53 - Operação com Direito a Crédito - Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno",
188 |     "54": "54 - Operação com Direito a Crédito - Vinculada a Receitas Tributadas no Mercado Interno e de Exportação",
189 |     "55": "55 - Operação com Direito a Crédito - Vinculada a Receitas Não-Tributadas no Mercado Interno e de Exportação",
190 |     "56": "56 - Operação com Direito a Crédito - Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno, e de Exportação",
191 |     "60": "60 - Crédito Presumido - Operação de Aquisição Vinculada Exclusivamente a Receita Tributada no Mercado Interno",
192 |     "61": "61 - Crédito Presumido - Operação de Aquisição Vinculada Exclusivamente a Receita Não-Tributada no Mercado Interno",
193 |     "62": "62 - Crédito Presumido - Operação de Aquisição Vinculada Exclusivamente a Receita de Exportação",
194 |     "63": "63 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno",
195 |     "64": "64 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Tributadas no Mercado Interno e de Exportação",
196 |     "65": "65 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Não-Tributadas no Mercado Interno e de Exportação",
197 |     "66": "66 - Crédito Presumido - Operação de Aquisição Vinculada a Receitas Tributadas e Não-Tributadas no Mercado Interno, e de Exportação",
198 |     "67": "67 - Crédito Presumido - Outras Operações",
199 |     "70": "70 - Operação de Aquisição sem Direito a Crédito",
200 |     "71": "71 - Operação de Aquisição com Isenção",
201 |     "72": "72 - Operação de Aquisição com Suspensão",
202 |     "73": "73 - Operação de Aquisição a Alíquota Zero",
203 |     "74": "74 - Operação de Aquisição sem Incidência da Contribuição",
204 |     "75": "75 - Operação de Aquisição por Substituição Tributária",
205 |     "98": "98 - Outras Operações de Entrada",
206 |     "99": "99 - Outras Operações",
207 | }
```

- **Linhas 173-207** — `CST_PIS_LOOKUP` (os códigos não são contíguos: 01-09, 49-56, 60-67, 70-75, 98, 99). Substitui as linhas 349-485 do `.bas` — 137 linhas de `If/ElseIf` viram um dicionário. Consumida em `nfe_parser` linha 292, sem `vba_default` (o VBA tinha `Else` na linha 483).
- O comentário das linhas 171-172 diz "30 códigos", mas a contagem real do dicionário é **33** (medida em execução: `len(CST_PIS_LOOKUP) == 33`). Divergência de comentário, não de comportamento — o mesmo número desatualizado aparece no `CLAUDE.md` do projeto, seção 2.3.

```python
209 | # CST COFINS — quase idêntico ao PIS, mas o VBA legado tem 2 typos genuínos
210 | # que devem ser preservados para paridade exata: CST 08 e 09 com "contribuição"
211 | # em minúsculo (e CST 09 com "suspensão" minúsculo).
212 | # CST COFINS — almost identical to PIS, but legacy VBA has 2 genuine typos
213 | # that must be preserved for exact parity: CST 08 and 09 with lowercase
214 | # "contribuição" (and CST 09 with lowercase "suspensão").
215 | CST_COFINS_LOOKUP: dict[str, str] = {
216 |     **CST_PIS_LOOKUP,
217 |     "08": "08 - Operação Sem Incidência da contribuição",
218 |     "09": "09 - Operação com suspensão da contribuição",
219 | }
```

- **Linhas 215-219** — `CST_COFINS_LOOKUP` é construída com **unpacking** de `CST_PIS_LOOKUP` (`**CST_PIS_LOOKUP`) e sobrescreve duas chaves. Isso é DRY levado a sério: a tabela do COFINS é idêntica à do PIS **exceto** em dois typos genuínos do VBA (linhas 521 e 525 do `.bas`: "contribuição" e "suspensão" em minúsculo). Como as chaves repetidas ganham o último valor, as linhas 217-218 vencem o conteúdo herdado.
- Por que preservar typo? Porque paridade é comparação de string. Um `"C"` maiúsculo aqui quebraria o hash MD5 da coluna na validação contra o baseline.

```python
221 | MOD_FRETE_LOOKUP: dict[str, str] = {
222 |     "0": "0- Contratação do Frete por Conta do Remetente (CIF)",
223 |     "1": "1- Contratação do Frete por Conta do Destinatário/Remetente (FOB)",
224 |     "2": "2- Contratação do Frete por Conta de Terceiros",
225 |     "3": "3- Transporte Próprio por Conta do Remetente",
226 |     "4": "4- Transporte Próprio por Conta do Destinatário",
227 |     "9": "9- Sem Ocorrência de Transporte",
228 | }
229 | 
230 | TP_AMB_LOOKUP: dict[str, str] = {
231 |     "1": "1 - Produção",
232 |     "2": "2 - Homologação",
233 | }
234 | 
235 | TP_VIA_TRANSP_LOOKUP: dict[str, str] = {
236 |     "1": "1 - Marítima",
237 |     "2": "2 - Fluvial",
238 |     "3": "3 - Lacustre",
239 |     "4": "4 - Aérea",
240 |     "5": "5 - Postal",
241 |     "6": "6 - Ferroviaria",
242 |     "7": "7 - Rodoviária",
243 |     "8": "8 - Conduto / Rede Transmissão",
244 |     "9": "9 - Meios Próprios",
245 |     "10": "10 - Entrada / Saída Ficta",
246 |     "11": "11 - Courier",
247 |     "12": "12 - Em Mãos",
248 |     "13": "13 - Por Reboque",
249 | }
250 | 
251 | TP_INTERMEDIO_LOOKUP: dict[str, str] = {
252 |     "0": "0 - Operação Sem Intermediador",
253 |     "1": "1 - Operação em Site ou Plataforma de Terceiros",
254 |     "2": "2 - Operação Não Presencial (INTERNET)",
255 |     "3": "3 - Operação Não Presencial (TELEATENDIMENTO)",
256 |     "4": "4 - NFC-e e Operação com Entrega em Domicílio",
257 |     "9": "9 - Operação Não Presencial (OUTROS)",
258 | }
259 | 
260 | TP_EMIS_LOOKUP: dict[str, str] = {
261 |     "1": "1 - Emissão Normal (não em contingência)",
262 |     "2": "2 - Contingência FS-IA, com impressão do DANFE em formulário de segurança",
263 |     "3": "3 - Contingência SCAN (Sistema de Contingência do Ambiente Nacional)",
264 |     "4": "4 - Contingência DPEC (Declaração Prévia da Emissão em Contingência)",
265 |     "5": "5 - Contingência FS-DA, com impressão do DANFE em formulário de segurança",
266 |     "6": "6 - Contingência SVC-AN (SEFAZ Virtual de Contingência do AN)",
267 |     "7": "7 - Contingência SVC-RS (SEFAZ Virtual de Contingência do RS)",
268 | }
```

- **Linhas 221-228** — `MOD_FRETE_LOOKUP`. Repare que as descrições usam `"0- Contratação..."` (sem espaço antes do hífen), diferente do padrão `"1 - ..."` das outras tabelas. É cópia fiel do VBA (linhas 640-670 do `.bas`). Consumida em `nfe_parser` linhas 109-111.
- **Linhas 230-233** — `TP_AMB_LOOKUP`: produção x homologação. VBA 690-702, com `Else` final na linha 700 — é **a única** tabela consumida com `vba_default=None` no parser (linha 120).
- **Linhas 235-249** — `TP_VIA_TRANSP_LOOKUP`, 13 vias de transporte (campo da DI). VBA 710-762. A descrição `"6 - Ferroviaria"` está sem acento, igual ao legado.
- **Linhas 251-258** — `TP_INTERMEDIO_LOOKUP`, 6 códigos (0-4 e 9). VBA 766-790.
- **Linhas 260-268** — `TP_EMIS_LOOKUP`, 7 tipos de emissão/contingência. VBA 798-826.

### 6.4. `NFE_LABELS` — os rótulos do header

```python
271 | # ─────────────────────────────────────────────────────────────────────
272 | # Mapeamento técnico → label PT-BR usado no header do .xlsx final
273 | # Technical key → PT-BR label used in final .xlsx header
274 | #
275 | # Os labels foram extraídos do output VBA legado e devem ser preservados
276 | # EXATAMENTE como estão (incluindo typos como "Destinatério", espaços
277 | # extras, e "vCredpress") para manter paridade visual com o sistema atual.
278 | # ─────────────────────────────────────────────────────────────────────
```

O comentário das linhas 274-277 é a regra mais importante do arquivo: os rótulos foram **extraídos do output VBA** e devem ser preservados exatamente, typos incluídos. Sem isso, a comparação de header entre o `.xlsx` novo e o antigo falha e o usuário final percebe a troca de ferramenta pelo cabeçalho.

```python
279 | NFE_LABELS: dict[str, str] = {
280 |     "nNF": "Número da NF",
281 |     "dhEmi": "Data de Emissão",
282 |     "dhRecbto": "Data de Recebimento",
283 |     "chNFe": "Chave de Acesso",
284 |     "nItem": "Número do Item",
285 |     "mod": "Cód Modelo da Nfe",
286 |     "cUF": "Código da UF",
287 |     "natOp": "Natureza da Operação",
288 |     "finNFe": "Finalidade da Emissão da Nfe",
289 |     "emitCNPJ": "CNPJ Emitente",
290 |     "emitxNome": "Razão Social Emitente",
291 |     "emitIE": "IE Emitente",
292 |     "emitCRT": "CRT Emitente",
293 |     "destCNPJ": "CNPJ Destinatário",
294 |     "destxNome": "Razão Social Destinatério",  # typo herdado do VBA
295 |     "destIE": "IE Destinatário",
296 |     "xProd": "Descrição do Produto",
297 |     "cProd": "Código do Produto",
298 |     "NCM": "NCM",
299 |     "CEST": "CEST",
300 |     "CFOP": "CFOP",
301 |     "vProd": "Valor do Produto",
302 |     "qCom": "Quantidade Comercial ",  # espaço extra herdado do VBA
303 |     "uCom": "Unidade de Medida",
304 |     "CST_ICMS": "CST ICMS",
305 |     "vBC_ICMS": "Base de Cálculo ICMS (Produto)",
306 |     "pICMS": "Alíquota ICMS (Produto)",
307 |     "vICMS": "Valor ICMS (Produto)",
308 |     "cEnq": "Código de Enquadramento Legal do IPI",
309 |     "CST_IPI": "CST_IPI",
310 |     "vBC_IPI": "Base de Cálculo IPI (Produto)",
311 |     "pIPI": "Alíquota IPI (Produto)",
312 |     "vIPI": "Valor IPI (Produto)",
313 |     "CST_PIS": "CST_PIS",
314 |     "vBC_PIS": "Base de Cálculo PIS (Produto)",
315 |     "pPIS": "Alíquota PIS (Produto)",
316 |     "vPIS": "Valor PIS (Produto)",
317 |     "CST_COFINS": "CST_COFINS",
318 |     "vBC_COFINS": "Base de Cálculo COFINS (Produto)",
319 |     "pCOFINS": "Alíquota COFINS (Produto)",
320 |     "vCOFINS": "Valor COFINS (Produto)",
```

- **Linha 279** — `NFE_LABELS: dict[str, str]`: mapeia chave técnica (a mesma de `NFE_COLUMNS`) → rótulo PT-BR.
- **Linha 294** — `"Razão Social Destinatério"`: typo herdado, sinalizado com comentário inline.
- **Linha 302** — `"Quantidade Comercial "`: **espaço extra no fim**, também herdado. Um `.strip()` "de limpeza" aqui quebraria paridade.
- **Linhas 305-307, 310-312, etc.** — os rótulos do item terminam com "(Produto)" para diferenciar dos totais da nota, que dizem "TOTAL da Nfe". É essa distinção que evita o erro analítico de somar a coluna errada.

```python
321 |     "vBCTot": "Base de Cálculo ICMS TOTAL da Nfe",
322 |     "vICMSTot": "Valor ICMS TOTAL da NFe",
323 |     "vICMSDeson": "Valor ICMS Desoneração",
324 |     "vFCP": "Valor ICMS FCP",
325 |     "vProdTot": "Valor TOTAL dos Produtos",
326 |     "vFrete": "Valor do Frete",
327 |     "vSeg": "Valor TOTAL do Seguro",
328 |     "vDesc": "Valor do Desconto",
329 |     "vII": "Valor do Imposto de Importação",
330 |     "vIPITot": "Valor TOTAL do IPI",
331 |     "vPISTot": "Valor TOTAL do PIS",
332 |     "vCOFINSTot": "Valor TOTAL COFINS",
333 |     "vNF": "Valor TOTAL da NFe",
334 |     "modFrete": "Modalidade do Frete",
335 |     "nProt": "Número do Protocolo da NFe",
336 |     "cStat": "Código do Status da Mensagem Enviada",
337 |     "xMotivo": "Descrição do Status do Serviço Solicitado",
338 |     "vICMSDeson_det": "Valor do ICMS de Desoneração",
339 |     "cBenef": "Código do Benefício Fiscal",
340 |     "RATEIO": "Rateio de Navio?",
341 |     "tpAmb": "Ambiente de Transmissão",
342 |     "nDI": "Num. DI",
343 |     "dDI": "Data DI",
344 |     "xLocDesemb": "Local Desembarque",
345 |     "UFDesemb": "UF Desembarque",
346 |     "dDesemb": "Data Desembarque",
347 |     "tpViaTransp": "Via de Transporte",
348 |     "vAFRMM": "Valor AFRMM",
349 |     "tpIntermedio": "Intermediador",
350 |     "DI_CNPJ": "CNPJ",
351 |     "cExportador": "Código do Exportador",
352 |     "nAdicao": "Num. Adição",
353 |     "nSeqAdic": "Num. Seq. Adicional",
354 |     "cFabricante": "Código do Fabricante Estrangeiro",
355 |     "tpEmis": "Tipo Emissão",
```

- **Linhas 321-333** — rótulos dos totais. Note a inconsistência de grafia herdada: "Nfe", "NFe" e "NF-e" convivem (linhas 321, 322, 333).
- **Linha 340** — `"RATEIO": "Rateio de Navio?"` — é aqui que se descobre o significado de negócio da coluna derivada: marcar notas de rateio de frete de navio.
- **Linha 350** — `"DI_CNPJ": "CNPJ"`. O rótulo é ambíguo no Excel (existem outras três colunas de CNPJ), mas é o rótulo do legado; a chave técnica é que desambigua no código.

```python
356 |     "IBSCBS_CST": "CST (IBS)",
357 |     "IBSCBS_cClassTrib": "Class. Tributo (IBS)",
358 |     "IBSCBS_vBC": "Base de Cálculo (IBS)",
359 |     "IBSCBS_pIBSUF": "Pibsuf - IBS UF (IBS)",
360 |     "IBSCBS_vDevTribUF": "vDevTrib - IBS UF(IBS)",
361 |     "IBSCBS_vIBSUF": "vIBSUF - IBS UF (IBS)",
362 |     "IBSCBS_pIBSMun": "pIBSMun - IBS MUN (IBS)",
363 |     "IBSCBS_vDevTribMun": "vDevTrib - IBS MUN (IBS)",
364 |     "IBSCBS_vIBSMun": "vIBSmun - IBS MUN (IBS)",
365 |     "IBSCBS_vIBS": "vIBS (IBS)",
366 |     "IBSCBS_pCBS": "pCBS (CBS)",
367 |     "IBSCBS_vDevTribCBS": "vDevTrib (CBS)",
368 |     "IBSCBS_vCBS": "vCBS (CBS)",
369 |     "IBSCBSTot_vBCIBSCBS": "vBCICSCBS (IBS TOT)",  # typo herdado
370 |     "IBSCBSTot_vDifUF": "vDIF - IBS UF (IBS TOT)",
371 |     "IBSCBSTot_vDevTribUF": "vDevTrib - IBS UF (IBS TOT)",
372 |     "IBSCBSTot_vIBSUF": "vIBSUF - IBS UF (IBS TOT)",
373 |     "IBSCBSTot_vDifMun": "vDif (IBS TOT)",
374 |     "IBSCBSTot_vDevTribMun": "vDevTrib - IBS MUN (IBS TOT)",
375 |     "IBSCBSTot_vIBSMun": "vIBSMun - IBS MUN (IBS TOT)",
376 |     "IBSCBSTot_vIBS": "vIBS (IBS TOT)",
377 |     "IBSCBSTot_vCredPresIBS": "vCredPres (IBS TOT)",
378 |     "IBSCBSTot_vCredPresCondSusIBS": "vCredPresCondSus (IBS TOT)",
379 |     "IBSCBSTot_vDifCBS": "vDif - CBS (IBS TOT)",
380 |     "IBSCBSTot_vDevTribCBS": "vDevTrib - CBS (IBS TOT)",
381 |     "IBSCBSTot_vCBS": "vCBS - CBS (IBS TOT)",
382 |     "IBSCBSTot_vCredPresCBS": "vCredpres - CBS (IBS TOT)",  # case inconsistente herdado
383 |     "IBSCBSTot_vCredPresCondSusCBS": "vCredPressCondSus - CBS (IBS TOT)",  # typo herdado
384 |     "infAdFisco": "Informações Adicionais de Interesse do Fisco da NF-e",
385 |     "infCpl": "Informações Complementares de Interesse do Contribuinte. ",  # espaço extra herdado
386 | }
```

- **Linhas 356-368** — rótulos IBS/CBS por item. A grafia é irregular de propósito (`"Pibsuf - IBS UF (IBS)"`, `"vDevTrib - IBS UF(IBS)"` sem espaço antes do parêntese) — cópia do legado.
- **Linhas 369, 382, 383** — três typos marcados por comentário: `"vBCICSCBS"` (deveria ser vBCIBSCBS), `"vCredpres"` (case inconsistente) e `"vCredPressCondSus"` (S dobrado).
- **Linha 385** — `"Informações Complementares de Interesse do Contribuinte. "`: ponto final **e** espaço no fim.

```python
387 | assert len(NFE_LABELS) == 106, f"NFE_LABELS deve ter 106 itens, tem {len(NFE_LABELS)}"
388 | assert set(NFE_LABELS.keys()) == set(NFE_COLUMNS), "NFE_LABELS não cobre todas as NFE_COLUMNS"
```

- **Linha 387** — garante 106 rótulos.
- **Linha 388** — garante que os conjuntos de chaves são **idênticos**. Esta é a asserção que realmente protege o writer: `_write_headers` faz `NFE_LABELS.get(col_name, col_name)`, ou seja, cairia silenciosamente na chave técnica se faltasse um rótulo. A asserção transforma esse silêncio em falha de import.

---

## 7. src/utils/xml_utils.py — a camada de leitura segura

Arquivo de 300 linhas. É o módulo mais reusado do projeto: tudo aqui é genérico por design, para servir aos parsers futuros. Nenhuma função aqui conhece a NFe especificamente — nem mesmo `cst_icms`, que só assume a existência de um nó com bloco `imposto/ICMS`.

### 7.1. Docstring e imports

```python
 1 | """Utilitários de parsing XML — equivalentes Python das funções VBA legadas.
 2 | XML parsing utilities — Python equivalents of legacy VBA functions.
 3 | 
 4 | Mapeamento VBA → Python:
 5 | - ValidarTag(node, xpath)       → safe_text(node, xpath)
 6 | - ValidarValores(node, xpath)   → safe_float(node, xpath)
 7 | - ValidarAliquota(node, xpath)  → safe_aliquota(node, xpath)
 8 | - CST_ICMS(node)                → cst_icms(node)
 9 | - (LoadXML + Replace namespace) → load_xml(filepath, namespace_bytes)
10 | """
11 | 
12 | from __future__ import annotations
13 | 
14 | import logging
15 | from datetime import datetime
16 | from pathlib import Path
17 | from typing import Callable
18 | 
19 | from lxml import etree
20 | 
21 | from src.config.common import MISSING, lookup
22 | 
23 | log = logging.getLogger(__name__)
```

- **Linhas 1-10** — a docstring é uma **tabela de tradução VBA → Python**. Ela é a chave de leitura do módulo: cada função aqui existe porque uma função VBA existia.
- **Linha 12** — `from __future__ import annotations`, mesmo motivo do `main.py`: permite `etree._Element | None` como anotação.
- **Linha 14** — `logging` para o logger de módulo.
- **Linha 15** — `datetime` de `datetime`: usado só em `parse_date` (linha 277), via `datetime.strptime`.
- **Linha 16** — `Path`: só na anotação de `load_xml` (o `read_bytes` da linha 81 é método do objeto recebido).
- **Linha 17** — `Callable` de `typing`: usado na anotação do parâmetro `mask` de `_format_digits` (linha 220). É o que documenta que ali entra uma função, não um dado.
- **Linha 19** — `from lxml import etree`: **a única dependência externa** deste módulo. `lxml` é libxml2 compilado em C — a escolha está justificada em `ARCHITECTURE.md` seção 6 (10-50x mais rápido que MSXML2 do VBA).
- **Linha 21** — importa `MISSING` e `lookup` de `src.config.common`. Note a direção da dependência: utils → config, nunca o contrário. `config` não importa nada.
- **Linha 23** — `log = logging.getLogger(__name__)`: logger nomeado `src.utils.xml_utils`. Aparece no `%(name)s` do formato definido em `main._setup_logging`, o que permite distinguir no log um aviso do parser de um aviso do writer.

### 7.2. Os namespaces

```python
25 | # Namespace padrão da NF-e v4.00. Removido antes do parse para que XPath sem
26 | # prefixo funcione (mesmo padrão usado pelo VBA legado).
27 | # NF-e v4.00 default namespace. Stripped before parse so prefix-less XPath
28 | # works (same approach used by legacy VBA).
29 | NFE_NS_BYTES = b' xmlns="http://www.portalfiscal.inf.br/nfe"'
30 | 
31 | # Namespace padrão da CT-e v4.00. Removido antes do parse para que XPath sem
32 | # prefixo funcione (mesmo padrão usado pelo VBA legado).
33 | # CT-e v4.00 default namespace. Stripped before parse so prefix-less XPath
34 | # works (same approach used by legacy VBA).
35 | CTE_NS_BYTES = b' xmlns="http://www.portalfiscal.inf.br/cte"'
```

- **Linha 29** — `NFE_NS_BYTES = b' xmlns="http://www.portalfiscal.inf.br/nfe"'`. É `bytes` (prefixo `b`), não `str`, porque o strip é feito antes da decodificação, direto sobre os bytes lidos do disco (linha 88). Repare no **espaço inicial** dentro da string: ele faz parte do que se remove, senão sobraria um espaço duplo no XML resultante. É a tradução exata da linha 219 do `.bas`.
- **Linha 35** — `CTE_NS_BYTES`, mesmo padrão para o CT-e. Está aqui porque `load_xml` recebe o namespace como parâmetro — a generalização feita para não duplicar a função por tipo de documento.

### 7.3. `_SAFE_PARSER` — o parser endurecido

```python
37 | # Parser hardened contra ataques XML (XXE, billion laughs / quadratic blowup).
38 | # Hardened parser against XML attacks (XXE, billion laughs / quadratic blowup).
39 | #
40 | # Defesas / Defenses:
41 | # - resolve_entities=False → bloqueia expansão de entidades internas (billion laughs)
42 | #                          → blocks internal entity expansion (billion laughs)
43 | # - no_network=True       → bloqueia fetch de DTD/entidade externa via http(s)
44 | #                          → blocks external DTD/entity fetch via http(s)
45 | # - load_dtd=False        → não carrega DTD declarado externamente
46 | #                          → does not load externally declared DTD
47 | # - dtd_validation=False  → não valida contra DTD (NFe usa XSD, não DTD)
48 | #                          → does not validate against DTD (NFe uses XSD, not DTD)
49 | # - huge_tree=False       → limita árvore para evitar DoS por memória
50 | #                          → limits tree size to prevent memory DoS
51 | #
52 | # NFe v4.00 não usa entidades internas nem DTD externo, então essas restrições
53 | # não afetam parsing de XMLs legítimos (validado por testes de regressão).
54 | # NFe v4.00 does not use internal entities or external DTD, so these restrictions
55 | # do not affect parsing of legitimate XMLs (validated by regression tests).
56 | _SAFE_PARSER = etree.XMLParser(
57 |     resolve_entities=False,
58 |     no_network=True,
59 |     load_dtd=False,
60 |     dtd_validation=False,
61 |     huge_tree=False,
62 | )
```

Instância **única de módulo** (criada uma vez no import), usada por `load_xml` na linha 91.

- **Linhas 37-55** — o comentário documenta cada defesa e o motivo. Vale ler como registro de decisão: veio da revisão de segurança da Fase 9 (`ROADMAP.md`, 2026-05-07), que identificou vulnerabilidade real de *billion laughs*.
- **Linha 57** — `resolve_entities=False`: entidades internas (`<!ENTITY x "...">`) não são expandidas. Bloqueia billion laughs / quadratic blowup, em que um XML de poucos KB expande para gigabytes.
- **Linha 58** — `no_network=True`: proíbe o parser de buscar DTD/entidade externa via http(s). Bloqueia XXE com exfiltração.
- **Linha 59** — `load_dtd=False`: não carrega DTD declarado externamente.
- **Linha 60** — `dtd_validation=False`: não valida contra DTD. NF-e usa XSD, não DTD, então nada se perde.
- **Linha 61** — `huge_tree=False`: mantém os limites default do libxml2 para profundidade/tamanho de árvore. É proteção contra DoS de memória.
- Uma instância compartilhada é segura aqui porque `parse_single_file` roda em **processos** separados (não threads): cada worker tem sua própria cópia do módulo e, portanto, seu próprio parser.

### 7.4. `load_xml` — do disco à árvore

```python
65 | def load_xml(filepath: Path, namespace_bytes: bytes) -> etree._Element | None:
66 |     """Carrega um arquivo XML fiscal e retorna o elemento raiz (ou None em falha).
67 |     Loads a fiscal XML file and returns the root element (or None on failure).
68 | 
69 |     Args:
70 |         filepath: caminho do arquivo .xml
71 |         namespace_bytes: namespace padrão removido antes do parse (ex.:
72 |             NFE_NS_BYTES, CTE_NS_BYTES) para que XPath sem prefixo funcione
73 | 
74 |     Falhas tratadas:
75 |     - Arquivo inexistente / IO error → None + log warning
76 |     - XML malformado / sintaxe inválida → None + log warning
77 |     - XML com entidades maliciosas (XXE/billion laughs) → recusado pelo parser
78 |     - XML with malicious entities (XXE/billion laughs) → rejected by parser
79 |     """
80 |     try:
81 |         raw = filepath.read_bytes()
82 |     except OSError as exc:
83 |         log.warning("Erro ao ler %s: %s", filepath.name, exc)
84 |         return None
85 | 
86 |     # Strip do namespace padrão para que XPath relativos sem prefixo funcionem.
87 |     # Strip default namespace so prefix-less relative XPath queries work.
88 |     raw = raw.replace(namespace_bytes, b"")
89 | 
90 |     try:
91 |         return etree.fromstring(raw, _SAFE_PARSER)
92 |     except etree.XMLSyntaxError as exc:
93 |         log.warning("XML inválido %s: %s", filepath.name, exc)
94 |         return None
```

Chamada por: `nfe_parser.parse_single_file` linha 334 (e por `cte_parser`, fora do escopo deste documento). Retorna: o elemento raiz ou `None`.

- **Linha 65** — assinatura. `filepath: Path` é o caminho vindo do `rglob`; `namespace_bytes: bytes` é `NFE_NS_BYTES` quando chamada pelo parser da NFe. O retorno anotado `etree._Element | None` é o padrão "objeto ou None" que o chamador é obrigado a checar.
- **Linhas 80-84** — leitura em **bytes**, não em texto. Duas razões: (a) o strip da linha 88 opera em bytes; (b) deixar o `lxml` decidir o encoding pela declaração XML é mais confiável que adivinhar em Python — a NF-e é UTF-8, mas o módulo é genérico e a DI (futura) é ISO-8859-1. Falha de IO (arquivo apagado entre o `rglob` e a leitura, permissão, disco) vira `log.warning` + `None`. Repare que o log usa `filepath.name`, não o caminho completo, e não inclui conteúdo — regra de dados sensíveis.
- **Linha 88** — `raw.replace(namespace_bytes, b"")`. Substituição literal de bytes, sem regex. Consequência aceita: se um XML declarasse o namespace com aspas simples ou espaçamento diferente, o strip não pegaria e as buscas devolveriam `None` — o arquivo cairia no Fail Fast de `nNF` e seria pulado. Mesma limitação do VBA.
- **Linhas 90-94** — `etree.fromstring(raw, _SAFE_PARSER)`: parse com o parser endurecido. `XMLSyntaxError` (XML truncado, tag não fechada, encoding inválido, entidade proibida) vira `log.warning` + `None`. Só essa exceção é capturada; qualquer outra subiria — e, como `parse_single_file` roda dentro do `Pool`, subiria pelo worker. Não está explícito no código nenhum `try/except` genérico em volta disso.

### 7.5. `safe_text` — o equivalente de `ValidarTag`

```python
 97 | def safe_text(
 98 |     node: etree._Element | None,
 99 |     xpath: str,
100 |     default: str = MISSING,
101 | ) -> str:
102 |     """Retorna texto da tag em `xpath` relativo a `node`.
103 |     Returns text of tag at `xpath` relative to `node`.
104 | 
105 |     Comportamento alinhado ao VBA `ValidarTag` (paridade exata):
106 |     - Tag AUSENTE (find retorna None) → retorna `default` (geralmente MISSING)
107 |     - Tag PRESENTE mas com texto vazio (`<X></X>` ou `<X/>`) → retorna `""`
108 |     - Tag PRESENTE com texto → retorna o texto
109 | 
110 |     Behavior aligned with VBA `ValidarTag` (exact parity):
111 |     - ABSENT tag → returns `default` (usually MISSING)
112 |     - PRESENT tag but empty text → returns `""`
113 |     - PRESENT tag with text → returns the text
114 |     """
115 |     if node is None:
116 |         return default
117 |     el = node.find(xpath)
118 |     if el is None:
119 |         return default
120 |     # Tag existe mas vazia → "" (VBA .Text retorna "" nesse caso)
121 |     # Tag exists but empty → "" (VBA .Text returns "" in this case)
122 |     if el.text is None:
123 |         return ""
124 |     return el.text
```

A função mais chamada do projeto (38 chamadas em `nfe_parser.py`, mais 3 internas a este módulo, dentro de `cst_icms`).

- **Linhas 97-101** — assinatura: `node` (elemento de referência, pode ser `None`), `xpath` (caminho ElementPath **relativo** ao node), `default: str = MISSING`.
- **Linhas 115-116** — `node is None` → `default`. Guarda que permite compor sem checar antes.
- **Linha 117** — `node.find(xpath)`: primeira ocorrência, ou `None`. Como visto no glossário, é **ElementPath**, não XPath completo — daí `.//` em todos os caminhos.
- **Linhas 118-119** — **tag ausente** → `default` (na prática, `MISSING`).
- **Linhas 120-123** — **tag presente e vazia** (`<X/>` ou `<X></X>`) → `""`. Esta distinção é paridade fina com o VBA: lá, `Node.SelectSingleNode(Tag)` existir e `.Text` ser `""` produzia célula vazia, enquanto o nó inexistente produzia os hifens. Verificado em execução: `safe_text` em `<b></b>` devolve `''`.
- **Linha 124** — tag com texto → o texto **cru**, sem `strip()`. Preserva espaços do XML original, como o VBA.

### 7.6. `safe_float` — o equivalente de `ValidarValores`

```python
127 | def safe_float(
128 |     node: etree._Element | None,
129 |     xpath: str,
130 |     default=0.0,
131 | ):
132 |     """Retorna o valor numérico da tag, ou `default` se ausente/inválido.
133 |     Returns numeric value of tag, or `default` if missing/invalid.
134 | 
135 |     Aceita vírgula ou ponto como separador decimal (VBA serializa com vírgula
136 |     em alguns contextos; XMLs canônicos usam ponto).
137 |     Accepts comma or dot as decimal separator (VBA serializes with comma in
138 |     some contexts; canonical XMLs use dot).
139 | 
140 |     Equivalente a VBA `ValidarValores`.
141 |     """
142 |     text = safe_text(node, xpath, "")
143 |     if not text:
144 |         return default
145 |     try:
146 |         return float(text.replace(",", "."))
147 |     except (ValueError, AttributeError):
148 |         return default
```

- **Linhas 127-131** — assinatura. `default=0.0` **sem anotação de tipo**, deliberadamente: o mesmo parâmetro recebe `MISSING` (string) quando chamado via `safe_float_or_missing`. Anotar como `float` seria mentira.
- **Linha 142** — reusa `safe_text` com `default=""`. Isso colapsa "tag ausente" e "tag vazia" no mesmo caminho: ambos chegam como string vazia.
- **Linhas 143-144** — string vazia → `default`. É aqui que se decide se o resultado será `0.0` ou `MISSING`, dependendo de quem chamou.
- **Linhas 145-148** — `float(text.replace(",", "."))`. A troca de vírgula por ponto cobre o caso de XML com decimal em formato BR (o XML canônico usa ponto; o VBA fazia a troca inversa, `Replace(..., ".", ",")`, porque o locale do Excel espera vírgula). `ValueError` (texto não numérico, ex.: `"N/A"`) e `AttributeError` (não-string) caem no `default`. Note: **não há log** nesse except. É a única captura silenciosa do módulo, e a razão é volume — logar cada tag não-numérica de 40 mil XMLs inundaria o arquivo. Vale registrar como escolha consciente, não como descuido.

### 7.7. `safe_aliquota` e `safe_float_or_missing` — dois aliases com contratos diferentes

```python
151 | def safe_aliquota(node, xpath, default: float = 0.0) -> float:
152 |     """Lê a alíquota como valor cru, sem dividir por 100.
153 |     Reads the tax rate as a raw value, without dividing by 100.
154 | 
155 |     Alias semântico de `safe_float` com corpo idêntico. Sinaliza a divergência
156 |     intencional do VBA `ValidarAliquota` (que dividia por 100); o sufixo "%" é
157 |     aplicado só na formatação (writer.py PERCENT_FORMAT), não no valor.
158 |     Semantic alias of `safe_float` with identical body. Marks the deliberate
159 |     divergence from VBA `ValidarAliquota` (which divided by 100).
160 |     """
161 |     return safe_float(node, xpath, default)
162 | 
163 | 
164 | def safe_float_or_missing(node, xpath, default=MISSING):
165 |     """Como `safe_float`, mas devolve a string MISSING quando a tag está ausente.
166 |     Like `safe_float`, but returns the MISSING string when the tag is absent.
167 | 
168 |     Muda apenas o contrato de retorno pelo default: MISSING (string) em vez de
169 |     0.0 numérico quando a tag não existe.
170 |     Only the default changes the return contract: MISSING string instead of
171 |     numeric 0.0 when the tag does not exist.
172 |     """
173 |     return safe_float(node, xpath, default)
```

- **Linhas 151-161** — `safe_aliquota` tem **corpo idêntico** a `safe_float` (`return safe_float(node, xpath, default)`). Existe como *alias semântico*: marca no ponto de chamada que aquele campo é uma alíquota e que a divisão por 100 do VBA (`Legado/Funções.bas` linha 61) foi **removida de propósito**. Chamada 4 vezes, em `_extract_product_fields` (linhas 283, 289, 294, 299). Consequência: `pICMS` de `"18.00"` vira `18.0`, não `0.18`. O `"%"` é adicionado só na formatação da célula (`PERCENT_FORMAT`, `writer.py` linha 115). Decisão registrada no `ROADMAP.md` (2026-05-07) e é uma das 14 divergências da seção 13.
- **Linhas 164-173** — `safe_float_or_missing` também delega a `safe_float`; o que muda é **só o default**: `MISSING` em vez de `0.0`. Isso reproduz os campos em que o VBA usava `ValidarTag` (função de texto) sobre um valor numérico — devolvendo hifens em vez de zero. É semanticamente relevante: `0.00` afirma "o imposto é zero"; `MISSING` afirma "a nota não trouxe esse campo". Chamada 30 vezes no parser (todas as `IBSCBS*`, `vICMSDeson`, `vFCP`, `vAFRMM`, `vICMSDeson_det`).
- Efeito colateral no writer: uma célula com `MISSING` numa coluna monetária recebe `number_format` de moeda, mas como o valor é texto o Excel ignora o formato. Registrado como aceitável no `CLAUDE.md` seção 2.5.

### 7.8. `lookup_text` — texto + tradução em uma chamada

```python
176 | def lookup_text(
177 |     node: etree._Element | None,
178 |     xpath: str,
179 |     table: dict,
180 |     vba_default: str | None = None,
181 | ) -> str:
182 |     """Combina `safe_text` + `config.lookup`.
183 |     Combines `safe_text` + `config.lookup`.
184 | 
185 |     `vba_default` controla o que retornar quando o código não está mapeado
186 |     OU quando a tag está ausente (caso em que `safe_text` devolve `MISSING`,
187 |     que tipicamente não está em `table`):
188 |     - `None` (padrão) → valor cru (paridade VBA com `Else` final — ex: `tpAmb`,
189 |                         CST_PIS, CST_COFINS, CST_IPI)
190 |     - `MISSING` → string `MISSING` (divergente do VBA, decisão consciente —
191 |                         usado nas 7 colunas: mod, finNFe, emitCRT, modFrete,
192 |                         tpEmis, tpViaTransp, tpIntermedio)
193 |     - `""` → string vazia (paridade VBA "bug-by-design": NÃO usado mais
194 |                         no projeto; mantido por flexibilidade)
195 | 
196 |     `vba_default` controls the value when the code is unmapped OR the tag
197 |     is absent (in which case `safe_text` returns `MISSING`, typically not
198 |     a key in `table`):
199 |     - `None` (default) → raw value (VBA parity with final `Else`)
200 |     - `MISSING` → returns `MISSING` string (deliberate VBA divergence)
201 |     - `""` → empty string (legacy VBA "bug-by-design" — not used anymore)
202 |     """
203 |     return lookup(table, safe_text(node, xpath, MISSING), default=vba_default)
```

- **Linhas 176-181** — assinatura: `node`, `xpath`, `table` (a lookup table de `config/nfe.py`) e `vba_default: str | None = None`.
- **Linhas 182-201** — a docstring documenta os três estados possíveis do `vba_default` e nomeia quais colunas usam cada um. É a documentação canônica das 7 divergências de lookup.
- **Linha 203** — o corpo é uma linha só: `lookup(table, safe_text(node, xpath, MISSING), default=vba_default)`. A ordem de avaliação: primeiro `safe_text` (que devolve texto, `""` ou `MISSING`), depois `lookup`. O ponto sutil: quando a tag falta, `safe_text` devolve `MISSING`, que **não é chave de nenhuma tabela**; então o `lookup` cai no fallback. Com `vba_default=None`, o fallback é "devolva o valor cru", e o valor cru **é o próprio `MISSING`** — ou seja, `vba_default=None` também produz `MISSING` para tag ausente. A diferença entre `None` e `MISSING` só aparece quando a tag **existe** com um código fora da tabela: `None` devolve o código; `MISSING` devolve os hifens.
- Criada na Fase 8 (`ROADMAP.md`, 2026-05-07) justamente para eliminar a repetição `lookup(TABELA, safe_text(...))` que existia em cada campo do parser.

### 7.9. Os formatadores de máscara

```python
206 | # ─────────────────────────────────────────────────────────────────────
207 | # Formatadores — preservam aparência do output VBA legado
208 | # Formatters — preserve legacy VBA output appearance
209 | #
210 | # Genéricos: úteis em todos os parsers (NFE, CTE, DI, REINF) que precisem
211 | # formatar CNPJ/NCM/CEST ou converter datas para datetime do Excel.
212 | # Generic: useful for all parsers that format CNPJ/NCM/CEST or convert
213 | # dates to Excel datetime.
214 | # ─────────────────────────────────────────────────────────────────────
215 | 
216 | 
217 | def _format_digits(
218 |     value: str,
219 |     expected_len: int,
220 |     mask: Callable[[str], str],
221 | ) -> str:
222 |     """Aplica `mask` sobre os dígitos de `value` se tiver o comprimento esperado.
223 |     Applies `mask` to `value`'s digits if it matches expected length.
224 | 
225 |     Preserva o valor cru (incluindo `MISSING` / não-string) sem transformar —
226 |     mantém o contrato dos formatadores por-máscara.
227 |     Preserves raw value (including `MISSING` / non-string) untransformed —
228 |     keeps per-mask formatter contracts intact.
229 |     """
230 |     if not value or value == MISSING or not isinstance(value, str):
231 |         return value
232 |     digits = "".join(c for c in value if c.isdigit())
233 |     if len(digits) != expected_len:
234 |         return value
235 |     return mask(digits)
```

- **Linhas 206-214** — o comentário registra que estes formatadores foram movidos de `nfe_parser.py` para cá na Fase 8, por serem genéricos.
- **Linhas 217-221** — `_format_digits` é privada (prefixo `_`) e é o **motor** das três máscaras. Parâmetros: `value` (texto cru), `expected_len` (quantos dígitos a máscara exige) e `mask` (função que recebe os dígitos e devolve a string formatada).
- **Linha 230** — três guardas em uma: valor vazio (`not value` cobre `""` e `None`), valor igual a `MISSING`, ou não-string. Em qualquer caso, devolve o valor **intacto**. É o que impede a máscara de transformar hifens em `"---.---.---/----.--"`.
- **Linha 232** — `"".join(c for c in value if c.isdigit())`: extrai só os dígitos. Aceita CNPJ que venha com pontuação no XML.
- **Linhas 233-234** — se a contagem de dígitos não é a esperada, devolve o valor cru. Preferir o dado bruto a uma máscara errada é a decisão certa em dado fiscal: um CNPJ de 13 dígitos aparece como está e chama atenção, em vez de ser silenciosamente reformatado.
- **Linha 235** — aplica a máscara.

```python
238 | def format_cnpj(value: str) -> str:
239 |     """Aplica máscara `00.000.000/0000-00` ao CNPJ (14 dígitos).
240 |     Applies mask `00.000.000/0000-00` to CNPJ (14 digits)."""
241 |     return _format_digits(
242 |         value,
243 |         14,
244 |         lambda d: f"{d[0:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:14]}",
245 |     )
246 | 
247 | 
248 | def format_ncm(value: str) -> str:
249 |     """Aplica máscara `0000.00.00` ao NCM (8 dígitos).
250 |     Applies mask `0000.00.00` to NCM (8 digits)."""
251 |     return _format_digits(
252 |         value,
253 |         8,
254 |         lambda d: f"{d[0:4]}.{d[4:6]}.{d[6:8]}",
255 |     )
256 | 
257 | 
258 | def format_cest(value: str) -> str:
259 |     """Aplica máscara `00.000.00` ao CEST (7 dígitos).
260 |     Applies mask `00.000.00` to CEST (7 digits)."""
261 |     return _format_digits(
262 |         value,
263 |         7,
264 |         lambda d: f"{d[0:2]}.{d[2:5]}.{d[5:7]}",
265 |     )
```

- **Linhas 238-245** — `format_cnpj`: 14 dígitos → `00.000.000/0000-00`, via `lambda` com fatiamento posicional. Chamada 3 vezes no parser (`emitCNPJ` 102, `destCNPJ` 106, `DI_CNPJ` 169). Equivale ao `Format(..., "00\.000\.000\/0000-00")` do VBA (linha 285 do `.bas`).
- **Linhas 248-255** — `format_ncm`: 8 dígitos → `0000.00.00`. Chamada 1 vez (linha 272).
- **Linhas 258-265** — `format_cest`: 7 dígitos → `00.000.00`. Chamada 1 vez (linha 273).
- Detalhe de paridade que o Python resolve melhor: o VBA prefixava essas células com apóstrofo (`"'" & ...`) para forçar texto no Excel e não perder o zero à esquerda. O `openpyxl` escreve string como string, então o apóstrofo é desnecessário — e não aparece na célula.

### 7.10. `parse_date`

```python
268 | def parse_date(value: str):
269 |     """Converte string ISO/data em `datetime` (Excel reconhece como data real).
270 |     Converts ISO/date string to `datetime` (Excel recognizes as real date).
271 |     Retorna MISSING se valor ausente/inválido — mantém contrato com VBA."""
272 |     if not value or value == MISSING:
273 |         return MISSING
274 |     try:
275 |         # Aceita "YYYY-MM-DD" puro ou ISO completo "YYYY-MM-DDTHH:MM:SS-03:00"
276 |         # Accepts pure "YYYY-MM-DD" or full ISO "YYYY-MM-DDTHH:MM:SS-03:00"
277 |         return datetime.strptime(value[:10], "%Y-%m-%d")
278 |     except (ValueError, TypeError):
279 |         return MISSING
```

- **Linha 268** — recebe **string** (não um node): é chamada com o resultado de outra função, não com o XML. Quatro chamadas no parser: `dhEmi` (95), `dhRecbto` (96), `dDI` (158), `dDesemb` (161).
- **Linha 268** — sem anotação de retorno, porque o retorno é heterogêneo: `datetime` ou a string `MISSING`.
- **Linhas 272-273** — valor vazio ou `MISSING` → `MISSING`. Preserva o contrato: célula sem data mostra hifens, não `1900-01-01`.
- **Linha 277** — `datetime.strptime(value[:10], "%Y-%m-%d")`. O fatiamento `[:10]` descarta hora e fuso (`2024-01-15T10:30:00-03:00` → `2024-01-15`), reproduzindo o `Left(..., 10)` do VBA (linha 243 do `.bas`). **A hora é descartada por decisão de paridade**, não por limitação.
- **Linhas 278-279** — data inválida (`"2024-13-45"`) ou tipo errado → `MISSING`.
- O valor devolvido é `datetime`, e é isso que faz o Excel tratar a célula como data real (filtro por mês/ano funciona nativamente) quando combinado com `DATE_FORMAT` no writer. Verificado em execução com a fixture: `dhEmi` = `datetime.datetime(2024, 1, 15, 0, 0)`.

### 7.11. `cst_icms`

```python
282 | def cst_icms(det_node: etree._Element | None) -> str:
283 |     """Concatena `<orig>` + (`<CST>` ou `<CSOSN>`) do nó `<det>`.
284 |     Concatenates `<orig>` + (`<CST>` or `<CSOSN>`) from `<det>` node.
285 | 
286 |     NFe normais usam `<CST>`. Simples Nacional (Regime Normal Simplificado)
287 |     usa `<CSOSN>`. Apenas um deles está presente por nó.
288 |     Standard NFe uses `<CST>`. Simples Nacional uses `<CSOSN>`. Only one is
289 |     present per node.
290 | 
291 |     Equivalente a VBA `CST_ICMS`.
292 |     """
293 |     if det_node is None:
294 |         return ""
295 |     orig = safe_text(det_node, ".//imposto/ICMS//orig", "")
296 |     cst = safe_text(det_node, ".//imposto/ICMS//CST", "")
297 |     if not cst:
298 |         cst = safe_text(det_node, ".//imposto/ICMS//CSOSN", "")
299 |     return orig + cst
```

Chamada por: `_extract_product_fields`, linha 281, com o nó `<det>`.

- **Linhas 293-294** — `det_node is None` → `""`.
- **Linha 295** — `orig` = origem da mercadoria (0 nacional, 1 importada, 2 adquirida no mercado interno...). Default `""`, não `MISSING`.
- **Linhas 296-298** — tenta `CST`; se vazio, tenta `CSOSN`. A razão está na docstring: NF-e de regime normal traz `<CST>`, do Simples Nacional traz `<CSOSN>`, e só um dos dois existe por nó. O VBA fazia o mesmo com `If ... Is Nothing` (linhas 25-33 de `Funções.bas`), na ordem inversa (testava `CST` e caía em `CSOSN`).
- **Linha 299** — concatenação simples. Com a fixture sintética: `orig="0"` + `CST="00"` → `"000"` (verificado em execução).
- **Divergência de default não documentada**: aqui os defaults são `""`, enquanto o VBA usava `ValidarTag`, que devolvia 23 hifens. Numa NF-e sem bloco ICMS, o VBA produziria `"----------------------------------------------"` (dois placeholders concatenados) e o Python produz `""`. O comportamento Python é claramente melhor, mas não consta na lista das 14 divergências registradas.
- Repare também nos caminhos: `.//imposto/ICMS//orig` usa `//` no meio, porque entre `<ICMS>` e `<orig>` existe um nível variável (`<ICMS00>`, `<ICMS20>`, `<ICMSSN102>`... um grupo por situação tributária). Essa é a razão de quase todo XPath de imposto no projeto usar `//`.

---

## 8. src/parsers/nfe_parser.py — o núcleo da extração

Arquivo de 416 linhas. É a tradução direta de `Legado/RelatórioNFE.bas` (900 linhas), e a comparação entre os dois é a melhor aula de refatoração disponível no projeto: o VBA misturava leitura de XML, escrita de célula e formatação num único `Sub` de 700 linhas; aqui há 12 funções pequenas, nenhuma delas sabendo o que é Excel.

### 8.1. Docstring

```python
 1 | """Parser de NFe — equivalente Python do módulo VBA `RelatórioNFE.bas`.
 2 | NFe parser — Python equivalent of VBA module `RelatórioNFE.bas`.
 3 | 
 4 | Expõe:
 5 | - `parse_single_file(filepath)` → (rows, error_msg)  ← unidade de paralelização
 6 | - `parse_folder(folder, workers)` → (rows, stats)
 7 | 
 8 | Cada `<det>` (produto) gera UMA linha. Campos document-level são extraídos
 9 | uma vez e mesclados em todas as linhas (otimização vs. loop aninhado do VBA).
10 | Each `<det>` (product) yields ONE row. Document-level fields are extracted
11 | once and merged into every row (optimization vs. VBA's nested loop).
12 | """
```

- **Linhas 4-6** — declara a API pública: duas funções. Todo o resto é privado (prefixo `_`).
- **Linhas 8-11** — a otimização estrutural em relação ao VBA. O legado tinha **loop aninhado** `For Each PRODUTO ... For Each CHAVE` (linhas 234-236 do `.bas`) e reextraía todos os campos do documento para cada produto. Aqui os campos de documento são extraídos **uma vez** e mesclados em cada linha. Efeito colateral bem-vindo: num XML com dois `<infNFe>`, o VBA duplicaria as linhas (produtos × chaves); o Python gera uma linha por `<det>`, sempre.

### 8.2. Imports

```python
14 | from __future__ import annotations
15 | 
16 | import logging
17 | import multiprocessing
18 | from multiprocessing.pool import Pool
19 | from pathlib import Path
20 | 
21 | from lxml import etree
22 | 
23 | from src.config.common import MISSING
24 | from src.config.nfe import (
25 |     CRT_LOOKUP,
26 |     CST_COFINS_LOOKUP,
27 |     CST_IPI_LOOKUP,
28 |     CST_PIS_LOOKUP,
29 |     FIN_NFE_LOOKUP,
30 |     MOD_FRETE_LOOKUP,
31 |     MOD_LOOKUP,
32 |     NFE_COLUMNS,
33 |     TP_AMB_LOOKUP,
34 |     TP_EMIS_LOOKUP,
35 |     TP_INTERMEDIO_LOOKUP,
36 |     TP_VIA_TRANSP_LOOKUP,
37 | )
38 | from src.utils.xml_utils import (
39 |     NFE_NS_BYTES,
40 |     cst_icms,
41 |     format_cest,
42 |     format_cnpj,
43 |     format_ncm,
44 |     load_xml,
45 |     lookup_text,
46 |     parse_date,
47 |     safe_aliquota,
48 |     safe_float,
49 |     safe_float_or_missing,
50 |     safe_text,
51 | )
52 | 
53 | log = logging.getLogger(__name__)
54 | 
55 | # Threshold abaixo do qual processamos sequencialmente (overhead de spawn não compensa).
56 | # Threshold below which we run sequentially (process spawn overhead not worth it).
57 | PARALLEL_THRESHOLD = 50
```

- **Linha 16** — `logging` para o logger de módulo (linha 53).
- **Linha 17** — `multiprocessing`: usado só em `multiprocessing.cpu_count()` (linha 394).
- **Linha 18** — `from multiprocessing.pool import Pool`: importa a **classe** `Pool` diretamente. Note que é o `Pool` de `multiprocessing.pool`, e não o método-fábrica `multiprocessing.Pool()`; instanciar a classe é equivalente para o uso feito aqui (linha 401).
- **Linha 19** — `Path`: normalização de caminho nas linhas 332 e 379.
- **Linha 21** — `from lxml import etree`: **usado apenas em anotações de tipo** (`etree._Element`). O parsing efetivo acontece dentro de `xml_utils.load_xml`.
- **Linha 23** — `MISSING`, para o teste de sentinela da linha 80.
- **Linhas 24-37** — as 11 lookup tables e `NFE_COLUMNS`, em ordem alfabética (formatação do `ruff`/`isort`). Todas as 11 são efetivamente usadas.
- **Linhas 38-51** — os 11 utilitários de `xml_utils`, incluindo `NFE_NS_BYTES`. É aqui que a dependência "parser → utils" se materializa.
- **Linha 53** — logger nomeado `src.parsers.nfe_parser`. Usado uma única vez, na linha 410.
- **Linha 57** — `PARALLEL_THRESHOLD = 50`. Constante de módulo, decisão do `ROADMAP.md` 3.7: abaixo de 50 arquivos o custo de criar processos (no Windows, *spawn* — cada worker reimporta tudo) supera o ganho. Consumida na linha 396.

### 8.3. `_extract_chave` — a chave de acesso

```python
66 | def _extract_chave(root: etree._Element) -> str:
67 |     """Chave de acesso: últimos 44 caracteres do atributo Id do infNFe.
68 |     Access key: last 44 chars of the infNFe Id attribute."""
69 |     info = root.find(".//infNFe")
70 |     if info is None:
71 |         return ""
72 |     id_attr = info.get("Id", "")
73 |     return id_attr[-44:] if len(id_attr) >= 44 else id_attr
```

Chamada por: `_extract_identification`, linha 97. Devolve string.

- **Linha 69** — `root.find(".//infNFe")`: pega o **primeiro** `<infNFe>`. Se o arquivo tivesse duas notas, só a primeira seria considerada — coerente com a decisão de uma linha por `<det>`.
- **Linhas 70-71** — sem `<infNFe>` → `""`. Não é `MISSING`: aqui a ausência significa "documento sem identificação", e o arquivo provavelmente já vai morrer no Fail Fast do `nNF`.
- **Linha 72** — `info.get("Id", "")`: leitura de **atributo**, não de tag filha. O `Id` tem a forma `NFe` + 44 dígitos.
- **Linha 73** — `id_attr[-44:] if len(id_attr) >= 44 else id_attr`: pega os últimos 44 caracteres, descartando o prefixo `NFe`. O `if` evita devolver uma chave truncada silenciosamente quando o atributo é mais curto que o esperado — devolve o que veio, para que o problema seja visível. Equivale ao `Right(NFe.SelectSingleNode("//@Id").Text, 44)` do VBA (linha 251 do `.bas`), com a guarda que o VBA não tinha.
- Verificado com a fixture: `chNFe = '35240112345678000100550010000001231234567890'` (44 caracteres, sem o `NFe` do atributo).

### 8.4. `_extract_dh_emi` — compatibilidade com NF-e antiga

```python
76 | def _extract_dh_emi(root: etree._Element) -> str:
77 |     """Data de emissão (NFe antigas usam <dEmi>, novas usam <dhEmi>).
78 |     Issue date (legacy NFe use <dEmi>, new ones use <dhEmi>)."""
79 |     dh = safe_text(root, ".//dhEmi")
80 |     return dh if dh != MISSING else safe_text(root, ".//dEmi")
```

Chamada por: `_extract_identification`, linha 95, embrulhada em `parse_date`.

- **Linha 79** — tenta `<dhEmi>` (NF-e 4.00, com data e hora).
- **Linha 80** — **compara o resultado com `MISSING`** para decidir se tenta `<dEmi>` (formato antigo, só data). É o uso de `MISSING` como sentinela de controle de fluxo, e é a tradução literal da linha 247 do `.bas` (`If DT_EMISSÃO = "-----------------------" Then ...`). Aqui está a razão prática de `MISSING` ser uma constante e não um literal espalhado: quando o número de hifens mudou de 23 para 25, este `if` continuou correto sem alteração.

### 8.5. `_derive_rateio` — a única coluna calculada

```python
83 | def _derive_rateio(root: etree._Element) -> str:
84 |     """SIM se 'RATEIO' aparece em infCpl (case-insensitive), NÃO caso contrário.
85 |     SIM if 'RATEIO' appears in infCpl (case-insensitive), otherwise NÃO."""
86 |     infCpl = safe_text(root, ".//infAdic/infCpl", "")
87 |     return "SIM" if "RATEIO" in (infCpl or "").upper() else "NÃO"
```

Chamada por: `_extract_identification`, linha 117.

- **Linha 86** — lê `<infAdic><infCpl>` com default `""` (não `MISSING`): o objetivo é uma busca de substring, e hifens poluiriam.
- **Linha 87** — `"RATEIO" in (infCpl or "").upper()`. Três detalhes:
  - `(infCpl or "")` protege contra `None` (que `safe_text` não devolve hoje, mas a expressão é defensiva de graça).
  - `.upper()` torna a busca case-insensitive, equivalente ao `vbTextCompare` do `InStr` do VBA (linha 678 do `.bas`).
  - o retorno é `"SIM"` ou `"NÃO"` — **string em PT-BR, com acento**, porque é o valor que aparece na célula e é o valor que o writer compara para escolher a cor (`writer.py` linha 255).

### 8.6. `_extract_identification` — 26 campos de documento

```python
 90 | def _extract_identification(root: etree._Element) -> dict:
 91 |     """Identificação + emitente + destinatário + protocolo + flags derivadas.
 92 |     Identification + issuer + recipient + protocol + derived flags."""
 93 |     return {
 94 |         "nNF": safe_text(root, ".//nNF"),
 95 |         "dhEmi": parse_date(_extract_dh_emi(root)),
 96 |         "dhRecbto": parse_date(safe_text(root, ".//dhRecbto")),
 97 |         "chNFe": _extract_chave(root),
 98 |         "mod": lookup_text(root, ".//mod", MOD_LOOKUP, vba_default=MISSING),
 99 |         "cUF": safe_text(root, ".//cUF"),
100 |         "natOp": (safe_text(root, ".//natOp") or "").upper(),
101 |         "finNFe": lookup_text(root, ".//finNFe", FIN_NFE_LOOKUP, vba_default=MISSING),
102 |         "emitCNPJ": format_cnpj(safe_text(root, ".//emit/CNPJ")),
103 |         "emitxNome": (safe_text(root, ".//emit/xNome") or "").upper(),
104 |         "emitIE": safe_text(root, ".//emit/IE"),
105 |         "emitCRT": lookup_text(root, ".//emit/CRT", CRT_LOOKUP, vba_default=MISSING),
106 |         "destCNPJ": format_cnpj(safe_text(root, ".//dest/CNPJ")),
107 |         "destxNome": (safe_text(root, ".//dest/xNome") or "").upper(),
108 |         "destIE": safe_text(root, ".//dest/IE"),
109 |         "modFrete": lookup_text(
110 |             root, ".//modFrete", MOD_FRETE_LOOKUP, vba_default=MISSING
111 |         ),
112 |         "nProt": safe_text(root, ".//nProt"),
113 |         "cStat": safe_text(root, ".//cStat"),
114 |         "xMotivo": safe_text(root, ".//xMotivo"),
115 |         "vICMSDeson_det": safe_float_or_missing(root, ".//vICMSDeson"),
116 |         "cBenef": safe_text(root, ".//cBenef"),
117 |         "RATEIO": _derive_rateio(root),
118 |         # tpAmb tem `Else` final no VBA → não-mapeado retorna valor cru.
119 |         # tpAmb has final `Else` in VBA → unmapped returns raw value.
120 |         "tpAmb": lookup_text(root, ".//tpAmb", TP_AMB_LOOKUP),
121 |         "tpEmis": lookup_text(root, ".//tpEmis", TP_EMIS_LOOKUP, vba_default=MISSING),
122 |         "infAdFisco": safe_text(root, ".//infAdic/infAdFisco"),
123 |         "infCpl": safe_text(root, ".//infAdic/infCpl"),
124 |     }
```

Chamada por: `_extract_doc_fields`, linha 258. Devolve um dict de 26 chaves. Todas as buscas partem de `root` (a raiz do arquivo, tipicamente `<nfeProc>`), com caminhos `.//` — o que significa "onde estiver". É por isso que campos de `<protNFe>` (fora de `<infNFe>`) são achados sem esforço.

Campo por campo:

- **94 `nNF`** — número da nota. `safe_text` com default `MISSING`. Já se sabe que existe, porque o Fail Fast da linha 340 rejeitou o arquivo se não existisse.
- **95 `dhEmi`** — `parse_date(_extract_dh_emi(root))`: composição de duas funções. Resultado: `datetime` ou `MISSING`.
- **96 `dhRecbto`** — data de recebimento pela SEFAZ, vinda de `<protNFe>`. Também convertida para `datetime`.
- **97 `chNFe`** — `_extract_chave(root)`.
- **98 `mod`** — `lookup_text(..., MOD_LOOKUP, vba_default=MISSING)`. Uma das 7 divergências: tag ausente ou código fora de `{55, 65}` devolve hifens em vez de célula vazia.
- **99 `cUF`** — código IBGE da UF do emitente, texto cru.
- **100 `natOp`** — `(safe_text(...) or "").upper()`: natureza da operação em MAIÚSCULAS, igual ao `UCase` do VBA (linha 265 do `.bas`). O `or ""` evita `AttributeError` se algum dia vier `None`.
- **101 `finNFe`** — lookup com `vba_default=MISSING` (divergência).
- **102 `emitCNPJ`** — `format_cnpj(safe_text(...))`: composição leitura + máscara.
- **103 `emitxNome`** — razão social em maiúsculas.
- **104 `emitIE`** — inscrição estadual, texto cru (sem máscara: o formato varia por UF).
- **105 `emitCRT`** — lookup com `vba_default=MISSING` (divergência).
- **106-108 `destCNPJ`, `destxNome`, `destIE`** — espelho do emitente para o destinatário.
- **109-111 `modFrete`** — lookup com `vba_default=MISSING` (divergência). Quebrado em três linhas por causa do limite de coluna do `black`.
- **112-114 `nProt`, `cStat`, `xMotivo`** — campos do protocolo de autorização. `cStat=100` é "autorizado".
- **115 `vICMSDeson_det`** — `safe_float_or_missing(root, ".//vICMSDeson")`. Atenção ao caminho: é `.//vICMSDeson` **sem** o prefixo `ICMSTot`, então casa com a **primeira** ocorrência em qualquer lugar do documento. Como o bloco `<total><ICMSTot>` costuma aparecer depois dos `<det>` no XML, esta coluna e `vICMSDeson` (linha 139, que exige `ICMSTot/`) podem divergir num XML que tenha desoneração no item. É cópia fiel do VBA, que usava `//vICMSDeson` no offset 58 (linha 675 do `.bas`) e `//ICMSTot/vICMSDeson` no offset 43.
- **116 `cBenef`** — código de benefício fiscal, texto cru.
- **117 `RATEIO`** — `_derive_rateio(root)`.
- **118-120 `tpAmb`** — o comentário bilíngue registra a exceção: **é o único lookup sem `vba_default`**, porque a cadeia `If/ElseIf` do VBA tinha `Else` final (linha 700 do `.bas`). Consequência: código não mapeado devolve o valor cru.
- **121 `tpEmis`** — lookup com `vba_default=MISSING` (divergência).
- **122-123 `infAdFisco`, `infCpl`** — os dois campos de texto livre, os mais largos do relatório. `infCpl` é lido duas vezes por XML: aqui, para a coluna, e em `_derive_rateio`, para a flag.

### 8.7. `_extract_totals` — o bloco `<ICMSTot>`

```python
127 | def _extract_totals(root: etree._Element) -> dict:
128 |     """Totais fiscais do documento (bloco <ICMSTot>).
129 |     Document-level tax totals (<ICMSTot> block).
130 | 
131 |     vICMSDeson e vFCP usam ValidarTag no VBA (número quando presente,
132 |     MISSING quando ausente); demais retornam 0.0 em ausência.
133 |     vICMSDeson and vFCP use VBA's ValidarTag (numeric when present,
134 |     MISSING when absent); the others return 0.0 on absence.
135 |     """
136 |     return {
137 |         "vBCTot": safe_float(root, ".//ICMSTot/vBC"),
138 |         "vICMSTot": safe_float(root, ".//ICMSTot/vICMS"),
139 |         "vICMSDeson": safe_float_or_missing(root, ".//ICMSTot/vICMSDeson"),
140 |         "vFCP": safe_float_or_missing(root, ".//ICMSTot/vFCP"),
141 |         "vProdTot": safe_float(root, ".//ICMSTot/vProd"),
142 |         "vFrete": safe_float(root, ".//ICMSTot/vFrete"),
143 |         "vSeg": safe_float(root, ".//ICMSTot/vSeg"),
144 |         "vDesc": safe_float(root, ".//ICMSTot/vDesc"),
145 |         "vII": safe_float(root, ".//ICMSTot/vII"),
146 |         "vIPITot": safe_float(root, ".//ICMSTot/vIPI"),
147 |         "vPISTot": safe_float(root, ".//ICMSTot/vPIS"),
148 |         "vCOFINSTot": safe_float(root, ".//ICMSTot/vCOFINS"),
149 |         "vNF": safe_float(root, ".//ICMSTot/vNF"),
150 |     }
```

Chamada por: `_extract_doc_fields`, linha 259. 13 chaves.

- **Linhas 128-135** — a docstring explica a assimetria: `vICMSDeson` e `vFCP` usam `safe_float_or_missing` (default `MISSING`) porque no VBA eles eram lidos com `ValidarTag`; os outros 11 usam `safe_float` (default `0.0`) porque eram lidos com `ValidarValores`. Não é inconsistência do Python — é reprodução fiel de uma inconsistência do legado.
- **137-138** — `vBCTot` e `vICMSTot` vêm de `ICMSTot/vBC` e `ICMSTot/vICMS`. O sufixo `Tot` existe só no nome da coluna; no XML as tags têm o mesmo nome das do item, e é o caminho que desambigua.
- **139-140** — os dois campos com `MISSING`.
- **141-149** — `vProdTot`, `vFrete`, `vSeg`, `vDesc`, `vII`, `vIPITot`, `vPISTot`, `vCOFINSTot`, `vNF`. Todos `safe_float`, todos com caminho `.//ICMSTot/<tag>`.
- Observação de leitura: `vNF` (valor total da nota) é o campo que os analistas mais conferem. Vindo como `float`, soma direto no Excel.

### 8.8. `_extract_di` — Declaração de Importação

```python
153 | def _extract_di(root: etree._Element) -> dict:
154 |     """Declaração de Importação (bloco <DI>) — presente só em NF-e de importação.
155 |     Import Declaration (<DI> block) — present only in import NF-e."""
156 |     return {
157 |         "nDI": safe_text(root, ".//DI/nDI"),
158 |         "dDI": parse_date(safe_text(root, ".//DI/dDI")),
159 |         "xLocDesemb": safe_text(root, ".//DI/xLocDesemb"),
160 |         "UFDesemb": safe_text(root, ".//DI/UFDesemb"),
161 |         "dDesemb": parse_date(safe_text(root, ".//DI/dDesemb")),
162 |         "tpViaTransp": lookup_text(
163 |             root, ".//DI/tpViaTransp", TP_VIA_TRANSP_LOOKUP, vba_default=MISSING
164 |         ),
165 |         "vAFRMM": safe_float_or_missing(root, ".//DI/vAFRMM"),
166 |         "tpIntermedio": lookup_text(
167 |             root, ".//DI/tpIntermedio", TP_INTERMEDIO_LOOKUP, vba_default=MISSING
168 |         ),
169 |         "DI_CNPJ": format_cnpj(safe_text(root, ".//DI/CNPJ")),
170 |         "cExportador": safe_text(root, ".//DI/cExportador"),
171 |         "nAdicao": safe_text(root, ".//adi/nAdicao"),
172 |         "nSeqAdic": safe_text(root, ".//adi/nSeqAdic"),
173 |         "cFabricante": safe_text(root, ".//adi/cFabricante"),
174 |     }
```

Chamada por: `_extract_doc_fields`, linha 260. 13 chaves. Na esmagadora maioria das notas, **todas** devolvem `MISSING` — o bloco `<DI>` só existe em NF-e de importação.

- **157 `nDI`** — número da DI, texto.
- **158 `dDI`** e **161 `dDesemb`** — datas, via `parse_date`.
- **159-160 `xLocDesemb`, `UFDesemb`** — local e UF de desembaraço.
- **162-164 `tpViaTransp`** — lookup com `vba_default=MISSING`. É uma das duas colunas que **motivaram** a mudança para `MISSING` (`ROADMAP.md`, 2026-05-07): antes, com `vba_default=""`, ela vinha vazia em massa e o analista não distinguia "não é importação" de "erro de extração".
- **165 `vAFRMM`** — adicional de frete da marinha mercante, `safe_float_or_missing`.
- **166-168 `tpIntermedio`** — a outra coluna que motivou a mudança.
- **169 `DI_CNPJ`** — com máscara de CNPJ.
- **170-173** — `cExportador` e os três campos de adição (`.//adi/...`), que no XML ficam **dentro** de `<DI>` mas são buscados a partir da raiz, exatamente como no VBA (linhas 794-796 do `.bas`).

### 8.9. `_extract_ibscbs` — a reforma tributária

```python
177 | def _extract_ibscbs(root: etree._Element) -> dict:
178 |     """Reforma tributária IBS/CBS — por item + totalizadores.
179 |     Tax reform IBS/CBS — per-item + totals.
180 | 
181 |     Geralmente ausente em NF-e v4.00 atuais; campos numéricos usam
182 |     ValidarTag (MISSING quando ausente). CST/cClassTrib são textuais.
183 |     Usually absent in current v4.00 NF-e; numeric fields use ValidarTag
184 |     (MISSING when absent). CST/cClassTrib are textual codes.
185 |     """
186 |     return {
187 |         "IBSCBS_CST": safe_text(root, ".//IBSCBS/CST"),
188 |         "IBSCBS_cClassTrib": safe_text(root, ".//IBSCBS/cClassTrib"),
189 |         "IBSCBS_vBC": safe_float_or_missing(root, ".//IBSCBS/gIBSCBS/vBC"),
190 |         "IBSCBS_pIBSUF": safe_float_or_missing(root, ".//IBSCBS/gIBSCBS/gIBSUF/pIBSUF"),
191 |         "IBSCBS_vDevTribUF": safe_float_or_missing(
192 |             root, ".//IBSCBS/gIBSCBS/gIBSUF/gDevTrib/vDevTrib"
193 |         ),
194 |         "IBSCBS_vIBSUF": safe_float_or_missing(root, ".//IBSCBS/gIBSCBS/gIBSUF/vIBSUF"),
195 |         "IBSCBS_pIBSMun": safe_float_or_missing(
196 |             root, ".//IBSCBS/gIBSCBS/gIBSMun/pIBSMun"
197 |         ),
198 |         "IBSCBS_vDevTribMun": safe_float_or_missing(
199 |             root, ".//IBSCBS/gIBSCBS/gIBSMun/gDevTrib/vDevTrib"
200 |         ),
201 |         "IBSCBS_vIBSMun": safe_float_or_missing(
202 |             root, ".//IBSCBS/gIBSCBS/gIBSMun/vIBSMun"
203 |         ),
204 |         "IBSCBS_vIBS": safe_float_or_missing(root, ".//IBSCBS/gIBSCBS/vIBS"),
205 |         "IBSCBS_pCBS": safe_float_or_missing(root, ".//IBSCBS/gIBSCBS/gCBS/pCBS"),
206 |         "IBSCBS_vDevTribCBS": safe_float_or_missing(
207 |             root, ".//IBSCBS/gIBSCBS/gCBS/gDevTrib/vDevTrib"
208 |         ),
209 |         "IBSCBS_vCBS": safe_float_or_missing(root, ".//IBSCBS/gIBSCBS/gCBS/vCBS"),
```

Chamada por: `_extract_doc_fields`, linha 261. 28 chaves (13 por item + 15 totalizadores) — é a maior função do arquivo, e é essencialmente uma tabela.

- **Linhas 178-185** — a docstring diz o essencial: em NF-e v4.00 emitidas hoje esses campos **não existem**; foram mapeados antecipadamente para que a chegada da reforma não exija mudança de código (risco #6 do `ROADMAP.md`). O default `MISSING` dos campos numéricos deixa explícito no relatório que o dado não veio.
- **187-188** — `IBSCBS_CST` e `IBSCBS_cClassTrib` usam `safe_text` (são códigos, não valores).
- **189-209** — os 11 campos numéricos por item, todos `safe_float_or_missing`, com caminhos que espelham a hierarquia do XML: `IBSCBS/gIBSCBS/gIBSUF/...` (parcela estadual), `gIBSMun/...` (municipal), `gCBS/...` (federal). O aninhamento `gDevTrib/vDevTrib` aparece nos três grupos.
- Ponto que merece atenção do leitor: **estes campos são de item no schema, mas são extraídos de `root`**, não de `det`, e por isso entram no bloco *document-level*. Consequência: num XML com vários itens, todas as linhas recebem o IBS/CBS do **primeiro** item encontrado. Isso reproduz o VBA, que também usava `//IBSCBS/...` a partir do nó da chave (linhas 828-840 do `.bas`), mas é uma limitação real a considerar quando a reforma entrar em vigor e as notas passarem a trazer valores diferentes por item.

```python
210 |         "IBSCBSTot_vBCIBSCBS": safe_float_or_missing(root, ".//IBSCBSTot/vBCIBSCBS"),
211 |         "IBSCBSTot_vDifUF": safe_float_or_missing(
212 |             root, ".//IBSCBSTot/gIBS/gIBSUF/vDif"
213 |         ),
214 |         "IBSCBSTot_vDevTribUF": safe_float_or_missing(
215 |             root, ".//IBSCBSTot/gIBS/gIBSUF/vDevTrib"
216 |         ),
217 |         "IBSCBSTot_vIBSUF": safe_float_or_missing(
218 |             root, ".//IBSCBSTot/gIBS/gIBSUF/vIBSUF"
219 |         ),
220 |         "IBSCBSTot_vDifMun": safe_float_or_missing(
221 |             root, ".//IBSCBSTot/gIBS/gIBSMun/vDif"
222 |         ),
223 |         "IBSCBSTot_vDevTribMun": safe_float_or_missing(
224 |             root, ".//IBSCBSTot/gIBS/gIBSMun/vDevTrib"
225 |         ),
226 |         "IBSCBSTot_vIBSMun": safe_float_or_missing(
227 |             root, ".//IBSCBSTot/gIBS/gIBSMun/vIBSMun"
228 |         ),
229 |         "IBSCBSTot_vIBS": safe_float_or_missing(root, ".//IBSCBSTot/gIBS/vIBS"),
230 |         "IBSCBSTot_vCredPresIBS": safe_float_or_missing(
231 |             root, ".//IBSCBSTot/gIBS/vCredPres"
232 |         ),
233 |         "IBSCBSTot_vCredPresCondSusIBS": safe_float_or_missing(
234 |             root, ".//IBSCBSTot/gIBS/vCredPresCondSus"
235 |         ),
236 |         "IBSCBSTot_vDifCBS": safe_float_or_missing(root, ".//IBSCBSTot/gCBS/vDif"),
237 |         "IBSCBSTot_vDevTribCBS": safe_float_or_missing(
238 |             root, ".//IBSCBSTot/gCBS/vDevTrib"
239 |         ),
240 |         "IBSCBSTot_vCBS": safe_float_or_missing(root, ".//IBSCBSTot/gCBS/vCBS"),
241 |         "IBSCBSTot_vCredPresCBS": safe_float_or_missing(
242 |             root, ".//IBSCBSTot/gCBS/vCredPres"
243 |         ),
244 |         "IBSCBSTot_vCredPresCondSusCBS": safe_float_or_missing(
245 |             root, ".//IBSCBSTot/gCBS/vCredPresCondSus"
246 |         ),
247 |     }
```

- **210-247** — os 15 totalizadores, sob `IBSCBSTot`. Mesmo padrão: `safe_float_or_missing` e caminhos hierárquicos (`gIBS/gIBSUF`, `gIBS/gIBSMun`, `gCBS`). São os campos que o writer trata como monetários (as 15 colunas `IBSCBSTot_*` de `MONETARY_COLUMNS`).
- A quebra de linha em quase toda entrada é formatação do `black` (limite de 100 colunas), não semântica.

### 8.10. `_extract_doc_fields` — a composição

```python
250 | def _extract_doc_fields(root: etree._Element) -> dict:
251 |     """Extrai campos document-level (compartilhados por todos os produtos).
252 |     Extracts document-level fields (shared by all products).
253 | 
254 |     Composição de 4 dimensões independentes — cada helper responde por
255 |     uma seção coesa da NF-e (identificação, totais, importação, IBS/CBS).
256 |     """
257 |     return {
258 |         **_extract_identification(root),
259 |         **_extract_totals(root),
260 |         **_extract_di(root),
261 |         **_extract_ibscbs(root),
262 |     }
```

Chamada por: `parse_single_file`, linha 347. Devolve o dict com **80 chaves** (26 + 13 + 13 + 28), contagem confirmada em execução.

- **Linhas 257-262** — quatro *dict unpackings* (`**`) fundidos num literal. Se duas dessas funções devolvessem a mesma chave, a última venceria silenciosamente — não acontece hoje, e as asserções de `config/nfe.py` mais o teste `test_parse_single_file_todas_colunas_presentes` cobrem o contrato do conjunto.
- A divisão em quatro helpers é o que mantém cada função abaixo do limite de 50 linhas do `CLAUDE.md`. `_extract_ibscbs` é a exceção tolerada por ser tabela de dados, não lógica.

### 8.11. `_extract_product_fields` — os campos do item

```python
265 | def _extract_product_fields(det: etree._Element) -> dict:
266 |     """Extrai campos do nível do produto (`<det>`).
267 |     Extracts product-level fields (`<det>`)."""
268 |     return {
269 |         "nItem": det.get("nItem", ""),
270 |         "xProd": safe_text(det, "prod/xProd"),
271 |         "cProd": safe_text(det, "prod/cProd"),
272 |         "NCM": format_ncm(safe_text(det, "prod/NCM")),
273 |         "CEST": format_cest(safe_text(det, "prod/CEST")),
274 |         "CFOP": safe_text(det, "prod/CFOP"),
275 |         "uCom": safe_text(det, "prod/uCom"),
276 |         "qCom": safe_float(det, "prod/qCom"),
277 |         "vProd": safe_float(det, "prod/vProd"),
278 |         # NOTA: xProd preserva case original (VBA legado também não aplica UCase).
279 |         # NOTE: xProd preserves original case (legacy VBA also does not apply UCase).
280 |         # ICMS
281 |         "CST_ICMS": cst_icms(det),
282 |         "vBC_ICMS": safe_float(det, ".//imposto/ICMS//vBC"),
283 |         "pICMS": safe_aliquota(det, ".//imposto/ICMS//pICMS"),
284 |         "vICMS": safe_float(det, ".//imposto/ICMS//vICMS"),
285 |         # IPI
286 |         "cEnq": safe_text(det, "imposto/IPI/cEnq"),
287 |         "CST_IPI": lookup_text(det, "imposto/IPI/IPITrib/CST", CST_IPI_LOOKUP),
288 |         "vBC_IPI": safe_float(det, ".//imposto/IPI//vBC"),
289 |         "pIPI": safe_aliquota(det, ".//imposto/IPI//pIPI"),
290 |         "vIPI": safe_float(det, "imposto/IPI//vIPI"),
291 |         # PIS
292 |         "CST_PIS": lookup_text(det, ".//imposto/PIS//CST", CST_PIS_LOOKUP),
293 |         "vBC_PIS": safe_float(det, ".//imposto/PIS//vBC"),
294 |         "pPIS": safe_aliquota(det, ".//imposto/PIS//pPIS"),
295 |         "vPIS": safe_float(det, ".//imposto/PIS//vPIS"),
296 |         # COFINS
297 |         "CST_COFINS": lookup_text(det, ".//imposto/COFINS//CST", CST_COFINS_LOOKUP),
298 |         "vBC_COFINS": safe_float(det, ".//imposto/COFINS//vBC"),
299 |         "pCOFINS": safe_aliquota(det, ".//imposto/COFINS//pCOFINS"),
300 |         "vCOFINS": safe_float(det, ".//imposto/COFINS//vCOFINS"),
301 |     }
```

Chamada por: `parse_single_file`, linha 352, **uma vez por `<det>`**. Devolve 26 chaves. Aqui o `node` de referência é o próprio `det`, e é por isso que os caminhos são relativos curtos (`prod/xProd`) em vez de `.//`.

- **269 `nItem`** — `det.get("nItem", "")`: **atributo** do `<det>`, não tag. É o número do item na nota. Vem como string ("1", "2"...), não int — paridade com o VBA, que lia `ValidarTag(PRODUTO, "@nItem")`.
- **270-275** — `xProd`, `cProd`, `NCM` (com máscara), `CEST` (com máscara), `CFOP`, `uCom`. Todos com caminho `prod/<tag>`, filho direto.
- **276-277** — `qCom` e `vProd` como `safe_float`. `qCom` é o caso especial documentado no `CLAUDE.md` 2.5: **não** é monetário (pode ser Kg, L, UN) e por isso não entra em `MONETARY_COLUMNS`.
- **278-279** — comentário registrando uma decisão fácil de "corrigir por engano": `xProd` **não** recebe `.upper()`, porque o VBA também não aplicava `UCase` nele (linha 309 do `.bas`), ao contrário de `natOp`, `emitxNome` e `destxNome`.
- **281 `CST_ICMS`** — `cst_icms(det)`: a concatenação `orig + CST/CSOSN`.
- **282-284** — `vBC_ICMS`, `pICMS` (via `safe_aliquota`, valor cru), `vICMS`. Caminhos com `.//imposto/ICMS//`, por causa do nível variável `<ICMS00>`/`<ICMS20>`/`<ICMSSN102>`.
- **286-290** — IPI. `cEnq` tem caminho **exato** (`imposto/IPI/cEnq`, filho direto); `CST_IPI` também (`imposto/IPI/IPITrib/CST`), consumido **sem** `vba_default` porque o VBA tinha `Else`. `vBC_IPI` e `pIPI` usam `.//imposto/IPI//`. Já **`vIPI` (linha 290) usa `"imposto/IPI//vIPI"`** — relativo, sem `.//` inicial, mas com `//` no meio: encontra `IPITrib/vIPI`. O VBA usava `imposto/IPI/vIPI` (filho direto), caminho que **não encontra nada** no layout v4.00, onde `vIPI` fica dentro de `<IPITrib>`. Verificado em execução com a fixture: `find("imposto/IPI/vIPI")` devolve `None` e `find("imposto/IPI//vIPI")` devolve `250.00`. Ou seja, esta coluna provavelmente vem zerada no baseline VBA e correta no Python — divergência real, não registrada na lista das 14.
- **292-295** — PIS: CST via lookup (sem `vba_default`), base, alíquota crua, valor.
- **297-300** — COFINS, idêntico em forma, usando `CST_COFINS_LOOKUP` (a tabela com os dois typos preservados).

### 8.12. `_empty_row` — o contrato de colunas

```python
304 | def _empty_row() -> dict:
305 |     """Linha com todas as 106 colunas vazias — usada para garantir contrato.
306 |     Row with all 106 columns empty — ensures column contract."""
307 |     return {col: "" for col in NFE_COLUMNS}
```

Chamada por: `parse_single_file`, linha 350, uma vez por linha gerada.

- **Linha 307** — dict comprehension criando as 106 chaves com `""`. É o que garante que **toda** linha tem **todas** as colunas, mesmo que algum helper deixe de devolver alguma chave. Sem isso, `_write_data` cairia no `row_dict.get(col_name, "")` e o problema passaria invisível; com isso, o contrato é criado na origem. É também o que faz o teste `test_parse_single_file_todas_colunas_presentes` ser trivialmente verdadeiro.

### 8.13. `parse_single_file` — a unidade de paralelização

```python
316 | def parse_single_file(filepath: Path) -> tuple[list[dict], str | None]:
317 |     """Faz parsing de um único arquivo XML de NFe.
318 |     Parses a single NFe XML file.
319 | 
320 |     Args:
321 |         filepath: caminho do arquivo .xml
322 | 
323 |     Returns:
324 |         (rows, error_msg):
325 |             rows: lista de dicts (1 por produto). Vazia se erro.
326 |             error_msg: None em sucesso; string descritiva em falha.
327 | 
328 |     Esta função é o **ponto de paralelização** — ela é chamada por
329 |     `multiprocessing.Pool.map()`. DEVE permanecer pura (sem state global,
330 |     sem efeitos colaterais persistentes).
331 |     """
332 |     filepath = Path(filepath)
333 | 
334 |     root = load_xml(filepath, NFE_NS_BYTES)
335 |     if root is None:
336 |         return [], f"Falha ao carregar XML: {filepath.name}"
337 | 
338 |     # Validação Fail Fast — ver CLAUDE.md do projeto seção 2.1
339 |     # Fail Fast validation — see project CLAUDE.md section 2.1
340 |     if root.find(".//nNF") is None:
341 |         return [], f"Tag crítica ausente (nNF): {filepath.name}"
342 | 
343 |     dets = root.findall(".//det")
344 |     if not dets:
345 |         return [], f"Nenhum produto (<det>) encontrado: {filepath.name}"
346 | 
347 |     doc_fields = _extract_doc_fields(root)
348 |     rows = []
349 |     for det in dets:
350 |         row = _empty_row()
351 |         row.update(doc_fields)
352 |         row.update(_extract_product_fields(det))
353 |         rows.append(row)
354 | 
355 |     return rows, None
```

Chamada por: `parse_folder` — na linha 399 (sequencial) ou na linha 402 (via `Pool.map`). É a função mais importante do arquivo.

- **Linha 316** — assinatura: recebe `Path`, devolve `tuple[list[dict], str | None]`.
- **Linhas 328-330** — a docstring registra a restrição de projeto: **precisa ser pura**. Sem estado global, sem efeito colateral persistente. A razão é técnica: no Windows o `multiprocessing` usa *spawn*, então a função e seus argumentos são serializados (pickle) e reconstruídos no worker; qualquer estado do processo pai não existe lá.
- **Linha 332** — `filepath = Path(filepath)`: normalização defensiva. Custa nada e permite chamar com string (o que os testes fazem).
- **Linhas 334-336** — carrega o XML. `root is None` cobre **todos** os erros de leitura e de sintaxe, que já foram logados dentro de `load_xml`. Devolve `([], "Falha ao carregar XML: nome.xml")` — o padrão `(rows, error)`.
- **Linhas 338-341** — Fail Fast #1: `nNF` ausente. Note que se usa `root.find(".//nNF") is None` direto, e não `safe_text`, porque aqui interessa a existência da tag, não o texto. O `CLAUDE.md` seção 2.1 lista `nNF` como tag crítica.
- **Linhas 343-345** — Fail Fast #2: `root.findall(".//det")` vazio. `findall` (plural) devolve **lista** de todos os itens — é o mesmo que o VBA fazia com `SelectNodes("//det")` e testava `PRODUTOS.Length <> 0` (linha 232 do `.bas`). Sem produto não há linha a gerar; o arquivo é pulado com motivo.
- **Linha 347** — extrai os 80 campos de documento, **uma vez**.
- **Linhas 348-353** — o loop de montagem, três passos por item:
  1. `_empty_row()` → 106 chaves vazias;
  2. `row.update(doc_fields)` → sobrescreve 80;
  3. `row.update(_extract_product_fields(det))` → sobrescreve 26.
  80 + 26 = 106 e os dois conjuntos são disjuntos, o que significa que, num XML completo, nenhuma chave permanece `""` por falta de escrita (embora várias fiquem `MISSING` por falta de tag). A ordem importa: produto **depois** de documento, para que um eventual conflito de chave fique com o valor do item.
- **Linha 355** — `return rows, None`: sucesso. `None` no segundo elemento é o sinal que `parse_folder` testa.

Nada aqui levanta exceção para o chamador em caso de XML ruim. É o que permite que um lote de 40 mil arquivos com 13 problemas termine com sucesso.

### 8.14. `parse_folder` — varredura, paralelismo e estatísticas

```python
358 | def parse_folder(
359 |     folder: Path,
360 |     workers: int = 0,
361 | ) -> tuple[list[dict], dict]:
362 |     """Faz parsing de todos os XMLs de NFe em uma pasta (recursivo).
363 |     Parses all NFe XMLs in a folder (recursive).
364 | 
365 |     Args:
366 |         folder: pasta raiz a varrer (subpastas incluídas via rglob)
367 |         workers: 0 = auto (cpu_count - 1), 1 = sequencial, >1 = paralelo
368 | 
369 |     Returns:
370 |         (rows, stats):
371 |             rows: lista de todos os dicts agregados
372 |             stats: {
373 |                 'files_total': total de XMLs encontrados,
374 |                 'files_processed': processados com sucesso,
375 |                 'files_failed': falharam (pulados),
376 |                 'error_files': lista de "nome.xml: motivo" (limitado a 50)
377 |             }
378 |     """
379 |     folder = Path(folder)
380 |     xml_files = sorted(folder.rglob("*.xml"))
381 | 
382 |     stats = {
383 |         "files_total": len(xml_files),
384 |         "files_processed": 0,
385 |         "files_failed": 0,
386 |         "error_files": [],
387 |     }
388 | 
389 |     if not xml_files:
390 |         return [], stats
391 | 
```

Chamada por: `main.main`, linha 213, via a tupla de `PARSERS` (`parse_fn(args.input_folder, workers=args.workers)`).

- **Linhas 358-361** — assinatura: `folder: Path`, `workers: int = 0`; devolve `tuple[list[dict], dict]`.
- **Linhas 362-378** — a docstring documenta o contrato de `workers` (0/1/N) e as quatro chaves de `stats`, incluindo o limite de 50 em `error_files`.
- **Linha 379** — `Path(folder)`, normalização defensiva.
- **Linha 380** — `sorted(folder.rglob("*.xml"))`. Três decisões numa linha:
  - `rglob` = varredura **recursiva** (subpastas incluídas). Decisão do Plan Mode; é diferença de comportamento em relação ao VBA, que só lia `pasta.Files` do primeiro nível (linha 63 do `.bas`).
  - `sorted` = ordem determinística. Sem ele, a ordem viria do sistema de arquivos e duas execuções sobre a mesma pasta poderiam gerar `.xlsx` com linhas em ordem diferente — o que quebraria comparação por hash na validação.
  - `"*.xml"` é case-sensitive no padrão glob do `pathlib`, mas o Windows trata nomes de arquivo sem diferenciar caixa, então `.XML` também casa nesta plataforma. Em Linux não casaria; o alvo é Windows.
- **Linhas 382-387** — `stats` inicializado com zeros e lista vazia.
- **Linhas 389-390** — retorno antecipado para pasta sem XML: `([], stats)` com `files_total = 0`. Quem transforma isso em erro fatal é o `main` (linhas 216-218). A separação é boa: o parser relata fatos, o `main` decide política.

```python
392 |     # Decidir modo de execução / Decide execution mode
393 |     if workers == 0:
394 |         workers = max(1, multiprocessing.cpu_count() - 1)
395 | 
396 |     sequential = workers == 1 or len(xml_files) < PARALLEL_THRESHOLD
397 | 
398 |     if sequential:
399 |         results = [parse_single_file(f) for f in xml_files]
400 |     else:
401 |         with Pool(processes=workers) as pool:
402 |             results = pool.map(parse_single_file, xml_files)
403 | 
404 |     all_rows: list[dict] = []
405 |     for filepath, (rows, error) in zip(xml_files, results):
406 |         if error is not None:
407 |             stats["files_failed"] += 1
408 |             if len(stats["error_files"]) < 50:
409 |                 stats["error_files"].append(f"{filepath.name}: {error}")
410 |             log.warning("%s: %s", filepath.name, error)
411 |         else:
412 |             stats["files_processed"] += 1
413 |             all_rows.extend(rows)
414 | 
415 |     return all_rows, stats
```

- **Linhas 393-394** — `workers == 0` → `max(1, cpu_count() - 1)`. O `-1` deixa um núcleo para o sistema operacional e para o Excel, que está aberto esperando; o `max(1, ...)` protege máquina de 1 núcleo, onde a conta daria 0 e `Pool(processes=0)` levantaria `ValueError`.
- **Linha 396** — a decisão de modo: `sequential = workers == 1 or len(xml_files) < PARALLEL_THRESHOLD`. Basta uma das duas condições. Note que `--workers 1` força sequencial mesmo com 40 mil arquivos — é o interruptor de diagnóstico quando se suspeita do paralelismo.
- **Linha 399** — modo sequencial: list comprehension. Simples, sem overhead, e é o caminho que os testes exercitam (as fixtures são 3 arquivos).
- **Linhas 400-402** — modo paralelo: `with Pool(processes=workers) as pool: results = pool.map(parse_single_file, xml_files)`.
  - O `with` garante `terminate()` dos workers ao sair do bloco, inclusive por exceção.
  - `pool.map` preserva a **ordem** da entrada na saída — é isso que legitima o `zip` da linha 405.
  - `pool.map` também é bloqueante e materializa a lista inteira de resultados; não há `imap` nem chunking explícito (o `map` usa chunksize automático).
- **Linha 404** — `all_rows: list[dict] = []`, o acumulador.
- **Linha 405** — `zip(xml_files, results)` com desempacotamento aninhado `(rows, error)` no próprio `for`. Duas listas alinhadas por posição: o arquivo e o que ele produziu.
- **Linhas 406-410** — caminho de falha: incrementa `files_failed`; anexa `"nome.xml: motivo"` a `error_files` **só até 50** (para não inflar o JSON que o VBA vai ler nem o MsgBox); e loga `log.warning` **sempre**, sem limite — o log é a lista completa.
- **Linhas 411-413** — caminho de sucesso: incrementa `files_processed` e `extend` (não `append`) das linhas, porque cada arquivo devolve **uma lista** de linhas.
- **Linha 415** — devolve `(all_rows, stats)`.

Uma consequência arquitetural desta função: **todas** as linhas do lote ficam simultaneamente em memória. Para os 39.793 XMLs / 54.856 linhas do teste real isso foi confortável; é o risco #3 do `ROADMAP.md` e o ponto onde uma futura escrita em streaming entraria.

---

## 9. src/writer.py — do dict à célula formatada

Arquivo de 311 linhas. Recebe uma lista de dicts e produz o `.xlsx`. Não sabe o que é XML, não sabe o que é NF-e — exceto por dois acoplamentos deliberados: importa `NFE_LABELS` para os rótulos e trata a coluna `RATEIO` como caso especial quando `doc_type == "nfe"`.

### 9.1. Docstring e imports

```python
 1 | """Escrita de relatório `.xlsx` formatado via openpyxl.
 2 | Formatted `.xlsx` report writing via openpyxl.
 3 | 
 4 | Layout:
 5 | - Linha 1: banner reservado para título/identificação (preenchido futuramente)
 6 | - Linha 2: headers das colunas (negrito, fundo escuro, fonte branca)
 7 | - Linha 3..: dados (uma linha por produto)
 8 | - AutoFilter ativo, freeze panes em A3, autofit aproximado de largura
 9 | - Coluna RATEIO: cor de fundo verde (SIM) ou vermelha (NÃO) — herdado do VBA
10 | """
11 | 
12 | from __future__ import annotations
13 | 
14 | import logging
15 | from pathlib import Path
16 | 
17 | from openpyxl import Workbook
18 | from openpyxl.styles import Alignment, Font, PatternFill
19 | from openpyxl.utils import get_column_letter
20 | 
21 | from src.config.common import MISSING
22 | from src.config.nfe import NFE_LABELS
23 | 
24 | log = logging.getLogger(__name__)
```

- **Linhas 1-10** — a docstring descreve o layout final: linha 1 banner, linha 2 headers, linha 3+ dados.
- **Linha 15** — `Path` para normalizar `output_path` (linha 136) e para o teste de existência da logo (linha 177).
- **Linha 17** — `Workbook` de `openpyxl`: a planilha em memória.
- **Linha 18** — `Alignment`, `Font`, `PatternFill` de `openpyxl.styles`: os três objetos de estilo usados. `PatternFill` é o preenchimento de fundo (banner, header, RATEIO).
- **Linha 19** — `get_column_letter` de `openpyxl.utils`: converte índice numérico em letra de coluna (`1 → "A"`, `106 → "DB"`). Usado nas linhas 265 e 310. Faz o que o VBA fazia com `Split(Cells(1, UC).Address, "$")(1)`.
- **Linha 21** — `MISSING`: usado uma única vez, na linha 304, para excluir placeholders do cálculo de largura.
- **Linha 22** — `NFE_LABELS`: usado em `_write_headers` (204) e em `_apply_layout` (300).
- **Linha 24** — logger `src.writer`.

### 9.2. Constantes de estilo

```python
26 | # Cores RATEIO — preservam comportamento do VBA legado.
27 | # RATEIO colors — preserve legacy VBA behavior.
28 | RATEIO_COLOR_SIM = "DDEEA5"  # RGB(221, 238, 165) — verde claro / light green
29 | RATEIO_COLOR_NAO = "FF3B3B"  # RGB(255,  59,  59) — vermelho / red
30 | 
31 | # Cores de header — alinhadas com paleta do projeto (verde escuro Fertipar).
32 | # Header colors — aligned with project palette (Fertipar dark green).
33 | HEADER_BG = "284734"  # Verde escuro
34 | HEADER_FONT = "FFFFFF"  # Branco
35 | BANNER_COLOR = "D8E4DF"  # Verde Claro
36 | 
37 | LOGO_PATH = Path(
38 |     r"S:\CONTROL\FISCAL_REPORTS\15_LOGOS_GRUPO_FERTIPAR\GRUPO_FERTIPAR_FUNDO_CLARO.png"
39 | )
40 | 
41 | # Limite de caracteres para autofit — evita colunas absurdamente largas.
42 | # Char limit for autofit — prevents absurdly wide columns.
43 | MAX_COL_WIDTH = 60
```

- **Linhas 28-29** — as cores de RATEIO em hexadecimal, com o RGB do VBA no comentário para rastreabilidade: `DDEEA5` = `RGB(221, 238, 165)` (linha 681 do `.bas`) e `FF3B3B` = `RGB(255, 59, 59)` (linha 686). `openpyxl` usa hex; o VBA usava a função `RGB`.
- **Linhas 33-35** — paleta do header: fundo verde escuro `284734`, fonte branca, banner `D8E4DF`. O `284734` corresponde ao `RGB(42, 71, 52)` que o VBA usava em `FormatarPlanilha_REINF` (linha 250 de `Funções.bas`).
- **Linhas 37-39** — `LOGO_PATH` em `S:`, com prefixo `r`. É a única leitura de rede em tempo de execução no fluxo de escrita, e é opcional (linhas 177-185).
- **Linha 43** — `MAX_COL_WIDTH = 60`: teto de largura. Impede que `infCpl` (texto livre de centenas de caracteres) crie uma coluna intransitável.

### 9.3. As três categorias de coluna

```python
45 | # Colunas que devem ser formatadas como data (DD/MM/AAAA) no Excel.
46 | # Columns to be formatted as date (DD/MM/YYYY) in Excel.
47 | DATE_COLUMNS = {"dhEmi", "dhRecbto", "dDI", "dDesemb"}
```

- **Linha 47** — `DATE_COLUMNS`: 4 colunas. É um `set`, não lista — a busca `col in DATE_COLUMNS` é O(1), e ela roda uma vez por coluna em `_write_data` (linhas 220-229) e em `_apply_layout` (linha 293). Só entram aqui colunas cujo valor é `datetime` (produzido por `parse_date`); ordenar/filtrar por mês no Excel depende disso.

```python
49 | # Colunas que devem ser formatadas como moeda contábil BR no Excel.
50 | # Columns to be formatted as Brazilian accounting currency in Excel.
51 | MONETARY_COLUMNS = {
52 |     "vBCTot",
53 |     "vICMSTot",
54 |     "vProdTot",
55 |     "vFrete",
56 |     "vSeg",
57 |     "vDesc",
58 |     "vII",
59 |     "vIPITot",
60 |     "vPISTot",
61 |     "vCOFINSTot",
62 |     "vNF",
63 |     "vProd",
64 |     "vBC_ICMS",
65 |     "vICMS",
66 |     "vBC_IPI",
67 |     "vIPI",
68 |     "vBC_PIS",
69 |     "vPIS",
70 |     "vBC_COFINS",
71 |     "vCOFINS",
72 |     "vICMSDeson",
73 |     "vICMSDeson_det",
74 |     "vFCP",
75 |     "IBSCBSTot_vBCIBSCBS",
76 |     "IBSCBSTot_vDifUF",
77 |     "IBSCBSTot_vDevTribUF",
78 |     "IBSCBSTot_vIBSUF",
79 |     "IBSCBSTot_vDifMun",
80 |     "IBSCBSTot_vDevTribMun",
81 |     "IBSCBSTot_vIBSMun",
82 |     "IBSCBSTot_vIBS",
83 |     "IBSCBSTot_vCredPresIBS",
84 |     "IBSCBSTot_vCredPresCondSusIBS",
85 |     "IBSCBSTot_vDifCBS",
86 |     "IBSCBSTot_vDevTribCBS",
87 |     "IBSCBSTot_vCBS",
88 |     "IBSCBSTot_vCredPresCBS",
89 |     "IBSCBSTot_vCredPresCondSusCBS",
90 | }
```

- **Linhas 51-90** — `MONETARY_COLUMNS`, **38 colunas** (contagem confirmada). A composição, na ordem em que aparecem no `set`:
  - 11 totais clássicos (`vBCTot` … `vNF`);
  - 9 valores de item (`vProd`, `vBC_ICMS`, `vICMS`, `vBC_IPI`, `vIPI`, `vBC_PIS`, `vPIS`, `vBC_COFINS`, `vCOFINS`);
  - 3 campos que podem vir `MISSING` (`vICMSDeson`, `vICMSDeson_det`, `vFCP`);
  - 15 totalizadores IBS/CBS (`IBSCBSTot_*`).
- A expansão de 20 → 38 é a mudança de 2026-05-11 registrada no `ROADMAP.md`. O que **não** está aqui é intencional: `qCom` (unidade variável) e todas as 11 colunas `IBSCBS_*` de item que não são totalizadores.

```python
 92 | # Colunas que devem ser formatadas como porcentagem no Excel.
 93 | # Columns to be formatted as percentage in Excel.
 94 | PERCENT_COLUMNS = {
 95 |     "pICMS",
 96 |     "pIPI",
 97 |     "pPIS",
 98 |     "pCOFINS",
 99 |     "IBSCBS_pCBS",
100 |     "IBSCBS_pIBSUF",
101 |     "IBSCBS_pIBSMun",
102 | }
103 | 
104 | # Strings de formato Excel.
105 | # Excel format strings.
106 | DATE_FORMAT = "DD/MM/YYYY"
107 | # Formato contábil brasileiro: "R$ 1.234,56" com alinhamento de centavos
108 | # e parênteses para negativos. Equivale ao "Contábil" do Excel.
109 | # Brazilian accounting format: "R$ 1,234.56" with aligned cents and
110 | # parentheses for negatives. Equivalent to Excel's "Accounting".
111 | ACCOUNTING_FORMAT = r'_-"R$" * #,##0.00_-;-"R$" * #,##0.00_-;_-"R$" * "-"??_-;_-@_-'
112 | 
113 | # Strings de formato percentual.
114 | # Percentage format strings.
115 | PERCENT_FORMAT = '0.0000"%"'
```

- **Linhas 94-102** — `PERCENT_COLUMNS`, 7 colunas: as 4 alíquotas clássicas mais 3 do IBS/CBS. Exatamente as 7 divergências percentuais da seção 13.
- **Linha 106** — `DATE_FORMAT = "DD/MM/YYYY"`: formato brasileiro.
- **Linhas 107-111** — `ACCOUNTING_FORMAT`: string de formato do Excel para o estilo "Contábil". Lendo as quatro seções separadas por `;`: positivo, negativo, zero (mostrado como `"-"`), texto. O `_-` insere espaço do tamanho de um hífen (alinhamento), o `*` repete o próximo caractere para preencher a largura (é o que empurra o `R$` para a esquerda e o número para a direita), e o `??` reserva espaço para os centavos. Escrita como raw string (`r'...'`) porque contém `\` — sem o `r`, `\ ` seria interpretado como escape do Python.
- **Linha 115** — `PERCENT_FORMAT = '0.0000"%"'`. Este é o ponto que mais confunde e o mais importante de entender: as aspas em volta do `%` fazem dele um **literal**, não o operador de porcentagem do Excel. O formato nativo `0.00%` **multiplica por 100** ao exibir; `0.0000"%"` só cola o caractere. É essa escolha que casa com `safe_aliquota` devolvendo valor cru: `18.0` exibe `18.0000%`. Se o formato fosse `0.00%`, a mesma célula mostraria `1800.00%`. As 4 casas decimais vêm da mudança de 2026-05-11.

### 9.4. `write_xlsx` — a orquestração da escrita

```python
118 | def write_xlsx(
119 |     rows: list[dict],
120 |     output_path: Path,
121 |     columns: list[str],
122 |     doc_type: str = "nfe",
123 | ) -> int:
124 |     """Escreve `rows` em `output_path` como `.xlsx` formatado.
125 |     Writes `rows` to `output_path` as formatted `.xlsx`.
126 | 
127 |     Args:
128 |         rows: lista de dicts, uma linha cada (chaves devem cobrir `columns`)
129 |         output_path: caminho do arquivo de saída
130 |         columns: lista ordenada de nomes de coluna a escrever
131 |         doc_type: "nfe" ativa coloração condicional da coluna RATEIO
132 | 
133 |     Returns:
134 |         Número de linhas de dados escritas (excluindo headers).
135 |     """
136 |     output_path = Path(output_path)
137 |     output_path.parent.mkdir(parents=True, exist_ok=True)
138 | 
139 |     wb = Workbook()
140 |     ws = wb.active
141 |     ws.title = doc_type.upper()
142 | 
143 |     _write_banner(ws, columns)
144 |     _write_headers(ws, columns)
145 |     _write_data(ws, rows, columns)
146 | 
147 |     if doc_type == "nfe" and "RATEIO" in columns:
148 |         _apply_rateio_coloring(ws, rows, columns)
149 | 
150 |     _apply_layout(ws, columns, rows)
151 | 
152 |     wb.save(output_path)
153 |     log.info("Arquivo gerado: %s (%d linhas)", output_path, len(rows))
154 |     return len(rows)
```

Chamada por: `main.main`, linha 223. Único ponto de entrada público do módulo.

- **Linhas 118-123** — assinatura. `rows` são os dicts do parser; `output_path` vem do `--output-file`; `columns` vem de `PARSERS` (é `NFE_COLUMNS`); `doc_type` tem default `"nfe"` mas é sempre passado explicitamente pelo `main`.
- **Linha 136** — `Path(output_path)`, normalização.
- **Linha 137** — `output_path.parent.mkdir(parents=True, exist_ok=True)`: cria a pasta de destino se necessário. Se não houver permissão, o `PermissionError` sobe daqui e é capturado no `main` (linha 225) como `OUTPUT_PERMISSION`.
- **Linhas 139-141** — cria o workbook, pega a planilha ativa (`wb.active`, que o `openpyxl` cria por padrão) e nomeia a aba com `doc_type.upper()` → `"NFE"`.
- **Linhas 143-145** — as três etapas de escrita, em ordem: banner, headers, dados. A ordem é obrigatória apenas por legibilidade — cada função escreve em linhas distintas.
- **Linhas 147-148** — a coloração de RATEIO é condicional em **duas** guardas: o tipo é `nfe` **e** a coluna existe na lista recebida. A segunda guarda evita `ValueError` no `columns.index("RATEIO")` da linha 245.
- **Linha 150** — layout por último, porque precisa saber quantas linhas foram escritas para definir o intervalo do AutoFilter.
- **Linha 152** — `wb.save(output_path)`: é **aqui** que o arquivo toca o disco. Tudo antes era memória. É também aqui que nasce o `PermissionError` do caso "planilha aberta no Excel".
- **Linha 153** — log com caminho e contagem.
- **Linha 154** — `return len(rows)`, que vira `rows_written` no JSON. Note: é o tamanho da lista recebida, não uma contagem de células escritas.

### 9.5. `_write_banner`

```python
162 | def _write_banner(ws, columns: list[str]) -> None:
163 |     """Pinta a linha 1 (banner) e embute a logo em A1 quando disponível.
164 |     Paints row 1 (banner) and embeds the logo at A1 when available.
165 | 
166 |     Banner = faixa colorida acima do header; logo entra sobreposta em A1.
167 |     Banner = colored strip above the header; logo is overlaid at A1.
168 |     """
169 |     banner_fill = PatternFill(
170 |         start_color=BANNER_COLOR, end_color=BANNER_COLOR, fill_type="solid"
171 |     )
172 |     ws.row_dimensions[1].height = 115
173 | 
174 |     for col_idx in range(1, len(columns) + 1):
175 |         ws.cell(row=1, column=col_idx).fill = banner_fill
176 | 
177 |     if LOGO_PATH.exists():
178 |         from openpyxl.drawing.image import Image
179 | 
180 |         img = Image(str(LOGO_PATH))
181 |         img.width = 173
182 |         img.height = 151
183 |         ws.add_image(img, "A1")
184 |     else:
185 |         log.warning("Logo não encontrada em %s — relatório gerado sem logo", LOGO_PATH)
186 | 
```

Chamada por: `write_xlsx`, linha 143.

- **Linhas 169-171** — cria o `PatternFill` verde-claro. `start_color` e `end_color` iguais com `fill_type="solid"` é a forma de dizer "cor sólida" no `openpyxl`.
- **Linha 172** — altura de 115 pontos na linha 1, para caber a logo. Mesmo número do VBA (`Range("A1").RowHeight = 115`, linha 248 de `Funções.bas`).
- **Linhas 174-175** — pinta **célula por célula** de 1 até `len(columns)`. Não usa merge: a faixa continua sendo 106 células independentes, o que evita problemas de AutoFilter e de cópia de dados.
- **Linhas 177-183** — a logo. `LOGO_PATH.exists()` é checado a cada execução (é caminho de rede). O `from openpyxl.drawing.image import Image` está **dentro** do `if`: import tardio, deliberado, porque esse módulo depende de `Pillow` e só é necessário quando há logo. Tamanho fixo 173×151 px, ancorada em `A1`.
- **Linhas 184-185** — sem a logo, `log.warning` e o relatório sai sem imagem. Degradação graciosa: `S:` indisponível não impede a entrega do relatório.

### 9.6. `_write_headers`

```python
188 | def _write_headers(ws, columns: list[str]) -> None:
189 |     """Escreve os headers na linha 2 (labels PT-BR pareados com o VBA legado).
190 |     Writes headers on row 2 (PT-BR labels paired with legacy VBA output).
191 | 
192 |     Usa `NFE_LABELS` para traduzir chaves técnicas (ex: 'nNF' → 'Número da NF').
193 |     Uses `NFE_LABELS` to translate technical keys (e.g. 'nNF' → 'Número da NF').
194 |     """
195 |     header_font = Font(name="Calibri", size=14, bold=True, color=HEADER_FONT)
196 |     header_fill = PatternFill(
197 |         start_color=HEADER_BG, end_color=HEADER_BG, fill_type="solid"
198 |     )
199 |     center = Alignment(horizontal="center", vertical="center")
200 | 
201 |     ws.row_dimensions[2].height = 35
202 | 
203 |     for col_idx, col_name in enumerate(columns, start=1):
204 |         label = NFE_LABELS.get(col_name, col_name)
205 |         cell = ws.cell(row=2, column=col_idx, value=label)
206 |         cell.font = header_font
207 |         cell.fill = header_fill
208 |         cell.alignment = center
```

Chamada por: `write_xlsx`, linha 144.

- **Linha 195** — `Font(name="Calibri", size=14, bold=True, color=HEADER_FONT)`. Objeto de estilo criado **uma vez** e reatribuído a cada célula (linha 206) — `openpyxl` permite compartilhar objetos de estilo, e criar um por célula seria desperdício.
- **Linhas 196-199** — fill do header e alinhamento centralizado (horizontal e vertical).
- **Linha 201** — altura 35 pt na linha 2.
- **Linhas 203-208** — o loop: `enumerate(columns, start=1)` porque as colunas do Excel são 1-based.
  - **Linha 204** — `NFE_LABELS.get(col_name, col_name)`: traduz a chave técnica para o rótulo PT-BR e, se não houver rótulo, escreve a própria chave. Esse fallback é o que a asserção da linha 388 de `config/nfe.py` torna inalcançável para a NFe — e é o que permitirá o writer atender outros tipos de documento antes de terem tabela de rótulos.
  - **Linha 205** — `ws.cell(row=2, column=col_idx, value=label)` cria e preenche em uma chamada.
  - **Linhas 206-208** — aplica fonte, fundo e alinhamento.

### 9.7. `_write_data` — o laço quente

```python
211 | def _write_data(ws, rows: list[dict], columns: list[str]) -> None:
212 |     """Escreve linhas de dados a partir da linha 3.
213 |     Writes data rows starting at row 3."""
214 |     center = Alignment(horizontal="center", vertical="center")
215 | 
216 |     data_font = Font(name="Calibri", size=10)
217 | 
218 |     # Pré-computa qual formato cada coluna recebe (evita lookup por célula).
219 |     # Pre-compute format per column (avoids per-cell lookup).
220 |     formats_per_col = [
221 |         DATE_FORMAT
222 |         if col in DATE_COLUMNS
223 |         else ACCOUNTING_FORMAT
224 |         if col in MONETARY_COLUMNS
225 |         else PERCENT_FORMAT
226 |         if col in PERCENT_COLUMNS
227 |         else None
228 |         for col in columns
229 |     ]
230 | 
231 |     for row_offset, row_dict in enumerate(rows, start=3):
232 |         for col_idx, col_name in enumerate(columns, start=1):
233 |             value = row_dict.get(col_name, "")
234 |             cell = ws.cell(row=row_offset, column=col_idx, value=value)
235 |             cell.alignment = center
236 |             cell.font = data_font
237 |             fmt = formats_per_col[col_idx - 1]
238 |             if fmt is not None:
239 |                 cell.number_format = fmt
```

Chamada por: `write_xlsx`, linha 145. É o trecho executado mais vezes em todo o programa: 54.856 linhas × 106 colunas ≈ 5,8 milhões de células no lote real. Cada microssegundo aqui é multiplicado por 5,8 milhões — o que explica cada decisão de otimização.

- **Linhas 214-216** — `Alignment` e `Font` criados **uma vez** fora do laço.
- **Linhas 218-229** — `formats_per_col`: uma lista com o `number_format` de cada coluna, pré-computada por uma cadeia de expressões condicionais. A alternativa ingênua seria testar `col in DATE_COLUMNS`/`MONETARY_COLUMNS`/`PERCENT_COLUMNS` dentro do laço interno, ou seja, até 3 buscas × 5,8 milhões. Aqui são 3 buscas × 106. A ordem de precedência é data → monetário → percentual → `None` (sem formato); os conjuntos são disjuntos, então a ordem não muda resultado, só custo.
- **Linha 231** — `enumerate(rows, start=3)`: os dados começam na linha 3 (1 = banner, 2 = header). `row_offset` é o número da linha no Excel.
- **Linha 232** — `enumerate(columns, start=1)`: a ordem de `NFE_COLUMNS` **é** a ordem das colunas. Este é o ponto onde o contrato de offsets se materializa.
- **Linha 233** — `row_dict.get(col_name, "")`: célula vazia se a chave faltar. Com `_empty_row` garantindo as 106 chaves, o default é rede de segurança.
- **Linha 234** — escreve a célula. O `openpyxl` infere o tipo: `float` vira número, `datetime` vira data serial do Excel, `str` vira texto. É por isso que `MISSING` numa coluna monetária fica texto e ignora o formato.
- **Linhas 235-236** — alinhamento e fonte.
- **Linhas 237-239** — aplica o formato pré-computado, se houver. `formats_per_col[col_idx - 1]` compensa o `start=1` do `enumerate`.

### 9.8. `_apply_rateio_coloring`

```python
242 | def _apply_rateio_coloring(ws, rows: list[dict], columns: list[str]) -> None:
243 |     """Aplica cor de fundo verde/vermelho na coluna RATEIO conforme valor.
244 |     Applies green/red background to RATEIO column based on value."""
245 |     rateio_col_idx = columns.index("RATEIO") + 1
246 |     fill_sim = PatternFill(
247 |         start_color=RATEIO_COLOR_SIM, end_color=RATEIO_COLOR_SIM, fill_type="solid"
248 |     )
249 |     fill_nao = PatternFill(
250 |         start_color=RATEIO_COLOR_NAO, end_color=RATEIO_COLOR_NAO, fill_type="solid"
251 |     )
252 | 
253 |     for row_offset, row_dict in enumerate(rows, start=3):
254 |         cell = ws.cell(row=row_offset, column=rateio_col_idx)
255 |         if row_dict.get("RATEIO") == "SIM":
256 |             cell.fill = fill_sim
257 |         else:
258 |             cell.fill = fill_nao
```

Chamada por: `write_xlsx`, linha 148, apenas quando `doc_type == "nfe"` e a coluna existe.

- **Linha 245** — `columns.index("RATEIO") + 1`: descobre a posição da coluna pela lista (offset 60 na lista, coluna 61 do Excel, letra `BI` — conferido em execução). Não há número mágico: se a ordem de `NFE_COLUMNS` mudar, isto acompanha.
- **Linhas 246-251** — os dois fills, criados uma vez.
- **Linhas 253-258** — percorre as linhas de dados e pinta verde quando o valor é exatamente `"SIM"`, vermelho em **qualquer** outro caso (inclusive `""`, se algum dia a chave faltar). Espelha o `If/Else` do VBA (linhas 678-688 do `.bas`), que também não tinha terceiro estado.
- Note que aqui se usa `ws.cell(row=..., column=...)` **sem** `value`: recupera a célula já escrita por `_write_data` e só troca o `fill`. Um segundo passe sobre uma coluna (54.856 células) é barato; um segundo passe sobre todas seria não.

### 9.9. `_apply_layout` — filtro, painéis e larguras

```python
261 | def _apply_layout(ws, columns: list[str], rows: list[dict]) -> None:
262 |     """Aplica AutoFilter, freeze panes, altura de linhas e largura aproximada.
263 |     Applies AutoFilter, freeze panes, row height and approximate column width."""
264 |     num_rows = len(rows)
265 |     last_col_letter = get_column_letter(len(columns))
266 |     last_row = max(2, num_rows + 2)
267 | 
268 |     ws.auto_filter.ref = f"A2:{last_col_letter}{last_row}"
269 |     ws.freeze_panes = "A3"
270 | 
271 |     for row_idx in range(3, last_row + 1):
272 |         ws.row_dimensions[row_idx].height = 20
273 | 
274 |     # Larguras constantes — não precisam varrer dados.
275 |     # Constant widths — no data scan needed.
276 |     DATE_WIDTH = 35  # "DD/MM/YYYY" (35) + margem
277 |     PERCENT_WIDTH = 35  # "100.00%"  (35) + margem
278 | 
279 |     def _money_len(v):
280 |         """Comprimento de v formatado como contábil BR, sem alocar string.
281 |         Length of v as BR accounting, no string allocation."""
282 |         if not isinstance(v, (int, float)):
283 |             return len(str(v))
284 |         abs_int = abs(int(v))
285 |         digits = len(str(abs_int))
286 |         seps = (digits - 1) // 3
287 |         sign = 1 if v < 0 else 0
288 |         return 5 + sign + digits + seps + 3  # "R$ " + sinal + dígitos + seps + ",XX"
```

Chamada por: `write_xlsx`, linha 150, por último. É a função que passou pela refatoração de performance de 2026-05-11 (autofit de ~10s para ~0,5s em 54 mil linhas, conforme `ROADMAP.md`).

- **Linha 264** — `num_rows = len(rows)`.
- **Linha 265** — `last_col_letter = get_column_letter(len(columns))` → `"DB"` para 106 colunas.
- **Linha 266** — `last_row = max(2, num_rows + 2)`: as duas linhas de cabeçalho deslocam o total. O `max(2, ...)` cobre o caso de zero linhas, garantindo que o intervalo do AutoFilter seja válido (é o caso do teste `test_write_xlsx_lista_vazia`).
- **Linha 268** — `ws.auto_filter.ref = f"A2:{last_col_letter}{last_row}"`: filtro ancorado na **linha 2** (os headers), não na 1.
- **Linha 269** — `ws.freeze_panes = "A3"`: congela tudo acima da linha 3, ou seja, banner e header ficam fixos na rolagem. Equivale ao `Range("A3").Select` + `FreezePanes = True` do VBA.
- **Linhas 271-272** — altura fixa de 20 pt em cada linha de dados. É um laço por linha (não por célula), portanto 54.856 iterações baratas.
- **Linhas 276-277** — `DATE_WIDTH` e `PERCENT_WIDTH`, ambos 35. **Os comentários dessas duas linhas estão errados**: dizem que `"DD/MM/YYYY"` e `"100.00%"` têm 35 caracteres, o que não é verdade (têm 10 e 7). O número 35 é a largura escolhida; o comentário parece resíduo de uma edição anterior. Comportamento não afetado.
- **Linhas 279-288** — `_money_len`, função aninhada (fechamento local, sem custo de atributo de módulo). Calcula o **comprimento** que o valor teria formatado como contábil, **sem** construir a string — evita 5,8 milhões de alocações. Passo a passo:
  - **281-283** — não numérico → `len(str(v))`.
  - **284** — `abs_int = abs(int(v))`: parte inteira em módulo.
  - **285** — `digits`: quantos dígitos tem a parte inteira.
  - **286** — `seps = (digits - 1) // 3`: quantos separadores de milhar. Para 4 dígitos → 1; para 7 → 2.
  - **287** — `sign`: 1 caractere extra se negativo.
  - **288** — `5 + sign + digits + seps + 3`. O comentário decompõe: `"R$ "` + sinal + dígitos + separadores + `",XX"`. Conferindo com `vNF = 5450.0`: `5 + 0 + 4 + 1 + 3 = 13`, e `"R$ 5.450,00"` tem 11 caracteres — a fórmula é uma estimativa com folga, não uma medida exata. Para largura de coluna, folga é preferível a corte.

```python
290 |     for col_idx, col_name in enumerate(columns, start=1):
291 |         # Caminhos rápidos — largura fixa, sem varrer células.
292 |         # Fast paths — fixed width, no cell scan.
293 |         if col_name in DATE_COLUMNS:
294 |             width = DATE_WIDTH
295 |         elif col_name in PERCENT_COLUMNS:
296 |             width = PERCENT_WIDTH
297 |         else:
298 |             # Caminho geral: maior entre label PT-BR e dados.
299 |             # General path: max between PT-BR label and data.
300 |             max_len = len(NFE_LABELS.get(col_name, col_name))
301 |             is_money = col_name in MONETARY_COLUMNS
302 |             for row_dict in rows:  # ← itera dict diretamente
303 |                 v = row_dict.get(col_name)
304 |                 if v is None or v == "" or v == MISSING:
305 |                     continue
306 |                 length = _money_len(v) if is_money else len(str(v))
307 |                 if length > max_len:
308 |                     max_len = length
309 |             width = min(max_len + 10, MAX_COL_WIDTH)
310 |         ws.column_dimensions[get_column_letter(col_idx)].width = width
```

- **Linha 290** — laço por coluna.
- **Linhas 293-296** — caminhos rápidos: data e percentual recebem largura fixa **sem varrer uma única célula**. São 11 das 106 colunas que saem de graça.
- **Linhas 298-309** — caminho geral:
  - **300** — o piso da largura é o comprimento do **rótulo PT-BR** (não da chave técnica). Antes da refatoração, o piso era a chave, e colunas com rótulo longo saíam apertadas.
  - **301** — `is_money` calculado uma vez por coluna, fora do laço de linhas.
  - **302-308** — varre os **dicts em memória** (`row_dict.get(col_name)`), não as células da planilha. Era esse o gargalo antigo: `ws.cell()` × 5,7 milhões.
  - **304** — pula `None`, `""` e `MISSING`. Sem isso, os 25 hifens de uma coluna quase toda ausente ditariam a largura — o defeito visual citado no `ROADMAP.md` (onde o texto menciona 23 caracteres, número anterior à mudança para 25).
  - **306** — usa `_money_len` para monetário, `len(str(v))` para o resto.
  - **309** — `min(max_len + 10, MAX_COL_WIDTH)`: 10 de folga (margem para o botão do AutoFilter e para o centralizado respirar), limitado a 60.
- **Linha 310** — grava a largura em `ws.column_dimensions[letra].width`.

O trade-off assumido: isto é *autofit aproximado*, não o `EntireColumn.AutoFit` do Excel (que só o Excel sabe calcular, medindo a fonte). Em troca, roda em meio segundo e não exige abrir o Excel.

---

## 10. Trace concreto: um XML inteiro, do disco à célula

Esta seção acompanha a fixture sintética `tests/fixtures/nfe_mod55_simple.xml` (dados fictícios — nunca se usa XML real no repositório, regra do `CLAUDE.md` de pasta). Os valores da tabela abaixo foram produzidos **executando** `parse_single_file` sobre a fixture, não redigidos à mão.

### 10.1. O XML de entrada

```xml
 1 | <?xml version="1.0" encoding="UTF-8"?>
 2 | <nfeProc xmlns="http://www.portalfiscal.inf.br/nfe" versao="4.00">
 3 |   <NFe>
 4 |     <infNFe Id="NFe35240112345678000100550010000001231234567890" versao="4.00">
 5 |       <ide>
 6 |         <cUF>35</cUF>
 7 |         <natOp>VENDA DE MERCADORIA</natOp>
 8 |         <mod>55</mod>
 9 |         <serie>1</serie>
10 |         <nNF>123</nNF>
11 |         <dhEmi>2024-01-15T10:30:00-03:00</dhEmi>
12 |         <tpEmis>1</tpEmis>
13 |         <finNFe>1</finNFe>
14 |         <tpAmb>1</tpAmb>
15 |       </ide>
16 |       <emit>
17 |         <CNPJ>12345678000100</CNPJ>
18 |         <xNome>EMPRESA EMITENTE LTDA</xNome>
19 |         <IE>123456789012</IE>
20 |         <CRT>3</CRT>
21 |       </emit>
22 |       <dest>
23 |         <CNPJ>98765432000199</CNPJ>
24 |         <xNome>EMPRESA DESTINATARIA SA</xNome>
25 |         <IE>987654321098</IE>
26 |       </dest>
27 |       <det nItem="1">
28 |         <prod>
29 |           <cProd>PRD001</cProd>
30 |           <xProd>FERTILIZANTE NPK 04-14-08</xProd>
```

Recorte do começo. O arquivo tem 1 `<det>`, o bloco `<total><ICMSTot>`, `<transp><modFrete>`, `<infAdic>` e um `<protNFe>` no fim.

### 10.2. A sequência de chamadas, na ordem real

1. `main.main` valida a pasta e chama `parse_folder(pasta, workers=0)`.
2. `parse_folder` faz `sorted(pasta.rglob("*.xml"))`. Com 3 fixtures, `len < 50` → **modo sequencial**, sem `Pool`.
3. Para este arquivo, `parse_single_file(Path(".../nfe_mod55_simple.xml"))`:
   - `load_xml` lê os bytes, remove ` xmlns="http://www.portalfiscal.inf.br/nfe"` (linha 2 do XML) e faz o parse com `_SAFE_PARSER`. Raiz resultante: `nfeProc` (verificado em execução).
   - `root.find(".//nNF")` → existe (`123`). Passa o Fail Fast #1.
   - `root.findall(".//det")` → 1 elemento. Passa o Fail Fast #2.
   - `_extract_doc_fields(root)` → 80 chaves.
   - Loop: `_empty_row()` → `update(doc_fields)` → `update(_extract_product_fields(det))`.
   - Retorna `([row], None)`.
4. `parse_folder` incrementa `files_processed` e faz `all_rows.extend(rows)`.
5. `main` chama `write_xlsx(rows, saida, NFE_COLUMNS, doc_type="nfe")`.
6. `write_xlsx` pinta o banner, escreve os 106 rótulos na linha 2, escreve a linha de dados na linha 3, pinta `RATEIO` de vermelho (valor `NÃO`), aplica AutoFilter `A2:DB3`, freeze em `A3`, larguras, e salva.

### 10.3. O que cada função devolveu (execução real)

| Coluna | Nível | Como é produzida | Valor obtido | Tipo Python |
| --- | --- | --- | --- | --- |
| `nNF` | documento | `safe_text(root, './/nNF')` | `'123'` | `str` |
| `dhEmi` | documento | `parse_date(_extract_dh_emi(root))` | `datetime.datetime(2024, 1, 15, 0, 0)` | `datetime` |
| `dhRecbto` | documento | `parse_date(safe_text(root, './/dhRecbto'))` | `datetime.datetime(2024, 1, 15, 0, 0)` | `datetime` |
| `chNFe` | documento | `_extract_chave(root)` | `'35240112345678000100550010000001231234567890'` | `str` |
| `mod` | documento | `lookup_text(root, './/mod', MOD_LOOKUP, vba_default=MISSING)` | `'55 (NF-e)'` | `str` |
| `natOp` | documento | `safe_text(...).upper()` | `'VENDA DE MERCADORIA'` | `str` |
| `finNFe` | documento | `lookup_text(..., FIN_NFE_LOOKUP, vba_default=MISSING)` | `'1 - NFe Normal'` | `str` |
| `emitCNPJ` | documento | `format_cnpj(safe_text(root, './/emit/CNPJ'))` | `'12.345.678/0001-00'` | `str` |
| `emitCRT` | documento | `lookup_text(..., CRT_LOOKUP, vba_default=MISSING)` | `'3 - Regime Normal'` | `str` |
| `destCNPJ` | documento | `format_cnpj(safe_text(root, './/dest/CNPJ'))` | `'98.765.432/0001-99'` | `str` |
| `modFrete` | documento | `lookup_text(..., MOD_FRETE_LOOKUP, vba_default=MISSING)` | `'0- Contratação do Frete por Conta do Remetente (CIF)'` | `str` |
| `nProt` | documento | `safe_text(root, './/nProt')` | `'135240000001234'` | `str` |
| `cStat` | documento | `safe_text(root, './/cStat')` | `'100'` | `str` |
| `vICMSDeson_det` | documento | `safe_float_or_missing(root, './/vICMSDeson')` | `0.0` | `float` |
| `cBenef` | documento | `safe_text(root, './/cBenef')` | `MISSING` (25 hifens) | `str` |
| `RATEIO` | derivada | `_derive_rateio(root)` | `'NÃO'` | `str` |
| `tpAmb` | documento | `lookup_text(root, './/tpAmb', TP_AMB_LOOKUP)` | `'1 - Produção'` | `str` |
| `tpEmis` | documento | `lookup_text(..., TP_EMIS_LOOKUP, vba_default=MISSING)` | `'1 - Emissão Normal (não em contingência)'` | `str` |
| `vBCTot` | documento | `safe_float(root, './/ICMSTot/vBC')` | `5000.0` | `float` |
| `vFCP` | documento | `safe_float_or_missing(root, './/ICMSTot/vFCP')` | `0.0` | `float` |
| `vNF` | documento | `safe_float(root, './/ICMSTot/vNF')` | `5450.0` | `float` |
| `nDI` | documento (DI) | `safe_text(root, './/DI/nDI')` | `MISSING` (25 hifens) | `str` |
| `tpViaTransp` | documento (DI) | `lookup_text(..., TP_VIA_TRANSP_LOOKUP, vba_default=MISSING)` | `MISSING` (25 hifens) | `str` |
| `tpIntermedio` | documento (DI) | `lookup_text(..., TP_INTERMEDIO_LOOKUP, vba_default=MISSING)` | `MISSING` (25 hifens) | `str` |
| `IBSCBS_CST` | documento (IBS/CBS) | `safe_text(root, './/IBSCBS/CST')` | `MISSING` (25 hifens) | `str` |
| `IBSCBS_vBC` | documento (IBS/CBS) | `safe_float_or_missing(root, './/IBSCBS/gIBSCBS/vBC')` | `MISSING` (25 hifens) | `str` |
| `IBSCBSTot_vCBS` | documento (IBS/CBS) | `safe_float_or_missing(root, './/IBSCBSTot/gCBS/vCBS')` | `MISSING` (25 hifens) | `str` |
| `nItem` | produto | `det.get('nItem', '')` | `'1'` | `str` |
| `xProd` | produto | `safe_text(det, 'prod/xProd')` | `'FERTILIZANTE NPK 04-14-08'` | `str` |
| `cProd` | produto | `safe_text(det, 'prod/cProd')` | `'PRD001'` | `str` |
| `NCM` | produto | `format_ncm(safe_text(det, 'prod/NCM'))` | `'3105.20.00'` | `str` |
| `CEST` | produto | `format_cest(safe_text(det, 'prod/CEST'))` | `'01.001.00'` | `str` |
| `qCom` | produto | `safe_float(det, 'prod/qCom')` | `1000.0` | `float` |
| `vProd` | produto | `safe_float(det, 'prod/vProd')` | `5000.0` | `float` |
| `CST_ICMS` | produto | `cst_icms(det)` | `'000'` | `str` |
| `pICMS` | produto | `safe_aliquota(det, './/imposto/ICMS//pICMS')` | `18.0` | `float` |
| `vICMS` | produto | `safe_float(det, './/imposto/ICMS//vICMS')` | `900.0` | `float` |
| `cEnq` | produto | `safe_text(det, 'imposto/IPI/cEnq')` | `'999'` | `str` |
| `CST_IPI` | produto | `lookup_text(det, 'imposto/IPI/IPITrib/CST', CST_IPI_LOOKUP)` | `'50 - Saída Tributada'` | `str` |
| `pIPI` | produto | `safe_aliquota(det, './/imposto/IPI//pIPI')` | `5.0` | `float` |
| `vIPI` | produto | `safe_float(det, 'imposto/IPI//vIPI')` | `250.0` | `float` |
| `CST_PIS` | produto | `lookup_text(det, './/imposto/PIS//CST', CST_PIS_LOOKUP)` | `'01 - Operação Tributável - Alíquota Normal'` | `str` |
| `pPIS` | produto | `safe_aliquota(det, './/imposto/PIS//pPIS')` | `1.65` | `float` |
| `CST_COFINS` | produto | `lookup_text(det, './/imposto/COFINS//CST', CST_COFINS_LOOKUP)` | `'01 - Operação Tributável - Alíquota Normal'` | `str` |
| `infAdFisco` | documento | `safe_text(root, './/infAdic/infAdFisco')` | `'INFORMACAO ADICIONAL FISCO TESTE'` | `str` |
| `infCpl` | documento | `safe_text(root, './/infAdic/infCpl')` | `'INFORMACAO COMPLEMENTAR DA NOTA'` | `str` |

Leituras que essa tabela permite:

- **`pICMS = 18.0`**, não `0.18`. É a divergência de alíquota em ação: no `.xlsx` a célula mostra `18.0000%` por causa do `PERCENT_FORMAT`.
- **`vICMSDeson_det = 0.0` e `vFCP = 0.0`** porque a fixture **traz** as tags com valor `0.00`. Se as tags não existissem, ambos seriam `MISSING` — é a diferença entre "é zero" e "não veio".
- **Os 13 campos de DI e os 28 de IBS/CBS vêm `MISSING`**, porque a fixture é uma venda nacional sem importação e sem reforma tributária. Numa execução real, essa é a situação da maioria absoluta das notas.
- **`nItem` é string `'1'`**, não int. Paridade com o VBA, que lia o atributo como texto.
- **`dhEmi` é `datetime`**, com hora zerada: `parse_date` corta a string em 10 caracteres antes de converter.
- **`CST_ICMS = '000'`** = `orig` (`0`) + `CST` (`00`). Três caracteres, não um código de dois.

---

## 11. Tabela de rastreabilidade

Todas as funções do fluxo NFE. "Chamada por" e "Chama" foram conferidos por busca no código-fonte.

| Função | Arquivo | Chamada por | Chama | Propósito |
| --- | --- | --- | --- | --- |
| `main` | `src/main.py` 180 | `__main__` 259 (e testes) | `_setup_logging`, `_build_parser`, `_emit_error`, `_emit_json`, `parse_folder`, `write_xlsx` | Orquestra a execução e define o exit code |
| `_setup_logging` | `src/main.py` 42 | `main` 191 | `os.getenv`, `logging.basicConfig` | Decide se o log é local (dev) ou de rede (prod) |
| `_build_parser` | `src/main.py` 136 | `main` 194 | `argparse.ArgumentParser` | Declara os 5 argumentos da CLI |
| `_emit_json` | `src/main.py` 100 | `_emit_error` 128, `main` 238 | `json.dumps`, `print`, `Path.write_text` | Emite o resultado em stdout e/ou arquivo |
| `_emit_error` | `src/main.py` 124 | `main` 203, 206, 217, 226, 229 | `logging.error`, `_emit_json` | Emite erro fatal e devolve exit code 1 |
| `lookup` | `src/config/common.py` 10 | `lookup_text` 203 | — | Traduz código fiscal com fallback configurável |
| `load_xml` | `src/utils/xml_utils.py` 65 | `parse_single_file` 334 | `Path.read_bytes`, `bytes.replace`, `etree.fromstring` | Lê, tira o namespace e faz parse seguro |
| `safe_text` | `src/utils/xml_utils.py` 97 | `nfe_parser` (38 chamadas), `safe_float` 142, `lookup_text` 203, `cst_icms` 295-298 | `Element.find` | Texto da tag, ou default se ausente |
| `safe_float` | `src/utils/xml_utils.py` 127 | `nfe_parser` (21), `safe_aliquota` 161, `safe_float_or_missing` 173 | `safe_text`, `float` | Valor numérico da tag, ou default |
| `safe_aliquota` | `src/utils/xml_utils.py` 151 | `_extract_product_fields` 283, 289, 294, 299 | `safe_float` | Alíquota como valor cru (sem dividir por 100) |
| `safe_float_or_missing` | `src/utils/xml_utils.py` 164 | `nfe_parser` (30 chamadas) | `safe_float` | Número quando presente, `MISSING` quando ausente |
| `lookup_text` | `src/utils/xml_utils.py` 176 | `nfe_parser` (11 chamadas) | `safe_text`, `lookup` | Lê a tag e traduz pela lookup table |
| `_format_digits` | `src/utils/xml_utils.py` 217 | `format_cnpj` 241, `format_ncm` 251, `format_cest` 261 | a `mask` recebida | Aplica máscara se a contagem de dígitos bater |
| `format_cnpj` | `src/utils/xml_utils.py` 238 | `_extract_identification` 102, 106; `_extract_di` 169 | `_format_digits` | Máscara `00.000.000/0000-00` |
| `format_ncm` | `src/utils/xml_utils.py` 248 | `_extract_product_fields` 272 | `_format_digits` | Máscara `0000.00.00` |
| `format_cest` | `src/utils/xml_utils.py` 258 | `_extract_product_fields` 273 | `_format_digits` | Máscara `00.000.00` |
| `parse_date` | `src/utils/xml_utils.py` 268 | `_extract_identification` 95, 96; `_extract_di` 158, 161 | `datetime.strptime` | String ISO → `datetime` (ou `MISSING`) |
| `cst_icms` | `src/utils/xml_utils.py` 282 | `_extract_product_fields` 281 | `safe_text` (3x) | Concatena `orig` + `CST`/`CSOSN` |
| `_extract_chave` | `src/parsers/nfe_parser.py` 66 | `_extract_identification` 97 | `Element.find`, `Element.get` | Últimos 44 caracteres do `infNFe/@Id` |
| `_extract_dh_emi` | `src/parsers/nfe_parser.py` 76 | `_extract_identification` 95 | `safe_text` (2x) | `dhEmi` com fallback para `dEmi` |
| `_derive_rateio` | `src/parsers/nfe_parser.py` 83 | `_extract_identification` 117 | `safe_text` | Flag `SIM`/`NÃO` a partir de `infCpl` |
| `_extract_identification` | `src/parsers/nfe_parser.py` 90 | `_extract_doc_fields` 258 | `safe_text`, `lookup_text`, `parse_date`, `format_cnpj`, `safe_float_or_missing`, `_extract_chave`, `_extract_dh_emi`, `_derive_rateio` | 26 campos de identificação/emitente/destinatário/protocolo |
| `_extract_totals` | `src/parsers/nfe_parser.py` 127 | `_extract_doc_fields` 259 | `safe_float`, `safe_float_or_missing` | 13 totais do bloco `ICMSTot` |
| `_extract_di` | `src/parsers/nfe_parser.py` 153 | `_extract_doc_fields` 260 | `safe_text`, `parse_date`, `lookup_text`, `safe_float_or_missing`, `format_cnpj` | 13 campos da Declaração de Importação |
| `_extract_ibscbs` | `src/parsers/nfe_parser.py` 177 | `_extract_doc_fields` 261 | `safe_text`, `safe_float_or_missing` | 28 campos da reforma tributária |
| `_extract_doc_fields` | `src/parsers/nfe_parser.py` 250 | `parse_single_file` 347 | os quatro `_extract_*` acima | Funde os 80 campos de nível de documento |
| `_extract_product_fields` | `src/parsers/nfe_parser.py` 265 | `parse_single_file` 352 | `safe_text`, `safe_float`, `safe_aliquota`, `lookup_text`, `format_ncm`, `format_cest`, `cst_icms` | 26 campos do item `<det>` |
| `_empty_row` | `src/parsers/nfe_parser.py` 304 | `parse_single_file` 350 | — | Dict com as 106 chaves vazias (contrato) |
| `parse_single_file` | `src/parsers/nfe_parser.py` 316 | `parse_folder` 399 e 402 (`Pool.map`) | `load_xml`, `_extract_doc_fields`, `_empty_row`, `_extract_product_fields` | Uma linha por `<det>`; unidade de paralelismo |
| `parse_folder` | `src/parsers/nfe_parser.py` 358 | `main` 213 (via `PARSERS`) | `Path.rglob`, `cpu_count`, `Pool.map`, `parse_single_file` | Varre a pasta, distribui, agrega linhas e estatísticas |
| `write_xlsx` | `src/writer.py` 118 | `main` 223 | `_write_banner`, `_write_headers`, `_write_data`, `_apply_rateio_coloring`, `_apply_layout`, `Workbook.save` | Gera o `.xlsx` formatado |
| `_write_banner` | `src/writer.py` 162 | `write_xlsx` 143 | `PatternFill`, `Image` | Linha 1: faixa colorida e logo |
| `_write_headers` | `src/writer.py` 188 | `write_xlsx` 144 | `Font`, `PatternFill`, `Alignment`, `NFE_LABELS.get` | Linha 2: rótulos PT-BR formatados |
| `_write_data` | `src/writer.py` 211 | `write_xlsx` 145 | `Worksheet.cell` | Linhas 3+: valores e `number_format` |
| `_apply_rateio_coloring` | `src/writer.py` 242 | `write_xlsx` 148 | `PatternFill`, `list.index` | Verde para `SIM`, vermelho para o resto |
| `_apply_layout` | `src/writer.py` 261 | `write_xlsx` 150 | `get_column_letter`, `_money_len` | AutoFilter, freeze panes, alturas e larguras |
| `_money_len` | `src/writer.py` 279 (aninhada) | `_apply_layout` 306 | — | Estima o comprimento do valor em formato contábil |

---

## 12. Casos de borda e política de erro

O princípio é **falha local, sucesso global**: o que é problema de um arquivo não derruba o lote; o que é problema do pedido (pasta errada, saída sem permissão) derruba.

| Caso | Onde é detectado | O que acontece | Exit code |
| --- | --- | --- | --- |
| Pasta inexistente | `main.py` 202 | JSON `INPUT_FOLDER_NOT_FOUND` | 1 |
| Caminho de entrada é arquivo, não pasta | `main.py` 205 | JSON `INPUT_NOT_FOLDER` | 1 |
| Pasta existe mas sem nenhum `.xml` | `parse_folder` 389 devolve `files_total=0`; `main.py` 216 decide | JSON `NO_FILES` | 1 |
| Arquivo apagado/bloqueado entre o `rglob` e a leitura | `load_xml` 82 (`OSError`) | `log.warning`, `None` → `parse_single_file` devolve motivo; `files_failed++` | 0 |
| XML malformado, truncado, encoding inválido | `load_xml` 92 (`XMLSyntaxError`) | idem acima | 0 |
| XML com bomba de entidades (billion laughs) / XXE | `_SAFE_PARSER` recusa; cai no mesmo `XMLSyntaxError` | idem acima | 0 |
| XML sem `<nNF>` | `parse_single_file` 340 | `([], "Tag crítica ausente (nNF): ...")` | 0 |
| XML sem nenhum `<det>` | `parse_single_file` 343 | `([], "Nenhum produto (<det>) encontrado: ...")` | 0 |
| Tag opcional ausente | `safe_text` 118 / `safe_float_or_missing` | célula recebe `MISSING` ou `0.0`, conforme o campo | 0 |
| Tag presente e vazia | `safe_text` 122 | célula recebe `""` | 0 |
| Valor numérico não conversível | `safe_float` 147 | devolve o default; **sem log** (escolha por volume) | 0 |
| Data inválida | `parse_date` 278 | devolve `MISSING` | 0 |
| CNPJ/NCM/CEST com contagem de dígitos inesperada | `_format_digits` 233 | devolve o valor cru, sem máscara | 0 |
| Código fiscal fora da lookup table | `lookup` 29/30 | valor cru (`vba_default=None`) ou `MISSING` | 0 |
| Logo indisponível em `S:` | `_write_banner` 177 | `log.warning`; relatório sai sem logo | 0 |
| Log de rede indisponível | `_setup_logging` 59 | fallback para log local | 0 |
| `.xlsx` de saída aberto no Excel | `wb.save` → `PermissionError` em `main.py` 225 | JSON `OUTPUT_PERMISSION` | 1 |
| Disco cheio / caminho de saída inválido | `main.py` 228 (`OSError`) | JSON `OUTPUT_IO_ERROR` | 1 |
| Stdout indisponível (build `--windowed`) | `_emit_json` 112 | `logging.debug`; o `--result-file` cobre | inalterado |
| Mais de 50 arquivos com erro | `parse_folder` 408 | `error_files` para de crescer; o log continua completo | 0 |

Três coisas que o código **não** trata, e que vale saber:

1. **`--workers` negativo** chegaria a `Pool(processes=-5)` e levantaria `ValueError` sem tratamento. Não há validação de faixa no `argparse`. Na prática o VBA nunca passa esse argumento.
2. **Exceção inesperada dentro de um worker** (algo fora de `OSError`/`XMLSyntaxError`) propagaria pelo `Pool.map` e abortaria a execução inteira, sem JSON de erro. Não existe `try/except` genérico envolvendo `parse_single_file`.
3. **Memória**: todas as linhas ficam em RAM até o `wb.save`. Risco #3 do `ROADMAP.md`, aceito para o volume atual.

---

## 13. Divergências intencionais do VBA legado

São 14 colunas mais o `MISSING`. Cada uma é decisão registrada, não acidente.

### 13.1. As 7 colunas percentuais — valor cru em vez de decimal

O VBA dividia por 100:

```vb
53 | Public Function ValidarAliquota(ByVal Node As IXMLDOMNode, Tag As String) As Double
54 | 
55 |     If Node.SelectSingleNode(Tag) Is Nothing Then
56 | 
57 |         ValidarAliquota = 0
58 |     
59 |     Else
60 |     
61 |         ValidarAliquota = Replace(Node.SelectSingleNode(Tag).Text, ".", ",") / 100
62 |     
63 |     End If
64 | 
65 | End Function
```

- **Linha 61 do `.bas`** — `Replace(..., ".", ",") / 100`: a alíquota `"18.00"` virava `0.18`, e a célula era formatada com o percentual nativo do Excel, exibindo `18,00%`.

O Python **não divide**:

```python
151 | def safe_aliquota(node, xpath, default: float = 0.0) -> float:
152 |     """Lê a alíquota como valor cru, sem dividir por 100.
153 |     Reads the tax rate as a raw value, without dividing by 100.
154 | 
155 |     Alias semântico de `safe_float` com corpo idêntico. Sinaliza a divergência
156 |     intencional do VBA `ValidarAliquota` (que dividia por 100); o sufixo "%" é
157 |     aplicado só na formatação (writer.py PERCENT_FORMAT), não no valor.
158 |     Semantic alias of `safe_float` with identical body. Marks the deliberate
159 |     divergence from VBA `ValidarAliquota` (which divided by 100).
160 |     """
161 |     return safe_float(node, xpath, default)
```

E compensa na formatação:

```python
113 | # Strings de formato percentual.
114 | # Percentage format strings.
115 | PERCENT_FORMAT = '0.0000"%"'
```

- `'0.0000"%"'` com o `%` entre aspas é literal: não multiplica nada, só cola o caractere. Resultado visual no Excel: `18.0000%` — o mesmo que o usuário via antes. Resultado no valor por trás da célula: `18.0` em vez de `0.18`.
- **Colunas afetadas** (as 7 de `PERCENT_COLUMNS`): `pICMS`, `pIPI`, `pPIS`, `pCOFINS`, `IBSCBS_pCBS`, `IBSCBS_pIBSUF`, `IBSCBS_pIBSMun`.
- **Consequência de validação**: `validacao/full_python.xlsx` deixa de bater hash MD5 com o baseline VBA nessas 7 colunas. Registrado no `ROADMAP.md` (2026-05-07) e no `CLAUDE.md` seção 2.5.
- **Motivo**: o valor armazenado deve refletir o XML literal. Quem consome a coluna em fórmula recebe `18`, que é o que a nota diz.

### 13.2. As 7 colunas de lookup com `vba_default=MISSING`

No VBA, algumas cadeias `If/ElseIf` **não tinham `Else`**. Exemplo, o `modFrete` (offset 54):

```vb
660 |                     .Offset(, 54).Value = "3- Transporte Próprio por Conta do Remetente"
661 | 
662 |                 ElseIf NFe.SelectSingleNode("//modFrete").Text = 4 Then
663 | 
664 |                     .Offset(, 54).Value = "4- Transporte Próprio por Conta do Destinatário"
665 | 
666 |                 ElseIf NFe.SelectSingleNode("//modFrete").Text = 9 Then
667 | 
668 |                     .Offset(, 54).Value = "9- Sem Ocorrência de Transporte"
669 | 
670 |                 End If
```

- **Linha 670 do `.bas`** — `End If` sem `Else`: se o código não casasse com nenhum dos seis, a célula ficava **vazia**. É o "bug-by-design" do legado.

No Python, essas 7 colunas passam `vba_default=MISSING`:

```python
 96 |         "dhRecbto": parse_date(safe_text(root, ".//dhRecbto")),
 97 |         "chNFe": _extract_chave(root),
 98 |         "mod": lookup_text(root, ".//mod", MOD_LOOKUP, vba_default=MISSING),
 99 |         "cUF": safe_text(root, ".//cUF"),
100 |         "natOp": (safe_text(root, ".//natOp") or "").upper(),
101 |         "finNFe": lookup_text(root, ".//finNFe", FIN_NFE_LOOKUP, vba_default=MISSING),
102 |         "emitCNPJ": format_cnpj(safe_text(root, ".//emit/CNPJ")),
103 |         "emitxNome": (safe_text(root, ".//emit/xNome") or "").upper(),
104 |         "emitIE": safe_text(root, ".//emit/IE"),
105 |         "emitCRT": lookup_text(root, ".//emit/CRT", CRT_LOOKUP, vba_default=MISSING),
106 |         "destCNPJ": format_cnpj(safe_text(root, ".//dest/CNPJ")),
107 |         "destxNome": (safe_text(root, ".//dest/xNome") or "").upper(),
108 |         "destIE": safe_text(root, ".//dest/IE"),
109 |         "modFrete": lookup_text(
110 |             root, ".//modFrete", MOD_FRETE_LOOKUP, vba_default=MISSING
111 |         ),
```

| Coluna | Linha no parser | Frequência real de ausência |
| --- | --- | --- |
| `mod` | 98 | Rara |
| `finNFe` | 101 | Rara |
| `emitCRT` | 105 | Rara |
| `modFrete` | 109-111 | Rara |
| `tpEmis` | 121 | Rara |
| `tpViaTransp` | 162-164 | **Comum** — só existe em NF-e de importação |
| `tpIntermedio` | 166-168 | **Comum** — só existe em NF-e de importação |

- **Motivo** (`ROADMAP.md`, 2026-05-07): `tpViaTransp` e `tpIntermedio` vinham vazias em massa e o analista não distinguia "não se aplica" de "falha de extração". As outras cinco foram unificadas por consistência.
- **A exceção**: `tpAmb` (linha 120) **não** recebe `vba_default`, porque a cadeia do VBA tinha `Else` final (linha 700 do `.bas`). É o único lookup em paridade estrita.

### 13.3. `MISSING` com 25 hifens em vez de 23

O VBA:

```vb
 3 | 'Valida e verifica a existência ou não da tag selecionada.
 4 | Public Function ValidarTag(ByVal Node As IXMLDOMNode, Tag As String)
 5 | 
 6 |     If Node.SelectSingleNode(Tag) Is Nothing Then
 7 | 
 8 |         ValidarTag = "-----------------------"
 9 |     
10 |     Else
11 |     
12 |         ValidarTag = Node.SelectSingleNode(Tag).Text
13 |     
14 |     End If
15 | 
16 | End Function
```

- **Linha 8 do `.bas`** — `"-----------------------"`, **23 hifens** (contados por script: 23).

O Python:

```python
1 | # ─────────────────────────────────────────────────────────────────────
2 | # Default value for missing XML tags
3 | # Valor padrão para tags XML ausentes
4 | # ─────────────────────────────────────────────────────────────────────
5 | MISSING = "-------------------------"
```

- **25 hifens** (contados por script: `len(MISSING) == 25`). Mudança consciente para padronizar placeholders em múltiplos de 5 (`CLAUDE.md` 3.1, commit `92230dc`).
- **Consequência**: toda célula com tag ausente difere do baseline VBA no número de caracteres. Como são milhares de células, isso torna a comparação byte a byte inútil nessas posições — o que se compara hoje é o **conjunto** de células com placeholder, não o texto do placeholder.
- **Efeito colateral já tratado**: o comentário do `ROADMAP.md` sobre o autofit menciona "`-----` de 23 chars"; o código (`writer.py` linha 304) compara com a constante, não com um literal, então continuou correto após a mudança.

### 13.4. Divergências que existem no código mas não estão na lista das 14

Encontradas na leitura linha a linha deste documento. Nenhuma é defeito — todas parecem melhorias — mas nenhuma está registrada como decisão:

1. **`vIPI` (offset 32)**: o VBA usa `imposto/IPI/vIPI` (filho direto de `<IPI>`), caminho que não encontra nada no layout v4.00, onde `vIPI` fica sob `<IPITrib>`; o Python usa `imposto/IPI//vIPI` e encontra. Verificado em execução com a fixture (`find("imposto/IPI/vIPI")` → `None`; `find("imposto/IPI//vIPI")` → `250.00`). Ou seja, é provável que a coluna venha zerada no baseline e correta no Python.
2. **`cst_icms` com defaults `""`**: o VBA concatenava dois `ValidarTag`, então uma NF-e sem bloco ICMS produzia dois placeholders emendados; o Python devolve `""`.
3. **Varredura recursiva**: o VBA lia só `pasta.Files` (primeiro nível, linha 63 do `.bas`); o Python usa `rglob` (subpastas incluídas). É decisão registrada no Plan Mode, mas não aparece na lista de divergências de paridade — e altera a contagem de arquivos processados sobre a mesma pasta.
4. **Uma linha por `<det>`**: o VBA percorria produtos × `<infNFe>`, o que duplicaria linhas em arquivo com mais de uma nota; o Python gera uma linha por item.
5. **Sem apóstrofo de texto**: o VBA prefixava várias células com `'` para forçar texto; no `.xlsx` gerado pelo `openpyxl` isso é desnecessário e não existe.

---

## 14. Estado da suite de testes e como reproduzir o trace

Os testes que cobrem o fluxo descrito aqui são três arquivos:

| Arquivo | O que cobre |
| --- | --- |
| `tests/test_xml_utils.py` | `load_xml` (incluindo billion laughs e XXE), `safe_text`, `safe_float`, `safe_aliquota`, `cst_icms` |
| `tests/test_nfe_parser.py` | `parse_single_file` (campos, máscaras, datas, lookups, RATEIO, multi-produto, erros) e `parse_folder` (fixtures, pasta vazia, recursividade, XML inválido) |
| `tests/test_writer.py` | criação do arquivo, contagem de linhas, lista vazia, headers PT-BR, dados a partir da linha 3, cores de RATEIO, freeze panes, AutoFilter |

Para rodar só o que diz respeito à NFE:

```bash
python -m pytest tests/test_nfe_parser.py tests/test_writer.py tests/test_xml_utils.py -q --no-header
```

Para repetir o trace da seção 10 com qualquer fixture:

```bash
python -c "from pathlib import Path; from src.parsers.nfe_parser import parse_single_file; rows, err = parse_single_file(Path('tests/fixtures/nfe_mod55_simple.xml')); print(err); print({k: v for k, v in rows[0].items() if v})"
```

Para executar o fluxo completo (parse + escrita) sem o Excel:

```bash
python -m src.main --doc-type nfe --input-folder tests/fixtures --output-file saida.xlsx --workers 1
```

O JSON sai no stdout e o log em `extrator-xmls.log`.

---

## 15. Onde continuar a leitura

- `docs/ARCHITECTURE.md` — os diagramas de contexto, componentes e dados.
- `docs/DOCUMENTACAO-TECNICA.md` — decisões de stack, contrato da CLI, segurança, build.
- `docs/ROADMAP.md` seção 7 — o histórico datado de cada decisão citada aqui.
- `CLAUDE.md` (raiz) — regras de negócio: RATEIO, CST, formatação, política de erro.
- `Legado/RelatórioNFE.bas` e `Legado/Funções.bas` — o original, para comparar quando a dúvida for "por que isso é assim".
