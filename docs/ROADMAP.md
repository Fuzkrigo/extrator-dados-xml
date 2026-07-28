# ROADMAP — Extrator de XMLs Fiscais

> Documento vivo (antigo `PLANEJAMENTO.md`, renomeado para `ROADMAP.md` conforme padrão da skill `iniciar-projeto`). Atualizado a cada decisão arquitetural, novo risco identificado, mudança de escopo, ou conclusão de fase. Histórico ao final.

---

## 1. Identidade do projeto

| Campo          | Valor                                                                                |
| -------------- | ------------------------------------------------------------------------------------ |
| Nome humano    | Extrator de XMLs Fiscais                                                             |
| Nome técnico   | `extrator-xmls`                                                                      |
| Data de início | 2026-05-04                                                                           |
| Responsável    | Bruno Krieger                                                                        |
| Status atual   | MVP NFE concluído e validado (39.793 XMLs reais). Fases 1-9 fechadas. Iniciando o ciclo pós-MVP com o módulo CTE. |
| Tipo           | Refatoração grande (VBA legado → Python + Excel)                                     |
| Raiz           | `C:\Users\bruno.krieger\Desktop\FERTIPAR\0 - Claude\0 - Apps\01 - Refatoração XMLs\` |

---

## 2. Resumo do problema

A ferramenta atual `Legado/3 - Relatório de dados XML.xlsm` extrai dados de 6 tipos de documentos fiscais XML brasileiros (NFE, CTE, CTE Complementar, DI, REINF PF R-4010, REINF PJ R-4020) usando 13 módulos VBA com MSXML2. É lenta (single-threaded, escrita célula a célula, ~600 linhas de `if/elseif` para lookups CST), pouco confiável (XMLs problemáticos travam o Excel), difícil de manter (qualquer ajuste exige editar VBA opaco) e bloqueia o Excel durante execução. Volume de uso atinge **10.000+ XMLs por execução**, em time de 2-5 pessoas, dados destinados a múltiplos consumos incluindo declarações fiscais oficiais — onde erro pode gerar multa.

A refatoração migra o processamento de dados para Python (compilado em `.exe` via PyInstaller), mantendo o Excel como front-end de UI. Comunicação Excel ↔ Python via CLI (argparse). Cada tipo de documento gera um `.xlsx` independente formatado, consumido como produto analítico final (sem dependência rígida de layout legado).

---

## 3. Decisões arquiteturais

### 3.1. Stack
- **Python 3.10+** com `lxml` (parser XML C-compiled, 10-50x mais rápido que MSXML2 via COM) e `openpyxl` (escrita `.xlsx` formatada).
- **Sem pandas** no MVP — `openpyxl.append()` é suficiente para o volume e mantém o `.exe` ~15 MB menor.
- **PyInstaller** com `--onefile --noconsole` para distribuição standalone.
- **VBA front-end** em `.xlsm`, chama `.exe` via `WScript.Shell.Run` (janela oculta, aguarda término).

### 3.2. Estrutura de diretórios — adaptação justificada
A estrutura canônica da skill `pipeline-corporativo` (`processors/{reader, processor, writer}`) é otimizada para pipelines tabulares (Python lê `.xlsx` → transforma → escreve `.xlsx`). **Nosso caso é diferente**: lemos pasta de XMLs (não tabular) e escrevemos `.xlsx`. Não faz sentido separar reader de processor porque a leitura XPath é a própria transformação.

Estrutura adotada:
```
01 - Refatoração XMLs/
├── .venv/
├── src/
│   ├── __init__.py
│   ├── main.py                  ← entry point + argparse + logging
│   ├── config.py                ← colunas, lookups, constantes
│   ├── parsers/
│   │   ├── __init__.py
│   │   ├── nfe_parser.py        ← MVP
│   │   └── (cte, cte_comp, di, reinf_pf, reinf_pj depois)
│   ├── writer.py                ← escrita .xlsx formatada (openpyxl)
│   └── utils/
│       ├── __init__.py
│       └── xml_utils.py         ← load, strip namespace, safe_text/float
├── tests/
│   ├── __init__.py
│   ├── fixtures/                ← XMLs sintéticos
│   ├── test_xml_utils.py
│   ├── test_nfe_parser.py
│   └── test_writer.py
├── dist/                        ← .exe (não comitado em backup)
├── _backups/
│   └── vba/                     ← exports .bas (referência do legado)
├── Legado/                      ← .xlsm original + .bas (preservados)
├── extrator-xmls.log            ← log dev (prod vai pra S:\)
├── extrator-xmls.spec           ← config PyInstaller
├── requirements.txt
├── docs/                        ← documentação do projeto
│   ├── ROADMAP.md
│   ├── ARCHITECTURE.md
│   ├── RESUMO-EXECUTIVO.md
│   ├── DOCUMENTACAO-TECNICA.md
│   ├── MANUAL.md
│   ├── APRESENTACAO.md
│   ├── CHECKLIST.md
│   ├── 03_apresentacao.pptx     ← artefato de apresentação
│   ├── 04_plan-mode.md          ← histórico do Plan Mode
│   └── 05_vba-instrucoes.md     ← instruções de integração VBA
├── README.md                    ← visão geral do repositório
└── CLAUDE.md                    ← instruções específicas do projeto
```

### 3.3. IPC Excel ↔ Python (adaptação dos argumentos)
A skill `pipeline-corporativo` define `--file`, `--sheet`, `--output` (caso tabular). Adaptamos para o nosso caso:
```
extrator-xmls.exe --doc-type nfe --input-folder <pasta> --output-file <saida.xlsx> [--workers N]
```
- Retorno: `sys.exit(0)` em sucesso + JSON no stdout com stats; `sys.exit(1)` em falha + stderr + log.
- VBA: `WScript.Shell.Run(cmd, 0, True)` aguardando término.

### 3.4. Padrão de leitura/escrita de arquivos
- `.xlsm` (front-end VBA) → Python **NUNCA** abre. Regra inegociável (openpyxl destrói macros).
- `.xlsx` (saída) → produto final analítico, aberto como workbook independente após geração.

### 3.5. Logging
Segue padrão da skill `pipeline-corporativo`:
- Dev (`USERNAME == bruno.krieger` + `.venv` presente): log local em `extrator-xmls.log`.
- Prod (qualquer outro usuário): `S:\...\2 - Logs\extrator-xmls\<usuario>\extrator-xmls.log`.
- Level `INFO` durante MVP (debugging), depois `ERROR` em produção.
- Logar: erro com stack trace, nome do arquivo XML que falhou, motivo, usuário.
- **Não logar:** valores de XML (podem ter CNPJ/CPF de PF), dados fiscais sensíveis.

### 3.6. Política de erro
Decisão tomada no briefing: **pular XML inválido, continuar processamento, registrar no log com motivo**. Ao final, retornar contagem de falhas no JSON do stdout para que o VBA exiba relatório ao usuário.

### 3.7. Paralelismo
- `multiprocessing.Pool` com `cpu_count() - 1` workers (notebook corporativo padrão = 4-8 cores lógicos).
- Threshold: pastas com <50 arquivos rodam sequencial (overhead de spawn não compensa).
- Cada XML é unidade independente de trabalho — paralelização é trivial e segura.

### 3.8. Tratamento de versões NFe
Suporte oficial **apenas v4.00** no MVP (decisão Plan Mode 2026-05-05 — sem amostras de v3.10/v2.x para validar).
- IBS/CBS (reforma tributária 2026/2027) suportado dentro de v4.00 — campos novos extraídos com `safe_text` que retorna default quando ausentes.
- Detecção de versão implementada (`infNFe/@versao`) só para warning no log: "Versão X não testada".
- Validação com fixtures sintéticas + amostra real de v4.00.

### 3.9. Output `.xlsx`
- Formatação rica (headers coloridos, AutoFilter, freeze panes, autofit, RATEIO color-coded).
- Layout flexível (uso analítico final, sem consumidores downstream rígidos) — temos liberdade para melhorar legibilidade vs VBA atual.
- Nome do arquivo: definido em runtime pelo VBA (default: `extrator-xmls_nfe_YYYYMMDD_HHMMSS.xlsx` na pasta **Downloads do usuário** — `%USERPROFILE%\Downloads` — ou pasta escolhida).

### 3.10. UX no Excel — 6 botões separados por tipo
Decisão Plan Mode (2026-05-05): aba inicial com **6 botões** (NFE, CTE, CTE Comp, DI, REINF PF, REINF PJ).
- MVP: apenas "Importar NFE" habilitado. Demais desabilitados (cinza), com MsgBox "Disponível na próxima versão".
- Habilitação progressiva conforme cada migração for entregue.
- Layout em grid 2×3 ou 3×2 — detalhes visuais finalizados na implementação VBA.

---

## 4. Skills e configurações ativas

| Recurso                                     | Status    | Função neste projeto                                                            |
| ------------------------------------------- | --------- | ------------------------------------------------------------------------------- |
| Skill `iniciar-projeto`                     | Ativa     | Conduz o fluxo de 9 fases                                                       |
| Skill `pipeline-corporativo`                | Ativa     | Templates de estrutura, logging, IPC, build/deploy, backup                      |
| Skill `revisar-seguranca`                   | Pendente  | Será carregada na Fase 9 (revisão final) e ao tocar em features sensíveis       |
| `~/.claude/CLAUDE.md` (global)              | Ativa     | Diretrizes de tom, fluxo, TDD, snippets cirúrgicos, anti-alucinação             |
| `0 - Apps/CLAUDE.md` (pasta)                | Ativa     | Restrições corporativas (Windows, sem Git, S:\, .exe standalone, dados fiscais) |
| `01 - Refatoração XMLs/CLAUDE.md` (projeto) | A criar   | Será gerado durante Fase 2 com `REQUIRED_COLUMNS`, regras de negócio NFe        |
| `@.claude/PATTERNS.md`                      | Verificar | Pode ser carregado em discussões de arquitetura                                 |
| `@.claude/CODIGO.md`                        | Verificar | Referência de stack/padrões durante implementação                               |

---

## 5. Roadmap de desenvolvimento

### 5.1. MVP NFE — CONCLUÍDO (2026-05-04 a 2026-05-13)

Fases 1-9 fechadas. Núcleo validado em produção com 39.793 XMLs reais (54.856 linhas, 2min12s, ~14x mais rápido que o VBA), paridade 29/30 colunas, 94% de cobertura. Único pendente operacional: deploy final do `.exe` em `S:\...\0 - Executáveis\` (passo manual do responsável).

1. **Setup** — estrutura de pastas, `.venv`, `requirements.txt` ✅
2. **Documentos formais (Fases 2-4)** — Roadmap, Doc Técnica, Apresentação ✅
3. **Plan Mode (Fase 5)** — refinamento da arquitetura final ✅
4. **TDD (Fase 6)** — fixtures sintéticos + testes antes do código ✅
5. **Implementação (Fase 7)** — `config` → `xml_utils` → `nfe_parser` → `writer` → `main` ✅
6. **Validação** — comparação com output VBA em amostra real ✅
7. **Build** — PyInstaller, deploy em S:\ ✅ (build ok; deploy final pendente)
8. **VBA front-end** — `ModProcessar.bas`, botão e UX reformulada ✅
9. **Revisão de segurança (Fase 9)** — skill `revisar-seguranca` ✅

NFE foi escolhido como MVP por ser o de maior volume, maior complexidade e maior valor — provou o pipeline que os cinco módulos restantes reusam.

### 5.2. Ciclo pós-MVP — 5 módulos + release v1.0.0

Ordem definida pelo responsável do projeto: **CTE → DI → REINF PJ → REINF PF → CTE Complementar**. Cada módulo segue o mesmo **tri-passo**: **TDD → Implementação → Refatoração + Segurança + Validação**. Milestones no GitHub/Linear: `v0.2.0` (CTE) … `v0.6.0` (CTE Complementar), consolidadas em `v1.0.0`.

O tri-passo por módulo:
- **TDD:** fixtures sintéticas do tipo, testes de parser e writer escritos antes do código, RED confirmado.
- **Implementação:** parser `src/parsers/<doc>_parser.py`, extensão do `writer.py` quando surgirem novas categorias de coluna, registro em `PARSERS` (`main.py`), habilitação do botão VBA correspondente, rebuild do `.exe`.
- **Refatoração + Segurança + Validação:** refino DRY/KISS, revisão com o agente `security-reviewer`, validação com amostra real e hash de paridade documentado.

| # | Módulo | Milestone | Particularidades técnicas |
| - | ------ | --------- | ------------------------- |
| 1 | **CTE** | `v0.2.0` | 32 colunas, sem problemas de encoding. Base para o CTE Complementar (módulo #5). |
| 2 | **DI** | `v0.3.0` | **Encoding detection** (leitura ISO-8859-1 byte-a-byte), stripping de control chars, 106 colunas. O mais delicado quanto a leitura de arquivo. |
| 3 | **REINF PJ R-4020** | `v0.4.0` | Namespace **dinâmico** (descoberto em runtime via `NamespaceURI` — cobre v2_01_01, v2_01_02 etc.), ~80 campos. Primeiro evento eSocial/REINF do pipeline. |
| 4 | **REINF PF R-4010** | `v0.5.0` | Namespace **fixo** (`v2_01_02`), 135 campos. Contém **CPF** → exige revisão LGPD adicional na etapa de segurança. |
| 5 | **CTE Complementar** | `v0.6.0` | Depende do CTE (módulo #1); cross-reference (chave do CT-e original) resolvido via lookup em Python. Como o intervalo entre os dois módulos é grande, revalidar o parser do CT-e ao implementar o cross-reference. |

**Consolidação v1.0.0:** benchmarks finais dos 6 tipos, apresentação atualizada, deploy consolidado do `.exe` em `S:\...\0 - Executáveis\`, release notes. Marca a paridade funcional total com o VBA legado.

---

## 6. Riscos e pontos de atenção

| #   | Risco                                                               | Mitigação                                                                                     |
| --- | ------------------------------------------------------------------- | --------------------------------------------------------------------------------------------- |
| 1   | Paridade de output com VBA atual                                    | Validação com amostra real (Bruno gera essa semana). Testes de comparação automatizados.      |
| 2   | XMLs malformados em produção (10k+ por execução)                    | Política `pula + log com motivo`. Cada parser isolado em try/except no nível do arquivo.      |
| 3   | Memory blowup com 10k+ arquivos × 50+ produtos cada                 | Paralelismo + escrita em batch. Monitorar uso de RAM em testes com lote real.                 |
| 4   | Dados fiscais sensíveis em logs (CNPJ, CPF de PF, valores)          | Logar só nome do arquivo + tipo do erro, nunca conteúdo de tag.                               |
| 5   | Defender Antivirus quarentenando o `.exe` ao buildar/distribuir     | Documentar exceção no Defender + procedimento de restauração no manual.                       |
| 6   | Schema NFe muda (novos campos IBS/CBS pós-reforma 2026/2027)        | XPath flexível com defaults. Adicionar fixture para cada versão. Cobertura por safe_text.     |
| 7   | Performance abaixo do esperado em hardware modesto                  | `cpu_count()-1` adapta-se. Threshold sequencial para lotes pequenos. Benchmarks documentados. |
| 8   | Distribuição manual do `.exe` (Bruno atualiza caminho no botão VBA) | Aceito conscientemente. Versionamento simples por nome de arquivo (`extrator-xmls_v1.0.exe`). |
| 9   | Mantenedor único (Bruno) — risco de "caixa-preta" no futuro         | Documentação técnica detalhada, type hints, testes como contrato, comentários bilíngues.      |
| 10  | Apresentação atual usa estimativas, não dados reais                 | Pós-projeto: atualizar `docs/03_apresentacao.pptx` com benchmarks reais, paridade medida, lições aprendidas para apresentar ao time fiscal. |

---

## 7. Histórico de mudanças do plano

| Data       | Mudança                                                                                           | Motivo                                                          |
| ---------- | ------------------------------------------------------------------------------------------------- | --------------------------------------------------------------- |
| 2026-05-04 | Criação inicial do PLANEJAMENTO.md após Fase 1 (Briefing).                                        | Início formal do projeto seguindo skill `iniciar-projeto`.      |
| 2026-05-04 | Aprovado nome técnico `extrator-xmls` e estrutura `parsers/` (em vez de `processors/`).           | Validação do usuário após apresentação do PLANEJAMENTO inicial. |
| 2026-05-04 | Documento 1 (Resumo Executivo e Roadmap) gerado em `docs/01_resumo-executivo-e-roadmap.md`.       | Conclusão da Fase 2 conforme skill `iniciar-projeto`.           |
| 2026-05-05 | Documento 2 (Documentação Técnica e Manual) gerado em `docs/02_documentacao-tecnica-e-manual.md`. | Conclusão da Fase 3 conforme skill `iniciar-projeto`.           |
| 2026-05-05 | Output default do `.xlsx` mudou de `%TEMP%` para `%USERPROFILE%\Downloads`.                       | Decisão do responsável após revisão do Doc 2 — pasta Downloads é mais visível e familiar ao usuário final. |
| 2026-05-05 | Documento 3 (Apresentação) gerado em `docs/03_apresentacao.pptx` (10 slides, paleta Midnight Executive). | Conclusão da Fase 4 conforme skill `iniciar-projeto`. |
| 2026-05-05 | Paleta da apresentação trocada para identidade Fertipar (verde `#00713C` + vermelho `#E30613` + amarelo `#E1E000` + cinza `#878787`) e logo oficial inserida nos slides 1 e 10. | Solicitação do responsável para alinhar com identidade visual corporativa. |
| 2026-05-05 | Plan Mode (Fase 5) gerado em `docs/04_plan-mode.md`. Decisões fechadas: UX 6 botões progressivos, NFe só v4.00, scan recursivo, exe path hardcoded. | Conclusão da Fase 5 conforme skill `iniciar-projeto`.                |
| 2026-05-05 | Paralelismo mantido no MVP após avaliação de impacto. | Trade-off de performance era significativo (~30x → ~10x sem workers). Implementação é direta com `multiprocessing.Pool`. |
| 2026-05-05 | Fase 6 (TDD) concluída: 43 testes escritos, 3 fixtures criadas, RED confirmado. | Pré-requisito de Fase 7 segundo CLAUDE.md global ("RECUSE CÓDIGO DE PRODUÇÃO até os testes estarem definidos"). |
| 2026-05-05 | Fase 7 — núcleo Python implementado: config, xml_utils, nfe_parser, writer, main. 43/43 testes verdes, 94% cobertura geral, 93% no parser, 98% no writer. | Implementação bottom-up TDD passou todos os testes. Ganhos vs metas (70%/90%) folgados. |
| 2026-05-05 | Fase 7 — `.exe` (13.5 MB) gerado via PyInstaller `--onefile --console`. Smoke test E2E passou: 3 XMLs → 5 linhas em 0.03s. | Build válido para validação. Em produção rebuildar com `--windowed` (sem janela CMD). |
| 2026-05-05 | Fase 7 — `ModProcessar.bas` + `docs/05_vba-instrucoes.md` entregues. 6 botões (NFE habilitado, demais com aviso "indisponível"). | Front-end VBA pronto para integração manual no .xlsm pelo responsável. |
| 2026-05-06 | Adaptação do output Python ao formato VBA: 106 labels PT-BR (`COLUMN_LABELS`), máscara CNPJ/NCM/CEST, datas como `datetime`, `safe_float_or_missing` para campos numéricos com `ValidarTag`, `safe_text` retorna `""` quando tag presente vazia, `lookup` com `default=""` em campos VBA sem `Else` final. | Validação real exigia paridade exata com output VBA legado para comparação byte-a-byte. |
| 2026-05-06 | `multiprocessing.freeze_support()` adicionado no entry-point — fix obrigatório no Windows para evitar fork bomb em PyInstaller. | Bug detectado em sub-amostra real: cada worker re-executava o `.exe` sem args. |
| 2026-05-06 | **Validação real concluída em 39.793 XMLs (54.856 linhas, 2min12s, ~14x mais rápido que VBA).** Paridade: 29 de 30 colunas com hash MD5 idêntico ao VBA. As ~30 divergências amostradas são todas do mesmo bug de encoding UTF-8/Latin-1 do VBA legado (`'NÂº' → 'Nº'`) — Python está correto. | Critério "combinação equilibrada de performance, paridade e confiabilidade" do briefing atendido com folga. |
| 2026-05-07 | Fase 8 (Refatoração contínua): `format_cnpj/ncm/cest` e `parse_date` movidos de `nfe_parser.py` para `xml_utils.py` (genéricos para futuros parsers CTE/DI/REINF); criado `lookup_text` (combina `safe_text` + `lookup`); corrigido `vba_default=MISSING` indevido em CST_IPI/PIS/COFINS. 46/46 testes verdes, hash MD5 idêntico ao baseline em `sample_100`. | Preparação para reuso pelos próximos 5 parsers + paridade VBA reforçada. |
| 2026-05-07 | Fase 9 (Revisão de Segurança): identificado e corrigido **vulnerabilidade billion laughs / quadratic blowup** no parser XML. Criado `_SAFE_PARSER` em `xml_utils.py` com `resolve_entities=False`, `no_network=True`, `load_dtd=False`, `huge_tree=False`. Adicionados 2 testes de segurança. XXE externo já bloqueado por default do lxml. Demais itens OWASP/LGPD avaliados — sem outros itens críticos. | Skill `revisar-seguranca` confirmou risco real; correção sem regressão (hash MD5 idêntico). |
| 2026-05-07 | Layout visual finalizado em `writer.py`: banner linha 1 (verde claro `D8E4DF`, altura 115pt), header linha 2 (Calibri 14 negrito branca, fundo `284734`, altura 35pt), dados Calibri 10 altura 20pt. Adicionadas categorias de formatação `DATE_COLUMNS` (4), `MONETARY_COLUMNS` (20) com formato contábil BR, `PERCENT_COLUMNS` (7) com `'0.00"%"'`. Datas agora são `datetime` real (filtrável por mês/ano), valores monetários em formato contábil. | Solicitação do responsável: melhorar usabilidade analítica do `.xlsx` (filtros nativos, leitura confortável). |
| 2026-05-07 | `safe_aliquota` deixa de dividir por 100 — agora retorna valor cru do XML (18.0 em vez de 0.18 para "18.00"). Combina com `PERCENT_FORMAT = '0.00"%"'` que adiciona apenas o sufixo "%" literal. Teste `test_safe_aliquota_retorna_valor_bruto` e ajuste em `test_parse_single_file_simple_valores_numericos` (`pICMS == 18.0`). | Decisão consciente do responsável: valor armazenado deve refletir o XML literal. **Quebra paridade VBA nas 7 colunas `pICMS, pIPI, pPIS, pCOFINS, IBSCBS_p*`** — visual idêntico no Excel ("18.00%") mas valor cru difere (VBA=0.18, Python=18.0). `validacao/full_python.xlsx` deixa de ser referência válida para essas colunas; demais 99 colunas permanecem em paridade. |
| 2026-05-07 | Todos os 7 lookups com `vba_default=""` migrados para `vba_default=MISSING` em `nfe_parser.py` (`mod`, `finNFe`, `emitCRT`, `modFrete`, `tpEmis`, `tpViaTransp`, `tpIntermedio`). Único lookup mantendo paridade `Else` final: `tpAmb`. Docstring de `lookup_text` em `xml_utils.py` atualizada para refletir o novo padrão. | Decisão do responsável após perceber que `tpViaTransp` e `tpIntermedio` (campos de `<DI>`) ficavam em branco em massa nas NF-e sem importação — `MISSING` é mais informativo analiticamente. As outras 5 colunas raramente produzem ausência, mas foram unificadas por consistência. **Quebra adicional de paridade VBA** nessas 7 colunas (somam-se às 7 percentuais). Total: 14 colunas fora do baseline VBA original, intencionalmente. |
| 2026-05-11 | Refatoração do `_apply_layout` em `writer.py` para autofit performático: passa `rows` direto (em vez de `num_rows`), itera dicts em memória (sem `ws.cell()`), pula scan em `DATE_COLUMNS` e `PERCENT_COLUMNS` (larguras fixas em 35), calcula largura monetária matematicamente via `_money_len`, ignora `MISSING` no cálculo (evita contaminação por `"-----"` de 23 chars), usa label PT-BR como piso de largura. Tempo de autofit caiu de ~10s para ~0.5s em 54k linhas. | Performance: a versão anterior com `ws.cell()` × 5.7M chamadas era lenta. Visual: autofit antes contaminava por chave técnica e `MISSING`, gerando colunas mal dimensionadas. |
| 2026-05-11 | `MONETARY_COLUMNS` expandido de 20 para 38 colunas em `writer.py` — incluídas `vICMSDeson`, `vICMSDeson_det`, `vFCP` e 15 colunas IBS/CBS totais (`IBSCBSTot_*`). `PERCENT_FORMAT` mudado para `'0.0000"%"'` (4 casas decimais em vez de 2). | Reforma tributária: novas colunas IBS/CBS precisam de formato monetário. Precisão maior nas alíquotas conforme solicitação do responsável. |
| 2026-07-24 | Reconciliação documental com a skill `iniciar-projeto` atualizada: `PLANEJAMENTO.md` renomeado para `ROADMAP.md`; criados na raiz os cinco documentos formais `ARCHITECTURE.md`, `RESUMO-EXECUTIVO.md`, `DOCUMENTACAO-TECNICA.md`, `MANUAL.md` e `APRESENTACAO.md`. Os documentos de `docs/` (01, 02, 04, 05) permanecem como fonte histórica; o `.pptx` (03) segue como artefato final da apresentação. | Alinhamento ao novo padrão de nomenclatura e separação de documentos da skill, antes de iniciar o módulo CTE. |
| 2026-07-27 | Reescrita do ROADMAP e do CHECKLIST para o ciclo pós-MVP: seção 5 reorganizada (MVP marcado como concluído; 5 módulos detalhados com o tri-passo TDD → Implementação → Refatoração/Segurança/Validação e release v1.0.0); CHECKLIST ganhou o Bloco 4 (E1-E16). Provisionamento de milestones `v0.2.0`..`v1.0.0` no GitHub/Linear. **Ordem definitiva, retificada nesta mesma data após revisão do responsável: CTE (`v0.2.0`) → DI (`v0.3.0`) → REINF PJ R-4020 (`v0.4.0`) → REINF PF R-4010 (`v0.5.0`) → CTE Complementar (`v0.6.0`) → consolidação `v1.0.0`.** Uma versão intermediária deste documento chegou a registrar REINF PJ como primeiro módulo; foi corrigida. | Fechamento formal do MVP e abertura do ciclo pós-MVP. A ordem é decisão do responsável do projeto — não deriva de complexidade crescente nem de qualquer outro critério técnico. O CTE Complementar permanece após o CTE por dependência real (cross-reference da chave do CT-e original). |
| 2026-07-27 | Board GitHub Project #4 completado ao padrão Fuzkrigo Projects: campo Status expandido de 3 para 7 estados (`Backlog`, `Todo`, `In Progress`, `In Review`, `Done`, `Canceled`, `Duplicate`), alinhado ao Linear; Status de cada item sincronizado com o estado no Linear (16 Backlog, 2 In Progress, 7 Done); readme do Project preenchido com a descrição das 5 views do padrão para criação manual futura. Títulos das 9 issues do MVP (#27..#35) padronizados para `[M1] Etapa F<n>: ...` (o prefixo `F` marca fases fixas do fluxo `iniciar-projeto`, coerente com o padrão do Gestão de Processos Fertipar que usa `F9` para revisão de segurança) — bodies das mesmas 9 issues reescritos para o template `Escopo / Referências / Definition of Done` usado pelas novas. Contradição documental do paralelismo (CHECKLIST Fase 5 dizia "adiado", mas o código foi implementado com `multiprocessing.Pool`) reconciliada nesta mesma branch. Contagem da tabela de progresso do CHECKLIST corrigida (86/93/10 → 88/94/12). | Fechamento do padrão de organização Fuzkrigo Projects (issues, board e histórico documentam a mesma verdade). |
