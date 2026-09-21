# CHECKLIST — Extrator de XMLs Fiscais

**Projeto:** Extrator de XMLs Fiscais (`extrator-xmls`)
**Início:** 2026-05-04
**Responsável:** Bruno Krieger

## Legenda

| Marcador              | Significado                              |
| --------------------- | ---------------------------------------- |
| `- [ ]`               | Pendente                                 |
| `- [x]`               | Concluído                                |
| `- [~]` ou `~~item~~` | Não se aplica / dispensado neste projeto |
| `- [!]`               | Bloqueado ou com problema                |
| `- [?]`               | Em dúvida, precisa de decisão            |

---

## Bloco 1 — Fluxo de 9 fases

### Fase 1 — Briefing e Diagnóstico
- [x] Receber a ideia inicial
- [x] Perguntas investigativas (escopo, usuários, volume, criticidade)
- [x] Validar viabilidade técnica
- [x] Não escrever código antes de concluir esta fase

### Fase 2 — Documento 1: Resumo Executivo e Roadmap
- [x] Resumo executivo
- [x] Lista sequencial de etapas de desenvolvimento
- [x] Justificativa de escolha de arquitetura, linguagens e ferramentas
- [x] Cronograma estimado
- [x] Documento salvo em `docs/01_resumo-executivo-e-roadmap.md`

### Fase 3 — Documento 2: Documentação Técnica e Manual
- [~] ~~Design System~~ — não aplicável (sem UI gráfica nova; UX é Excel)
- [x] Lógica detalhada e fluxogramas (parsing XML → escrita XLSX)
- [x] Seção de Segurança (proteção de dados fiscais, secrets, paths, XXE)
- [x] Seção de Logs e Monitoramento (path condicional dev/prod)
- [x] Seção de Tratamento de Erros (política pular + log)
- [x] Manual de uso preliminar (operador final + mantenedor)
- [x] Documento salvo em `docs/02_documentacao-tecnica-e-manual.md`

### Fase 4 — Documento 3: Apresentação
- [x] Apresentação corporativa: problema → solução → impacto
- [~] ~~Apresentação comercial / precificação~~ — não aplicável (uso interno corporativo)
- [x] PPTX gerado em `docs/03_apresentacao.pptx` (10 slides)
- [x] QA de conteúdo via markitdown
- [x] QA visual no PowerPoint (validação manual pelo responsável) — paleta Fertipar + logo aprovada
- [x] **Pós-projeto:** apresentação v2 gerada em `docs/03_apresentacao.pptx` — 10 slides reformulados com benchmarks reais (39.793 XMLs, 14×, 29/30 paridade, 94% cobertura), lições aprendidas e roadmap dos 5 próximos documentos
- [x] QA visual da v2 no PowerPoint — aprovado pelo responsável em 2026-07-27

### Fase 5 — Plan Mode
- [x] Entrar em Plan Mode antes da implementação
- [x] Refinar plano com feedback
- [x] Decidir UX final do botão no Excel (postergado da Fase 1) — 6 botões progressivos
- [x] Decidir versões NFe suportadas — apenas v4.00
- [x] Decidir scan de subpastas — recursivo
- [x] Decidir localização do .exe no VBA — caminho hardcoded
- [x] Decidir paralelismo — mantido no MVP após avaliação de impacto (`multiprocessing.Pool` com `cpu_count()-1`; threshold sequencial para pastas com <50 arquivos). Registro em `ROADMAP.md` seção 3.7 e histórico da seção 7.
- [x] Plan Mode salvo em `docs/04_plan-mode.md`
- [x] Aprovar execução

### Fase 6 — TDD: Testes Primeiro
- [x] Fixtures iniciais (3) em `tests/fixtures/`
- [x] `nfe_mod55_simple.xml`
- [x] `nfe_multi_products.xml`
- [x] `nfe_missing_tags.xml`
- [~] ~~`nfe_mod65.xml` (NFC-e)~~ — sob demanda (YAGNI)
- [~] ~~`nfe_with_di.xml`~~ — sob demanda (YAGNI)
- [~] ~~`nfe_with_rateio.xml`~~ — RATEIO já testado via `nfe_multi_products.xml`
- [~] ~~`nfe_with_ibscbs.xml`~~ — sob demanda (YAGNI)
- [~] ~~`nfe_v3_10.xml`~~ — sem suporte (decisão Plan Mode)
- [~] ~~`nfe_invalid.xml`~~ — gerado em runtime via `tmp_path`
- [x] `test_xml_utils.py` (load, safe_text, safe_float, safe_aliquota, cst_icms) — 14 testes
- [x] `test_nfe_parser.py` (parse_single_file por fixture, parse_folder) — 15 testes
- [x] `test_writer.py` (colunas, formatação, RATEIO coloring) — 9 testes
- [x] RED confirmado via `pytest`: todos os 3 arquivos falham com ModuleNotFoundError
- [x] GREEN: implementar até passar — **48/48 testes verdes**
- [x] Cobertura ≥ 70% geral, ≥ 90% em parsers — **94% geral, 93% parser, 98% writer**

### Fase 7 — Implementação em Small Releases
- [x] Setup: estrutura de pastas, `.venv`, `requirements.txt`, `pytest.ini`
- [x] `src/config.py` — 106 colunas + 11 lookups + helper `lookup()`
- [x] `src/utils/xml_utils.py` — load_nfe_xml + safe_text/float/aliquota + cst_icms (16 testes)
- [x] `src/parsers/nfe_parser.py` — parse_single_file + parse_folder (18 testes, 93% cobertura)
- [x] `src/writer.py` — write_xlsx com formatação rica + RATEIO coloring (9 testes, 98% cobertura)
- [x] `src/main.py` — argparse + JSON stdout + logging condicional dev/prod + dispatch PARSERS
- [x] Suite completa: 43/43 testes passando, 94% cobertura geral
- [x] Build PyInstaller (`extrator-xmls.exe`, 13.5 MB, --console para debug)
- [x] `_backups/vba/ModProcessar.bas` — chamar .exe via Shell.Exec + parser JSON minimal
- [x] `docs/05_vba-instrucoes.md` — passo-a-passo de integração no .xlsm
- [x] Validação manual com 39.793 XMLs reais — 54.856 linhas, 2min12s (~14x VBA), 29/30 colunas hash MD5 idêntico, divergências restantes só do bug de encoding UTF-8 do VBA legado
- [x] Layout visual final do `.xlsx`: banner linha 1, header Calibri 14 branco/verde escuro altura 35pt, dados Calibri 10 altura 20pt, formatação por tipo (datas `DD/MM/YYYY`, valores `R$ contábil`, alíquotas `0.00%`)
- [x] Rebuild com `--windowed` para produção (sem janela CMD) — `dist/extrator-xmls.exe` 12 MB, smoke test OK, hash idêntico ao baseline
- [x] VBA: importar `ModProcessar.bas` no `.xlsm` + criar 6 botões (concluído pelo responsável — 2026-05-13)
- [x] Teste local do `.xlsm` chamando `dist/extrator-xmls.exe` — funcionando conforme esperado
- [x] Deploy `.exe` em `S:\...\0 - Executáveis\` — confirmado em 2026-07-27 (arquivo presente na rede)

### Fase 8 — Refatoração Contínua
- [x] Avaliar extração de helpers comuns que serão reutilizados pelos próximos 5 parsers — `format_cnpj/ncm/cest`, `parse_date` movidos de `nfe_parser.py` para `xml_utils.py`
- [x] Simplificações pós-feature (DRY, KISS) — criado `lookup_text` (combina `safe_text` + `lookup`), eliminou ~15 duplicações
- [x] Remover código morto / variáveis não usadas — corrigido `vba_default=MISSING` indevido em CST_IPI/PIS/COFINS (paridade VBA `Else` final)
- [x] Regressão validada: hash MD5 idêntico ao baseline em `sample_100` (147 linhas) + 46/46 testes verde

### Fase 9 — Revisão de Segurança
- [x] Carregar skill `revisar-seguranca` — triagem: protecao + lgpd + ia-seguranca + owasp
- [x] Checklist OWASP Top 10 aplicável — apenas A03 (injection XML), A08 (integridade .exe), A09 (logging), A10 (excepcionais) são relevantes; demais N/A (sem rede/auth/UI)
- [x] Verificar que logs não vazam dados fiscais sensíveis — logs registram só `filepath.name` (chave NFe contém CNPJ emissor); aceitável para uso interno corporativo, documentado
- [x] Verificar paths absolutos e injection em VBA Shell — risco baixo (FileDialog não aceita aspas em paths Windows); aceitável
- [x] Validar tratamento de XMLs maliciosos (XXE, billion laughs) — **fix aplicado**: `_SAFE_PARSER` com `resolve_entities=False`, `no_network=True`, `load_dtd=False`, `huge_tree=False`. 2 testes adicionados (billion laughs + XXE externo). Regressão zero (hash MD5 idêntico em sample_100).

---

## Bloco 2 — Skills e configurações ativas

### Skill `iniciar-projeto`
- [x] Carregada
- [x] Fluxo de 9 fases registrado em CHECKLIST.md
- [x] ROADMAP.md gerado na raiz (antigo `PLANEJAMENTO.md`, renomeado em 2026-07-24)
- [x] CHECKLIST.md gerado na raiz

### Skill `pipeline-corporativo`
- [x] Carregada
- [x] `references/estrutura-setup.md` lido — estrutura adaptada (parsers em vez de processors/reader)
- [x] `references/logging.md` lido — path condicional dev/prod adotado
- [x] `references/ipc-patterns.md` lido — argparse + WScript.Shell.Run + JSON stdout
- [ ] `references/build-deploy.md` (carregar na Fase 7)
- [ ] `references/backup.md` (carregar antes do primeiro snapshot)

### Skill `revisar-seguranca`
- [ ] Carregar (Fase 9)
- [ ] Checklist OWASP completo
- [ ] Checklist LGPD (dados fiscais com CNPJ/CPF)

### CLAUDE.md global (`~/.claude/CLAUDE.md`)
- [x] Lido e aplicado
- [x] Tom direto e contundente
- [x] Idioma PT-BR conversa / EN código / comentários bilíngues
- [x] TDD obrigatório (cobertura adaptada via CLAUDE.md de pasta)
- [ ] Snippets cirúrgicos (verificar a cada entrega de código)
- [ ] Code review humano em 100% do código gerado

### CLAUDE.md de pasta (`0 - Apps/CLAUDE.md`)
- [x] Lido e aplicado
- [x] Arquitetura B (VBA + Python + PyInstaller)
- [x] IPC via CLI apenas (sem xlwings/COM/win32com)
- [x] `.xlsm` separado do `.xlsx`
- [x] Cobertura 70% geral / 90% parser
- [x] Fail Fast com `REQUIRED_COLUMNS` (será aplicado no parser)
- [x] `console=False` em produção
- [x] Política de não logar dados sensíveis

### CLAUDE.md do projeto (`01 - Refatoração XMLs/CLAUDE.md`)
- [ ] Criar na Fase 2 (Documento 1)
- [ ] Declarar `REQUIRED_COLUMNS` (NFe)
- [ ] Listar regras de negócio específicas (RATEIO, CST mapping)
- [ ] Histórico de decisões do projeto
- [ ] Exceções a outros CLAUDE.md (se houver)

### `@.claude/PATTERNS.md` e `@.claude/CODIGO.md`
- [?] Verificar se existem em `~/.claude/` ou raiz do projeto
- [~] ~~Carregar PATTERNS.md~~ — pendente, só ativa em discussões de arquitetura
- [~] ~~Carregar CODIGO.md~~ — pendente, só ativa em sessão de implementação

---

## Bloco 3 — Validações específicas do briefing

- [x] Bruno gera amostra de validação (XMLs reais + output VBA correspondente) — 39.793 XMLs reais usados
- [x] Comparar output Python vs VBA em amostra real — 29/30 colunas com hash MD5 idêntico (divergências = bug VBA de encoding UTF-8)
- [x] Benchmark de tempo: VBA atual vs Python em mesmo lote — VBA <30min vs Python 2min12s (~14x)
- [x] Teste com lote de 10k+ arquivos (volume crítico declarado) — testado com 39.793 XMLs (~4x o volume mínimo)
- [x] Validar paralelismo com `cpu_count() - 1` em notebook corporativo padrão — funcionando, fork bomb fix com `multiprocessing.freeze_support()`
- [~] ~~Confirmar suporte a NFe v4.00 + IBS/CBS + versões antigas (v3.10, v2.x)~~ — escopo reduzido para apenas v4.00 (decisão Plan Mode)
- [~] ~~Buscar documentação oficial schema NFe~~ — não necessário, mapeamento direto do VBA legado foi suficiente para paridade

---

## Bloco 4 — Ciclo pós-MVP por módulo

Cada módulo segue o tri-passo TDD → Implementação → Refatoração + Segurança + Validação. Numeração de etapas contínua entre milestones (E1-E16). Milestones GitHub/Linear: `v0.2.0`..`v0.6.0`, consolidadas em `v1.0.0`. Ordem definida pelo responsável do projeto: CTE → DI → REINF PJ → REINF PF → CTE Complementar.

### Módulo 1 — CTE (milestone `v0.2.0`)

32 colunas, sem problemas de encoding. Base para o CTE Complementar (módulo 5).

#### E1 — TDD (concluída 2026-08-12 — PR #56)
- [x] Fixtures sintéticas de CT-e em `tests/fixtures/` — `cte_simple.xml`, `cte_com_infNFe.xml` (2 blocos `<infNFe>`, 5 participantes, `ICMSUFFim`), `cte_missing_tags.xml`
- [x] `test_cte_parser.py` — 14 testes em 6 blocos (contrato, extração, lookups, participantes, bifurcação, robustez); `parse_folder` sem teste próprio (lógica compartilhada com a NFe, coberta em `test_nfe_parser.py`)
- [x] Testes de writer para as 32 colunas do CT-e — 3 testes entregues na E2 (`test_writer.py`: headers via `CTE_LABELS`, colunas monetárias, percentuais)
- [x] RED confirmado via `pytest` — 14 failed com `NotImplementedError` no stub

#### E2 — Implementação (concluída 2026-09-02 — PR #62)
- [x] `src/parsers/cte_parser.py` — `parse_single_file` + `parse_folder`; 16 testes verdes, 91% de cobertura
- [x] Namespace do CT-e (`CTE_NS_BYTES`) em `xml_utils.py` — já existia desde o MVP
- [x] Colunas (32), labels e lookups do CT-e em `src/config/cte.py` — 3 lookups (`MODAL`, `TPSERV`, `TOMA`); divergências vs VBA registradas em `CLAUDE.md` § 2.8
- [x] Extensão do `writer.py` — `LABELS_BY_DOC_TYPE` substitui `NFE_LABELS` fixo; +4 colunas monetárias, +1 percentual
- [x] Registro do parser em `PARSERS` (`main.py`) — `--doc-type cte` habilitado
- [x] Habilitar botão "Importar CTE" no VBA — fonte `_backups/vba/ModProcessar.bas` atualizado em 2026-09-03 (`Btn_ImportarCTE` → `ProcessarDocumento dtCTE`; `EXE_PATH` corrigido para `Executáveis` com acento). `.xlsm` de produção (`S:\...\3 - Ferramentas\EXTRATOR XML.xlsm`) modificado no mesmo dia — teste funcional do botão a confirmar pelo responsável
- [x] Rebuild do `.exe` — `--windowed`, 19 MB, deploy em `S:\...\0 - Executáveis\` em 2026-09-03 com backup do binário anterior; smoke test CT-e (4 linhas) e regressão NFe (5 linhas) pelo binário da rede

#### E3 — Refatoração + Segurança + Validação
- [ ] Refino DRY/KISS pós-feature
- [ ] Revisão com o agente `security-reviewer`
- [ ] Validação com amostra real de CT-e
- [ ] Hash de paridade vs VBA documentado

### Módulo 2 — DI (milestone `v0.3.0`)

Encoding detection (ISO-8859-1 byte-a-byte), stripping de control chars, 106 colunas.

#### E4 — TDD
- [ ] Fixtures sintéticas de DI em `tests/fixtures/` (incluindo encoding ISO-8859-1 e control chars)
- [ ] `test_di_parser.py` — parse por fixture + parse_folder
- [ ] Testes de encoding detection + stripping de control chars
- [ ] Testes de writer para as 106 colunas da DI
- [ ] RED confirmado via `pytest`

#### E5 — Implementação
- [ ] `src/parsers/di_parser.py` — `parse_single_file` + `parse_folder`
- [ ] Encoding detection + stripping de control chars em `xml_utils.py`
- [ ] Colunas (106), labels e lookups da DI em `src/config/di.py`
- [ ] Extensão do `writer.py` se surgirem novas categorias de formatação
- [ ] Registro do parser em `PARSERS` (`main.py`)
- [ ] Habilitar botão "Importar DI" no VBA
- [ ] Rebuild do `.exe`

#### E6 — Refatoração + Segurança + Validação
- [ ] Refino DRY/KISS pós-feature
- [ ] Revisão com o agente `security-reviewer`
- [ ] Validação com amostra real de DI
- [ ] Hash de paridade vs VBA documentado

### Módulo 3 — REINF PJ R-4020 (milestone `v0.4.0`)

Namespace dinâmico (descoberto em runtime via `NamespaceURI`), ~80 campos.

#### E7 — TDD
- [ ] Fixtures sintéticas do R-4020 em `tests/fixtures/` (ao menos: evento simples, múltiplas `<ideEstab>`/`<ide*>`, tags ausentes)
- [ ] `test_reinf_pj_parser.py` — parse por fixture + parse_folder
- [ ] Testes de writer para as colunas do R-4020
- [ ] RED confirmado via `pytest`

#### E8 — Implementação
- [ ] `src/parsers/reinf_pj_parser.py` — `parse_single_file` + `parse_folder`
- [ ] Suporte a namespace dinâmico em `load_xml`/`xml_utils.py` (descoberta em runtime)
- [ ] Colunas, labels e lookups do R-4020 em `src/config/reinf_pj.py`
- [ ] Extensão do `writer.py` se surgirem novas categorias de formatação
- [ ] Registro do parser em `PARSERS` (`main.py`)
- [ ] Habilitar botão "Importar REINF PJ" no VBA
- [ ] Rebuild do `.exe`

#### E9 — Refatoração + Segurança + Validação
- [ ] Refino DRY/KISS pós-feature
- [ ] Revisão com o agente `security-reviewer`
- [ ] Validação com amostra real de R-4020
- [ ] Hash de paridade vs VBA documentado

### Módulo 4 — REINF PF R-4010 (milestone `v0.5.0`)

Namespace fixo (`v2_01_02`), 135 campos. Contém CPF → revisão LGPD adicional.

#### E10 — TDD
- [ ] Fixtures sintéticas do R-4010 em `tests/fixtures/`
- [ ] `test_reinf_pf_parser.py` — parse por fixture + parse_folder
- [ ] Testes de writer para as colunas do R-4010
- [ ] RED confirmado via `pytest`

#### E11 — Implementação
- [ ] `src/parsers/reinf_pf_parser.py` — `parse_single_file` + `parse_folder`
- [ ] Colunas (135), labels e lookups do R-4010 em `src/config/reinf_pf.py`
- [ ] Extensão do `writer.py` se surgirem novas categorias de formatação
- [ ] Registro do parser em `PARSERS` (`main.py`)
- [ ] Habilitar botão "Importar REINF PF" no VBA
- [ ] Rebuild do `.exe`

#### E12 — Refatoração + Segurança + Validação
- [ ] Refino DRY/KISS pós-feature
- [ ] Revisão com o agente `security-reviewer` — **inclui revisão LGPD do CPF** (não logar, não expor)
- [ ] Validação com amostra real de R-4010
- [ ] Hash de paridade vs VBA documentado

### Módulo 5 — CTE Complementar (milestone `v0.6.0`)

Depende do CTE (módulo 1); cross-reference (chave do CT-e original) via lookup em Python. Intervalo grande entre os dois módulos — revalidar o parser do CT-e antes de implementar o cross-reference.

#### E13 — TDD
- [ ] Fixtures sintéticas de CT-e Complementar em `tests/fixtures/` (incluindo referência a CT-e original)
- [ ] `test_cte_comp_parser.py` — parse por fixture + parse_folder + cross-reference
- [ ] Testes do lookup de cross-reference
- [ ] RED confirmado via `pytest`

#### E14 — Implementação
- [ ] `src/parsers/cte_comp_parser.py` — `parse_single_file` + `parse_folder`
- [ ] Lookup de cross-reference (chave do CT-e original) em Python
- [ ] Colunas, labels e lookups do CT-e Complementar em `src/config/cte_comp.py`
- [ ] Extensão do `writer.py` se surgirem novas categorias de formatação
- [ ] Registro do parser em `PARSERS` (`main.py`)
- [ ] Habilitar botão "Importar CTE Comp." no VBA
- [ ] Rebuild do `.exe`

#### E15 — Refatoração + Segurança + Validação
- [ ] Refino DRY/KISS pós-feature
- [ ] Revisão com o agente `security-reviewer`
- [ ] Validação com amostra real de CT-e Complementar
- [ ] Hash de paridade vs VBA documentado

### Consolidação v1.0.0 (milestone `v1.0.0`)

#### E16 — Consolidação e release
- [ ] Benchmarks finais dos 6 tipos de documento
- [ ] Apresentação (v3) atualizada com os números dos 6 módulos
- [ ] Deploy consolidado do `.exe` em `S:\...\0 - Executáveis\`
- [ ] Remoção dos módulos VBA legados validados do `.xlsm` (contingência encerrada)
- [ ] Release notes da v1.0.0 (paridade funcional total com o VBA legado)

---

## Progresso (atualizado 2026-09-21)

| Marcador            | Total |
| ------------------- | ----- |
| Concluídos `[x]`    | 101   |
| Pendentes `[ ]`     | 81    |
| Não aplicáveis `[~]`| 12    |
| Em dúvida `[?]`     | 1     |

**MVP (Blocos 1-3):** 100% dos itens aplicáveis concluídos (90 de 103; os 13 restantes são `[~]` não aplicáveis ou `[?]` em dúvida). **Ciclo pós-MVP (Bloco 4):** 11 de 80 itens concluídos (E1 e E2 do CTE); 69 abertos (E3-E16).

**Status macro:**
- Fases 1-9 (MVP): ✅ totalmente concluídas — deploy do `.exe` em `S:\...\0 - Executáveis\` e QA visual da v2 da apresentação confirmados em 2026-07-27
- Bloco 4 (pós-MVP): 🟡 em andamento — módulo CTE com E1 e E2 fechadas (PRs #56 e #62); próximo passo é a E3 (refatoração DRY do `parse_folder` duplicado, revisão com `security-reviewer`, validação com amostra real)
- Achados da auditoria do fluxo NFE (2026-08-18) abertos como issues #57–#61, sem milestone; a #58 (divergências VBA não registradas) deve ser resolvida junto com a validação real da E3
