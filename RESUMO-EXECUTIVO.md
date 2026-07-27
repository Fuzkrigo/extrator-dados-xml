# Resumo Executivo — Extrator de XMLs Fiscais

**Projeto:** Extrator de XMLs Fiscais (`extrator-xmls`)
**Responsável:** Bruno Krieger
**Início:** 2026-05-04
**Status:** MVP NFE concluído, validado em produção (39.793 XMLs reais) e integrado ao Excel. Iniciando o ciclo pós-MVP pelo módulo CTE.

> Documento vivo. Consolida o porquê do projeto, o que foi entregue em cada fase e o cotejo entre o cronograma estimado e o executado. Decisões técnicas datadas ficam em `ROADMAP.md`; diagramas em `ARCHITECTURE.md`; detalhamento de API e configuração em `DOCUMENTACAO-TECNICA.md`.

---

## 1. Resumo Executivo

### 1.1. Problema

A área de Inteligência de Dados Fiscais operava uma ferramenta em VBA (`Relatório de dados XML.xlsm`) que extrai informações de seis tipos de documentos fiscais eletrônicos: NFE, CTE, CTE Complementar, DI, REINF PF (R-4010) e REINF PJ (R-4020). Quatro problemas críticos:

- **Lentidão:** processamento single-threaded com escrita célula a célula. Lotes de 10.000+ XMLs (volume habitual) consumiam horas com o Excel indisponível.
- **Confiabilidade:** XMLs malformados travavam toda a execução, sem registro de quais falharam nem por quê.
- **Manutenibilidade:** ~600 linhas de `if/elseif` para mapeamento de CST, lógica espalhada por 13 módulos VBA.
- **Bloqueio operacional:** Excel travado durante todo o processamento.

Como os dados abastecem declarações fiscais oficiais (SPED, EFD, REINF), erros silenciosos podem gerar multas e exposição em auditorias.

### 1.2. Solução

Reescrita do núcleo em **Python**, compilado em executável standalone (**PyInstaller**), mantendo o **Excel como front-end**. Comunicação por linha de comando (CLI), sem `xlwings` nem COM. Cada tipo de documento gera um `.xlsx` independente e formatado. A justificativa completa de stack está na seção 2; o histórico datado das decisões, no `ROADMAP.md` (seções 3 e 7).

### 1.3. Impacto — estimado x medido

| Indicador | VBA (antes) | Alvo (estimado) | Python (medido) |
| --- | --- | --- | --- |
| Tempo (lote real de 39.793 XMLs) | dezenas de minutos a horas | "minutos" | 2min12s (~14x mais rápido) |
| Linhas geradas no lote real | — | — | 54.856 |
| Excel disponível durante execução | Não | Sim | Sim (processo separado) |
| XMLs problemáticos | Travam o lote | Pulados + log | Pulados + log com motivo |
| Paridade de dados com o VBA | referência | "mesmos dados" | 29 de 30 colunas com hash MD5 idêntico |
| Cobertura de testes | inexistente | 70% / 90% | 94% geral, 93% parser, 98% writer |

As divergências de paridade observadas na amostra vêm de um bug de encoding UTF-8/Latin-1 do próprio VBA legado (`'NÂº' → 'Nº'`) — o Python está correto. Além dessas, há 14 colunas com divergência **intencional** e documentada (7 percentuais com valor cru + 7 lookups com `MISSING`), decididas com o responsável.

### 1.4. Escopo

MVP focado em **NFE** — maior volume, maior complexidade (106 colunas, CST extenso, campos IBS/CBS da reforma) e maior peso fiscal. Validar NFE prova a viabilidade do pipeline para os cinco tipos restantes.

### 1.5. Status atual

O **MVP NFE está concluído e validado**; o único pendente é o deploy final do `.exe` (passo manual). O projeto entra agora no **ciclo pós-MVP**, que migra os cinco tipos restantes reusando a base já pronta. A ordem, definida pelo responsável do projeto, é: **CTE → DI → REINF PJ → REINF PF → CTE Complementar**, encerrando na release **v1.0.0** (paridade funcional total com o VBA legado). Cada módulo segue o tri-passo TDD → Implementação → Refatoração/Segurança/Validação. Detalhes no `ROADMAP.md` (seção 5.2) e no `CHECKLIST.md` (Bloco 4).

---

## 2. Justificativa Técnica (resumo)

O raciocínio detalhado de cada escolha está registrado no `ROADMAP.md` seção 3 e na `DOCUMENTACAO-TECNICA.md`. Em síntese:

- **VBA + Python compilado:** distribuição via pasta de rede sem instalar Python por máquina; front-end Excel familiar; alinhado às restrições de TI (sem Git, nuvem ou containers).
- **`lxml`:** compilado em C, 10-50x mais rápido que MSXML2, XPath completo, encoding nativo.
- **`openpyxl` sem `pandas`:** formatação rica com `.exe` ~15 MB menor.
- **`multiprocessing`:** parsing é CPU-bound; o GIL inviabiliza `threading`; `asyncio` não ajuda em I/O local.
- **MVP em NFE:** se funciona no tipo mais complexo, valida a arquitetura para os demais.

---

## 3. Retrospecto por Fase (o que foi entregue e por quê)

| Fase | Entrega | Resultado |
| --- | --- | --- |
| 1 — Briefing | Diagnóstico do VBA legado, escopo, critérios de sucesso (performance + paridade + confiabilidade). | Viabilidade confirmada; MVP NFE definido. |
| 2 — Documento 1 | Resumo executivo e roadmap. | Base para o `CLAUDE.md` do projeto e o roadmap pós-MVP. |
| 3 — Documento 2 | Documentação técnica e manual preliminar. | Contrato de módulos, segurança, logs e tratamento de erro. |
| 4 — Documento 3 | Apresentação corporativa (paleta e logo Fertipar). | Comunicação do projeto ao time fiscal; v2 pós-projeto com números reais. |
| 5 — Plan Mode | Decisões fechadas: UX de 6 botões progressivos, NFe só v4.00, scan recursivo, path do `.exe` hardcoded. | Roteiro de implementação em 12 marcos. |
| 6 — TDD | 3 fixtures sintéticas + suíte de testes escrita antes do código (RED confirmado). | Contrato de comportamento antes da implementação. |
| 7 — Implementação | `config` → `xml_utils` → `nfe_parser` → `writer` → `main`; build PyInstaller; front-end VBA (`ModProcessar.bas`, 6 botões). | 48/48 testes verdes, 94% cobertura; validação real em 39.793 XMLs (2min12s, ~14x). |
| 8 — Refatoração | Helpers genéricos (`format_cnpj/ncm/cest`, `parse_date`) movidos para `xml_utils`; criado `lookup_text`; layout visual final; formatação por tipo de coluna. | Regressão zero (hash MD5 idêntico ao baseline); base pronta para reuso pelos próximos parsers. |
| 9 — Segurança | Parser hardened `_SAFE_PARSER` (XXE, billion laughs / quadratic blowup); avaliação OWASP/LGPD; logs sem dados sensíveis. | Vulnerabilidade real corrigida sem regressão; sem outros itens críticos. |

**Pendências operacionais (passos manuais do responsável):** deploy final do `.exe` em `S:\...\0 - Executáveis\` e QA visual da apresentação v2 no PowerPoint. Todo o núcleo técnico está concluído e validado.

---

## 4. Cronograma — Estimado x Executado

Estimativas em horas de trabalho ativo do mantenedor único (projeto sem deadline rígido).

### 4.1. MVP NFE

| Bloco | Estimado (Documento 1) | Executado (apurado) |
| --- | --- | --- |
| Fases 2-4 (3 documentos formais) | 3 a 4 h | dentro do previsto |
| Fase 5 (Plan Mode) | 1 a 2 h | dentro do previsto |
| Fase 6 (TDD) | 4 a 6 h | dentro do previsto |
| Fase 7 (implementação Python) | 6 a 8 h | dentro do previsto |
| Validação com lote real + benchmarks | 2 a 3 h | concluída (39.793 XMLs, paridade 29/30) |
| Build PyInstaller | 1 a 2 h | concluído (`.exe` 12 MB `--windowed`) |
| Front-end VBA | 3 a 4 h | concluído (6 botões, NFE ativo) |
| Deploy + smoke test | 1 h | **pendente** (passo manual em produção) |
| Fase 9 (segurança) | 1 a 2 h | concluída (fix XXE/billion laughs) |
| **Total MVP** | **22 a 32 h** | dentro da faixa; resta o deploy final |

O MVP foi executado dentro da faixa estimada. Surgiram dois trabalhos não previstos originalmente, absorvidos sem estourar o orçamento: adaptação ao formato exato do output VBA para paridade (106 labels PT-BR, máscaras, datetime) e o fix do `multiprocessing.freeze_support()` (fork bomb no Windows sob PyInstaller).

### 4.2. Migrações pós-MVP (estimado)

Na ordem de execução definida para o ciclo pós-MVP:

| Tipo | Estimado |
| --- | --- |
| CTE | 4 a 6 h |
| DI | 8 a 10 h |
| REINF PJ (R-4020) | 6 a 8 h |
| REINF PF (R-4010) | 8 a 10 h |
| CTE Complementar | 2 a 3 h |
| **Total restante** | **28 a 37 h** |

**Total do projeto (6 tipos):** 50 a 70 h de trabalho ativo. O módulo CTE é o próximo a ser desenvolvido.

---

## 5. Critérios de Sucesso (atendimento)

Sucesso é a combinação equilibrada dos três eixos — todos atendidos no MVP:

| Eixo | Critério | Situação |
| --- | --- | --- |
| Performance | Lote grande processado em tempo muito menor que o VBA | Atendido (~14x, 39.793 XMLs em 2min12s) |
| Paridade | Mesmos dados do output VBA na amostra | Atendido (29/30 colunas idênticas; divergências = bug do VBA) |
| Confiabilidade | XMLs problemáticos isolados e registrados; zero falha silenciosa | Atendido (política "pula + log"; proibido `except: pass`) |

Critérios complementares atendidos: cobertura acima da meta (94% vs 70%), `.exe` standalone distribuível via `S:\`, Excel não trava durante o processamento, documentação suficiente para o mantenedor retomar o sistema meses depois.

---

## 6. Próximos Passos

1. Deploy final do `.exe` em `S:\...\0 - Executáveis\` e smoke test em máquina de outro usuário.
2. Iniciar o módulo **CTE** (32 colunas, sem problemas de encoding) reusando `xml_utils` e `writer`.
3. Seguir a ordem de migração do roadmap: CTE → DI → REINF PJ → REINF PF → CTE Complementar, encerrando na release v1.0.0.
