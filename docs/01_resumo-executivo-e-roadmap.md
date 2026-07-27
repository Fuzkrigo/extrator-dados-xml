# Documento 1 — Resumo Executivo e Roadmap

**Projeto:** Extrator de XMLs Fiscais (`extrator-xmls`)
**Versão:** 1.0
**Data:** 2026-05-04
**Responsável Técnico:** Bruno Krieger
**Status:** Fase 2 (Documentação) — Aprovado para iniciar implementação após documentação completa

---

## 1. Resumo Executivo

### 1.1. Problema

A área de Inteligência de Dados Fiscais opera hoje uma ferramenta em VBA (`Relatório de dados XML.xlsm`) que extrai informações de seis tipos de documentos fiscais eletrônicos brasileiros: NFE, CTE, CTE Complementar, DI, REINF PF (R-4010) e REINF PJ (R-4020). A ferramenta tem apresentado quatro problemas críticos:

- **Lentidão:** processamento single-threaded em VBA com escrita célula a célula no Excel. Lotes de 10.000+ XMLs (volume habitual) consomem horas, durante as quais o Excel fica indisponível.
- **Confiabilidade:** XMLs malformados travam toda a execução. Não há registro de quais arquivos falharam nem o motivo, gerando retrabalho manual.
- **Manutenibilidade:** ~600 linhas de `if/elseif` para mapeamento de códigos CST, lógica espalhada entre 13 módulos VBA. Adicionar campos novos (ex: IBS/CBS da reforma tributária) é caro.
- **Bloqueio operacional:** Excel inteiramente travado durante o processamento, impedindo o usuário de trabalhar em paralelo.

Como os dados extraídos abastecem múltiplos consumos — incluindo declarações fiscais oficiais (SPED, EFD, REINF) — erros silenciosos podem gerar multas e exposição em auditorias.

### 1.2. Solução Proposta

Reescrita do núcleo de processamento em **Python** (compilado em executável standalone via PyInstaller), mantendo o **Excel como front-end de UI**. A comunicação entre os dois lados acontece por linha de comando (CLI), sem dependências externas como `xlwings` ou COM Automation.

A nova arquitetura entrega:

- **Performance:** parsing XML com biblioteca `lxml` (compilada em C, 10-50x mais rápida que MSXML2 via VBA) + paralelismo nativo (`multiprocessing.Pool`). Estimativa: redução de horas para minutos.
- **Confiabilidade:** XMLs problemáticos são isolados, registrados em log com motivo e o pipeline continua. Ao final, o usuário recebe relatório com contagem de sucessos e falhas.
- **Manutenibilidade:** lookup tables em dicionários Python substituem cadeias de `if/elseif`. Estrutura modular permite adicionar novos campos ou novos tipos de documento sem refatorar o existente.
- **Não bloqueante:** o `.exe` roda em processo separado. Excel permanece responsivo (com barra de progresso real).

### 1.3. Impacto Esperado

| Indicador                                | Estado atual (VBA)           | Estado alvo (Python)               |
| ---------------------------------------- | ---------------------------- | ---------------------------------- |
| Tempo de processamento (10.000 XMLs NFE) | ~horas                       | ~minutos                           |
| Excel disponível durante execução        | Não (totalmente travado)     | Sim (processo separado)            |
| XMLs problemáticos                       | Travam toda a execução       | Pulados, registrados em log        |
| Visibilidade de falhas                   | Inexistente                  | Relatório de erros + log auditável |
| Custo de adicionar novo campo XML        | Alto (editar 13 módulos VBA) | Baixo (dict lookup + 1 coluna)     |
| Suporte a versões antigas + IBS/CBS      | Frágil                       | Nativo via XPath flexível          |

### 1.4. Escopo Inicial

**MVP:** apenas o parser de NFE (Nota Fiscal Eletrônica), o tipo de maior volume e maior complexidade. Validar o pipeline completo com NFE serve de prova de viabilidade para os outros cinco tipos.

---

## 2. Justificativa Técnica

### 2.1. Por que VBA + Python + PyInstaller (e não outra arquitetura)

| Alternativa avaliada              | Por que não foi escolhida                                                                   |
| --------------------------------- | ------------------------------------------------------------------------------------------- |
| Continuar em VBA puro             | Limitações intrínsecas de COM e single-threading não permitem o ganho de performance alvo.  |
| Python web (Flask/FastAPI)        | Exigiria servidor, infraestrutura, conexão de rede. Inviável no ambiente corporativo.       |
| Aplicativo desktop nativo (.NET)  | Curva de aprendizado e custo de manutenção altos para mantenedor único.                     |
| `xlwings` (Python ↔ Excel direto) | Exigiria Python instalado em cada máquina dos usuários. Proibido pela política corporativa. |

A combinação **VBA + Python compilado** atende às restrições corporativas:
- Distribuição via pasta de rede (`S:\`), sem instalação por usuário.
- Front-end em Excel (familiar ao time, sem treinamento).
- Sem dependência de Python na máquina do usuário (PyInstaller embarca tudo).
- Sem Git, sem nuvem, sem containers — alinhado às restrições de TI.

### 2.2. Por que `lxml` (e não MSXML2 ou `xml.etree.ElementTree`)

- **MSXML2 (atual):** acessada via COM em VBA, é lenta por overhead de marshaling e single-threaded.
- **`xml.etree.ElementTree`:** biblioteca Python pura. Mais lenta que `lxml` e com suporte limitado a XPath.
- **`lxml`:** compilada em C (libxml2), 10-50x mais rápida, suporte completo a XPath 1.0, detecção nativa de encoding (resolve o problema do parser de DI que hoje lê o arquivo duas vezes).

### 2.3. Por que `openpyxl` (e não `xlsxwriter`, `pandas` ou COM Automation)

- **`openpyxl`:** lê e escreve `.xlsx` puro, suporta formatação completa, AutoFilter, freeze panes, cores condicionais.
- **`xlsxwriter`:** apenas escrita (não lê). Marginalmente mais rápido, mas perdeu-se a opção de ajustes futuros.
- **`pandas`:** adiciona ~15 MB ao `.exe`. `openpyxl` sozinho é suficiente para o volume esperado (10k linhas x 106 colunas).
- **COM Automation (`win32com`):** proibido pela política de IPC corporativa.

### 2.4. Por que `multiprocessing` (e não `threading` ou `asyncio`)

- **GIL (Global Interpreter Lock):** parsing de XML é CPU-bound. `threading` não escala em workloads CPU-bound em Python.
- **`asyncio`:** apropriado para I/O concorrente (rede, banco). Não traz ganho em parsing local de arquivos.
- **`multiprocessing`:** cada processo tem seu próprio interpretador Python e pode usar um core independente. Speedup linear com número de cores até saturar o disco.

### 2.5. Por que MVP focado em NFE

NFE é o tipo de **maior volume** (10k+ por execução), **maior complexidade** (106 colunas, mapeamentos CST extensos, IBS/CBS pós-reforma) e **maior valor** (peso fiscal). Se o pipeline funcionar para NFE, validamos a arquitetura para os outros cinco tipos. A migração subsequente segue ordem de complexidade crescente para construir confiança no pipeline antes de atacar parsers mais delicados (DI, REINF PF).

---

## 3. Roadmap de Desenvolvimento

### 3.1. Fluxo de 9 Fases (skill `iniciar-projeto`)

| Fase | Marco                                            | Status    |
| ---- | ------------------------------------------------ | --------- |
| 1    | Briefing e diagnóstico                           | Concluída |
| 2    | Documento 1 — Resumo Executivo e Roadmap (este)  | Em curso  |
| 3    | Documento 2 — Documentação Técnica e Manual      | Pendente  |
| 4    | Documento 3 — Apresentação para supervisão       | Pendente  |
| 5    | Plan Mode — refinamento da arquitetura           | Pendente  |
| 6    | TDD — fixtures e testes antes do código          | Pendente  |
| 7    | Implementação em entregas pequenas               | Pendente  |
| 8    | Refatoração contínua                             | Pendente  |
| 9    | Revisão de segurança (skill `revisar-seguranca`) | Pendente  |

### 3.2. Etapas Sequenciais da Implementação (MVP NFE)

1. **Setup ambiental:** estrutura de pastas, ambiente virtual Python, dependências.
2. **Configuração e utilitários:** módulo `config.py` (definições de colunas e lookup tables), módulo `xml_utils.py` (helpers de parsing).
3. **Fixtures de teste:** XMLs sintéticos cobrindo casos típicos (mod 55, mod 65, multi-produtos, RATEIO, IBS/CBS, versões antigas, malformados).
4. **Parser NFE com TDD:** testes primeiro, implementação depois.
5. **Writer Excel:** geração do `.xlsx` com formatação rica (cores, AutoFilter, freeze panes, RATEIO color-coded).
6. **Entry point CLI:** argparse, logging condicional dev/prod, retorno via JSON no stdout.
7. **Validação com amostra real:** comparação de paridade contra output VBA atual.
8. **Build PyInstaller:** geração do `.exe` standalone.
9. **Front-end VBA:** módulo `ModProcessar.bas`, novo botão, UX reformulada.
10. **Deploy em rede:** `.exe` em `S:\...\0 - Executáveis\`.
11. **Revisão de segurança final:** skill `revisar-seguranca`, OWASP, LGPD aplicável.

### 3.3. Migrações Subsequentes (pós-MVP)

Em ordem de complexidade crescente, conforme decidido na Fase 1:

| Ordem | Tipo de Documento | Característica de Complexidade                          |
| ----- | ----------------- | ------------------------------------------------------- |
| 1     | REINF PJ (R-4020) | Namespace dinâmico, ~80 campos                          |
| 2     | REINF PF (R-4010) | Namespace fixo, 135 campos, valida pipeline em escala   |
| 3     | CTE               | 32 colunas, sem encoding issues                         |
| 4     | CTE Complementar  | Depende do CTE (cross-reference via lookup em Python)   |
| 5     | DI                | Encoding detection, control char stripping, 106 colunas |

Cada parser subsequente reusa a infraestrutura do MVP (writer, logging, IPC, build pipeline). Estimativa de esforço por parser adicional: ~50% do esforço do MVP, decrescendo conforme estabilizamos os helpers.

---

## 4. Cronograma Estimado

> Estimativas em **horas de trabalho ativo** do mantenedor único (sem prazo de calendário rígido — projeto sem deadline corporativo).

### 4.1. MVP NFE

| Etapa                                                               | Esforço estimado |
| ------------------------------------------------------------------- | ---------------- |
| Fase 2-4 (3 documentos formais)                                     | 3 a 4 h          |
| Fase 5 (Plan Mode — refinamento da arquitetura)                     | 1 a 2 h          |
| Fase 6 (TDD — fixtures + testes)                                    | 4 a 6 h          |
| Fase 7 (Implementação Python — config, utils, parser, writer, main) | 6 a 8 h          |
| Validação com lote real + benchmarks                                | 2 a 3 h          |
| Build PyInstaller + ajustes                                         | 1 a 2 h          |
| Front-end VBA + UX reformulada                                      | 3 a 4 h          |
| Deploy + smoke test em produção                                     | 1 h              |
| Fase 9 (Revisão de segurança)                                       | 1 a 2 h          |
| **Total MVP NFE**                                                   | **22 a 32 h**    |

### 4.2. Migrações Subsequentes (estimado, post-MVP)

| Tipo                | Esforço estimado |
| ------------------- | ---------------- |
| REINF PJ            | 6 a 8 h          |
| REINF PF            | 8 a 10 h         |
| CTE                 | 4 a 6 h          |
| CTE Complementar    | 2 a 3 h          |
| DI                  | 8 a 10 h         |
| **Total restantes** | **28 a 37 h**    |

### 4.3. Total do Projeto

**50 a 70 horas** de trabalho ativo do mantenedor para entregar todos os 6 tipos de documento migrados, validados e em produção.

---

## 5. Recursos Necessários

### 5.1. Hardware

- Notebook corporativo padrão (i5/i7, 8-16 GB RAM, SSD, 4-8 cores lógicos).
- Acesso de leitura/escrita à pasta de rede `S:\CONTROL\FISCAL_REPORTS\10_INTELIGENCIA DE DADOS\1 - Desenvolvimento\0 - Claude\` para deploy do `.exe` e logs centralizados.

### 5.2. Software

- **Desenvolvimento:** Python 3.10+, Git Bash, Google Antigravity (IDE), Microsoft Excel (testes do front-end VBA).
- **Bibliotecas Python:** `lxml`, `openpyxl`, `pytest`, `pytest-cov`, `pyinstaller` (instaladas em `.venv` local).
- **Distribuição:** apenas o `.exe` standalone — usuários finais não precisam de Python instalado.

### 5.3. Insumos do Negócio

- **Amostra de validação:** XMLs reais de NFE + output `.xlsx` correspondente do VBA atual, para comparação de paridade. Bruno gera essa semana.
- **Acesso à pasta de rede `S:\`** para deploy do `.exe`.

### 5.4. Tempo do Mantenedor

Aproximadamente 50-70 horas distribuídas conforme disponibilidade. Sem prazo rígido — fluxo das 9 fases segue rigoroso, sem atalhos.

---

## 6. Critérios de Sucesso

Conforme acordado no briefing, sucesso é a **combinação equilibrada** dos três eixos abaixo. Não basta um — todos precisam estar atendidos.

| Eixo           | Critério mensurável                                                              |
| -------------- | -------------------------------------------------------------------------------- |
| Performance    | Lote de 10.000 NFEs processado em tempo significativamente menor que o VBA atual |
| Paridade       | Output `.xlsx` Python contém os mesmos dados do output VBA em amostra de teste   |
| Confiabilidade | XMLs problemáticos isolados e registrados; zero falhas silenciosas               |

Critérios complementares:
- Cobertura de testes ≥ 70% geral, ≥ 90% nos parsers (override do CLAUDE.md de pasta).
- `.exe` distribuível via S:\, sem dependências externas.
- Excel não trava durante o processamento.
- Documentação completa permite ao mantenedor único entender o sistema 6 meses depois.

---

## 7. Aprovações e Decisões Tomadas

| Decisão                                                         | Data       | Status   |
| --------------------------------------------------------------- | ---------- | -------- |
| Stack: VBA + Python + PyInstaller + lxml + openpyxl             | 2026-05-04 | Aprovada |
| Sem pandas no MVP (reduz `.exe` em ~15 MB)                      | 2026-05-04 | Aprovada |
| Estrutura `parsers/` em vez de `processors/{reader, processor}` | 2026-05-04 | Aprovada |
| MVP focado em NFE                                               | 2026-05-04 | Aprovada |
| Output `.xlsx` independente (não copia para o `.xlsm`)          | 2026-05-04 | Aprovada |
| Política de erro: pular + log com motivo                        | 2026-05-04 | Aprovada |
| UX reformulada (detalhes na Fase 5)                             | 2026-05-04 | Aprovada |
| Roadmap pós-MVP por complexidade crescente                      | 2026-05-04 | Aprovada |

---

## 8. Riscos Principais (resumo)

Lista detalhada e mitigações no `ROADMAP.md`. Resumo executivo:

- **Paridade com output VBA:** mitigado por validação cruzada com amostra real.
- **Memory blowup com 10k+ arquivos:** mitigado por paralelismo + threshold + escrita em batch.
- **Antivírus quarentenando o `.exe`:** mitigado por documentação de exceção no Defender.
- **Mantenedor único (caixa-preta no futuro):** mitigado por documentação técnica detalhada e testes como contrato.

---

## 9. Próximos Passos

Após aprovação deste documento:

1. Avançar para **Fase 3 — Documento 2: Documentação Técnica e Manual**.
2. Em paralelo, Bruno gera a amostra de validação (XMLs reais + output VBA atual).
3. Após Fase 4 (Apresentação), entrar em **Plan Mode** (Fase 5) para refinar o plano de implementação.
