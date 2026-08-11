# Extrator de XMLs Fiscais (`extrator-xmls`)

Extração de dados de documentos fiscais eletrônicos brasileiros (XML) para planilha `.xlsx` analítica formatada, com Excel como front-end e núcleo em Python compilado.

Repositório: <https://github.com/Fuzkrigo/extrator-dados-xml>

---

## Status

**MVP NFE concluído e validado em produção** (2026-07-27). Validação com lote real de 39.793 XMLs: 54.856 linhas geradas em 2min12s (~14x mais rápido que o VBA legado), 29 de 30 colunas com hash MD5 idêntico ao baseline e 94% de cobertura de testes.

O projeto está no **ciclo pós-MVP**, migrando os cinco tipos restantes na ordem definida pelo responsável:

| Módulo | Milestone | Situação |
| --- | --- | --- |
| NFE | `v0.1.0` | Concluído |
| CTE | `v0.2.0` | Em andamento (Linear ID-121, GitHub #36) |
| DI | `v0.3.0` | Planejado |
| REINF PJ (R-4020) | `v0.4.0` | Planejado |
| REINF PF (R-4010) | `v0.5.0` | Planejado |
| CTE Complementar | `v0.6.0` | Planejado |

A release `v1.0.0` consolida a paridade funcional total com a ferramenta legada. Detalhamento em [ROADMAP.md](docs/ROADMAP.md) e [CHECKLIST.md](docs/CHECKLIST.md).

---

## Problema e solução

A área de Inteligência de Dados Fiscais operava a planilha VBA `Legado/3 - Relatório de dados XML.xlsm` para extrair dados de seis tipos de documentos (NFE, CTE, CTE Complementar, DI, REINF PF, REINF PJ). Em lotes de 10.000+ arquivos — volume habitual — o processamento single-threaded consumia horas com o Excel travado, um XML malformado derrubava a execução inteira sem registro do motivo, e a lógica espalhada por 13 módulos VBA era cara de manter. Como os dados alimentam declarações fiscais oficiais, erro silencioso vira multa.

A refatoração move o processamento para Python compilado em `.exe` (PyInstaller), preservando o Excel como interface do usuário. Ganho medido de ~14x em performance, Excel livre durante a execução, XMLs problemáticos pulados e registrados em log, e cobertura de testes como contrato de comportamento.

Contexto completo em [RESUMO-EXECUTIVO.md](docs/RESUMO-EXECUTIVO.md).

---

## Arquitetura em uma linha

O `.xlsm` (VBA) chama `extrator-xmls.exe` por linha de comando; o Python faz o parsing paralelo dos XMLs e grava um `.xlsx` formatado, devolvendo o resultado em JSON.

Sem `xlwings`, sem COM, sem Python instalado na máquina do usuário. Diagramas e decisões em [ARCHITECTURE.md](docs/ARCHITECTURE.md).

---

## Estrutura do repositório

```
.
├── src/
│   ├── main.py              CLI (argparse), logging, dispatch de parser, saída JSON
│   ├── config/              package de constantes por tipo de documento
│   │   ├── common.py        MISSING, helper lookup() — compartilhados
│   │   └── nfe.py           NFE_COLUMNS (106), NFE_LABELS, lookups CST da NFe
│   ├── writer.py            write_xlsx — formatação openpyxl (layout, cores, autofilter)
│   ├── parsers/             um módulo por tipo de documento (nfe_parser.py no MVP)
│   └── utils/xml_utils.py   load_xml, safe_text/float/aliquota, lookup_text, parser hardened
├── tests/
│   ├── fixtures/            XMLs sintéticos (nunca arquivos reais)
│   └── test_*.py            suíte pytest
├── Legado/                  .xlsm original + módulos .bas (referência de paridade)
├── _backups/vba/            ModProcessar.bas — front-end VBA atual
├── validacao/               scripts e planilhas de comparação com o baseline VBA
├── docs/                    documentos históricos e apresentação
├── build.bat                build de desenvolvimento via PyInstaller
└── extrator-xmls.spec       spec de build de produção (console=False)
```

---

## Requisitos

**Usuário final:** apenas a planilha `Relatório de dados XML.xlsm` e acesso à rede `S:\`, onde fica o executável. Nada a instalar.

**Desenvolvedor:** Windows, Python 3.10+ e as dependências de [`requirements.txt`](requirements.txt) (`lxml`, `openpyxl`, `pytest`, `pytest-cov`, `pyinstaller`, `Pillow`).

---

## Desenvolvimento

```bash
git clone https://github.com/Fuzkrigo/extrator-dados-xml.git
cd extrator-dados-xml

python -m venv .venv
source .venv/Scripts/activate
pip install -r requirements.txt
```

Rodar a suíte de testes:

```bash
pytest -v --cov=src --cov-report=term-missing
```

Rodar o núcleo sem o Excel (diagnóstico):

```bash
python -m src.main --doc-type nfe \
    --input-folder "C:\caminho\com\xmls" \
    --output-file "C:\saida\relatorio.xlsx"
```

Argumentos opcionais: `--workers N` (`0` = `cpu_count() - 1`, `1` força sequencial) e `--result-file` (grava o JSON de resultado em arquivo — obrigatório em builds `--windowed`). Contrato completo da CLI, códigos de erro e formato do JSON em [DOCUMENTACAO-TECNICA.md](docs/DOCUMENTACAO-TECNICA.md).

---

## Build do executável

Build de desenvolvimento (com console, para depuração):

```bash
./build.bat
```

Build de produção (sem janela de console):

```bash
pyinstaller --onefile --windowed --name extrator-xmls src/main.py
```

O artefato sai em `dist/extrator-xmls.exe` e é distribuído manualmente para `S:\CONTROL\FISCAL_REPORTS\10_INTELIGENCIA DE DADOS\1 - Desenvolvimento\0 - Claude\0 - Executáveis\`. Ao trocar o executável, conferir a constante `EXE_PATH` no `ModProcessar.bas` — procedimento em [MANUAL.md](docs/MANUAL.md) seção 8.

---

## Uso pela equipe

Abrir a planilha, clicar no botão do tipo de documento, selecionar a pasta com os XMLs. O relatório abre automaticamente e fica salvo em `Downloads`. Passo a passo, leitura do relatório e solução de problemas em [MANUAL.md](docs/MANUAL.md).

---

## Testes

`pytest` com fixtures sintéticas em `tests/fixtures/`. Metas de cobertura: **70% geral e 90% nos parsers**. Situação atual: **94% geral**, 93% no parser NFE, 98% no writer. Novo tipo de documento entra por TDD — testes e fixtures antes do parser, conforme o tri-passo descrito no [ROADMAP.md](docs/ROADMAP.md) seção 5.2.

---

## Documentação

| Documento | Conteúdo |
| --- | --- |
| [RESUMO-EXECUTIVO.md](docs/RESUMO-EXECUTIVO.md) | Visão executiva, impacto medido, cronograma estimado x executado |
| [ROADMAP.md](docs/ROADMAP.md) | Decisões arquiteturais datadas, roadmap, riscos, histórico |
| [ARCHITECTURE.md](docs/ARCHITECTURE.md) | Diagramas de contexto, componentes, fluxos e modelo de dados |
| [DOCUMENTACAO-TECNICA.md](docs/DOCUMENTACAO-TECNICA.md) | API por módulo, CLI, configuração, segurança, tratamento de erros |
| [MANUAL.md](docs/MANUAL.md) | Guia do usuário final e do responsável técnico |
| [APRESENTACAO.md](docs/APRESENTACAO.md) | Apresentação corporativa do projeto |
| [CHECKLIST.md](docs/CHECKLIST.md) | Execução do fluxo de fases e do ciclo pós-MVP |

Material histórico em `docs/`: Plan Mode (`04_plan-mode.md`), instruções de integração VBA (`05_vba-instrucoes.md`) e as versões iniciais dos documentos formais.

---

## Contribuindo

- Trabalho a partir de `main`, uma branch por item de backlog: `feature/id-<id-linear>-<descrição-curta>`.
- Commits no padrão Conventional Commits (`feat:`, `fix:`, `docs:`, `refactor:`, `test:`).
- Toda entrega via Pull Request, seguindo o template do repositório (testes passando, lint limpo, documentação atualizada).
- **Revisão humana é obrigatória em 100% do código**, inclusive o gerado com assistência de ferramentas.
- Nunca commitar XMLs reais, planilhas de produção, credenciais ou binários grandes.

---

## Licença

Projeto de uso interno corporativo (Grupo Fertipar). Não há arquivo `LICENSE` no repositório — [PENDENTE: definição formal de licença].

---

## Responsável

Bruno Krieger — Inteligência de Dados Fiscais.
