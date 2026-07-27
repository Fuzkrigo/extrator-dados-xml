# Manual do Usuário — Extrator de XMLs Fiscais

Guia de uso da ferramenta que extrai dados de documentos fiscais XML (NFe) para uma planilha Excel formatada. Escrito para quem nunca usou o sistema. A parte final (seções 5 a 8) é destinada ao responsável técnico que mantém a ferramenta.

---

## 1. O que a ferramenta faz

A partir de uma pasta com arquivos `.xml` de Nota Fiscal Eletrônica, a ferramenta lê todos os arquivos e gera uma planilha `.xlsx` com uma linha por produto de cada nota, já formatada para análise: cabeçalhos coloridos, filtros ativos, datas e valores no formato brasileiro, e a coluna RATEIO destacada em cores.

Tudo é disparado por um botão dentro do Excel. Você não precisa instalar nada além da planilha.

---

## 2. Antes de começar

- Ter acesso à planilha `Relatório de dados XML.xlsm` (na rede em `S:\...\0 - Executáveis\` ou uma cópia local).
- Ter uma pasta com os arquivos `.xml` de NFE. Podem estar organizados em subpastas — a ferramenta procura recursivamente.
- Estar conectado à rede `S:\` (a planilha usa o executável que fica lá).

---

## 3. Passo a passo (operador)

1. Abra a planilha no Excel. Se aparecer o aviso de macros, clique em **Habilitar conteúdo**.
2. Na aba inicial, clique no botão **Importar NFE**.
3. Na janela que abre, selecione a pasta com os XMLs e confirme.
4. Aguarde. A barra de status mostra "Processando...". O Excel continua utilizável — o processamento roda por fora.
5. Ao terminar, uma mensagem informa:
   - quantos arquivos foram processados;
   - quantos foram pulados (e onde ver o detalhe);
   - o tempo total.
6. A planilha de resultado abre automaticamente, em uma janela separada, e já fica salva na sua pasta **Downloads** com um nome do tipo `extrator-xmls_nfe_AAAA-MM-DD_HHMMSS.xlsx`.

Os cinco botões dos outros tipos de documento ainda não estão disponíveis: ao clicar, mostram um aviso de "Disponível na próxima versão". Serão liberados **progressivamente**, um por vez, conforme cada módulo (milestone) é concluído, na ordem: REINF PJ, REINF PF, CTE, CTE Complementar e DI. Cada nova versão do executável habilita o botão correspondente.

---

## 4. Lendo o relatório

- **Cabeçalho verde escuro (linha 2):** nome de cada coluna em português.
- **Filtros:** a linha de cabeçalho já tem filtro ativo — clique nas setas para filtrar por emitente, CFOP, data etc.
- **Datas** aparecem como `DD/MM/AAAA` e funcionam como data real (dá para filtrar por mês/ano).
- **Valores monetários** aparecem no formato contábil `R$ 1.234,56`.
- **Coluna RATEIO:** verde quando "SIM", vermelho quando "NÃO" — indica se a nota menciona rateio nas informações complementares.
- Cada linha corresponde a **um produto** de uma nota; notas com vários produtos ocupam várias linhas.

---

## 5. Se algo der errado

- Mensagem pedindo para "verificar o log": abra `S:\...\2 - Logs\extrator-xmls\<seu-usuário>\extrator-xmls.log`.
- Se arquivos específicos foram pulados, a lista parcial aparece na própria mensagem; a lista completa fica no log. Um arquivo pulado não interrompe os demais.
- Mensagem "Executável não encontrado": verifique a conexão com a rede `S:\` ou contate o responsável.
- Planilha de saída não abre por estar em uso: feche qualquer arquivo de mesmo nome e rode novamente.
- Em qualquer dúvida, contate Bruno.

---

## 6. Integração VBA no `.xlsm` (responsável técnico)

O módulo VBA que liga os botões ao executável é o `ModProcessar.bas` (em `_backups/vba/`). O guia detalhado, com posições de botões e macros, está em `docs/05_vba-instrucoes.md`. Resumo:

1. Abra a planilha, `Alt + F11` para o editor VBA.
2. `File` → `Import File...` → selecione `_backups/vba/ModProcessar.bas`.
3. Crie a aba `Inicio` (primeira do workbook) com título e instrução.
4. Insira 6 botões (grid 2×3) e atribua as macros:

| Posição | Botão | Macro | Estado |
| --- | --- | --- | --- |
| B5 | Importar NFE | `Btn_ImportarNFE` | Habilitado |
| D5 | Importar CTE | `Btn_ImportarCTE` | Aviso "indisponível" |
| F5 | Importar CTE Comp. | `Btn_ImportarCTEComplementar` | Aviso "indisponível" |
| B7 | Importar DI | `Btn_ImportarDI` | Aviso "indisponível" |
| D7 | Importar REINF PF | `Btn_ImportarREINF_PF` | Aviso "indisponível" |
| F7 | Importar REINF PJ | `Btn_ImportarREINF_PJ` | Aviso "indisponível" |

Sugestão visual: botão NFE em vermelho Fertipar `#E30613` (ação principal), demais em verde `#00713C`, fonte branca em negrito.

---

## 7. Manter o fluxo VBA legado em paralelo

Os módulos VBA originais (`RelatórioNFE.bas`, `RelatórioCT.bas`, etc.) devem permanecer no `.xlsm` durante a migração — servem de contingência caso o `.exe` esteja indisponível e de referência para validar paridade. Remova cada módulo legado só depois que o parser correspondente estiver validado em produção.

---

## 8. Atualizar o executável

Quando um novo `.exe` for gerado, copie-o para `S:\...\0 - Executáveis\`. O único ponto a ajustar no VBA é a constante `EXE_PATH` no topo do `ModProcessar.bas`:

```vba
Private Const EXE_PATH As String = _
    "S:\CONTROL\FISCAL_REPORTS\10_INTELIGENCIA DE DADOS\1 - Desenvolvimento\0 - Claude\0 - Executaveis\extrator-xmls.exe"
```

Editar a string, salvar o `.xlsm` e redistribuir aos usuários. Antes de distribuir, teste localmente: clique em **Importar NFE**, selecione uma pasta com 1 ou 2 XMLs, confirme que o resultado abre e que os botões desabilitados mostram o aviso.

Para rodar o núcleo sem o Excel (diagnóstico):

```bash
python -m src.main --doc-type nfe \
    --input-folder "C:\caminho\com\xmls" \
    --output-file "C:\saida\relatorio.xlsx"
```

Detalhes de build, testes e configuração: `DOCUMENTACAO-TECNICA.md`.
