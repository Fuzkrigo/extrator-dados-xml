# Apresentação — Extrator de XMLs Fiscais

**Contexto:** apresentação corporativa interna (equipe de Inteligência de Dados Fiscais e gestão do Grupo Fertipar). Foco em problema → solução → impacto, com números reais do MVP.

> Este `.md` é o roteiro de slides, pronto para virar apresentação. O formato final do artefato (PowerPoint x HTML) é uma decisão em aberto — o `.pptx` atual (`docs/03_apresentacao.pptx`, 10 slides, paleta e logo Fertipar) segue como material de exibição enquanto o formato definitivo não é decidido. **Precificação:** não se aplica (uso interno corporativo, sem cobrança).

---

## Slide 1 — Capa

**Extrator de XMLs Fiscais**
Da planilha VBA lenta a um extrator em minutos.
Grupo Fertipar — Inteligência de Dados Fiscais.

---

## Slide 2 — O problema

A ferramenta VBA que extrai dados de 6 tipos de documentos fiscais (NFE, CTE, CTE Comp., DI, REINF PF, REINF PJ) tinha quatro gargalos:

- **Lenta:** lotes de 10.000+ XMLs consumiam horas, com o Excel travado.
- **Frágil:** um XML malformado derrubava toda a execução, sem registro do motivo.
- **Difícil de manter:** ~600 linhas de `if/elseif` espalhadas por 13 módulos.
- **Bloqueante:** ninguém usava o Excel enquanto rodava.

Risco de fundo: os dados abastecem declarações fiscais oficiais — erro silencioso pode virar multa.

---

## Slide 3 — A solução

Núcleo reescrito em **Python**, compilado em um executável único, com o **Excel continuando como a interface** de sempre.

- Um clique no botão dispara o processamento por fora do Excel.
- Cada tipo de documento gera uma planilha `.xlsx` formatada e pronta para análise.
- Sem instalar nada na máquina do usuário; distribuição pela rede `S:\`.

---

## Slide 4 — Como funciona (visão simples)

1. O usuário clica em **Importar NFE** e escolhe a pasta com os XMLs.
2. O executável lê todos os arquivos em paralelo (usa vários núcleos do processador).
3. Gera a planilha formatada e devolve um resumo ao Excel.
4. O resultado abre automaticamente e fica salvo na pasta Downloads.

Diagramas técnicos completos em `ARCHITECTURE.md`.

---

## Slide 5 — Resultado: velocidade

Validação com um lote real de **39.793 XMLs**:

- **54.856 linhas** geradas.
- **2 minutos e 12 segundos** de processamento.
- **~14x mais rápido** que o VBA anterior.
- Excel livre o tempo todo.

---

## Slide 6 — Resultado: confiabilidade e paridade

- **29 de 30 colunas** com dados idênticos ao VBA (verificação por hash MD5).
- A única divergência é um **bug de encoding do próprio VBA legado** — o Python está correto.
- XMLs problemáticos são **pulados e registrados em log**, nunca derrubam o lote.
- **94% de cobertura** de testes automatizados (meta era 70%).

---

## Slide 7 — Segurança

- O executável usa um leitor de XML **blindado** contra ataques conhecidos (XXE e billion laughs).
- **Logs não guardam dados fiscais sensíveis** — apenas nome do arquivo e tipo de erro.
- Planilhas de saída ficam na pasta local do usuário, nunca expostas na rede automaticamente.

---

## Slide 8 — Escopo atual e próximos passos

- **Concluído e validado:** NFE (o tipo de maior volume e complexidade).
- **Na fila** (ordem definida para o ciclo): CTE, DI, REINF PJ, REINF PF, CTE Complementar.
- Cada novo tipo reaproveita a base já pronta — um botão por vez é habilitado.
- Meta final: **release v1.0.0**, com os 6 tipos migrados e paridade funcional total com a ferramenta VBA legada.

---

## Slide 9 — Por que essa abordagem

- **Sem servidor, sem nuvem, sem instalar Python** em cada máquina — alinhado às restrições de TI.
- **Excel continua sendo a interface** — zero treinamento para o time.
- **Base modular:** adicionar um campo ou um novo documento fiscal é barato.

---

## Slide 10 — Fechamento

De horas para minutos. De frágil para confiável. De caixa-preta para documentado e testado.

O MVP NFE está pronto; a expansão para os demais documentos já tem caminho traçado.

Grupo Fertipar — Inteligência de Dados Fiscais.
