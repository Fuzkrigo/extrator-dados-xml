# Documento 4 — Plan Mode (Fase 5)

> Plano de implementação refinado. Todas as decisões abertas foram fechadas.
> Após aprovação deste documento, avançamos para Fase 6 (TDD).

**Data:** 2026-05-05
**Status:** Aprovado em 2026-05-05

---

## 1. Contexto

Documentação completa (Documentos 1, 2, 3) já foi gerada. Este documento fecha as decisões abertas que ficaram flutuando entre as fases anteriores e estabelece o **roteiro de implementação concreto** para o MVP NFE.

O Plan Mode segundo a skill `iniciar-projeto` é o ponto onde o plano é refinado com feedback antes de aprovar a execução. **Nada de código ainda.**

---

## 2. Decisões Fechadas Nesta Fase

### 2.1. UX no Excel — Botões separados por tipo

Decidido: **6 botões na aba inicial**, um por tipo de documento.

**Comportamento por tipo:**
| Botão              | Estado MVP           | Comportamento                                      |
| ------------------ | -------------------- | -------------------------------------------------- |
| Importar NFE       | Habilitado           | Abre folder picker → executa `.exe` → abre `.xlsx` |
| Importar CTE       | Desabilitado (cinza) | MsgBox "Disponível na próxima versão"              |
| Importar CTE Comp. | Desabilitado (cinza) | Idem                                               |
| Importar DI        | Desabilitado (cinza) | Idem                                               |
| Importar REINF PF  | Desabilitado (cinza) | Idem                                               |
| Importar REINF PJ  | Desabilitado (cinza) | Idem                                               |

**Justificativa:** torna visível desde já que outros tipos virão. Habilitar progressivamente conforme as migrações forem entregues. Cada migração futura entrega = trocar a propriedade `Enabled` do botão correspondente.

**Layout sugerido:** botões em grid 2×3 ou 3×2 na aba inicial. Detalhes visuais finalizados durante implementação VBA.

### 2.2. Versões NFe suportadas — Apenas v4.00 no MVP

Decidido: **suporte oficial somente v4.00** no MVP.

- v3.10 e v2.x ficam fora do escopo (sem amostras disponíveis para validar).
- IBS/CBS (reforma tributária) continua suportado dentro de v4.00 — campos novos extraídos com `safe_text` que retorna default quando ausentes.
- Detecção de versão será implementada (XPath em `infNFe/@versao`) mas serve só para warning no log: "Versão X não testada".

**Mudança no ROADMAP.md:** atualizar seção 3.8 ("Tratamento de versões NFe") para refletir essa restrição.

### 2.3. Seleção de pasta — Recursiva

Decidido: **scan recursivo** de subpastas.

- Implementação Python: `folder.rglob("*.xml")` em vez de `folder.glob("*.xml")`.
- Ganha flexibilidade quando XMLs vêm organizados por mês/fornecedor.
- Performance: `rglob` em pasta grande não é mais lenta que `glob` — o gargalo é o parsing, não o `listdir`.

**Risco:** usuário aponta acidentalmente para pasta gigante (raiz de rede). Mitigação: log informativo do total de arquivos encontrados antes de iniciar. Se >50.000, exibir confirmação.

### 2.4. Localização do `.exe` no VBA — Caminho hardcoded

Decidido: **constante hardcoded** em VBA.

```vba
' Em ModProcessar.bas:
Private Const EXE_PATH As String = "S:\CONTROL\FISCAL_REPORTS\10_INTELIGENCIA DE DADOS\1 - Desenvolvimento\0 - Claude\0 - Executáveis\extrator-xmls.exe"
```

**Atualização do path:** Bruno edita a constante, salva o `.xlsm`, distribui. Aceito conscientemente — é mantenedor único.

**Verificação em runtime:** antes de chamar o `.exe`, VBA verifica `Dir(EXE_PATH) <> ""`. Se inexistente, MsgBox claro: "Executável não encontrado. Verifique conexão com S:\ ou contate o administrador."

---

## 3. Decisões Técnicas Tomadas (sem perguntar)

Decisões que são detalhes de implementação alinhados aos CLAUDE.md e à skill `pipeline-corporativo`.

### 3.1. Argumento `--workers` configurável (default = auto)

```
--workers N    (default: 0 = cpu_count() - 1)
```

Permite ao usuário avançado tunar via VBA (ex: `--workers 2` em máquina modesta) sem precisar rebuild do `.exe`. MVP usa default em todas as chamadas.

**Threshold sequencial:** pastas com <50 arquivos rodam sequencial (overhead de spawn de processos não compensa em lotes pequenos).

**Garantia arquitetural:** `parse_single_file` será função pura (sem state global, sem efeitos colaterais). É pré-requisito do `multiprocessing.Pool` no Windows (pickling).

### 3.2. Output filename com timestamp

Padrão: `extrator-xmls_nfe_AAAA-MM-DD_HHMMSS.xlsx`

- Timestamp evita colisão entre execuções concorrentes do mesmo usuário.
- Permite múltiplas rodadas sem fechar resultados anteriores.
- Localização: `%USERPROFILE%\Downloads` (decidido na Fase 3).

### 3.3. Ordem de implementação — Bottom-up TDD

Sequência interna:
1. `config.py` — sem testes (só dados estáticos)
2. `xml_utils.py` — testes primeiro, código depois
3. Fixtures sintéticas mínimas (3) — `simple`, `multi_products`, `missing_tags`
4. `nfe_parser.py` — testes primeiro, código depois
5. `writer.py` — testes primeiro, código depois
6. `main.py` — integra tudo, testado manualmente com fixture
7. Validação com XMLs reais (Bruno fornece amostra)
8. Adicionar fixtures complementares conforme bugs encontrados na validação real
9. Build PyInstaller
10. VBA `ModProcessar.bas`

**Justificativa bottom-up:** alinhado com TDD obrigatório do CLAUDE.md global. Permite ganhar confiança da base antes de subir.

### 3.4. Fixtures iniciais — 3 mínimas críticas, demais sob demanda

MVP começa com:
- `nfe_mod55_simple.xml` — 1 produto, todos os campos preenchidos. Caminho feliz.
- `nfe_multi_products.xml` — 3 produtos, tipos diferentes (CST normal + outras + ICMS SN).
- `nfe_missing_tags.xml` — campos opcionais ausentes, testa defaults.

Adicionar quando aparecer caso real:
- `nfe_with_di.xml` (DI dentro da NFe)
- `nfe_with_rateio.xml` (RATEIO em infCpl)
- `nfe_with_ibscbs.xml` (campos novos da reforma)
- `nfe_invalid.xml` (XML malformado)

**Justificativa:** YAGNI — começar pequeno, expandir conforme casos reais aparecem. Evita over-engineering de fixtures que talvez nunca sejam necessárias.

### 3.5. Múltiplas execuções simultâneas — Toleradas

- Cada execução gera output com timestamp único → sem colisão de arquivo.
- Logs concorrentes (mesmo `extrator-xmls.log`): Python `logging` é thread-safe; em multi-processo no Windows a escrita simultânea pode entrelaçar linhas, mas não corrompe.
- Aceitável para MVP. Se virar problema real em produção, migramos para `RotatingFileHandler` ou um log por PID.

### 3.6. Dispatch de doc_type no `main.py` — Preparado para futuros

Mesmo no MVP só com NFE, o `main.py` já implementa o dispatch via dicionário:

```python
PARSERS = {
    "nfe": (parse_folder_nfe, NFE_COLUMNS, "NFE"),
    # cte, di, reinf_pf, reinf_pj virão depois
}
```

**Justificativa:** custo de preparar dispatch agora é trivial (5 linhas). Quando o segundo parser entrar, basta adicionar uma entrada no dicionário. Mantém YAGNI sem entrar em over-engineering.

### 3.7. CLAUDE.md específico do projeto — Criar agora

Conteúdo mínimo:
- Objetivo do projeto (1 parágrafo)
- `REQUIRED_COLUMNS` (NFE) — referência ao `config.py`
- Regras de negócio específicas (RATEIO, CST mapping)
- Histórico de decisões (apontar para ROADMAP.md seção 7)
- Exceções a outros CLAUDE.md (se houver) — provavelmente nenhuma

Será gerado **antes** de iniciar Fase 6 (TDD).

---

## 4. Roteiro de Implementação — Marcos Concretos

Cada marco abaixo é um "small release" entregável independentemente. Após cada um, o sistema deve estar em estado funcional (mesmo que parcial).

### Marco 1: Setup ambiental
**Entrega:** estrutura de pastas + `.venv` + `requirements.txt` + `CLAUDE.md` do projeto.
**Critério de pronto:** `pytest --collect-only` roda sem erros (vazio).

### Marco 2: `config.py` (sem testes)
**Entrega:** 106 colunas NFE definidas, 11 lookup tables completos, helper `lookup()`.
**Critério de pronto:** `from src.config import NFE_COLUMNS, MOD_LOOKUP, lookup` funciona.

### Marco 3: `xml_utils.py` com testes
**Entrega:** `safe_text`, `safe_float`, `safe_aliquota`, `cst_icms`, `load_nfe_xml`. Cobertura ≥90%.
**Critério de pronto:** `pytest tests/test_xml_utils.py` passa, cobertura ≥90% no módulo.

### Marco 4: 3 fixtures sintéticas
**Entrega:** `nfe_mod55_simple.xml`, `nfe_multi_products.xml`, `nfe_missing_tags.xml` em `tests/fixtures/`.
**Critério de pronto:** XMLs validados como sintaxe correta (lxml parseia sem erro).

### Marco 5: `nfe_parser.py` com testes
**Entrega:** `parse_single_file`, `parse_folder` (paralelo + sequencial). Cobertura ≥90%.
**Critério de pronto:** `pytest tests/test_nfe_parser.py` passa. Cada fixture produz output esperado (asserções específicas: nNF correto, número de linhas, campos críticos).

### Marco 6: `writer.py` com testes
**Entrega:** `write_xlsx` com formatação completa (headers, AutoFilter, freeze, RATEIO coloring).
**Critério de pronto:** `pytest tests/test_writer.py` passa. Output `.xlsx` abre no Excel sem corrupção (validação manual).

### Marco 7: `main.py` integrado
**Entrega:** CLI funcional com argparse + logging condicional + dispatch + JSON stdout.
**Critério de pronto:** `python -m src.main --doc-type nfe --input-folder tests/fixtures --output-file /tmp/test.xlsx` produz `.xlsx` válido + JSON válido no stdout.

### Marco 8: Validação com XMLs reais
**Entrega:** comparação Python vs VBA em amostra fornecida pelo Bruno.
**Critério de pronto:** paridade de dados crítica (nNF, chNFe, totais, valores por produto) confirmada. Discrepâncias documentadas e corrigidas ou justificadas.

### Marco 9: Build PyInstaller
**Entrega:** `extrator-xmls.exe` standalone em `dist/`.
**Critério de pronto:** `.exe` roda em máquina sem Python instalado (testar com a máquina secundária ou container).

### Marco 10: VBA front-end
**Entrega:** `ModProcessar.bas` + 6 botões na aba inicial (5 desabilitados).
**Critério de pronto:** clique no botão "Importar NFE" → diálogo de pasta → `.exe` roda → `.xlsx` abre + MsgBox com stats.

### Marco 11: Deploy em S:\
**Entrega:** `.exe` copiado para `S:\...\0 - Executáveis\`. `.xlsm` distribuído.
**Critério de pronto:** smoke test em máquina de outro usuário do time.

### Marco 12: Revisão de Segurança (Fase 9)
**Entrega:** checklist OWASP + LGPD + verificação de logs.
**Critério de pronto:** zero vulnerabilidades médias/altas. Logs validados sem dados sensíveis.

---

## 5. Atualizações Necessárias em Documentos Anteriores

Após aprovação deste Plan Mode, atualizar:

- **ROADMAP.md** seção 3.8 — versões NFe: ajustar para "v4.00 oficial; outras versões: warning + tentativa de extração com defaults"
- **ROADMAP.md** seção 3.10 — UX: substituir "a definir na Fase 5" por "6 botões separados por tipo"
- **CHECKLIST.md** Fase 5 — marcar todos os itens como concluídos
- **docs/02_documentacao-tecnica-e-manual.md** seção 3.6 (VBA `ModProcessar.bas`) — adicionar referência aos 6 botões

---

## 6. Pontos Fora do Escopo do MVP

Para evitar over-engineering, **não** entram no MVP NFE:

- Versões NFe v3.10 e v2.x (sem amostras)
- Painel de configuração avançada no Excel (workers, output path)
- Histórico de execuções no `.xlsm`
- Verificação automática de versão do `.exe`
- Dashboard consolidado de logs
- Rotação automática de log
- Testes E2E rodando o `.exe` real
- Pre-commit hooks
- Apresentação atualizada com benchmarks reais (pós-projeto)

Todos esses ficam no roadmap de melhorias do `ROADMAP.md` seção 10 do Documento 2.

---

## 7. Critério de Aprovação deste Plan Mode

Este documento é considerado aprovado quando:

1. Bruno revisa as decisões fechadas (seção 2 e 3) e confirma alinhamento.
2. Marcos do roteiro (seção 4) refletem a sequência desejada.
3. Pontos fora do escopo (seção 6) são aceitos como não-MVP.

Após aprovação:
- Atualizar ROADMAP.md e CHECKLIST.md conforme seção 5.
- Avançar para **Fase 6 — TDD**.
- **Nenhum código de produção é escrito até os testes do primeiro módulo (`xml_utils.py`) estarem definidos.**

---

## 8. Histórico

| Data       | Mudança                                | Motivo                         |
| ---------- | -------------------------------------- | ------------------------------ |
| 2026-05-05 | Criação inicial do Plan Mode (Fase 5). | Refinamento pré-implementação. |
