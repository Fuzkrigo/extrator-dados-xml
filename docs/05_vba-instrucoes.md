# Documento 5 — Instruções de Integração VBA

> Como importar o `ModProcessar.bas` no `.xlsm` de produção e ligar os 6 botões da nova interface.

**Onde fica o `.xlsm` de produção:** `S:\CONTROL\FISCAL_REPORTS\10_INTELIGENCIA DE DADOS\1 - Desenvolvimento\0 - Claude\3 - Ferramentas\EXTRATOR XML.xlsm`. É um arquivo novo, criado pelo responsável no MVP — **não** é o `Legado/3 - Relatório de dados XML.xlsm`, que permanece intocado como referência histórica. Nenhum dos dois é versionado (`*.xlsm` está no `.gitignore`).

**Pré-requisito:** o `.exe` já deve estar disponível em `S:\...\0 - Executáveis\extrator-xmls.exe` (com acento em "Executáveis"). Caso contrário, atualize a constante `EXE_PATH` no topo do `ModProcessar.bas` antes de importar.

---

## 1. Importar `ModProcessar.bas` no `.xlsm`

### 1.1. Primeira importação

1. Abra `S:\...\3 - Ferramentas\EXTRATOR XML.xlsm`.
2. `Alt + F11` → abre o editor VBA.
3. No painel **Project Explorer** (esquerda), selecione `VBAProject (EXTRATOR XML.xlsm)`.
4. Menu `File` → `Import File...`.
5. Selecione `_backups/vba/ModProcessar.bas`.
6. Confirme — o módulo `ModProcessar` aparece em **Modules**.
7. Salve o `.xlsm` (`Ctrl + S`).

### 1.2. Re-importação (a cada parser migrado)

O VBA **não sobrescreve** um módulo existente ao importar — cria `ModProcessar1` e as macros ficam ambíguas. Remova o antigo antes:

1. No **Project Explorer**, clique direito em `ModProcessar` → **Remove ModProcessar...**
2. Em "Do you want to export before removing?" → **Não** (o fonte de referência é o `_backups/vba/ModProcessar.bas`).
3. Siga os passos 4-7 da seção 1.1.

**Atenção:** qualquer ajuste feito à mão diretamente no `.xlsm` (e não no `.bas`) se perde na re-importação. Todo ajuste deve ser feito no `.bas` primeiro e só então importado — o `.bas` é a fonte da verdade.

---

## 2. Criar a aba "Inicio"

Sugestão de UX (decisão Plan Mode):

1. Crie uma nova aba chamada `Inicio` (deixe-a como primeira do workbook).
2. Em `A1`, escreva o título: **EXTRATOR DE XMLs FISCAIS — Grupo Fertipar**.
3. Em `A3`, escreva: **Selecione o tipo de documento a importar:**

---

## 3. Criar os 6 botões (grid 2×3)

Para cada botão:

1. `Desenvolvedor` → `Inserir` → `Botão (Controle de Formulário)`.
2. Desenhe o botão na célula correspondente.
3. Ao soltar, surge a janela **Atribuir Macro** — selecione a macro indicada na tabela abaixo.
4. Renomeie o texto do botão (clique direito → `Editar texto`).

| Posição | Texto do botão        | Macro a atribuir            | Estado MVP    |
| ------- | --------------------- | --------------------------- | ------------- |
| B5      | Importar **NFE**      | `Btn_ImportarNFE`           | **Habilitado** |
| D5      | Importar **CTE**      | `Btn_ImportarCTE`           | Aviso "indisponível" |
| F5      | Importar **CTE Comp.**| `Btn_ImportarCTEComplementar` | Aviso "indisponível" |
| B7      | Importar **DI**       | `Btn_ImportarDI`            | Aviso "indisponível" |
| D7      | Importar **REINF PF** | `Btn_ImportarREINF_PF`      | Aviso "indisponível" |
| F7      | Importar **REINF PJ** | `Btn_ImportarREINF_PJ`      | Aviso "indisponível" |

> Os 5 botões não-NFE já têm subs registradas (`Btn_ImportarCTE`, etc.) que mostram MsgBox "Disponível na próxima versão". À medida que cada parser for migrado, essa Sub é trocada por `ProcessarDocumento dt<Tipo>`.

---

## 4. Sugestão visual — alinhamento com identidade Fertipar

Aplicar nos botões habilitados:

- Cor de preenchimento: verde Fertipar `#00713C`
- Cor da fonte: branco
- Negrito

Para o **NFE** habilitado, considere uma cor diferenciada (vermelho Fertipar `#E30613`) para destacar como ação principal disponível.

---

## 5. Manter o fluxo VBA legado em paralelo

Os módulos VBA originais (`RelatórioNFE.bas`, `RelatórioCT.bas`, etc.) continuam funcionando. **Não os apague** durante a migração — eles servem como:

- Contingência caso o `.exe` esteja indisponível na rede.
- Referência para validar paridade do output Python.

Após cada parser migrar e o output for validado em produção, podemos remover o respectivo módulo legado do `.xlsm`.

---

## 6. Testar antes de distribuir

Antes de salvar como `.xlsm` final e copiar para `S:\`, valide localmente:

1. Click no botão "Importar NFE".
2. Selecione uma pasta com 1-2 XMLs reais.
3. Aguarde — `Application.StatusBar` mostra "Processando...".
4. Ao final: MsgBox com stats (arquivos, linhas, tempo).
5. O `.xlsx` resultado abre automaticamente em janela separada.
6. Click nos 5 botões desabilitados — devem mostrar MsgBox "Disponível na próxima versão".

Se algo falhar, abra o `extrator-xmls.log` (na rede ou local) para diagnóstico.

---

## 7. Atualizando o caminho do `.exe`

A constante `EXE_PATH` no topo do `ModProcessar.bas` é o único ponto a ajustar quando uma nova versão do executável for distribuída:

```vba
Private Const EXE_PATH As String = _
    "S:\CONTROL\FISCAL_REPORTS\10_INTELIGENCIA DE DADOS\1 - Desenvolvimento\0 - Claude\0 - Executaveis\extrator-xmls.exe"
```

Atualizar = editar a string + salvar `.xlsm` + redistribuir o `.xlsm` aos usuários.
