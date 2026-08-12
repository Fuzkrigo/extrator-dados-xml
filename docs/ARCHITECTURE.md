# Arquitetura — Extrator de XMLs Fiscais

Visão de arquitetura do sistema. Atualizado em 2026-07-24.

O sistema migra a extração de dados de documentos fiscais XML de uma ferramenta VBA monolítica para um núcleo em Python compilado (`.exe` via PyInstaller), mantendo o Excel como front-end. O MVP cobre NFe; os demais tipos (CTE, CTE Complementar, DI, REINF PF, REINF PJ) reusam a mesma infraestrutura. Os diagramas abaixo são a referência viva da estrutura — atualizá-los junto com qualquer mudança estrutural (novo parser, nova integração, mudança de fluxo).

---

## 1. Visão geral (contexto)

Mostra o sistema no centro, quem o usa e com quais recursos externos ele conversa. O usuário nunca fala com o Python diretamente — só com o Excel, que delega ao executável.

```mermaid
graph TB
    Usuario[Analista Fiscal]
    Excel[Excel .xlsm<br/>front-end VBA]
    Exe[extrator-xmls.exe<br/>nucleo Python]
    Pasta[(Pasta de XMLs<br/>local ou rede)]
    Downloads[(Downloads do usuario<br/>relatorio .xlsx)]
    Logs[(S: rede<br/>logs por usuario)]
    ExeShare[(S: rede<br/>0 - Executaveis)]

    Usuario -->|clica botao e escolhe pasta| Excel
    Excel -->|linha de comando CLI| Exe
    Exe -->|le e faz parsing| Pasta
    Exe -->|grava relatorio formatado| Downloads
    Exe -->|registra execucao e falhas| Logs
    ExeShare -.->|distribuido a partir de| Exe
    Excel -->|abre automaticamente| Downloads
```

---

## 2. Componentes internos

Módulos do `.exe` e suas dependências. `main.py` orquestra; `config/common.py` e `xml_utils.py` são a base compartilhada por qualquer parser futuro; cada tipo de documento tem seu próprio módulo em `config/`.

```mermaid
graph LR
    Main[main.py<br/>CLI, logging, dispatch, JSON]
    Common[config/common.py<br/>MISSING, helper lookup]
    Nfe[config/nfe.py<br/>NFE_COLUMNS, NFE_LABELS,<br/>11 lookups da NFe]
    XmlUtils[xml_utils.py<br/>load_xml, safe_text/float/aliquota,<br/>lookup_text, formatadores, parser hardened]
    NfeParser[parsers/nfe_parser.py<br/>parse_folder, parse_single_file]
    Writer[writer.py<br/>write_xlsx, formatacao openpyxl]

    Main --> NfeParser
    Main --> Writer
    Main --> Nfe
    NfeParser --> XmlUtils
    NfeParser --> Common
    NfeParser --> Nfe
    Writer --> Common
    Writer --> Nfe
    XmlUtils --> Common

    Futuros[config futuros<br/>cte, cte_comp, di, reinf_pf, reinf_pj]
    Main -.dispatch preparado.-> Futuros
    Futuros -.reusam.-> Common
    Futuros -.reusam.-> XmlUtils
    Futuros -.reusam.-> Writer
```

---

## 3. Fluxo principal

Sequência do caso de uso central: usuário dispara a extração e recebe o relatório. A comunicação Excel ↔ Python é feita por CLI, com o resultado devolvido em JSON (stdout e/ou `--result-file`).

```mermaid
sequenceDiagram
    participant U as Usuario
    participant V as Excel VBA
    participant E as extrator-xmls.exe
    participant P as Pool de workers
    participant F as Sistema de arquivos

    U->>V: Clica "Importar NFE"
    V->>U: Abre seletor de pasta
    U->>V: Confirma pasta com XMLs
    V->>E: Executa CLI (doc-type, input, output, result-file)
    E->>F: rglob("*.xml") na pasta
    E->>P: Distribui arquivos entre workers
    P->>P: parse_single_file por XML
    P-->>E: rows + stats (processados, falhas)
    E->>F: write_xlsx (relatorio formatado)
    E->>F: Grava JSON de resultado
    E-->>V: Exit code 0/1 + JSON
    V->>U: MsgBox com estatisticas
    V->>U: Abre .xlsx automaticamente
```

---

## 4. Fluxo de parsing

Detalha o núcleo `parse_folder` → `parse_single_file`, incluindo o threshold de paralelismo e a política "falha local, sucesso global" (XML inválido é pulado e logado, o lote continua).

```mermaid
flowchart TD
    Start([parse_folder folder, workers]) --> Scan[rglob *.xml, ordena]
    Scan --> Empty{Zero arquivos?}
    Empty -->|Sim| ReturnEmpty[Retorna stats NO_FILES]
    Empty -->|Nao| Mode{workers==1 ou<br/>menos de 50 arquivos?}
    Mode -->|Sim| Seq[Execucao sequencial]
    Mode -->|Nao| Par[multiprocessing.Pool<br/>cpu_count - 1]
    Seq --> Collect[Agrega resultados]
    Par --> Collect
    Collect --> Loop{Para cada arquivo}
    Loop -->|error != None| Fail[files_failed++<br/>log.warning<br/>error_files ate 50]
    Loop -->|sucesso| Ok[files_processed++<br/>estende all_rows]
    Fail --> Loop
    Ok --> Loop
    Loop -->|fim| Return([Retorna rows, stats])

    subgraph single [parse_single_file]
        L1[load_xml + strip namespace<br/>parser hardened] --> L2{root is None?}
        L2 -->|Sim| E1[Retorna erro: falha ao carregar]
        L2 -->|Nao| L3{nNF ausente?}
        L3 -->|Sim| E2[Retorna erro: tag critica ausente]
        L3 -->|Nao| L4{Sem det?}
        L4 -->|Sim| E3[Retorna erro: sem produtos]
        L4 -->|Nao| L5[Extrai doc_fields uma vez]
        L5 --> L6[Para cada det:<br/>merge doc + product fields]
        L6 --> L7[Retorna rows, None]
    end
```

---

## 5. Modelo de dados

Não há banco de dados — a saída é um `.xlsx`. O "modelo" é a linha lógica do relatório: cada `<det>` (produto) de uma NFe gera uma linha, combinando campos de nível de documento (repetidos) com campos de nível de produto. São 106 colunas no total.

```mermaid
erDiagram
    NFE ||--|{ DET : contem
    DET ||--|| LINHA_XLSX : gera

    NFE {
        string chNFe "chave de acesso 44 digitos"
        string nNF "numero da nota (tag critica)"
        datetime dhEmi "data de emissao"
        string emitCNPJ "CNPJ emitente"
        string destCNPJ "CNPJ destinatario"
        float vNF "valor total da nota"
        string RATEIO "flag derivada de infCpl"
        string DI "campos de importacao (opcional)"
        string IBSCBSTot "totais reforma tributaria (opcional)"
    }
    DET {
        string nItem "numero do item"
        string cProd "codigo do produto (tag critica)"
        string xProd "descricao"
        string NCM "mascara 0000.00.00"
        float vProd "valor do produto"
        string CST_ICMS "orig + CST ou CSOSN"
        float pICMS "aliquota decimal cru"
    }
    LINHA_XLSX {
        string doc_level "campos da NFE repetidos"
        string product_level "campos do DET"
        int total_colunas "106"
    }
```

Notas sobre o contrato de dados:

- Tags ausentes retornam a constante `MISSING` (25 hifens: `"-------------------------"`) — nunca `None` ou célula vazia silenciosa.
- Campos monetários ausentes podem retornar `MISSING` (string) em vez de `0.0`, quando o VBA legado usava `ValidarTag` (comportamento preservado por `safe_float_or_missing`).
- 14 colunas divergem intencionalmente do baseline VBA (7 percentuais com valor cru + 7 lookups com `vba_default=MISSING`). Detalhe em `DOCUMENTACAO-TECNICA.md` e no `CLAUDE.md` do projeto.

---

## 6. Decisões de arquitetura

Lista curta; o raciocínio completo e o histórico datado estão em `ROADMAP.md` (seções 3 e 7).

| Decisão | Alternativa descartada | Justificativa |
| --- | --- | --- |
| Python compilado (`.exe`) com Excel como front-end | Continuar em VBA puro; app .NET; web | VBA não escala (COM single-threaded); web/servidor inviável no ambiente corporativo; .NET tem custo alto para mantenedor único. |
| IPC por CLI (argparse + JSON) | `xlwings` / `win32com` (COM) | COM e xlwings exigiriam Python instalado em cada máquina — proibido pela política corporativa. CLI mantém isolamento total. |
| `lxml` para parsing | MSXML2 (COM); `xml.etree` | `lxml` é compilado em C (libxml2), 10-50x mais rápido, XPath completo e detecção de encoding nativa. |
| `openpyxl` sem `pandas` | `pandas`; `xlsxwriter`; COM | `openpyxl` cobre formatação rica e reduz o `.exe` em ~15 MB frente ao `pandas`. |
| `multiprocessing.Pool` | `threading`; `asyncio` | Parsing é CPU-bound; o GIL neutraliza `threading`. Cada `parse_single_file` é função pura, apta a `Pool.map` no Windows. |
| `parsers/` (um por tipo) em vez de `processors/{reader,processor,writer}` | Estrutura canônica de pipeline tabular | Leitura XPath já é a transformação; não há etapa de "reader" tabular a separar. |
| Parser XML hardened (`_SAFE_PARSER`) | Parser padrão do lxml | Defesa contra XXE e billion laughs / quadratic blowup (Fase 9). NFe v4.00 não usa entidades nem DTD, então não há regressão. |
| Um `.xlsx` independente por execução | Escrever de volta no `.xlsm` | `openpyxl` destrói macros; o `.xlsx` é produto analítico final, com layout livre. |
