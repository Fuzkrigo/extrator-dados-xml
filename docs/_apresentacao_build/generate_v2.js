// Apresentação v2 — pós-entrega (Maio 2026)
// Atualiza docs/03_apresentacao.pptx com números reais da validação:
// - 39.793 XMLs processados em 2min12s (~14x mais rápido que VBA)
// - 29 de 30 colunas com hash MD5 idêntico ao output VBA (paridade)
// - 48/48 testes verdes, 94% cobertura geral
// - .exe 12.9 MB, hardened contra XXE/billion laughs
const pptxgen = require("pptxgenjs");
const path = require("path");

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.3" x 7.5"
pres.author = "Bruno Krieger";
pres.title = "Extrator de XMLs Fiscais — v1.0 Entregue";
pres.company = "Grupo Fertipar — Inteligência de Dados Fiscais";

// ───────── Paleta Fertipar ─────────
const GREEN_PRIMARY = "00713C";
const GREEN_DARK = "284734";
const RED_ACCENT = "E30613";
const YELLOW_HIGHLIGHT = "E1E000";
const WHITE = "FFFFFF";
const GREY_TXT = "878787";
const GREY_BG = "F4F6F4";
const GREY_BORDER = "D6DBD8";

const LOGO = path.join(__dirname, "logo.png");

// ───────── Helpers ─────────
function addContentHeader(slide, title, kicker) {
  slide.background = { color: WHITE };
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.18, h: 7.5,
    fill: { color: GREEN_PRIMARY }, line: { color: GREEN_PRIMARY, width: 0 },
  });
  if (kicker) {
    slide.addText(kicker, {
      x: 0.6, y: 0.4, w: 12.4, h: 0.35,
      fontSize: 12, fontFace: "Calibri", bold: true, color: RED_ACCENT,
      charSpacing: 6, margin: 0,
    });
  }
  slide.addText(title, {
    x: 0.6, y: 0.75, w: 12.4, h: 0.8,
    fontSize: 36, fontFace: "Calibri", bold: true, color: GREEN_DARK, margin: 0,
  });
}

function addFooter(slide, pageNumber) {
  slide.addText("Extrator de XMLs Fiscais  ·  v1.0 Entregue — Maio 2026", {
    x: 0.6, y: 7.05, w: 9, h: 0.3,
    fontSize: 9, fontFace: "Calibri", color: GREY_TXT, margin: 0,
  });
  slide.addText(String(pageNumber), {
    x: 12.4, y: 7.05, w: 0.4, h: 0.3,
    fontSize: 9, fontFace: "Calibri", color: GREY_TXT, align: "right", margin: 0,
  });
}

// ───────── Slide 1 — CAPA ─────────
{
  const s = pres.addSlide();
  s.background = { color: WHITE };
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.6, h: 7.5,
    fill: { color: GREEN_PRIMARY }, line: { color: GREEN_PRIMARY, width: 0 },
  });
  s.addImage({ path: LOGO, x: 10.7, y: 0.5, w: 2.0, h: 2.0 });

  s.addText("GRUPO FERTIPAR  ·  INTELIGÊNCIA DE DADOS FISCAIS", {
    x: 1.1, y: 2.3, w: 9.5, h: 0.4,
    fontSize: 13, fontFace: "Calibri", bold: true, color: GREEN_PRIMARY,
    charSpacing: 6, margin: 0,
  });
  s.addText("EXTRATOR DE XMLs FISCAIS", {
    x: 1.1, y: 2.85, w: 11.0, h: 1.0,
    fontSize: 50, fontFace: "Calibri", bold: true, color: GREEN_DARK,
    charSpacing: 2, margin: 0,
  });
  s.addText("v1.0 entregue — MVP NFE em produção", {
    x: 1.1, y: 3.95, w: 11.0, h: 0.6,
    fontSize: 22, fontFace: "Calibri", color: GREY_TXT, italic: true, margin: 0,
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 1.1, y: 4.85, w: 1.4, h: 0.06,
    fill: { color: RED_ACCENT }, line: { color: RED_ACCENT, width: 0 },
  });
  s.addText("Bruno Krieger  ·  Maio de 2026", {
    x: 1.1, y: 6.85, w: 11.0, h: 0.4,
    fontSize: 13, fontFace: "Calibri", color: GREY_TXT, margin: 0,
  });
}

// ───────── Slide 2 — O PROBLEMA (mantido como contexto) ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "O que motivou a refatoração", "CONTEXTO");

  const cards = [
    { title: "Lentidão", text: "Processamento single-threaded em VBA com escrita célula a célula. Lotes reais de 39 mil XMLs consumiam mais de 30 minutos." },
    { title: "Confiabilidade", text: "XMLs malformados travavam toda a execução. Sem registro do que falhou ou por quê — retrabalho manual recorrente." },
    { title: "Manutenibilidade", text: "~600 linhas de if/elseif para mapear códigos CST. Adicionar novos campos (ex: IBS/CBS) era caro e arriscado." },
    { title: "Bloqueio operacional", text: "Excel inteiramente travado durante o processamento. Usuário não conseguia trabalhar em paralelo no notebook." },
  ];
  const startY = 1.85;
  const cardW = 5.9, cardH = 2.3, gapX = 0.4, gapY = 0.3;
  cards.forEach((c, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.7 + col * (cardW + gapX);
    const y = startY + row * (cardH + gapY);
    s.addShape(pres.shapes.RECTANGLE, {
      x, y, w: cardW, h: cardH,
      fill: { color: GREY_BG }, line: { color: GREY_BORDER, width: 1 },
      shadow: { type: "outer", blur: 8, offset: 2, angle: 90, color: "000000", opacity: 0.06 },
    });
    s.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 0.08, h: cardH,
      fill: { color: RED_ACCENT }, line: { color: RED_ACCENT, width: 0 },
    });
    s.addText(c.title, {
      x: x + 0.3, y: y + 0.3, w: cardW - 0.5, h: 0.5,
      fontSize: 22, fontFace: "Calibri", bold: true, color: GREEN_DARK, margin: 0,
    });
    s.addText(c.text, {
      x: x + 0.3, y: y + 0.95, w: cardW - 0.5, h: cardH - 1.1,
      fontSize: 14, fontFace: "Calibri", color: GREY_TXT, margin: 0, valign: "top",
    });
  });
  addFooter(s, 2);
}

// ───────── Slide 3 — RESULTADOS (big numbers) ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "Os números que conquistamos", "RESULTADOS");

  const stats = [
    { big: "14×", label: "mais rápido\nque o VBA legado" },
    { big: "2min12s", label: "para processar\n39.793 XMLs" },
    { big: "29/30", label: "colunas com paridade\nhash MD5 ao VBA" },
    { big: "94%", label: "cobertura de testes\n(48/48 verdes)" },
  ];
  const startY = 2.4;
  const cardW = 2.85, cardH = 3.2, gapX = 0.3;
  stats.forEach((stat, i) => {
    const x = 0.7 + i * (cardW + gapX);
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: startY, w: cardW, h: cardH,
      fill: { color: GREEN_PRIMARY }, line: { color: GREEN_PRIMARY, width: 0 },
    });
    s.addShape(pres.shapes.RECTANGLE, {
      x: x + 0.4, y: startY + 0.5, w: 0.8, h: 0.05,
      fill: { color: YELLOW_HIGHLIGHT }, line: { color: YELLOW_HIGHLIGHT, width: 0 },
    });
    s.addText(stat.big, {
      x, y: startY + 0.8, w: cardW, h: 1.4,
      fontSize: 44, fontFace: "Calibri", bold: true, color: WHITE, align: "center", margin: 0,
    });
    s.addText(stat.label, {
      x: x + 0.2, y: startY + 2.3, w: cardW - 0.4, h: 0.8,
      fontSize: 13, fontFace: "Calibri", color: WHITE, align: "center", margin: 0,
    });
  });
  s.addText("Mais de 54 mil linhas geradas no .xlsx, com formatação rica e filtros nativos do Excel.", {
    x: 0.7, y: 6.1, w: 11.9, h: 0.5,
    fontSize: 16, fontFace: "Calibri", italic: true, color: GREY_TXT, align: "center", margin: 0,
  });
  addFooter(s, 3);
}

// ───────── Slide 4 — ANTES vs DEPOIS ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "Comparação direta — antes e depois", "TRANSFORMAÇÃO");

  const rows = [
    { metric: "Tempo (39.793 XMLs)", before: ">30 min", after: "2 min 12 s" },
    { metric: "Paralelismo", before: "Single-thread", after: "cpu_count − 1 workers" },
    { metric: "Erros silenciosos", before: "Comum", after: "Zero (log + skip + JSON)" },
    { metric: "Encoding", before: "Bug UTF-8 (NÂº)", after: "UTF-8 nativo" },
    { metric: "Manutenção", before: "~600 linhas if/elseif", after: "Lookup tables + testes" },
    { metric: "Distribuição", before: ".xlsm com macros", after: ".xlsm + .exe em rede" },
  ];

  const startY = 1.85;
  const headerH = 0.5, rowH = 0.65;
  const tableX = 0.7, tableW = 11.9;
  const colMetric = 4.1, colBefore = 3.7, colAfter = 4.1;
  const xMetric = tableX;
  const xBefore = tableX + colMetric;
  const xAfter = xBefore + colBefore;

  // Header da tabela
  s.addShape(pres.shapes.RECTANGLE, {
    x: tableX, y: startY, w: tableW, h: headerH,
    fill: { color: GREEN_DARK }, line: { color: GREEN_DARK, width: 0 },
  });
  s.addText("MÉTRICA", {
    x: xMetric + 0.2, y: startY, w: colMetric - 0.2, h: headerH,
    fontSize: 12, fontFace: "Calibri", bold: true, color: WHITE,
    charSpacing: 4, margin: 0, valign: "middle",
  });
  s.addText("ANTES (VBA)", {
    x: xBefore, y: startY, w: colBefore, h: headerH,
    fontSize: 12, fontFace: "Calibri", bold: true, color: WHITE,
    charSpacing: 4, margin: 0, valign: "middle", align: "center",
  });
  s.addText("DEPOIS (Python)", {
    x: xAfter, y: startY, w: colAfter, h: headerH,
    fontSize: 12, fontFace: "Calibri", bold: true, color: YELLOW_HIGHLIGHT,
    charSpacing: 4, margin: 0, valign: "middle", align: "center",
  });

  rows.forEach((row, i) => {
    const y = startY + headerH + i * rowH;
    if (i % 2 === 0) {
      s.addShape(pres.shapes.RECTANGLE, {
        x: tableX, y, w: tableW, h: rowH,
        fill: { color: GREY_BG }, line: { color: GREY_BG, width: 0 },
      });
    }
    s.addText(row.metric, {
      x: xMetric + 0.2, y, w: colMetric - 0.2, h: rowH,
      fontSize: 14, fontFace: "Calibri", bold: true, color: GREEN_DARK,
      margin: 0, valign: "middle",
    });
    s.addText(row.before, {
      x: xBefore, y, w: colBefore, h: rowH,
      fontSize: 14, fontFace: "Calibri", color: GREY_TXT,
      margin: 0, valign: "middle", align: "center",
    });
    s.addText(row.after, {
      x: xAfter, y, w: colAfter, h: rowH,
      fontSize: 14, fontFace: "Calibri", bold: true, color: GREEN_PRIMARY,
      margin: 0, valign: "middle", align: "center",
    });
  });
  addFooter(s, 4);
}

// ───────── Slide 5 — ARQUITETURA EM PRODUÇÃO ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "Excel como front-end, Python como motor — em produção", "ARQUITETURA");

  const blocks = [
    {
      title: "Excel (.xlsm)",
      sub: "Front-end VBA",
      text: "Botões progressivos no .xlsm. Operador escolhe a pasta de XMLs e o tipo de documento. Comunicação CLI via WScript.Shell.Run.",
      color: GREEN_PRIMARY,
    },
    {
      title: "Python (.exe)",
      sub: "Motor de processamento",
      text: "extrator-xmls.exe — 12.9 MB, standalone, sem instalação. lxml para parsing rápido + multiprocessing.Pool para paralelismo nativo. Hardened contra XXE/billion laughs.",
      color: GREEN_DARK,
    },
    {
      title: "Relatório (.xlsx)",
      sub: "Produto final",
      text: "Salvo em ~/Downloads. Datas DD/MM/AAAA, moeda contábil BR, percentuais, RATEIO colorido, filtros e congelamento prontos.",
      color: GREEN_PRIMARY,
    },
  ];

  const startY = 1.95;
  const cardW = 3.95, cardH = 4.2, gapX = 0.3;

  blocks.forEach((b, i) => {
    const x = 0.7 + i * (cardW + gapX);
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: startY, w: cardW, h: cardH,
      fill: { color: WHITE }, line: { color: GREY_BORDER, width: 1 },
      shadow: { type: "outer", blur: 8, offset: 2, angle: 90, color: "000000", opacity: 0.06 },
    });
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: startY, w: cardW, h: 0.12,
      fill: { color: b.color }, line: { color: b.color, width: 0 },
    });
    s.addText(b.title, {
      x: x + 0.3, y: startY + 0.4, w: cardW - 0.6, h: 0.55,
      fontSize: 22, fontFace: "Calibri", bold: true, color: GREEN_DARK, margin: 0,
    });
    s.addText(b.sub, {
      x: x + 0.3, y: startY + 1.0, w: cardW - 0.6, h: 0.35,
      fontSize: 13, fontFace: "Calibri", italic: true, color: RED_ACCENT, margin: 0,
    });
    s.addText(b.text, {
      x: x + 0.3, y: startY + 1.5, w: cardW - 0.6, h: cardH - 1.7,
      fontSize: 13, fontFace: "Calibri", color: GREY_TXT, margin: 0, valign: "top",
    });
  });

  s.addText("Comunicação via linha de comando (argparse + JSON). Sem xlwings, sem COM, sem nuvem.", {
    x: 0.7, y: 6.35, w: 11.9, h: 0.4,
    fontSize: 14, fontFace: "Calibri", italic: true, color: GREEN_DARK, align: "center", margin: 0,
  });
  addFooter(s, 5);
}

// ───────── Slide 6 — VALIDAÇÃO POR HASH MD5 ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "Como provamos que o Python entrega os mesmos dados", "VALIDAÇÃO");

  // Bloco explicativo grande à esquerda
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 1.95, w: 6.5, h: 4.5,
    fill: { color: GREY_BG }, line: { color: GREY_BORDER, width: 1 },
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 1.95, w: 0.08, h: 4.5,
    fill: { color: GREEN_PRIMARY }, line: { color: GREEN_PRIMARY, width: 0 },
  });
  s.addText("METODOLOGIA", {
    x: 1.0, y: 2.15, w: 6.1, h: 0.35,
    fontSize: 11, fontFace: "Calibri", bold: true, color: RED_ACCENT,
    charSpacing: 4, margin: 0,
  });
  s.addText("Hash MD5 coluna a coluna", {
    x: 1.0, y: 2.5, w: 6.1, h: 0.55,
    fontSize: 22, fontFace: "Calibri", bold: true, color: GREEN_DARK, margin: 0,
  });
  s.addText([
    { text: "1. Rodamos o VBA legado em 39.793 XMLs reais.", options: { breakLine: true, paraSpaceAfter: 8 } },
    { text: "2. Rodamos o Python novo na mesma pasta.", options: { breakLine: true, paraSpaceAfter: 8 } },
    { text: "3. Para cada coluna das 106, geramos hash MD5 do conteúdo serializado.", options: { breakLine: true, paraSpaceAfter: 8 } },
    { text: "4. Hashes iguais ⇒ paridade exata da coluna.", options: { breakLine: true, paraSpaceAfter: 8 } },
    { text: "5. Divergências viraram análise técnica (não tolerância).", options: {} },
  ], {
    x: 1.0, y: 3.15, w: 6.1, h: 3.1,
    fontSize: 14, fontFace: "Calibri", color: GREY_TXT, margin: 0, valign: "top",
  });

  // Card grande à direita com o resultado
  s.addShape(pres.shapes.RECTANGLE, {
    x: 7.5, y: 1.95, w: 5.1, h: 4.5,
    fill: { color: GREEN_PRIMARY }, line: { color: GREEN_PRIMARY, width: 0 },
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 7.9, y: 2.45, w: 0.8, h: 0.05,
    fill: { color: YELLOW_HIGHLIGHT }, line: { color: YELLOW_HIGHLIGHT, width: 0 },
  });
  s.addText("RESULTADO", {
    x: 7.7, y: 2.6, w: 4.7, h: 0.4,
    fontSize: 14, fontFace: "Calibri", bold: true, color: WHITE,
    charSpacing: 4, margin: 0,
  });
  s.addText("29/30", {
    x: 7.7, y: 3.1, w: 4.7, h: 1.4,
    fontSize: 96, fontFace: "Calibri", bold: true, color: WHITE, align: "center", margin: 0,
  });
  s.addText("colunas com paridade exata", {
    x: 7.7, y: 4.55, w: 4.7, h: 0.5,
    fontSize: 18, fontFace: "Calibri", color: WHITE, align: "center", margin: 0,
  });
  s.addText("A 30ª coluna diverge porque o VBA tinha um bug de encoding UTF-8 (próximo slide).", {
    x: 7.7, y: 5.3, w: 4.7, h: 0.9,
    fontSize: 12, fontFace: "Calibri", italic: true, color: WHITE, align: "center", margin: 0, valign: "top",
  });
  addFooter(s, 6);
}

// ───────── Slide 7 — BÔNUS: BUG DESCOBERTO ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "A refatoração descobriu (e corrigiu) um bug do VBA", "BÔNUS");

  // Card único centralizado com a explicação
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 1.95, w: 11.9, h: 1.8,
    fill: { color: GREY_BG }, line: { color: GREY_BORDER, width: 1 },
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 1.95, w: 0.08, h: 1.8,
    fill: { color: RED_ACCENT }, line: { color: RED_ACCENT, width: 0 },
  });
  s.addText("Encoding UTF-8 / Latin-1 misturado no parsing VBA", {
    x: 1.0, y: 2.15, w: 11.4, h: 0.55,
    fontSize: 20, fontFace: "Calibri", bold: true, color: GREEN_DARK, margin: 0,
  });
  s.addText('O VBA legado lia os XMLs em Latin-1 mesmo quando o arquivo declarava UTF-8. Caracteres como "º" e "ç" apareciam corrompidos no .xlsx — "Nº" virava "NÂº", "Operação" virava "OperaÃ§ÃƒÂ£o".', {
    x: 1.0, y: 2.75, w: 11.4, h: 0.95,
    fontSize: 14, fontFace: "Calibri", color: GREY_TXT, margin: 0, valign: "top",
  });

  // Dois cards lado-a-lado: antes vs depois
  const yCmp = 4.0;
  const cmpW = 5.85, cmpH = 2.3;

  // ANTES
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: yCmp, w: cmpW, h: cmpH,
    fill: { color: WHITE }, line: { color: GREY_BORDER, width: 1 },
  });
  s.addText("VBA LEGADO", {
    x: 1.0, y: yCmp + 0.2, w: cmpW - 0.4, h: 0.35,
    fontSize: 11, fontFace: "Calibri", bold: true, color: RED_ACCENT,
    charSpacing: 4, margin: 0,
  });
  s.addText('NÂº da NF\nOperaÃ§ÃƒÂ£o de venda\nFERTILIZANTES MARÃƒÂƒ', {
    x: 1.0, y: yCmp + 0.65, w: cmpW - 0.4, h: 1.5,
    fontSize: 14, fontFace: "Consolas", color: GREY_TXT, margin: 0, valign: "top",
  });

  // DEPOIS
  s.addShape(pres.shapes.RECTANGLE, {
    x: 7.05, y: yCmp, w: cmpW, h: cmpH,
    fill: { color: WHITE }, line: { color: GREY_BORDER, width: 1 },
  });
  s.addText("PYTHON v1.0", {
    x: 7.35, y: yCmp + 0.2, w: cmpW - 0.4, h: 0.35,
    fontSize: 11, fontFace: "Calibri", bold: true, color: GREEN_PRIMARY,
    charSpacing: 4, margin: 0,
  });
  s.addText("Nº da NF\nOperação de venda\nFERTILIZANTES MARÉ", {
    x: 7.35, y: yCmp + 0.65, w: cmpW - 0.4, h: 1.5,
    fontSize: 14, fontFace: "Consolas", bold: true, color: GREEN_DARK, margin: 0, valign: "top",
  });

  s.addText("Decisão: não replicar o bug. Python entrega o dado correto.", {
    x: 0.7, y: 6.5, w: 11.9, h: 0.4,
    fontSize: 14, fontFace: "Calibri", italic: true, color: GREEN_DARK, align: "center", margin: 0,
  });
  addFooter(s, 7);
}

// ───────── Slide 8 — LIÇÕES APRENDIDAS ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "O que tiramos para os próximos projetos", "APRENDIZADO");

  const lessons = [
    {
      n: "01",
      title: "TDD blinda refatoração",
      text: "48 testes verdes deram coragem para tomar decisões fortes: mudar safe_aliquota, expandir MONETARY_COLUMNS, hardening de segurança. Sem cobertura, isso teria sido suicídio.",
    },
    {
      n: "02",
      title: "Paridade não é ditadura",
      text: "Onde o VBA tinha bug (encoding, falta de Else, divisão por 100), Python diverge conscientemente. Documentar a decisão é mais valioso do que replicar erros.",
    },
    {
      n: "03",
      title: "Segurança vale ouro",
      text: "Skill revisar-seguranca apontou billion laughs no parser XML — vulnerabilidade real que passaria despercebida. _SAFE_PARSER corrigiu sem regressão.",
    },
    {
      n: "04",
      title: "Performance é arquitetura",
      text: "14× não veio só de Python ser \"mais rápido\". Veio de iterar dicts em vez de ws.cell(), cpu_count − 1 workers, lxml em C, evitar f-strings em hot loops.",
    },
  ];

  const startY = 1.95;
  const cardW = 5.9, cardH = 2.4, gapX = 0.4, gapY = 0.25;

  lessons.forEach((l, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.7 + col * (cardW + gapX);
    const y = startY + row * (cardH + gapY);
    s.addShape(pres.shapes.RECTANGLE, {
      x, y, w: cardW, h: cardH,
      fill: { color: WHITE }, line: { color: GREY_BORDER, width: 1 },
      shadow: { type: "outer", blur: 6, offset: 1, angle: 90, color: "000000", opacity: 0.05 },
    });
    s.addText(l.n, {
      x: x + 0.3, y: y + 0.25, w: 1.2, h: 0.7,
      fontSize: 36, fontFace: "Calibri", bold: true, color: GREEN_PRIMARY, margin: 0,
    });
    s.addText(l.title, {
      x: x + 1.5, y: y + 0.3, w: cardW - 1.7, h: 0.55,
      fontSize: 18, fontFace: "Calibri", bold: true, color: GREEN_DARK, margin: 0,
    });
    s.addText(l.text, {
      x: x + 1.5, y: y + 0.85, w: cardW - 1.7, h: cardH - 1.0,
      fontSize: 12, fontFace: "Calibri", color: GREY_TXT, margin: 0, valign: "top",
    });
  });
  addFooter(s, 8);
}

// ───────── Slide 9 — PRÓXIMOS PASSOS ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "5 tipos de documento restantes, em ordem de complexidade", "ROADMAP");

  s.addText("MVP NFE valida o pipeline (config → parser → writer → main → VBA → deploy). Botões para os 5 próximos tipos já existem no .xlsm — só precisam dos parsers correspondentes. Estimativa: 1-2 dias cada, com ~80% do código de utils/writer reusável.", {
    x: 0.7, y: 1.85, w: 11.9, h: 0.7,
    fontSize: 13, fontFace: "Calibri", italic: true, color: GREY_TXT, margin: 0, valign: "top",
  });

  const steps = [
    { n: "01", label: "CTE", desc: "Próximo natural — estrutura XML similar à NFE. ~80% de reuso direto." },
    { n: "02", label: "CTE Complementar", desc: "Subset do CTE — basicamente filtragem. ~95% de reuso." },
    { n: "03", label: "DI", desc: "Declaração de Importação (Siscomex). XML diferente — ~50% de reuso." },
    { n: "04", label: "REINF PF", desc: "R-4010 do eSocial. ~30% de reuso — namespace e estrutura bem diferentes." },
    { n: "05", label: "REINF PJ", desc: "R-4020. ~80% de reuso a partir do REINF PF." },
  ];

  const startY = 2.85;
  const rowW = 11.9, rowH = 0.8, rowGap = 0.05;

  steps.forEach((step, i) => {
    const y = startY + i * (rowH + rowGap);
    s.addShape(pres.shapes.RECTANGLE, {
      x: 0.7, y, w: rowW, h: rowH,
      fill: { color: i === 0 ? GREEN_PRIMARY : GREY_BG },
      line: { color: i === 0 ? GREEN_PRIMARY : GREY_BORDER, width: 1 },
    });
    s.addText(step.n, {
      x: 0.95, y, w: 1.0, h: rowH,
      fontSize: 24, fontFace: "Calibri", bold: true,
      color: i === 0 ? YELLOW_HIGHLIGHT : GREEN_PRIMARY,
      margin: 0, valign: "middle",
    });
    s.addText(step.label, {
      x: 2.0, y, w: 3.0, h: rowH,
      fontSize: 18, fontFace: "Calibri", bold: true,
      color: i === 0 ? WHITE : GREEN_DARK,
      margin: 0, valign: "middle",
    });
    s.addText(step.desc, {
      x: 5.0, y, w: 7.4, h: rowH,
      fontSize: 13, fontFace: "Calibri",
      color: i === 0 ? WHITE : GREY_TXT,
      margin: 0, valign: "middle",
    });
  });
  addFooter(s, 9);
}

// ───────── Slide 10 — ENCERRAMENTO ─────────
{
  const s = pres.addSlide();
  s.background = { color: GREEN_DARK };

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 13.3, h: 0.18,
    fill: { color: YELLOW_HIGHLIGHT }, line: { color: YELLOW_HIGHLIGHT, width: 0 },
  });
  s.addImage({ path: LOGO, x: 5.65, y: 1.4, w: 2.0, h: 2.0 });

  s.addText("MVP entregue.", {
    x: 0.6, y: 3.9, w: 12.1, h: 0.7,
    fontSize: 36, fontFace: "Calibri", bold: true, color: WHITE, align: "center", margin: 0,
  });
  s.addText("Pipeline validado. Próximo: CTE.", {
    x: 0.6, y: 4.6, w: 12.1, h: 0.5,
    fontSize: 22, fontFace: "Calibri", italic: true, color: YELLOW_HIGHLIGHT, align: "center", margin: 0,
  });

  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.95, y: 5.4, w: 1.4, h: 0.05,
    fill: { color: RED_ACCENT }, line: { color: RED_ACCENT, width: 0 },
  });

  s.addText("Grupo Fertipar  ·  Inteligência de Dados Fiscais  ·  Bruno Krieger  ·  2026", {
    x: 0.6, y: 6.85, w: 12.1, h: 0.4,
    fontSize: 12, fontFace: "Calibri", color: WHITE, align: "center", margin: 0,
  });
}

// ───────── Write ─────────
pres.writeFile({ fileName: path.join(__dirname, "..", "03_apresentacao.pptx") })
  .then((fn) => console.log("OK:", fn));
