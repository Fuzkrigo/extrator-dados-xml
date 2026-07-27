const pptxgen = require("pptxgenjs");
const path = require("path");

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.3" x 7.5"
pres.author = "Bruno Krieger";
pres.title = "Extrator de XMLs Fiscais";
pres.company = "Grupo Fertipar — Inteligência de Dados Fiscais";

// ───────── Paleta Fertipar ─────────
const GREEN_PRIMARY = "00713C";   // Verde principal da marca
const GREEN_DARK = "284734";       // Verde escuro do selo
const RED_ACCENT = "E30613";       // Vermelho da marca (accent forte)
const YELLOW_HIGHLIGHT = "E1E000"; // Amarelo do selo (destaques pontuais)
const WHITE = "FFFFFF";
const GREY_TXT = "878787";         // Cinza secundário
const GREY_BG = "F4F6F4";          // Cinza muito claro (fundos de cards)
const GREY_BORDER = "D6DBD8";      // Cinza para bordas sutis

const LOGO = path.join(__dirname, "logo.png");

// ───────── Slide 1 — CAPA ─────────
{
  const s = pres.addSlide();
  s.background = { color: WHITE };

  // Banda lateral grossa verde
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.6, h: 7.5,
    fill: { color: GREEN_PRIMARY }, line: { color: GREEN_PRIMARY, width: 0 },
  });

  // Logo no canto superior direito
  s.addImage({ path: LOGO, x: 10.7, y: 0.5, w: 2.0, h: 2.0 });

  // Kicker "GRUPO FERTIPAR"
  s.addText("GRUPO FERTIPAR  ·  INTELIGÊNCIA DE DADOS FISCAIS", {
    x: 1.1, y: 2.3, w: 9.5, h: 0.4,
    fontSize: 13, fontFace: "Calibri", bold: true, color: GREEN_PRIMARY,
    charSpacing: 6, margin: 0,
  });

  // Título
  s.addText("EXTRATOR DE XMLs FISCAIS", {
    x: 1.1, y: 2.85, w: 11.0, h: 1.0,
    fontSize: 50, fontFace: "Calibri", bold: true, color: GREEN_DARK,
    charSpacing: 2, margin: 0,
  });

  // Subtítulo
  s.addText("Refatoração VBA → Python para processamento em escala", {
    x: 1.1, y: 3.95, w: 11.0, h: 0.6,
    fontSize: 22, fontFace: "Calibri", color: GREY_TXT, italic: true, margin: 0,
  });

  // Linha decorativa vermelha (cor de marca)
  s.addShape(pres.shapes.RECTANGLE, {
    x: 1.1, y: 4.85, w: 1.4, h: 0.06,
    fill: { color: RED_ACCENT }, line: { color: RED_ACCENT, width: 0 },
  });

  // Footer
  s.addText("Bruno Krieger  ·  Maio de 2026", {
    x: 1.1, y: 6.85, w: 11.0, h: 0.4,
    fontSize: 13, fontFace: "Calibri", color: GREY_TXT, margin: 0,
  });
}

// ───────── Helpers de slides de conteúdo ─────────
function addContentHeader(slide, title, kicker) {
  slide.background = { color: WHITE };

  // Banda lateral fina verde
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.18, h: 7.5,
    fill: { color: GREEN_PRIMARY }, line: { color: GREEN_PRIMARY, width: 0 },
  });

  // Kicker (rótulo da seção em vermelho — accent da marca)
  if (kicker) {
    slide.addText(kicker, {
      x: 0.6, y: 0.4, w: 12.4, h: 0.35,
      fontSize: 12, fontFace: "Calibri", bold: true, color: RED_ACCENT,
      charSpacing: 6, margin: 0,
    });
  }

  // Título em verde escuro
  slide.addText(title, {
    x: 0.6, y: 0.75, w: 12.4, h: 0.8,
    fontSize: 36, fontFace: "Calibri", bold: true, color: GREEN_DARK, margin: 0,
  });
}

function addFooter(slide, pageNumber) {
  slide.addText("Extrator de XMLs Fiscais  ·  Documento 3 — Apresentação", {
    x: 0.6, y: 7.05, w: 9, h: 0.3,
    fontSize: 9, fontFace: "Calibri", color: GREY_TXT, margin: 0,
  });
  slide.addText(String(pageNumber), {
    x: 12.4, y: 7.05, w: 0.4, h: 0.3,
    fontSize: 9, fontFace: "Calibri", color: GREY_TXT, align: "right", margin: 0,
  });
}

// ───────── Slide 2 — O PROBLEMA ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "Quatro problemas críticos no fluxo atual", "O PROBLEMA");

  const cards = [
    { title: "Lentidão", text: "Processamento single-threaded em VBA com escrita célula a célula. Lotes de 10.000+ XMLs consomem horas." },
    { title: "Confiabilidade", text: "XMLs malformados travam toda a execução. Sem registro do que falhou ou por quê — retrabalho manual." },
    { title: "Manutenibilidade", text: "~600 linhas de if/elseif para mapear códigos CST. Adicionar novos campos é caro e arriscado." },
    { title: "Bloqueio operacional", text: "Excel inteiramente travado durante o processamento. Usuário não consegue trabalhar em paralelo." },
  ];

  const startY = 1.85;
  const cardW = 5.9, cardH = 2.3, gapX = 0.4, gapY = 0.3;

  cards.forEach((c, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.7 + col * (cardW + gapX);
    const y = startY + row * (cardH + gapY);

    // Card
    s.addShape(pres.shapes.RECTANGLE, {
      x, y, w: cardW, h: cardH,
      fill: { color: GREY_BG },
      line: { color: GREY_BORDER, width: 1 },
      shadow: { type: "outer", blur: 8, offset: 2, angle: 90, color: "000000", opacity: 0.06 },
    });

    // Barra de acento esquerda em vermelho
    s.addShape(pres.shapes.RECTANGLE, {
      x, y, w: 0.08, h: cardH,
      fill: { color: RED_ACCENT }, line: { color: RED_ACCENT, width: 0 },
    });

    // Título do card em verde escuro
    s.addText(c.title, {
      x: x + 0.3, y: y + 0.3, w: cardW - 0.5, h: 0.5,
      fontSize: 22, fontFace: "Calibri", bold: true, color: GREEN_DARK, margin: 0,
    });

    // Texto do card
    s.addText(c.text, {
      x: x + 0.3, y: y + 0.95, w: cardW - 0.5, h: cardH - 1.1,
      fontSize: 14, fontFace: "Calibri", color: GREY_TXT, margin: 0, valign: "top",
    });
  });

  addFooter(s, 2);
}

// ───────── Slide 3 — IMPACTO ATUAL ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "Volume e criticidade do uso atual", "IMPACTO");

  const stats = [
    { big: "10.000+", label: "XMLs processados\npor execução" },
    { big: "2-5", label: "usuários simultâneos\nno time" },
    { big: "Fiscal", label: "destino oficial:\nSPED, EFD, REINF" },
  ];

  const startY = 2.4;
  const cardW = 3.9, cardH = 3.2, gapX = 0.4;

  stats.forEach((stat, i) => {
    const x = 0.7 + i * (cardW + gapX);

    s.addShape(pres.shapes.RECTANGLE, {
      x, y: startY, w: cardW, h: cardH,
      fill: { color: GREEN_PRIMARY },
      line: { color: GREEN_PRIMARY, width: 0 },
    });

    // Linha decorativa amarela (destaque do selo)
    s.addShape(pres.shapes.RECTANGLE, {
      x: x + 0.4, y: startY + 0.5, w: 0.8, h: 0.05,
      fill: { color: YELLOW_HIGHLIGHT }, line: { color: YELLOW_HIGHLIGHT, width: 0 },
    });

    s.addText(stat.big, {
      x, y: startY + 0.8, w: cardW, h: 1.4,
      fontSize: 56, fontFace: "Calibri", bold: true, color: WHITE, align: "center", margin: 0,
    });

    s.addText(stat.label, {
      x: x + 0.3, y: startY + 2.3, w: cardW - 0.6, h: 0.7,
      fontSize: 14, fontFace: "Calibri", color: WHITE, align: "center", margin: 0,
    });
  });

  s.addText("Erros silenciosos podem gerar multas e exposição em auditorias.", {
    x: 0.7, y: 6.1, w: 11.9, h: 0.5,
    fontSize: 16, fontFace: "Calibri", italic: true, color: GREY_TXT, align: "center", margin: 0,
  });

  addFooter(s, 3);
}

// ───────── Slide 4 — A SOLUÇÃO ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "Excel como front-end, Python como motor", "A SOLUÇÃO");

  const boxes = [
    { title: "Excel (.xlsm)", sub: "Front-end VBA", detail: "Botões e fluxo de UI familiar ao time. Chama o motor via CLI.", color: GREEN_PRIMARY },
    { title: "Python (.exe)", sub: "Motor de processamento", detail: "lxml para parsing rápido + multiprocessing para paralelismo nativo.", color: RED_ACCENT },
    { title: "Relatório (.xlsx)", sub: "Produto final", detail: "Arquivo formatado, independente, salvo em Downloads do usuário.", color: GREEN_PRIMARY },
  ];

  const startY = 2.0;
  const boxW = 3.7, boxH = 3.0, gapX = 0.3;
  const totalW = boxW * 3 + gapX * 2;
  const startX = (13.3 - totalW) / 2;

  boxes.forEach((b, i) => {
    const x = startX + i * (boxW + gapX);

    s.addShape(pres.shapes.RECTANGLE, {
      x, y: startY, w: boxW, h: boxH,
      fill: { color: WHITE },
      line: { color: b.color, width: 2 },
      shadow: { type: "outer", blur: 8, offset: 2, angle: 90, color: "000000", opacity: 0.08 },
    });

    // Faixa superior colorida
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: startY, w: boxW, h: 0.7,
      fill: { color: b.color }, line: { color: b.color, width: 0 },
    });

    s.addText(b.title, {
      x: x + 0.2, y: startY + 0.1, w: boxW - 0.4, h: 0.5,
      fontSize: 18, fontFace: "Calibri", bold: true, color: WHITE, margin: 0,
    });

    s.addText(b.sub, {
      x: x + 0.3, y: startY + 0.95, w: boxW - 0.6, h: 0.4,
      fontSize: 14, fontFace: "Calibri", bold: true, color: b.color, margin: 0,
    });

    s.addText(b.detail, {
      x: x + 0.3, y: startY + 1.45, w: boxW - 0.6, h: boxH - 1.6,
      fontSize: 13, fontFace: "Calibri", color: GREY_TXT, margin: 0, valign: "top",
    });

    // Setas entre caixas
    if (i < boxes.length - 1) {
      s.addShape(pres.shapes.RIGHT_TRIANGLE, {
        x: x + boxW + 0.04, y: startY + boxH / 2 - 0.12, w: 0.22, h: 0.24,
        fill: { color: RED_ACCENT }, line: { color: RED_ACCENT, width: 0 }, rotate: 90,
      });
    }
  });

  s.addText("Comunicação via linha de comando (argparse + JSON). Sem xlwings, sem COM, sem rede.", {
    x: 0.7, y: 5.5, w: 11.9, h: 0.5,
    fontSize: 14, fontFace: "Calibri", italic: true, color: GREY_TXT, align: "center", margin: 0,
  });

  addFooter(s, 4);
}

// ───────── Slide 5 — ANTES vs DEPOIS ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "Comparação direta: estado atual e estado alvo", "ANTES vs DEPOIS");

  const tableData = [
    [
      { text: "INDICADOR", options: { bold: true, color: WHITE, fill: { color: GREEN_PRIMARY }, fontSize: 13, align: "left" } },
      { text: "ESTADO ATUAL (VBA)", options: { bold: true, color: WHITE, fill: { color: GREEN_PRIMARY }, fontSize: 13, align: "left" } },
      { text: "ESTADO ALVO (PYTHON)", options: { bold: true, color: WHITE, fill: { color: GREEN_PRIMARY }, fontSize: 13, align: "left" } },
    ],
    ["Tempo (10.000 NFEs)", "horas", "minutos"],
    ["Excel disponível durante execução", "Não — totalmente travado", "Sim — processo separado"],
    ["XMLs problemáticos", "Travam toda a execução", "Pulados, registrados em log"],
    ["Visibilidade de falhas", "Inexistente", "Relatório de erros + log auditável"],
    ["Custo de adicionar campo XML", "Alto (editar 13 módulos)", "Baixo (dict lookup + 1 coluna)"],
    ["Suporte a IBS/CBS (reforma)", "Frágil", "Nativo via XPath flexível"],
  ];

  s.addTable(tableData, {
    x: 0.7, y: 1.85, w: 11.9, h: 4.5,
    colW: [3.7, 4.1, 4.1],
    rowH: 0.55,
    fontSize: 13,
    fontFace: "Calibri",
    color: GREEN_DARK,
    border: { type: "solid", pt: 0.5, color: GREY_BORDER },
    valign: "middle",
    align: "left",
  });

  addFooter(s, 5);
}

// ───────── Slide 6 — POR QUE ESTA STACK ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "Quatro razões para VBA + Python + PyInstaller", "JUSTIFICATIVA");

  const reasons = [
    { num: "01", title: "Compatível com restrições corporativas", text: "Sem Git, sem nuvem, sem instalação por usuário. Distribuição via S:\\." },
    { num: "02", title: "Excel familiar ao time", text: "Front-end VBA mantém UX conhecida. Sem treinamento, sem curva de adoção." },
    { num: "03", title: "Performance comprovada", text: "lxml em C + multiprocessing supera VBA por ordem de magnitude." },
    { num: "04", title: "Manutenção sustentável", text: "Estrutura modular, type hints, testes como contrato. Próximos parsers reaproveitam infraestrutura." },
  ];

  const startY = 1.85;
  const rowH = 1.05, rowGap = 0.18;

  reasons.forEach((r, i) => {
    const y = startY + i * (rowH + rowGap);

    // Caixa de número em verde escuro
    s.addShape(pres.shapes.RECTANGLE, {
      x: 0.7, y, w: 1.2, h: rowH,
      fill: { color: GREEN_DARK }, line: { color: GREEN_DARK, width: 0 },
    });
    // Número em amarelo (destaque do selo)
    s.addText(r.num, {
      x: 0.7, y, w: 1.2, h: rowH,
      fontSize: 32, fontFace: "Calibri", bold: true, color: YELLOW_HIGHLIGHT,
      align: "center", valign: "middle", margin: 0,
    });

    // Caixa de conteúdo
    s.addShape(pres.shapes.RECTANGLE, {
      x: 1.95, y, w: 10.65, h: rowH,
      fill: { color: GREY_BG }, line: { color: GREY_BORDER, width: 1 },
    });

    s.addText(r.title, {
      x: 2.15, y: y + 0.12, w: 10.3, h: 0.4,
      fontSize: 17, fontFace: "Calibri", bold: true, color: GREEN_DARK, margin: 0,
    });
    s.addText(r.text, {
      x: 2.15, y: y + 0.55, w: 10.3, h: 0.5,
      fontSize: 13, fontFace: "Calibri", color: GREY_TXT, margin: 0,
    });
  });

  addFooter(s, 6);
}

// ───────── Slide 7 — ROADMAP ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "Fluxo de 9 fases até produção, 6 documentos no total", "ROADMAP");

  s.addText("Seguimos rigorosamente o protocolo das 9 fases (skill iniciar-projeto). MVP em NFE valida o pipeline; demais documentos em ordem de complexidade crescente.", {
    x: 0.7, y: 1.85, w: 11.9, h: 0.6,
    fontSize: 13, fontFace: "Calibri", color: GREY_TXT, italic: true, margin: 0,
  });

  // Coluna esquerda: 9 fases
  s.addText("9 FASES", {
    x: 0.7, y: 2.6, w: 5.5, h: 0.3,
    fontSize: 12, fontFace: "Calibri", bold: true, color: RED_ACCENT, charSpacing: 4, margin: 0,
  });

  const fases = [
    "1. Briefing e diagnóstico",
    "2. Documento 1 — Resumo Executivo",
    "3. Documento 2 — Documentação Técnica",
    "4. Documento 3 — Apresentação",
    "5. Plan Mode — refinamento da arquitetura",
    "6. TDD — fixtures e testes antes do código",
    "7. Implementação em entregas pequenas",
    "8. Refatoração contínua",
    "9. Revisão de segurança",
  ];

  s.addText(fases.map((f, i) => ({
    text: f,
    options: { breakLine: i < fases.length - 1, color: i < 4 ? GREEN_PRIMARY : GREY_TXT, bold: i < 4 },
  })), {
    x: 0.7, y: 2.95, w: 5.5, h: 3.7,
    fontSize: 14, fontFace: "Calibri", margin: 0,
    paraSpaceAfter: 4,
  });

  // Coluna direita: 6 documentos
  s.addText("6 DOCUMENTOS — ORDEM DE MIGRAÇÃO", {
    x: 6.5, y: 2.6, w: 6.1, h: 0.3,
    fontSize: 12, fontFace: "Calibri", bold: true, color: RED_ACCENT, charSpacing: 4, margin: 0,
  });

  const docs = [
    { num: "MVP", name: "NFE", note: "Maior volume e complexidade" },
    { num: "→ 1", name: "REINF PJ (R-4020)", note: "Namespace dinâmico" },
    { num: "→ 2", name: "REINF PF (R-4010)", note: "135 campos, valida escala" },
    { num: "→ 3", name: "CTE", note: "32 colunas, sem encoding issues" },
    { num: "→ 4", name: "CTE Complementar", note: "Cross-reference com CTE" },
    { num: "→ 5", name: "DI", note: "Encoding detection, mais delicado" },
  ];

  docs.forEach((d, i) => {
    const y = 2.95 + i * 0.55;
    const isMvp = i === 0;

    s.addShape(pres.shapes.RECTANGLE, {
      x: 6.5, y, w: 1.2, h: 0.45,
      fill: { color: isMvp ? RED_ACCENT : GREEN_PRIMARY },
      line: { color: isMvp ? RED_ACCENT : GREEN_PRIMARY, width: 0 },
    });
    s.addText(d.num, {
      x: 6.5, y, w: 1.2, h: 0.45,
      fontSize: 13, fontFace: "Calibri", bold: true, color: WHITE,
      align: "center", valign: "middle", margin: 0,
    });

    s.addText(d.name, {
      x: 7.85, y, w: 4.7, h: 0.22,
      fontSize: 14, fontFace: "Calibri", bold: true, color: GREEN_DARK, margin: 0,
    });
    s.addText(d.note, {
      x: 7.85, y: y + 0.22, w: 4.7, h: 0.22,
      fontSize: 11, fontFace: "Calibri", color: GREY_TXT, italic: true, margin: 0,
    });
  });

  addFooter(s, 7);
}

// ───────── Slide 8 — CRONOGRAMA ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "Estimativas de esforço, sem prazo rígido", "CRONOGRAMA");

  const callouts = [
    { hours: "22-32h", label: "MVP NFE\n(Documentação até produção)" },
    { hours: "50-70h", label: "Projeto completo\n(6 documentos migrados)" },
  ];

  callouts.forEach((c, i) => {
    const x = 0.7 + i * 6.3;
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: 1.95, w: 5.9, h: 2.0,
      fill: { color: GREEN_PRIMARY }, line: { color: GREEN_PRIMARY, width: 0 },
    });

    s.addText(c.hours, {
      x, y: 2.1, w: 5.9, h: 1.0,
      fontSize: 56, fontFace: "Calibri", bold: true, color: WHITE,
      align: "center", margin: 0,
    });
    s.addText(c.label, {
      x: x + 0.3, y: 3.1, w: 5.3, h: 0.7,
      fontSize: 14, fontFace: "Calibri", color: WHITE,
      align: "center", margin: 0,
    });
  });

  s.addText("BREAKDOWN POR ETAPA — MVP NFE", {
    x: 0.7, y: 4.3, w: 11.9, h: 0.3,
    fontSize: 12, fontFace: "Calibri", bold: true, color: RED_ACCENT, charSpacing: 4, margin: 0,
  });

  const breakdown = [
    [{ text: "Etapa", options: { bold: true, color: WHITE, fill: { color: GREEN_PRIMARY }, fontSize: 12 } },
     { text: "Esforço", options: { bold: true, color: WHITE, fill: { color: GREEN_PRIMARY }, fontSize: 12, align: "right" } }],
    ["Documentos formais (Fases 2-4)", { text: "3-4 h", options: { align: "right" } }],
    ["Plan Mode (Fase 5)", { text: "1-2 h", options: { align: "right" } }],
    ["TDD — fixtures + testes (Fase 6)", { text: "4-6 h", options: { align: "right" } }],
    ["Implementação Python (Fase 7)", { text: "6-8 h", options: { align: "right" } }],
    ["Validação + benchmarks", { text: "2-3 h", options: { align: "right" } }],
    ["Build + VBA front-end + deploy", { text: "5-7 h", options: { align: "right" } }],
    ["Revisão de segurança (Fase 9)", { text: "1-2 h", options: { align: "right" } }],
  ];

  s.addTable(breakdown, {
    x: 0.7, y: 4.65, w: 11.9, h: 2.1,
    colW: [9.9, 2.0],
    rowH: 0.26,
    fontSize: 12,
    fontFace: "Calibri",
    color: GREEN_DARK,
    border: { type: "solid", pt: 0.5, color: GREY_BORDER },
    valign: "middle",
  });

  addFooter(s, 8);
}

// ───────── Slide 9 — CRITÉRIOS DE SUCESSO ─────────
{
  const s = pres.addSlide();
  addContentHeader(s, "Três eixos equilibrados. Não basta um — todos precisam estar atendidos.", "SUCESSO");

  const eixos = [
    { title: "Performance", criterio: "10.000 NFEs em tempo significativamente menor que o VBA atual", icon: "▲" },
    { title: "Paridade", criterio: "Output Python contém os mesmos dados que o VBA em amostra de validação", icon: "=" },
    { title: "Confiabilidade", criterio: "XMLs problemáticos isolados e registrados. Zero falhas silenciosas.", icon: "✓" },
  ];

  const startY = 2.2;
  const cardW = 3.9, cardH = 4.0, gapX = 0.4;

  eixos.forEach((e, i) => {
    const x = 0.7 + i * (cardW + gapX);

    s.addShape(pres.shapes.RECTANGLE, {
      x, y: startY, w: cardW, h: cardH,
      fill: { color: WHITE },
      line: { color: GREEN_PRIMARY, width: 2 },
      shadow: { type: "outer", blur: 8, offset: 2, angle: 90, color: "000000", opacity: 0.08 },
    });

    // Círculo verde com ícone amarelo
    s.addShape(pres.shapes.OVAL, {
      x: x + cardW / 2 - 0.5, y: startY + 0.5, w: 1.0, h: 1.0,
      fill: { color: GREEN_PRIMARY }, line: { color: GREEN_PRIMARY, width: 0 },
    });
    s.addText(e.icon, {
      x: x + cardW / 2 - 0.5, y: startY + 0.5, w: 1.0, h: 1.0,
      fontSize: 32, fontFace: "Calibri", bold: true, color: YELLOW_HIGHLIGHT,
      align: "center", valign: "middle", margin: 0,
    });

    s.addText(e.title, {
      x: x + 0.2, y: startY + 1.7, w: cardW - 0.4, h: 0.5,
      fontSize: 22, fontFace: "Calibri", bold: true, color: GREEN_DARK,
      align: "center", margin: 0,
    });

    // Linha divisória vermelha
    s.addShape(pres.shapes.RECTANGLE, {
      x: x + cardW / 2 - 0.4, y: startY + 2.25, w: 0.8, h: 0.04,
      fill: { color: RED_ACCENT }, line: { color: RED_ACCENT, width: 0 },
    });

    s.addText(e.criterio, {
      x: x + 0.3, y: startY + 2.5, w: cardW - 0.6, h: 1.4,
      fontSize: 13, fontFace: "Calibri", color: GREY_TXT,
      align: "center", valign: "top", margin: 0,
    });
  });

  s.addText("Cobertura de testes: ≥ 70% geral, ≥ 90% nos parsers.", {
    x: 0.7, y: 6.4, w: 11.9, h: 0.4,
    fontSize: 14, fontFace: "Calibri", italic: true, color: GREY_TXT,
    align: "center", margin: 0,
  });

  addFooter(s, 9);
}

// ───────── Slide 10 — PRÓXIMOS PASSOS ─────────
{
  const s = pres.addSlide();
  s.background = { color: GREEN_PRIMARY };

  // Banda lateral vermelha (accent forte de marca)
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.4, h: 7.5,
    fill: { color: RED_ACCENT }, line: { color: RED_ACCENT, width: 0 },
  });

  // Logo no canto superior direito (em moldura branca para contraste)
  s.addShape(pres.shapes.RECTANGLE, {
    x: 11.0, y: 0.5, w: 1.8, h: 1.8,
    fill: { color: WHITE }, line: { color: WHITE, width: 0 },
  });
  s.addImage({ path: LOGO, x: 11.05, y: 0.55, w: 1.7, h: 1.7 });

  // Kicker
  s.addText("PRÓXIMOS PASSOS", {
    x: 1, y: 1.5, w: 9.5, h: 0.4,
    fontSize: 14, fontFace: "Calibri", bold: true, color: YELLOW_HIGHLIGHT,
    charSpacing: 6, margin: 0,
  });

  // Título grande
  s.addText("Documentação concluída.\nEntrar em Plan Mode.", {
    x: 1, y: 2.0, w: 11.3, h: 1.8,
    fontSize: 44, fontFace: "Calibri", bold: true, color: WHITE, margin: 0,
  });

  // Linha divisória amarela
  s.addShape(pres.shapes.RECTANGLE, {
    x: 1, y: 4.0, w: 1.4, h: 0.06,
    fill: { color: YELLOW_HIGHLIGHT }, line: { color: YELLOW_HIGHLIGHT, width: 0 },
  });

  // Steps numerados
  const steps = [
    { n: "1", title: "Plan Mode (Fase 5)", text: "Refinar arquitetura, decidir UX final no Excel." },
    { n: "2", title: "TDD (Fase 6)", text: "Fixtures sintéticos + testes antes do código." },
    { n: "3", title: "Implementação (Fase 7)", text: "config → utils → parser → writer → main → VBA → deploy." },
  ];

  steps.forEach((step, i) => {
    const y = 4.4 + i * 0.7;

    s.addText(step.n, {
      x: 1, y, w: 0.5, h: 0.5,
      fontSize: 22, fontFace: "Calibri", bold: true, color: YELLOW_HIGHLIGHT, margin: 0,
    });
    s.addText(step.title, {
      x: 1.5, y, w: 6.0, h: 0.3,
      fontSize: 16, fontFace: "Calibri", bold: true, color: WHITE, margin: 0,
    });
    s.addText(step.text, {
      x: 1.5, y: y + 0.3, w: 9.5, h: 0.3,
      fontSize: 13, fontFace: "Calibri", color: WHITE, margin: 0,
    });
  });

  // Footer
  s.addText("Grupo Fertipar  ·  Inteligência de Dados Fiscais  ·  Bruno Krieger  ·  2026", {
    x: 1, y: 6.9, w: 11.3, h: 0.3,
    fontSize: 11, fontFace: "Calibri", color: WHITE, margin: 0,
  });
}

pres.writeFile({ fileName: "../03_apresentacao.pptx" }).then(name => {
  console.log("Gerado:", name);
});
