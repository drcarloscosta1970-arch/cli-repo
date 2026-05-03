/**
 * generate-presentation.mjs
 * Gera apresentação PowerPoint de inteligência competitiva para clínicas médicas.
 *
 * Uso:
 *   node scripts/generate-presentation.mjs
 *
 * Configuração: edite config.json (baseado em config.example.json)
 */

import PptxGenJS from "pptxgenjs";
import { readFileSync } from "fs";
import path from "path";
import os from "os";

// ── Carrega configuração ─────────────────────────────────────────────────────
const cfg = JSON.parse(readFileSync("./config.json", "utf8"));
const { clinic, competitors, prices, swot, actionPlan, report } = cfg;

const pptx = new PptxGenJS();
pptx.layout  = "LAYOUT_WIDE";
pptx.author  = clinic.name;
pptx.title   = `Inteligência Competitiva — ${clinic.name}`;

// ── Paleta ───────────────────────────────────────────────────────────────────
const C = {
  verde:        "1A7A4A",
  verde2:       "27AE60",
  verdeClaro:   "D5F5E3",
  azul:         "154360",
  azul2:        "2E86C1",
  azulClaro:    "D6EAF8",
  cinza:        "2C3E50",
  cinza2:       "717D7E",
  cinzaClaro:   "F2F3F4",
  amarelo:      "F39C12",
  amareloClaro: "FEF9E7",
  laranja:      "E67E22",
  laranjaClaro: "FDEBD0",
  vermelho:     "C0392B",
  vermelhoClaro:"FADBD8",
  branco:       "FFFFFF",
  escuro:       "0D1B2A",
};

// ── Helpers ──────────────────────────────────────────────────────────────────

/**
 * Caixa colorida com texto — elemento único (sem TextBox sobreposto a Shape).
 * Ver: docs/pptx-layout-guide.md
 */
function box(slide, texto, x, y, w, h, bgCor, txtCor, opts = {}) {
  slide.addText(texto, {
    x, y, w, h,
    fill: { color: bgCor },
    color: txtCor,
    fontFace: "Calibri",
    fontSize: opts.size || 11,
    bold: opts.bold || false,
    italic: opts.italic || false,
    align: opts.align || "left",
    valign: "middle",
    margin: opts.margin !== undefined ? opts.margin : 8,
  });
}

/** Texto puro sem fundo */
function txt(slide, texto, x, y, w, h, cor, opts = {}) {
  slide.addText(texto, {
    x, y, w, h,
    color: cor,
    fontFace: "Calibri",
    fontSize: opts.size || 11,
    bold: opts.bold || false,
    italic: opts.italic || false,
    align: opts.align || "left",
    valign: "middle",
  });
}

/** Shape retangular puro (sem texto) */
function rect(slide, x, y, w, h, cor) {
  slide.addShape("rect", { x, y, w, h, fill: { color: cor }, line: { color: cor } });
}

/** Header padrão */
function header(slide, titulo, subtitulo) {
  box(slide, titulo, 0, 0, 13.33, 0.9, C.azul, C.branco, { size: 24, bold: true, align: "left", margin: 18 });
  rect(slide, 0, 0.9, 13.33, 0.05, C.verde2);
  if (subtitulo) txt(slide, subtitulo, 0.4, 0.95, 12.5, 0.38, C.cinza2, { size: 11, italic: true });
}

/** Rodapé padrão */
function rodape(slide, n, total) {
  box(slide, `${clinic.name}  |  Inteligência Competitiva  |  ${report.date}   •   ${n} / ${total}`,
    0, 7.2, 13.33, 0.3, "1A1A2E", "888888", { size: 9, align: "center" });
}

const totalSlides = 12;

// ── SLIDE 1 — CAPA ───────────────────────────────────────────────────────────
{
  const s = pptx.addSlide();
  s.background = { color: C.escuro };
  rect(s, 0, 0, 0.45, 7.5, C.verde);
  rect(s, 12.88, 0, 0.45, 7.5, C.verde2);

  txt(s, clinic.name.toUpperCase(), 1.1, 1.4, 11, 1.2, C.branco, { size: 52, bold: true });
  txt(s, `${clinic.tagline}  —  ${clinic.city}, ${clinic.state}`, 1.1, 2.75, 11, 0.5, "80CBC4", { size: 17 });
  rect(s, 1.1, 3.4, 7.0, 0.05, C.verde2);
  txt(s, "RELATÓRIO DE INTELIGÊNCIA COMPETITIVA", 1.1, 3.6, 11, 0.6, C.verde2, { size: 21, bold: true });
  txt(s, `${report.region}   |   Concorrentes  •  Satisfação  •  Preços`, 1.1, 4.3, 11, 0.45, "B2BABB", { size: 14 });
  txt(s, report.date, 1.1, 5.8, 4, 0.4, C.cinza2, { size: 13, italic: true });
}

// ── SLIDE 2 — SUMÁRIO ────────────────────────────────────────────────────────
{
  const s = pptx.addSlide();
  s.background = { color: "F8F9FA" };
  header(s, "SUMÁRIO EXECUTIVO", "Visão geral da análise competitiva");
  rodape(s, 2, totalSlides);

  const itens = [
    { n: "01", label: "Mapeamento",    desc: `${competitors.length} concorrentes mapeados`,  cor: C.azul2,    bg: C.azulClaro },
    { n: "02", label: "Satisfação",    desc: "Reputação e reclamações públicas",              cor: C.verde,    bg: C.verdeClaro },
    { n: "03", label: "Preços",        desc: "Particular vs. cartão de desconto",             cor: C.laranja,  bg: C.laranjaClaro },
    { n: "04", label: "Estratégia",    desc: "Análise SWOT completa",                         cor: C.verde2,   bg: C.verdeClaro },
    { n: "05", label: "Posicionamento",desc: "Diagnóstico digital da clínica",                cor: C.vermelho, bg: C.vermelhoClaro },
  ];

  itens.forEach((item, i) => {
    const x = 0.55 + i * 2.44;
    box(s, item.n,    x, 1.45, 2.2, 0.85, item.cor, C.branco,  { size: 30, bold: true, align: "center" });
    box(s, item.label,x, 2.32, 2.2, 0.5,  item.bg,  item.cor,  { size: 13, bold: true, align: "center" });
    box(s, item.desc, x, 2.84, 2.2, 2.8,  item.bg,  C.cinza,   { size: 10, align: "center" });
  });
}

// ── SLIDES 3–5 — CONCORRENTES (2 por slide) ──────────────────────────────────
// Gera automaticamente com base em config.json
competitors.forEach((comp, i) => {
  const s = pptx.addSlide();
  s.background = { color: "FAFAFA" };
  header(s, comp.name.toUpperCase() + " — " + comp.city, `Tipo: ${comp.type}  |  ${comp.distance}`);
  rodape(s, 3 + i, totalSlides);

  box(s, "✅  PONTOS FORTES", 0.4, 1.4, 5.9, 0.52, C.verde, C.branco, { size: 13, bold: true, align: "center" });
  comp.strengths.forEach((f, j) => {
    box(s, "• " + f, 0.4, 1.94 + j * 0.72, 5.9, 0.68, j % 2 === 0 ? "F0FFF4" : C.branco, C.cinza, { size: 11 });
  });

  box(s, "⚠️  PONTOS FRACOS", 7.0, 1.4, 5.9, 0.52, C.vermelho, C.branco, { size: 13, bold: true, align: "center" });
  comp.weaknesses.forEach((f, j) => {
    box(s, "• " + f, 7.0, 1.94 + j * 0.72, 5.9, 0.68, j % 2 === 0 ? "FEF0F0" : C.branco, C.cinza, { size: 11 });
  });

  box(s, `Satisfação estimada: ${comp.satisfaction}/10  —  ${comp.satisfactionNote}`,
    0.4, 6.2, 12.5, 0.68, comp.satisfaction >= 7 ? C.verdeClaro : (comp.satisfaction >= 5 ? C.laranjaClaro : C.vermelhoClaro),
    comp.satisfaction >= 7 ? C.verde : (comp.satisfaction >= 5 ? C.laranja : C.vermelho),
    { size: 12, bold: true });
});

// ── SLIDE — SATISFAÇÃO COMPARATIVA ──────────────────────────────────────────
{
  const s = pptx.addSlide();
  s.background = { color: "F8F9FA" };
  header(s, "SATISFAÇÃO COMPARATIVA — Escala 0 a 10", "Baseado em: Reclame Aqui, Doctoralia, notícias e auditorias públicas");
  rodape(s, competitors.length + 3, totalSlides);

  const dados = [
    { nome: clinic.name, nota: cfg.clinic.satisfactionScore || 8, cor: C.verde, destaque: true, status: cfg.clinic.satisfactionStatus || "Sua clínica" },
    ...competitors.map(c => ({ nome: c.name, nota: c.satisfaction, cor: `#${c.color}`.replace("##","#").replace("#",""), destaque: false, status: c.satisfactionNote })),
  ].sort((a, b) => b.nota - a.nota);

  const barStart = 3.2, barMaxW = 7.8, rowH = 0.75, startY = 1.42;

  dados.forEach((d, i) => {
    const y = startY + i * rowH;
    const bg = d.destaque ? C.verdeClaro : (i % 2 === 0 ? C.branco : C.cinzaClaro);
    box(s, d.nome, 0.4, y, 2.7, rowH - 0.06, bg, d.destaque ? C.verde : C.cinza, { size: 12, bold: d.destaque });
    rect(s, barStart, y + 0.14, barMaxW, rowH - 0.32, "E0E0E0");
    const filled = barMaxW * (d.nota / 10);
    rect(s, barStart, y + 0.14, filled, rowH - 0.32, d.cor);
    const notaX = filled > 1.2 ? barStart + filled - 1.1 : barStart + filled + 0.1;
    txt(s, d.nota + "/10", notaX, y + 0.15, 1.0, rowH - 0.34, filled > 1.2 ? C.branco : d.cor, { size: 13, bold: true, align: "center" });
    box(s, d.status, barStart + barMaxW + 0.15, y, 2.0, rowH - 0.06, bg, d.cor, { size: 10 });
  });
}

// ── SLIDE — PREÇOS ───────────────────────────────────────────────────────────
{
  const s = pptx.addSlide();
  s.background = { color: "F0F4F8" };
  header(s, "COMPARATIVO DE PREÇOS", "Fonte: Central de Consultas + benchmarks regionais");
  rodape(s, competitors.length + 4, totalSlides);

  rect(s, 0.4, 1.45, 0.28, 0.22, C.cinza2);
  txt(s, "Particular", 0.75, 1.42, 2.5, 0.28, C.cinza2, { size: 10 });
  rect(s, 3.5, 1.45, 0.28, 0.22, C.verde2);
  txt(s, "Com cartão de desconto", 3.85, 1.42, 2.5, 0.28, C.verde2, { size: 10, bold: true });

  const maxV = Math.max(...prices.specialties.map(e => e.private)) + 10;
  const bMax = 4.2, bX = 3.1, rowH = 0.74, startY = 1.8;

  prices.specialties.forEach((e, i) => {
    const y = startY + i * rowH;
    const bg = i % 2 === 0 ? C.branco : C.cinzaClaro;
    box(s, e.name, 0.4, y, 2.6, rowH - 0.04, bg, C.cinza, { size: 11 });
    const w1 = (e.private / maxV) * bMax;
    rect(s, bX, y + 0.08, bMax, 0.27, "D5D8DC");
    rect(s, bX, y + 0.08, w1, 0.27, "AEB6BF");
    txt(s, "R$ " + e.private, bX + w1 + 0.07, y + 0.06, 0.9, 0.3, C.cinza2, { size: 10 });
    const w2 = (e.discount / maxV) * bMax;
    rect(s, bX, y + 0.41, bMax, 0.27, "D5F5E3");
    rect(s, bX, y + 0.41, w2, 0.27, C.verde2);
    txt(s, "R$ " + e.discount, bX + w2 + 0.07, y + 0.39, 0.9, 0.3, C.verde, { size: 10, bold: true });
  });

  box(s, "EXAMES (estimativa)", 8.4, 1.42, 4.5, 0.52, C.azul, C.branco, { size: 12, bold: true, align: "center" });
  prices.exams.forEach(([nome, faixa] = [e.name, e.range], i) => {
    const e = prices.exams[i];
    const bg = i % 2 === 0 ? "EBF5FB" : C.branco;
    box(s, e.name,  8.4,  1.96 + i * 0.65, 2.8, 0.61, bg, C.cinza, { size: 10 });
    box(s, e.range, 11.2, 1.96 + i * 0.65, 1.7, 0.61, bg, C.azul2, { size: 10, bold: true, align: "right" });
  });
}

// ── SLIDE — SWOT ─────────────────────────────────────────────────────────────
{
  const s = pptx.addSlide();
  s.background = { color: "F8F9FA" };
  header(s, `ANÁLISE SWOT — ${clinic.name.toUpperCase()}`, "Diagnóstico estratégico completo");
  rodape(s, competitors.length + 5, totalSlides);

  const Q = [
    { titulo: "💪  FORCAS",       cor: C.verde,    bg: C.verdeClaro,    x: 0.4,  y: 1.38, itens: swot.strengths },
    { titulo: "FRAQUEZAS",        cor: C.laranja,  bg: C.laranjaClaro,  x: 6.77, y: 1.38, itens: swot.weaknesses },
    { titulo: "OPORTUNIDADES",    cor: C.azul2,    bg: C.azulClaro,     x: 0.4,  y: 4.38, itens: swot.opportunities },
    { titulo: "AMEACAS",          cor: C.vermelho, bg: C.vermelhoClaro, x: 6.77, y: 4.38, itens: swot.threats },
  ];

  Q.forEach(q => {
    box(s, q.titulo, q.x, q.y, 6.17, 0.55, q.cor, C.branco, { size: 13, bold: true, align: "center" });
    q.itens.forEach((item, j) => {
      box(s, "• " + item, q.x, q.y + 0.57 + j * 0.54, 6.17, 0.52, j % 2 === 0 ? q.bg : C.branco, C.cinza, { size: 10 });
    });
  });
}

// ── SLIDE — PLANO DE AÇÃO ────────────────────────────────────────────────────
{
  const s = pptx.addSlide();
  s.background = { color: "F8F9FA" };
  header(s, "PLANO DE ACAO — PROXIMOS 90 DIAS", "Acoes prioritarias para crescimento e diferenciacao");
  rodape(s, competitors.length + 6, totalSlides);

  const priorCor = { "ALTA": C.vermelho, "MEDIA": C.amarelo, "CONTINUA": C.verde2 };
  const priorBg  = { "ALTA": C.vermelhoClaro, "MEDIA": C.amareloClaro, "CONTINUA": C.verdeClaro };

  actionPlan.forEach((a, i) => {
    const cor = a.color || priorCor[a.priority] || C.cinza2;
    const bg  = priorBg[a.priority] || C.cinzaClaro;
    const y   = 1.42 + i * 0.84;
    rect(s, 0.4, y, 0.18, 0.78, cor);
    box(s, a.priority, 0.6, y, 1.7, 0.78, bg, cor, { size: 10, bold: true });
    box(s, a.action,   2.32, y, 4.3, 0.78, bg, C.cinza, { size: 12, bold: true });
    box(s, a.description, 6.65, y, 6.25, 0.78, bg, C.cinza2, { size: 10 });
  });
}

// ── SLIDE — ENCERRAMENTO ─────────────────────────────────────────────────────
{
  const s = pptx.addSlide();
  s.background = { color: C.escuro };
  rect(s, 0, 0, 0.45, 7.5, C.verde);
  rect(s, 12.88, 0, 0.45, 7.5, C.verde2);

  txt(s, clinic.name.toUpperCase(), 1.1, 1.4, 11, 1.1, C.branco, { size: 48, bold: true });
  txt(s, "Obrigado.", 1.1, 2.65, 11, 0.55, C.verde2, { size: 22, bold: true });
  rect(s, 1.1, 3.4, 6.5, 0.05, C.verde2);

  const contatos = [
    clinic.phones.join("   |   "),
    clinic.email,
    clinic.address,
    `${clinic.website}   |   ${clinic.instagram}`,
  ];
  contatos.forEach((c, i) => {
    txt(s, c, 1.1, 3.6 + i * 0.55, 11, 0.5, "B2BABB", { size: 13 });
  });

  txt(s, `Relatório gerado em ${report.date}  •  Dados públicos verificados`,
    1.1, 6.9, 11, 0.35, "555555", { size: 10, italic: true });
}

// ── SALVAR ───────────────────────────────────────────────────────────────────
import { mkdirSync } from "fs";
mkdirSync(report.outputPath, { recursive: true });
const destino = path.join(report.outputPath, "apresentacao-competitiva.pptx");
await pptx.writeFile({ fileName: destino });
console.log("Apresentacao gerada:", destino);
