import fs from "node:fs/promises";
import path from "node:path";
import { Presentation, PresentationFile } from "@oai/artifact-tool";

const OUT = path.resolve("slides/aula05-como-chegamos-ate-aqui.pptx");
const PREVIEW_DIR = path.resolve("tmp/rendered");
const W = 1280;
const H = 720;
const FONT = "Aptos";
const C = {
  paper: "#F7F3EA",
  ink: "#1E2A32",
  muted: "#52616B",
  blue: "#2E6F95",
  green: "#4E8F67",
  gold: "#D9B44A",
  clay: "#D08C60",
  red: "#C84B31",
  white: "#FFFFFF",
};

function addText(slide, text, x, y, w, h, opts = {}) {
  const box = slide.shapes.add({
    geometry: "textbox",
    position: { left: x, top: y, width: w, height: h },
    fill: "none",
    line: { style: "solid", fill: "none", width: 0 },
  });
  box.text = text;
  box.text.style = {
    typeface: FONT,
    fontSize: opts.size ?? 24,
    bold: opts.bold ?? false,
    color: opts.color ?? C.ink,
    alignment: opts.align ?? "left",
  };
  return box;
}

function addRect(slide, x, y, w, h, fill, line = "none", radius = 10) {
  return slide.shapes.add({
    geometry: "roundRect",
    position: { left: x, top: y, width: w, height: h },
    fill,
    line: { style: "solid", fill: line, width: line === "none" ? 0 : 2 },
    borderRadius: radius,
  });
}

function title(slide, text, subtitle = "") {
  addText(slide, text, 70, 52, 860, 92, { size: 38, bold: true });
  if (subtitle) addText(slide, subtitle, 72, 138, 900, 54, { size: 20, color: C.muted });
}

function footer(slide, n) {
  addText(slide, `Aula 05 | ${n}`, 1080, 660, 120, 24, { size: 14, color: C.muted, align: "right" });
}

function notes(slide, lines) {
  slide.speakerNotes.textFrame.setText(lines.join("\n"));
  slide.speakerNotes.setVisible(true);
}

const p = Presentation.create({ slideSize: { width: W, height: H } });

// 1
{
  const s = p.slides.add();
  s.background.fill = C.paper;
  addRect(s, 0, 0, 1280, 720, C.ink, "none", 0);
  addText(s, "Como chegamos até aqui", 72, 104, 850, 76, { size: 56, bold: true, color: C.white });
  addText(s, "A evolução da humanidade na Terra", 76, 190, 770, 48, { size: 28, color: "#EADFCB" });
  addText(s, "Uma aula sobre progresso, responsabilidade, trabalho e testemunho.", 78, 300, 760, 74, { size: 25, color: C.white });
  addRect(s, 900, 110, 260, 420, C.gold, "none", 16);
  addRect(s, 940, 154, 180, 332, C.clay, "none", 16);
  addRect(s, 980, 198, 100, 244, C.blue, "none", 16);
  addText(s, "45 min", 982, 286, 96, 44, { size: 30, bold: true, color: C.white, align: "center" });
  footer(s, 1);
  notes(s, ["Abrir com a tensão entre progresso técnico e progresso moral.", "[Sources] Material-base local, Aula 05, páginas renderizadas 47-56."]);
}

// 2
{
  const s = p.slides.add();
  s.background.fill = C.paper;
  title(s, "A pergunta não é só de onde viemos", "É o que estamos fazendo com a oportunidade que recebemos.");
  addText(s, "Somos capazes de curar, criar, ensinar e servir.", 94, 250, 480, 52, { size: 26, bold: true, color: C.blue });
  addText(s, "Também somos capazes de ferir, repetir orgulho e usar inteligência sem amor.", 94, 340, 520, 86, { size: 26, bold: true, color: C.red });
  addRect(s, 720, 214, 350, 250, C.white, "#E1D8C8", 14);
  addText(s, "Progresso material\nsem progresso moral\nproduz poder.\n\nProgresso moral\ntransforma poder\nem serviço.", 760, 246, 270, 190, { size: 28, bold: true, align: "center" });
  footer(s, 2);
  notes(s, ["Conduzir para a ideia de responsabilidade íntima.", "[Sources] Síntese pedagógica do material-base local."]);
}

// 3
{
  const s = p.slides.add();
  s.background.fill = "#FAFAF7";
  title(s, "Três planos para não misturar linguagem", "Ciência, doutrina e narrativa espiritualista têm funções diferentes.");
  const items = [
    [80, 220, 310, C.blue, "Ciência", "evolução biológica\nmigrações humanas\nagricultura e cidades"],
    [485, 220, 310, C.green, "Doutrina", "progresso do Espírito\npluralidade dos mundos\nreencarnação"],
    [890, 220, 310, C.clay, "Narrativa", "Capela e exílio\nraças-mãe como símbolo\nreparação moral"],
  ];
  for (const [x, y, w, color, head, body] of items) {
    addRect(s, x, y, w, 260, "#FFFFFF", color, 14);
    addText(s, head, x + 30, y + 34, w - 60, 40, { size: 30, bold: true, color });
    addText(s, body, x + 30, y + 96, w - 60, 116, { size: 22, color: C.ink });
  }
  addText(s, "A dignidade humana nunca pode ser hierarquizada por povo, etnia, aparência ou cultura.", 120, 565, 1040, 48, { size: 24, bold: true, color: C.red, align: "center" });
  footer(s, 3);
  notes(s, ["Explicar o cuidado com 'raças-mãe' como linguagem histórico-doutrinária, não categoria biológica.", "[Sources] Kardecpedia; Smithsonian Human Evolution; material-base local."]);
}

// 4
{
  const s = p.slides.add();
  s.background.fill = C.paper;
  title(s, "O corpo evolui; a consciência aprende", "A história humana pode ser vista como adaptação e como educação moral.");
  const xs = [130, 330, 550, 770, 990];
  const labels = [["Vida", "adaptação"], ["Humanidade", "linguagem"], ["Cultura", "cidades"], ["Consciência", "lei moral"], ["Testemunho", "serviço"]];
  s.shapes.add({ geometry: "line", position: { left: 110, top: 350, width: 1000, height: 0 }, line: { style: "solid", fill: C.ink, width: 5 }, fill: "none" });
  xs.forEach((x, i) => {
    s.shapes.add({ geometry: "ellipse", position: { left: x - 28, top: 322, width: 56, height: 56 }, fill: [C.blue, C.clay, C.green, "#9A6FB0", C.red][i], line: { style: "solid", fill: "none", width: 0 } });
    addText(s, labels[i][0], x - 85, 405, 170, 30, { size: 22, bold: true, align: "center" });
    addText(s, labels[i][1], x - 85, 438, 170, 26, { size: 17, color: C.muted, align: "center" });
  });
  footer(s, 4);
  notes(s, ["Usar a linha do tempo como ponte entre antropologia e progresso espiritual.", "[Sources] Smithsonian Human Evolution; OpenStax Neolithic Revolution."]);
}

// 5
{
  const s = p.slides.add();
  s.background.fill = C.paper;
  title(s, "As muitas moradas são estados de progresso", "A classificação dos mundos é uma pedagogia moral, não turismo astronômico.");
  const rows = [
    ["Primitivos", "despertar inicial"],
    ["Expiação e provas", "erro, dor, escolha e reparação"],
    ["Regeneração", "o bem começa a predominar"],
    ["Felizes", "fraternidade amadurecida"],
    ["Celestes", "harmonia superior"],
  ];
  rows.forEach((r, i) => {
    const y = 208 + i * 72;
    addRect(s, 160, y, 860, 50, i === 1 ? C.gold : "#FFFFFF", i === 1 ? C.gold : "#E1D8C8", 8);
    addText(s, r[0], 190, y + 10, 260, 30, { size: 22, bold: true });
    addText(s, r[1], 500, y + 11, 430, 30, { size: 21, color: C.muted });
  });
  addText(s, "A Terra como escola exigente: não castigo, mas oportunidade de resposta moral.", 160, 596, 860, 42, { size: 24, bold: true, color: C.blue, align: "center" });
  footer(s, 5);
  notes(s, ["Não romantizar sofrimento. Dizer que a dor pode ser educadora sem ser desejável.", "[Sources] Allan Kardec, O Evangelho segundo o Espiritismo, cap. III; Kardecpedia."]);
}

// 6
{
  const s = p.slides.add();
  s.background.fill = "#FAFAF7";
  title(s, "A Terra como oficina de progresso", "A pergunta espiritual muda o modo de olhar a própria vida.");
  const left = ["Por que isso aconteceu comigo?", "Quem tem culpa?", "Como fugir da dor?", "O que eu sei?"];
  const right = ["O que posso aprender e reparar?", "Qual é minha responsabilidade?", "Como transformar dor em serviço?", "O que já mudou em mim?"];
  addText(s, "Pergunta superficial", 135, 190, 390, 34, { size: 25, bold: true, color: C.red });
  addText(s, "Pergunta espiritual", 700, 190, 390, 34, { size: 25, bold: true, color: C.green });
  for (let i = 0; i < 4; i++) {
    const y = 252 + i * 78;
    addText(s, left[i], 120, y, 420, 42, { size: 23 });
    addText(s, "->", 595, y, 60, 42, { size: 25, bold: true, color: C.gold, align: "center" });
    addText(s, right[i], 700, y, 430, 42, { size: 23, bold: true });
  }
  footer(s, 6);
  notes(s, ["Convidar a turma a sentir a diferença entre explicação e transformação.", "[Sources] Material-base local; Allan Kardec, O Livro dos Espíritos."]);
}

// 7
{
  const s = p.slides.add();
  s.background.fill = C.paper;
  title(s, "Capela: o ponto moral é mais importante que o cenário", "A narrativa fala de inteligência sem amor sendo chamada à reparação.");
  addRect(s, 115, 230, 410, 250, "#FFFFFF", "#E1D8C8", 14);
  addText(s, "Intelecto desenvolvido", 150, 268, 340, 38, { size: 28, bold: true, color: C.blue });
  addText(s, "Conhecimento, organização, influência e poder.", 150, 330, 325, 84, { size: 24 });
  addRect(s, 755, 230, 410, 250, "#FFFFFF", "#E1D8C8", 14);
  addText(s, "Moral rebelde", 790, 268, 340, 38, { size: 28, bold: true, color: C.red });
  addText(s, "Orgulho, domínio, resistência ao bem e abuso da liberdade.", 790, 330, 325, 94, { size: 24 });
  addText(s, "Saber mais não é ser melhor.", 330, 548, 620, 48, { size: 34, bold: true, color: C.ink, align: "center" });
  footer(s, 7);
  notes(s, ["Apresentar Capela como narrativa espiritualista de reparação, não como prova científica.", "[Sources] Edgard Armond, Os Exilados da Capela; material-base local."]);
}

// 8
{
  const s = p.slides.add();
  s.background.fill = "#FAFAF7";
  title(s, "O que fazer com Atlântida, Lemúria e raças-mãe?", "Usar com prudência: símbolo moral, não evidência histórica ou hierarquia humana.");
  addText(s, "Aproveitar", 120, 220, 320, 40, { size: 30, bold: true, color: C.green });
  addText(s, "A ideia de ciclos, heranças, quedas, reconstruções e responsabilidade coletiva.", 120, 285, 430, 130, { size: 26 });
  addText(s, "Evitar", 710, 220, 320, 40, { size: 30, bold: true, color: C.red });
  addText(s, "Qualquer leitura racializante, literalista ou pseudocientífica apresentada como fato.", 710, 285, 430, 130, { size: 26 });
  addRect(s, 255, 530, 770, 56, C.ink, "none", 10);
  addText(s, "A medida do Espírito é amor vivido.", 300, 544, 680, 32, { size: 27, bold: true, color: C.white, align: "center" });
  footer(s, 8);
  notes(s, ["Este slide protege a aula de leituras indevidas e mantém foco evangélico.", "[Sources] Debates online localizados; Smithsonian Human Evolution; material-base local."]);
}

// 9
{
  const s = p.slides.add();
  s.background.fill = C.paper;
  title(s, "O Cristo acolhe sem dispensar responsabilidade", "Misericórdia não apaga a lei; justiça não elimina esperança.");
  addRect(s, 135, 240, 250, 145, C.blue, "none", 12);
  addText(s, "Acolhimento", 162, 292, 196, 34, { size: 28, bold: true, color: C.white, align: "center" });
  addText(s, "+", 460, 286, 80, 50, { size: 46, bold: true, color: C.gold, align: "center" });
  addRect(s, 590, 240, 250, 145, C.clay, "none", 12);
  addText(s, "Trabalho", 617, 292, 196, 34, { size: 28, bold: true, color: C.white, align: "center" });
  addText(s, "=", 900, 286, 80, 50, { size: 46, bold: true, color: C.gold, align: "center" });
  addRect(s, 1010, 240, 160, 145, C.green, "none", 12);
  addText(s, "Recomeço", 1022, 292, 136, 34, { size: 24, bold: true, color: C.white, align: "center" });
  addText(s, "O Cristo não humilha o devedor: confia no potencial de redenção.", 170, 500, 940, 50, { size: 28, bold: true, align: "center" });
  footer(s, 9);
  notes(s, ["Fazer a ponte para Jesus e os apóstolos: tarefa, serviço e testemunho.", "[Sources] Evangelhos; Edgard Armond, O Redentor; Boa Nova."]);
}

// 10
{
  const s = p.slides.add();
  s.background.fill = "#FAFAF7";
  title(s, "Depois de Jesus, a fé precisou caminhar", "Os apóstolos transformaram lembrança em tarefa.");
  const items = [["Medo", C.red], ["Estrada", C.blue], ["Trabalho", C.gold], ["Perseguição", C.clay], ["Testemunho", C.green]];
  items.forEach(([label, color], i) => {
    const x = 105 + i * 225;
    s.shapes.add({ geometry: "ellipse", position: { left: x, top: 282, width: 130, height: 130 }, fill: color, line: { style: "solid", fill: "none", width: 0 } });
    addText(s, label, x - 26, 430, 182, 34, { size: 24, bold: true, align: "center" });
    if (i < 4) s.shapes.add({ geometry: "line", position: { left: x + 140, top: 347, width: 75, height: 0 }, line: { style: "solid", fill: C.muted, width: 3, endArrowType: "triangle" }, fill: "none" });
  });
  addText(s, "O Evangelho deixou de ser palavra bonita e tornou-se vida posta à prova.", 185, 555, 910, 48, { size: 28, bold: true, color: C.ink, align: "center" });
  footer(s, 10);
  notes(s, ["Citar apóstolos sem alongar biografias: o foco é responsabilidade do discípulo.", "[Sources] Evangelhos; Atos dos Apóstolos; Boa Nova; O Redentor cap. 31."]);
}

// 11
{
  const s = p.slides.add();
  s.background.fill = C.paper;
  title(s, "Aceitar o Espiritismo é aceitar uma disciplina", "Conhecimento que não melhora a convivência ainda está na superfície.");
  const steps = [["Perceber", C.blue], ["Aceitar", C.green], ["Reparar", C.gold], ["Servir", C.clay], ["Testemunhar", C.red]];
  steps.forEach(([label, color], i) => {
    const x = 92 + i * 210;
    const y = 472 - i * 54;
    const h = 76 + i * 54;
    addRect(s, x, y, 188, h, color, "none", 8);
    addText(s, label, x + 14, y + h / 2 - 18, 160, 36, { size: 23, bold: true, color: i === 2 ? C.ink : C.white, align: "center" });
  });
  addText(s, "O testemunho começa na tarefa pequena feita com dignidade.", 160, 610, 900, 42, { size: 28, bold: true, align: "center" });
  footer(s, 11);
  notes(s, ["Conectar cada degrau a exemplos cotidianos: casa, trabalho, centro espírita.", "[Sources] Material-base local; Iniciação Espírita."]);
}

// 12
{
  const s = p.slides.add();
  s.background.fill = C.ink;
  addText(s, "A humanidade chegou até aqui.\nE eu?", 80, 86, 900, 124, { size: 50, bold: true, color: C.white });
  const qs = [
    "Onde ainda uso conhecimento para justificar orgulho?",
    "Que dor posso transformar em aprendizado responsável?",
    "Qual testemunho concreto posso oferecer nesta semana?",
  ];
  qs.forEach((q, i) => {
    addText(s, `${i + 1}. ${q}`, 130, 265 + i * 88, 930, 48, { size: 28, color: "#F7F3EA" });
  });
  addText(s, "Quem entende a lei do progresso precisa colaborar com ela.", 150, 590, 900, 42, { size: 29, bold: true, color: C.gold, align: "center" });
  footer(s, 12);
  notes(s, ["Finalizar com silêncio breve e convite prático para a semana.", "[Sources] Síntese da aula e perguntas de vivência adaptadas do material-base local."]);
}

await fs.mkdir(path.dirname(OUT), { recursive: true });
await fs.mkdir(PREVIEW_DIR, { recursive: true });

for (const [i, slide] of p.slides.items.entries()) {
  const png = await p.export({ slide, format: "png", scale: 1 });
  await fs.writeFile(path.join(PREVIEW_DIR, `slide-${String(i + 1).padStart(2, "0")}.png`), new Uint8Array(await png.arrayBuffer()));
}
const montage = await p.export({ format: "webp", montage: true, scale: 1 });
await fs.writeFile(path.resolve("tmp/deck-montage.webp"), new Uint8Array(await montage.arrayBuffer()));
const pptx = await PresentationFile.exportPptx(p);
await pptx.save(OUT);
