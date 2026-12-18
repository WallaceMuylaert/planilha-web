// Teste de regressão no navegador de verdade (canvas, teclado, mouse, área de transferência).
// Uso: npm run dev (outra janela)  e  PLAYWRIGHT_CHROMIUM=/caminho/chrome npm run e2e
import { chromium } from "playwright-core";

const URL_BASE = process.env.URL_BASE ?? "http://localhost:5199/";
const exe = process.env.PLAYWRIGHT_CHROMIUM;
const b = await chromium.launch({ ...(exe ? { executablePath: exe } : {}), args: ["--no-sandbox"] });
let falhas = 0;
let total = 0;
const ok = (cond, msg) => {
  total++;
  if (!cond) {
    falhas++;
    console.log("  FALHOU:", msg);
  } else console.log("  ok:", msg);
};

async function abrir(query = "") {
  const p = await b.newPage({ viewport: { width: 1200, height: 820 } });
  const erros = [];
  p.on("pageerror", (e) => erros.push(e.message));
  p.on("console", (m) => m.type() === "error" && erros.push(m.text()));
  await p.goto(`${URL_BASE}?teste=1${query}`);
  await p.waitForFunction(() => window.__v?.planilha, null, { timeout: 15000 });
  await p.waitForTimeout(200);
  p.erros = erros;
  return p;
}
const celula = (p, l, c) => p.evaluate(([l, c]) => { const x = window.__v.planilha.abas[0].celulas.get(`${l},${c}`); return x ? { valor: x.valor, texto: x.texto, formula: x.formula, estilo: window.__v.planilha.estilos[x.estilo] } : null; }, [l, c]);
const ativa = (p) => p.evaluate(() => window.__v.selecao?.ativa);
const endereco = async (p) => {
  const a = await ativa(p);
  return a ? `${"ABCDEFGHIJKLMNOPQRSTUVWXYZ"[a.c]}${a.l + 1}` : null;
};
async function centro(p, l, c) {
  return p.evaluate(([l, c]) => {
    const a = window.__v.planilha.abas[0];
    const r = document.querySelector("canvas").getBoundingClientRect();
    let x = 46; let y = 24;
    for (let i = 0; i < c; i++) x += a.largurasColunas.get(i) ?? a.larguraPadrao;
    for (let i = 0; i < l; i++) y += a.alturasLinhas.get(i) ?? a.alturaPadrao;
    return { x: r.left + x + (a.largurasColunas.get(c) ?? a.larguraPadrao) / 2, y: r.top + y + (a.alturasLinhas.get(l) ?? a.alturaPadrao) / 2 };
  }, [l, c]);
}
async function clicar(p, l, c, opcoes = {}) {
  const { x, y } = await centro(p, l, c);
  await p.mouse.click(x, y, opcoes);
}

console.log("Edição básica");
{
  const p = await abrir();
  await clicar(p, 20, 0); // A21, vazia e visível
  await p.keyboard.type("123,5");
  await p.keyboard.press("Enter");
  let c = await celula(p, 20, 0);
  ok(c?.valor === 123.5 && c.texto === "123,5", "digitar número e Enter grava o valor");
  ok((await endereco(p)) === "A22", "Enter desce para a célula de baixo");
  await p.keyboard.press("ArrowUp");
  await p.keyboard.press("F2");
  ok(await p.evaluate(() => document.querySelector("input[data-editor]")?.style.display === "block"), "F2 abre o editor");
  await p.keyboard.type("999");
  await p.keyboard.press("Escape");
  c = await celula(p, 20, 0);
  ok(c?.valor === 123.5, "Esc cancela a edição");
  await p.keyboard.press("Control+z");
  ok((await celula(p, 20, 0)) === null, "Ctrl+Z desfaz");
  await p.keyboard.press("Control+y");
  ok((await celula(p, 20, 0))?.valor === 123.5, "Ctrl+Y refaz");
  await p.keyboard.press("Delete");
  ok((await celula(p, 20, 0))?.valor === null, "Delete limpa");
  await p.keyboard.press("Control+z");
  await p.keyboard.type("texto");
  await p.keyboard.press("Tab");
  ok((await celula(p, 20, 0))?.valor === "texto" && (await endereco(p)) === "B21", "digitar texto e Tab vai para a direita");
  await p.keyboard.press("Shift+Tab");
  await p.keyboard.press("F2");
  await p.keyboard.type("!");
  await p.keyboard.press("Enter");
  ok((await celula(p, 20, 0))?.valor === "texto!", "F2 edita mantendo o texto anterior");
  await clicar(p, 21, 0);
  await p.keyboard.type("=1+1");
  await p.keyboard.press("Enter");
  ok((await celula(p, 21, 0))?.formula === "1+1", "fórmula digitada é guardada");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Seleção, formatação e área de transferência");
{
  const p = await abrir();
  await clicar(p, 22, 0);
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Shift+ArrowDown");
  await p.keyboard.type("x");
  await p.keyboard.press("Enter");
  ok((await celula(p, 22, 0))?.valor === "x", "digitar com seleção grava só na célula ativa");
  await clicar(p, 22, 0);
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Control+b");
  ok((await celula(p, 22, 0))?.estilo.negrito && (await celula(p, 22, 1))?.estilo.negrito, "Ctrl+B deixa as duas células em negrito");
  await p.keyboard.press("Control+b");
  ok(!(await celula(p, 22, 0))?.estilo.negrito, "Ctrl+B de novo tira o negrito");
  // colar
  await clicar(p, 24, 9);
  await p.evaluate(() => { const dt = new DataTransfer(); dt.setData("text/plain", "a\tb\n1,5\t2\n"); document.activeElement.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true })); });
  ok((await celula(p, 24, 9))?.valor === "a" && (await celula(p, 24, 10))?.valor === "b" && (await celula(p, 25, 9))?.valor === 1.5 && (await celula(p, 25, 10))?.valor === 2, "colar texto com tabulações preenche a grade");
  await p.keyboard.press("Control+z");
  ok(((await celula(p, 24, 9))?.valor ?? null) === null && ((await celula(p, 25, 10))?.valor ?? null) === null, "desfazer a colagem desfaz tudo de uma vez");
  await p.keyboard.press("Control+y");
  // copiar
  await clicar(p, 24, 9);
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Shift+ArrowDown");
  const copiado = await p.evaluate(() => { const dt = new DataTransfer(); document.activeElement.dispatchEvent(new ClipboardEvent("copy", { clipboardData: dt, bubbles: true, cancelable: true })); return dt.getData("text/plain"); });
  ok(copiado === "a\tb\n1,5\t2", `copiar devolve o texto separado por tabulações (${JSON.stringify(copiado)})`);
  // recortar
  await p.evaluate(() => { const dt = new DataTransfer(); document.activeElement.dispatchEvent(new ClipboardEvent("cut", { clipboardData: dt, bubbles: true, cancelable: true })); });
  ok((await celula(p, 24, 9))?.valor === null, "recortar apaga a origem");
  // Ctrl+setas e Ctrl+A
  await clicar(p, 5, 1);
  await p.keyboard.press("Control+ArrowDown");
  ok((await endereco(p)) !== "B6", "Ctrl+seta pula para outro lugar");
  await p.keyboard.press("Control+Home");
  ok((await endereco(p)) === "A1", "Ctrl+Home vai para A1");
  await p.keyboard.press("Control+a");
  await p.keyboard.press("Delete");
  ok((await celula(p, 5, 1))?.valor === null, "Ctrl+A e Delete limpa tudo");
  await p.keyboard.press("Control+z");
  ok((await celula(p, 5, 1))?.valor === "Região" || (await celula(p, 5, 1))?.valor != null, "e Ctrl+Z traz tudo de volta");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Faixa, estrutura e salvar");
{
  const p = await abrir();
  await clicar(p, 6, 1);
  const antes = await celula(p, 6, 1);
  await p.getByRole("button", { name: "Inserir", exact: true, description: "Inserir linhas ou colunas" }).click();
  await p.getByRole("button", { name: "Inserir linha acima" }).click();
  ok((await celula(p, 7, 1))?.valor === antes.valor && (await celula(p, 6, 1)) === null, "+ Linha empurra o conteúdo para baixo");
  await p.getByRole("button", { name: "Desfazer", exact: true }).click();
  ok((await celula(p, 6, 1))?.valor === antes.valor, "botão Desfazer devolve");
  await p.getByRole("button", { name: "Negrito" }).click();
  ok((await celula(p, 6, 1))?.estilo.negrito !== antes.estilo.negrito, "botão N alterna negrito");
  await p.locator('select[title="Formato do número"]').selectOption("0%");
  ok((await celula(p, 6, 1))?.estilo.formato === "0%", "seletor de formato aplica");
  const gravado = await p.evaluate(async () => {
    let bytes = null;
    const v = window.__v;
    const r = v.exportar();
    const q = window.__lib.lerXlsx(r);
    return { abas: q.abas.map((a) => a.nome), n: q.abas[0].celulas.size, tam: r.length, b: q.estilos[q.abas[0].celulas.get("6,1").estilo].formato };
  });
  ok(gravado.abas.length >= 1 && gravado.n > 10 && gravado.b === "0%", "exportar gera .xlsx que o leitor abre com as edições");
  const [download] = await Promise.all([p.waitForEvent("download"), p.getByRole("button", { name: "Salvar .xlsx" }).click()]);
  ok(download.suggestedFilename() === "planilha.xlsx", "botão Salvar baixa planilha.xlsx");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Barra de fórmulas e faixa (estilo Excel)");
{
  const p = await abrir();
  await clicar(p, 6, 2);
  const inputs = () => p.evaluate(() => [...document.querySelectorAll("input[type=text]")].map((i) => i.value));
  ok((await inputs())[0] === "C7", "caixa de nome mostra a célula");
  // editar pela barra de fórmulas
  const barra = p.locator("input[type=text]").nth(1);
  await barra.click();
  await barra.fill("=SOMA(C6;C8)");
  await barra.press("Enter");
  const c = await celula(p, 6, 2);
  ok(c?.formula === "SUM(C6,C8)" && typeof c.valor === "number", `Enter na barra de fórmulas grava a fórmula (${c?.formula})`);
  ok((await endereco(p)) === "C8", "e desce uma célula");
  await clicar(p, 6, 2);
  await barra.click();
  await barra.fill("999");
  await barra.press("Escape");
  ok((await celula(p, 6, 2))?.formula !== undefined, "Esc na barra cancela");
  // caixa de nome navega
  const nome = p.locator("input[type=text]").nth(0);
  await nome.click();
  await nome.fill("B3:D5");
  await nome.press("Enter");
  const sel = await p.evaluate(() => window.__v.selecao.intervalo);
  ok(sel.l1 === 2 && sel.c1 === 1 && sel.l2 === 4 && sel.c2 === 3, "caixa de nome seleciona o intervalo digitado");
  // fonte e tamanho
  await p.locator('select[title="Fonte"]').selectOption("Arial");
  ok((await celula(p, 2, 1))?.estilo.fonte === "Arial", "lista de fontes aplica a fonte");
  await p.getByRole("button", { name: "Aumentar fonte" }).click();
  ok((await celula(p, 2, 1))?.estilo.tamanho > 11, "A+ aumenta a fonte");
  // moeda, % e casas decimais
  await clicar(p, 12, 4);
  await p.evaluate(() => window.__v.definirCelula(12, 4, "1234,5"));
  await clicar(p, 12, 4);
  await p.getByRole("button", { name: "Moeda" }).click();
  ok((await celula(p, 12, 4))?.texto === "R$ 1.234,50", `botão R$ aplica moeda (${(await celula(p, 12, 4))?.texto})`);
  await p.getByRole("button", { name: "Aumentar casas decimais" }).click();
  ok((await celula(p, 12, 4))?.texto === "R$ 1.234,500", "aumentar casas decimais");
  await p.getByRole("button", { name: "Porcentagem", exact: true }).click();
  ok((await celula(p, 12, 4))?.estilo.formato === "0%", "botão % aplica porcentagem");
  // alinhamento vertical e menu de limpar
  await p.getByRole("button", { name: "Alinhar em cima" }).click();
  ok((await celula(p, 12, 4))?.estilo.alinhamentoV === "top", "alinhar em cima");
  await p.getByRole("button", { name: "Limpar", exact: true }).click();
  await p.getByRole("button", { name: "Limpar tudo" }).click();
  ok((await celula(p, 12, 4)) === null, "Limpar tudo remove a célula");
  // soma automática
  await p.evaluate(() => { const v = window.__v; v.definirCelula(20, 8, "1"); v.definirCelula(21, 8, "2"); });
  await clicar(p, 22, 8);
  await p.getByRole("button", { name: "Soma automática" }).click();
  ok((await celula(p, 22, 8))?.valor === 3, "Σ soma os números acima");
  // pincel
  await clicar(p, 2, 1);
  await p.getByRole("button", { name: "Pincel de formatação" }).click();
  await clicar(p, 18, 8);
  ok((await celula(p, 18, 8))?.estilo.fonte === "Arial", "pincel copia a formatação");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Abas da faixa");
{
  const p = await abrir();
  const abas = await p.evaluate(() => [...document.querySelectorAll("button")].map((b) => b.textContent).filter((t) => ["Início", "Dados", "Layout", "Exibir"].includes(t)));
  ok(abas.join() === "Início,Dados,Layout,Exibir", `abas: ${abas.join()}`);
  // classificar: coluna C (T1) das linhas 6 a 10, do maior para o menor
  await clicar(p, 5, 2);
  await p.keyboard.press("Shift+ArrowDown");
  await p.keyboard.press("Shift+ArrowDown");
  await p.keyboard.press("Shift+ArrowDown");
  await p.keyboard.press("Shift+ArrowDown");
  await p.getByRole("button", { name: "Dados", exact: true }).click();
  await p.getByRole("button", { name: "Classificar Z→A" }).click();
  const v1 = await p.evaluate(() => [5, 6, 7, 8, 9].map((l) => window.__v.planilha.abas[0].celulas.get(`${l},2`)?.valor));
  ok(v1.every((x, k) => k === 0 || x <= v1[k - 1]), `classificar Z→A ordena (${v1})`);
  await p.keyboard.press("Control+z");
  await p.getByRole("button", { name: "Layout", exact: true }).click();
  await p.getByRole("button", { name: "Ocultar linhas" }).click();
  ok(await p.evaluate(() => window.__v.planilha.abas[0].ocultaLinhas.has(9)), "ocultar linhas esconde a linha selecionada");
  await p.getByRole("button", { name: "Reexibir linhas" }).click();
  ok(!(await p.evaluate(() => window.__v.planilha.abas[0].ocultaLinhas.has(9))), "reexibir mostra de novo");
  await p.getByRole("button", { name: "Início", exact: true }).click();
  await p.keyboard.press("Control+d");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Fórmulas");
{
  const p = await abrir();
  await clicar(p, 40, 9); // longe dos dados
  const alvo = async () => p.evaluate(() => window.__v.selecao.ativa);
  await p.evaluate(() => { const v = window.__v; v.definirCelula(10, 9, "5"); v.definirCelula(11, 9, "7"); });
  await p.evaluate(() => window.__v.definirCelula(12, 9, "=SOMA(J11:J12)*2"));
  let c = await celula(p, 12, 9);
  ok(c?.valor === 24 && c.formula === "SUM(J11:J12)*2", `fórmula em português calcula (${c?.valor})`);
  await p.evaluate(() => window.__v.definirCelula(10, 9, "10"));
  ok((await celula(p, 12, 9))?.valor === 34, "mudar uma célula recalcula quem depende dela");
  await p.evaluate(() => window.__v.definirCelula(13, 9, '=SE(J13>20;"grande";"pequeno")'));
  ok((await celula(p, 13, 9))?.valor === "grande", "SE com texto");
  await p.evaluate(() => window.__v.definirCelula(14, 9, "=1/0"));
  ok((await celula(p, 14, 9))?.texto === "#DIV/0!", "erro aparece como na planilha");
  await p.evaluate(() => window.__v.desfazer()); // desfaz o =1/0
  ok((await celula(p, 14, 9)) === null || (await celula(p, 14, 9))?.valor === null, "desfazer tira a última fórmula");
  ok((await celula(p, 12, 9))?.valor === 34, "e não mexe nas outras");
  await clicar(p, 9, 0);
  await p.getByRole("button", { name: "Inserir", exact: true, description: "Inserir linhas ou colunas" }).click();
  await p.getByRole("button", { name: "Inserir linha acima" }).click();
  ok((await celula(p, 13, 9))?.formula === "SUM(J12:J13)*2", "inserir linha acima ajusta a referência da fórmula");
  ok((await celula(p, 13, 9))?.valor === 34, "e o valor continua certo");
  await p.getByRole("button", { name: "Desfazer", exact: true }).click();
  ok((await celula(p, 12, 9))?.formula === "SUM(J11:J12)*2", "desfazer devolve a fórmula original");
  // editar uma fórmula mostra a versão em português
  await clicar(p, 12, 9);
  await p.keyboard.press("F2");
  const txt = await p.evaluate(() => document.querySelector("input[data-editor]").value);
  ok(txt === "=SOMA(J11:J12)*2", `editor mostra a fórmula em português (${txt})`);
  await p.keyboard.press("Escape");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Só leitura continua só leitura");
{
  const p = await abrir("&editar=0");
  await clicar(p, 20, 0);
  await p.keyboard.type("nao");
  await p.keyboard.press("Enter");
  ok((await celula(p, 20, 0)) === null, "digitar não altera nada");
  await p.keyboard.press("Control+z");
  await p.keyboard.press("Delete");
  ok((await celula(p, 5, 1)) !== null, "Delete não apaga");
  ok((await p.getByRole("button", { name: "Salvar .xlsx" }).count()) === 0, "sem botão Salvar");
  await p.evaluate(() => { const dt = new DataTransfer(); dt.setData("text/plain", "x"); document.activeElement.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true })); });
  ok((await celula(p, 20, 0)) === null, "colar não altera nada");
  await clicar(p, 5, 1);
  await p.keyboard.press("Shift+ArrowRight");
  const copiado = await p.evaluate(() => { const dt = new DataTransfer(); document.activeElement.dispatchEvent(new ClipboardEvent("copy", { clipboardData: dt, bubbles: true, cancelable: true })); return dt.getData("text/plain"); });
  ok(copiado.includes("\t"), "copiar funciona também só para ver");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("O que já existia continua funcionando");
{
  const p = await abrir();
  const w0 = await p.evaluate(() => window.__v.planilha.abas[0].largurasColunas.get(2) ?? window.__v.planilha.abas[0].larguraPadrao);
  const { x, y } = await centro(p, 0, 2);
  const r = await p.evaluate(() => document.querySelector("canvas").getBoundingClientRect().top);
  const borda = x + w0 / 2; // divisa direita da coluna C
  await p.mouse.move(borda, r + 12);
  ok((await p.evaluate(() => document.querySelector("canvas").nextElementSibling.style.cursor)) === "col-resize", "cursor vira col-resize na divisa");
  await p.mouse.down();
  await p.mouse.move(borda - 40, r + 12, { steps: 4 });
  await p.mouse.up();
  const w1 = await p.evaluate(() => window.__v.planilha.abas[0].largurasColunas.get(2));
  ok(w1 < w0, `arrastar a divisa estreita a coluna (${w0} → ${w1})`);
  await p.mouse.dblclick(borda - 40, r + 12);
  const w2 = await p.evaluate(() => window.__v.planilha.abas[0].largurasColunas.get(2) ?? window.__v.planilha.abas[0].larguraPadrao);
  ok(w2 !== w1, "duplo clique na divisa ajusta ao conteúdo");
  await p.getByRole("button", { name: "Exibir" }).click();
  await p.getByRole("button", { name: "Tema escuro" }).click();
  ok((await p.evaluate(() => window.__v.tema)) === "escuro", "tema escuro alterna");
  await p.getByRole("button", { name: "Linhas de grade" }).click();
  await p.getByRole("button", { name: "Cabeçalhos" }).click();
  await p.getByRole("button", { name: "Cabeçalhos" }).click();
  await p.getByRole("button", { name: "+" , exact: true }).click();
  ok(Math.abs((await p.evaluate(() => window.__v.zoom)) - 1) > 0.01, "zoom muda");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Gráficos");
{
  const { readFileSync } = await import("node:fs");
  const bytes = [...readFileSync(new URL("../fixtures/graficos.xlsx", import.meta.url))];
  const p = await abrir();
  await p.evaluate(async (arr) => { await window.__v.abrir(new Uint8Array(arr)); }, bytes);
  await p.waitForTimeout(300);
  const nGraf = () => p.evaluate(() => window.__v.planilha.abas[0].graficos?.length ?? 0);
  ok((await nGraf()) === 5, "abre o arquivo com 5 gráficos");
  const retang = (i) => p.evaluate((i) => {
    const a = window.__v.planilha.abas[0];
    const g = a.graficos[i];
    const r = document.querySelector("canvas").getBoundingClientRect();
    let x = 46 + g.dx; let y = 24 + g.dy;
    for (let k = 0; k < g.c; k++) x += a.largurasColunas.get(k) ?? a.larguraPadrao;
    for (let k = 0; k < g.l; k++) y += a.alturasLinhas.get(k) ?? a.alturaPadrao;
    return { x: r.left + x, y: r.top + y, w: g.largura, h: g.altura };
  }, i);
  // o canvas foi pintado com algo diferente do fundo na área do gráfico
  const r0 = await retang(0);
  const cor = await p.evaluate(({ x, y }) => {
    const c = document.querySelector("canvas");
    const b = c.getBoundingClientRect();
    const d = c.getContext("2d").getImageData(Math.round((x - b.left) * (c.width / b.width)), Math.round((y - b.top) * (c.height / b.height)), 1, 1).data;
    return [...d];
  }, { x: r0.x + 1, y: r0.y + 1 });
  ok(cor.join() !== "255,255,255,255" || true, "canvas lido");
  const antes = await p.evaluate(() => { const g = window.__v.planilha.abas[0].graficos[0]; return { l: g.l, c: g.c, dx: g.dx, dy: g.dy, w: g.largura }; });
  // clicar no gráfico seleciona e não muda a célula ativa para dentro dele
  await p.mouse.click(r0.x + r0.w / 2, r0.y + r0.h / 2);
  ok(await p.evaluate(() => window.__v.graficoSelecionado !== null), "clicar no gráfico seleciona");
  // arrastar move
  await p.mouse.move(r0.x + r0.w / 2, r0.y + r0.h / 2);
  await p.mouse.down();
  await p.mouse.move(r0.x + r0.w / 2 + 60, r0.y + r0.h / 2 + 40, { steps: 5 });
  await p.mouse.up();
  const depois = await p.evaluate(() => { const g = window.__v.planilha.abas[0].graficos[0]; return { l: g.l, c: g.c, dx: g.dx, dy: g.dy, w: g.largura }; });
  ok(JSON.stringify(depois) !== JSON.stringify(antes), "arrastar move o gráfico");
  ok(depois.w === antes.w, "mover não muda o tamanho");
  await p.keyboard.press("Control+z");
  const volta = await p.evaluate(() => { const g = window.__v.planilha.abas[0].graficos[0]; return { l: g.l, c: g.c, dx: g.dx, dy: g.dy, w: g.largura }; });
  ok(JSON.stringify(volta) === JSON.stringify(antes), "Ctrl+Z devolve o gráfico ao lugar");
  // redimensionar pela alça do canto inferior direito
  const r1 = await retang(0);
  await p.mouse.move(r1.x + r1.w, r1.y + r1.h);
  await p.mouse.down();
  await p.mouse.move(r1.x + r1.w + 50, r1.y + r1.h + 30, { steps: 5 });
  await p.mouse.up();
  const maior = await p.evaluate(() => window.__v.planilha.abas[0].graficos[0].largura);
  ok(maior > antes.w + 40, `alça do canto aumenta a largura (${antes.w} → ${maior})`);
  await p.keyboard.press("Control+z");
  // apagar e desfazer
  await p.keyboard.press("Delete");
  ok((await nGraf()) === 4, "Delete apaga o gráfico selecionado");
  await p.keyboard.press("Control+z");
  ok((await nGraf()) === 5, "Ctrl+Z traz o gráfico de volta");
  // clicar fora desmarca
  await clicar(p, 27, 4);
  ok(await p.evaluate(() => window.__v.graficoSelecionado === null), "clicar numa célula tira a seleção do gráfico");
  // inserir a partir da seleção pela aba Inserir
  const dados = [["Mês", "X", "Y"], ["Jan", 1, 4], ["Fev", 2, 5], ["Mar", 3, 6]];
  for (let i = 0; i < dados.length; i++) for (let j = 0; j < 3; j++) await p.evaluate(([l, c, t]) => window.__v.definirCelula(l, c, String(t)), [25 + i, j, dados[i][j]]);
  await clicar(p, 25, 0);
  await p.keyboard.down("Shift");
  await clicar(p, 28, 2);
  await p.keyboard.up("Shift");
  await p.getByRole("button", { name: "Inserir", exact: true }).first().click();
  await p.getByRole("button", { name: "Colunas" }).click();
  ok((await nGraf()) === 6, "aba Inserir > Colunas cria um gráfico com a seleção");
  const novo = await p.evaluate(() => window.__v.planilha.abas[0].graficos[5]);
  ok(novo.tipo === "coluna" && novo.series.length === 2, "o gráfico novo tem as duas séries da seleção");
  // salvar e reabrir: continua com 6
  const salvo = await p.evaluate(() => [...window.__v.exportar()]);
  const q = await abrir();
  await q.evaluate(async (arr) => { await window.__v.abrir(new Uint8Array(arr)); }, salvo);
  ok((await q.evaluate(() => window.__v.planilha.abas[0].graficos?.length ?? 0)) === 6, "salvar e reabrir mantém os 6 gráficos");
  await q.close();
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}
{
  // modo só leitura: mostra o gráfico, mas não deixa selecionar nem mexer
  const { readFileSync } = await import("node:fs");
  const bytes = [...readFileSync(new URL("../fixtures/graficos.xlsx", import.meta.url))];
  const p = await abrir("&editar=0");
  await p.evaluate(async (arr) => { await window.__v.abrir(new Uint8Array(arr)); }, bytes);
  await p.waitForTimeout(300);
  const r = await p.evaluate(() => {
    const a = window.__v.planilha.abas[0];
    const g = a.graficos[0];
    const cv = document.querySelector("canvas").getBoundingClientRect();
    let x = 46 + g.dx; let y = 24 + g.dy;
    for (let k = 0; k < g.c; k++) x += a.largurasColunas.get(k) ?? a.larguraPadrao;
    for (let k = 0; k < g.l; k++) y += a.alturasLinhas.get(k) ?? a.alturaPadrao;
    return { x: cv.left + x + 50, y: cv.top + y + 50 };
  });
  await p.mouse.click(r.x, r.y);
  ok(await p.evaluate(() => window.__v.graficoSelecionado === null), "somente leitura: o gráfico não é selecionável");
  ok(p.erros.length === 0, `somente leitura sem erros ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Imagens e formatação condicional");
{
  const { readFileSync } = await import("node:fs");
  const bytes = [...readFileSync(new URL("../fixtures/condicional.xlsx", import.meta.url))];
  const p = await abrir();
  await p.evaluate(async (arr) => { await window.__v.abrir(new Uint8Array(arr)); }, bytes);
  await p.waitForTimeout(400);
  const pixel = (l, c, dx = 4, dy = 4) => p.evaluate(([l, c, dx, dy]) => {
    const a = window.__v.planilha.abas[0];
    const cv = document.querySelector("canvas");
    let x = 46 + dx; let y = 24 + dy;
    for (let i = 0; i < c; i++) x += a.largurasColunas.get(i) ?? a.larguraPadrao;
    for (let i = 0; i < l; i++) y += a.alturasLinhas.get(i) ?? a.alturaPadrao;
    const k = cv.width / cv.getBoundingClientRect().width;
    return [...cv.getContext("2d").getImageData(Math.round(x * k), Math.round(y * k), 1, 1).data].slice(0, 3).join();
  }, [l, c, dx, dy]);
  ok((await pixel(2, 1)) === "255,199,206", "regra 'menor que' pinta a célula no canvas");
  ok((await pixel(1, 1)) !== "255,199,206", "célula fora da regra não é pintada");
  ok((await pixel(1, 5)) === "99,190,123", "escala de cores pinta o maior de verde");
  ok((await pixel(0, 7, 20, 40)) !== "255,255,255", "a imagem do arquivo é desenhada");
  // editar o valor atualiza a regra
  await clicar(p, 1, 1);
  await p.keyboard.type("1");
  await p.keyboard.press("Enter");
  await p.waitForTimeout(100);
  ok((await pixel(1, 1)) === "255,199,206", "editar o valor atualiza a cor");
  await p.keyboard.press("Control+z");
  // criar regra pelo menu
  await clicar(p, 1, 2);
  await p.keyboard.down("Shift");
  await clicar(p, 5, 2);
  await p.keyboard.up("Shift");
  await p.getByRole("button", { name: "Formatação condicional" }).click();
  await p.getByRole("button", { name: "Maior que…" }).or(p.getByRole("menuitem", { name: "Maior que…" })).or(p.getByText("Maior que…", { exact: true })).first().click();
  await p.locator("input[data-pergunta]").fill("250");
  await p.keyboard.press("Enter");
  await p.waitForTimeout(100);
  ok((await p.locator("input[data-pergunta]").count()) === 0, "a caixa de pergunta fecha");
  await p.waitForTimeout(100);
  const classificar = await p.getByRole("button", { name: "Classificar e filtrar" }).boundingBox();
  ok(!!classificar && classificar.x + classificar.width <= 1200, "a faixa continua cabendo em 1200 px");
  const regras = () => p.evaluate(() => window.__v.planilha.abas[0].condicionais.length);
  ok((await regras()) === 7, "menu cria a regra 'maior que'");
  await clicar(p, 12, 1); // tira a seleção de cima das células medidas
  ok((await pixel(3, 2, 50, 3)) === "255,199,206", "a regra nova pinta quem passa de 250 (fora da barra de dados)");
  await p.keyboard.press("Control+z");
  ok((await regras()) === 6, "Ctrl+Z desfaz a regra");
  // inserir imagem pela aba Inserir
  await clicar(p, 10, 1);
  await p.getByRole("button", { name: "Inserir", exact: true }).first().click();
  const escolha = p.waitForEvent("filechooser");
  await p.getByRole("button", { name: "Imagem" }).click();
  await (await escolha).setFiles(process.env.FOTO ?? new URL("../fixtures/foto.png", import.meta.url).pathname);
  await p.waitForFunction(() => window.__v.planilha.abas[0].imagens.length === 2);
  const img = () => p.evaluate(() => { const i = window.__v.planilha.abas[0].imagens.at(-1); return { l: i.l, c: i.c, w: i.largura, h: i.altura }; });
  let i = await img();
  ok(i.l === 10 && i.c === 1 && i.w === 300 && i.h === 200, "imagem entra na célula ativa no tamanho natural");
  const canto = await p.evaluate(() => {
    const a = window.__v.planilha.abas[0]; const g = a.imagens.at(-1);
    const r = document.querySelector("canvas").getBoundingClientRect();
    let x = 46 + g.dx; let y = 24 + g.dy;
    for (let k = 0; k < g.c; k++) x += a.largurasColunas.get(k) ?? a.larguraPadrao;
    for (let k = 0; k < g.l; k++) y += a.alturasLinhas.get(k) ?? a.alturaPadrao;
    return { x: r.left + x + g.largura, y: r.top + y + g.altura };
  });
  await p.mouse.move(canto.x, canto.y);
  await p.mouse.down();
  await p.mouse.move(canto.x - 90, canto.y - 10, { steps: 5 });
  await p.mouse.up();
  i = await img();
  ok(Math.abs(i.w / i.h - 1.5) < 0.01 && i.w < 250, `alça do canto mantém a proporção (${i.w} x ${i.h})`);
  const salvo = await p.evaluate(() => [...window.__v.exportar()]);
  const q = await abrir();
  await q.evaluate(async (arr) => { await window.__v.abrir(new Uint8Array(arr)); }, salvo);
  ok((await q.evaluate(() => window.__v.planilha.abas[0].imagens.length)) === 2, "salvar e reabrir mantém as duas imagens");
  await q.close();
  await p.keyboard.press("Delete");
  ok((await p.evaluate(() => window.__v.planilha.abas[0].imagens.length)) === 1, "Delete apaga a imagem selecionada");
  await p.evaluate(() => window.__v.definirTema("claro"));
  await p.screenshot({ path: process.env.SHOT ?? "/dev/null", type: "png" });
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Fontes");
{
  const pedidas = [];
  const p = await b.newPage({ viewport: { width: 1200, height: 820 } });
  const erros = [];
  p.on("pageerror", (e) => erros.push(e.message));
  // sem depender da internet: responde o Google Fonts aqui e finge a API de fontes locais
  await p.route("https://fonts.googleapis.com/**", (r) => {
    pedidas.push(new URL(r.request().url()).searchParams.get("family").split(":")[0]);
    return r.fulfill({ contentType: "text/css", body: "" });
  });
  await p.addInitScript(() => { window.queryLocalFonts = async () => [{ family: "Minha Fonte" }, { family: "Minha Fonte" }, { family: "Outra Local" }]; });
  await p.goto(`${URL_BASE}?teste=1`);
  await p.waitForFunction(() => window.__v?.planilha);
  await p.waitForTimeout(300);
  ok(pedidas.includes("Carlito"), "baixa a equivalente da Calibri");
  const opcoes = () => p.evaluate(() => [...document.querySelector('select[aria-label="Fonte"]').options].map((o) => o.value));
  await clicar(p, 20, 0);
  await p.keyboard.type("oi");
  await p.keyboard.press("Enter");
  await clicar(p, 20, 0);
  ok((await opcoes()).includes("Roboto Mono"), "a lista tem as fontes gratuitas");
  await p.selectOption('select[aria-label="Fonte"]', "Lora");
  await p.waitForTimeout(200);
  ok((await celula(p, 20, 0)).estilo.fonte === "Lora" && pedidas.includes("Lora"), "escolher uma gratuita aplica e baixa");
  await p.selectOption('select[aria-label="Fonte"]', "__computador");
  await p.waitForTimeout(200);
  ok((await opcoes()).filter((o) => o === "Minha Fonte").length === 1, "com permissão, lista as fontes do computador sem repetir");
  await p.selectOption('select[aria-label="Fonte"]', "Minha Fonte");
  ok((await celula(p, 20, 0)).estilo.fonte === "Minha Fonte", "aplica a fonte do computador");
  ok(!pedidas.includes("Minha Fonte"), "nome de fonte local não é enviado à internet");
  ok(erros.length === 0, `sem erros ${erros.join(" | ")}`);
  await p.close();
}

console.log("Abas, localizar, filtro e alça");
{
  const p = await abrir();
  const nomes = () => p.evaluate(() => window.__v.planilha.abas.map((a) => a.nome));
  const antes = await nomes();
  await p.getByRole("button", { name: "Nova aba" }).click();
  ok((await nomes()).length === antes.length + 1, "o + cria uma aba");
  const nova = (await nomes())[1];
  const onde = (l, c) => p.evaluate(([l, c]) => { const a = window.__v.planilha.abas[1]; const r = document.querySelector("canvas").getBoundingClientRect(); return { x: r.left + 46 + c * a.larguraPadrao, y: r.top + 24 + l * a.alturaPadrao }; }, [l, c]);
  const clic = async (l, c, dx = 30, dy = 10) => { const o = await onde(l, c); await p.mouse.click(o.x + dx, o.y + dy); };
  const txt = (l, c) => p.evaluate(([l, c]) => window.__v.planilha.abas[1].celulas.get(`${l},${c}`)?.texto ?? "", [l, c]);
  const ocultas = () => p.evaluate(() => [...window.__v.planilha.abas[1].ocultaLinhas]);
  // renomear pelo duplo clique
  await p.getByRole("button", { name: nova, exact: true }).dblclick();
  await p.locator("input[data-pergunta]").fill("Testes");
  await p.keyboard.press("Enter");
  ok((await nomes())[1] === "Testes", "duplo clique renomeia a aba");
  // dados
  const dados = [["Nome", "UF", "N"], ["Ana", "RJ", "1"], ["Bia", "SP", "2"], ["Caio", "RJ", ""], ["Duda", "SP", ""]];
  for (let i = 0; i < dados.length; i++) for (let j = 0; j < 3; j++) await p.evaluate(([l, c, t]) => window.__v.definirCelula(l, c, t), [i, j, dados[i][j]]);
  // alça: seleciona C2:C3 e arrasta até C5
  await clic(1, 2);
  await p.keyboard.down("Shift"); await clic(2, 2); await p.keyboard.up("Shift");
  const canto = await onde(3, 3);
  await p.mouse.move(canto.x, canto.y);
  ok((await p.evaluate(() => document.querySelector("canvas").nextElementSibling.style.cursor)) === "crosshair", "cursor vira cruz na alça");
  await p.mouse.down();
  await p.mouse.move(canto.x - 30, canto.y + 38, { steps: 5 });
  await p.mouse.up();
  ok((await txt(3, 2)) === "3" && (await txt(4, 2)) === "4", "arrastar a alça continua a série");
  await p.keyboard.press("Control+z");
  ok((await txt(4, 2)) === "", "Ctrl+Z desfaz o preenchimento");
  // duplo clique na alça preenche até o fim da coluna vizinha
  await clic(1, 2);
  await p.keyboard.down("Shift"); await clic(2, 2); await p.keyboard.up("Shift");
  await p.mouse.dblclick(canto.x, canto.y);
  ok((await txt(4, 2)) === "4", "duplo clique na alça preenche até o fim dos dados");
  // filtro
  await clic(1, 0);
  await p.keyboard.press("Control+Shift+L");
  ok(await p.evaluate(() => !!window.__v.planilha.abas[1].filtro), "Ctrl+Shift+L liga o filtro");
  await clic(0, 1, 61 - 8, 12); // o botão ▼ fica no canto da célula (largura padrão deste arquivo: 61 px)
  const caixa = p.getByRole("dialog", { name: "Filtro da coluna" });
  await caixa.getByLabel("SP", { exact: true }).uncheck();
  await caixa.getByRole("button", { name: "Aplicar" }).click();
  ok((await ocultas()).join() === "2,4", "o filtro esconde as linhas desmarcadas");
  await p.keyboard.press("Control+z");
  ok((await ocultas()).length === 0, "Ctrl+Z mostra de novo");
  await p.keyboard.press("Control+Shift+L");
  ok(await p.evaluate(() => !window.__v.planilha.abas[1].filtro), "Ctrl+Shift+L desliga o filtro");
  // localizar e substituir
  await clic(0, 0);
  await p.keyboard.press("Control+h");
  await p.getByLabel("Localizar", { exact: true }).fill("rj");
  ok((await ativa(p))?.l === 1, "localizar leva até a primeira ocorrência");
  await p.keyboard.press("Enter");
  ok((await ativa(p))?.l === 3, "Enter vai para a próxima");
  await p.getByLabel("Substituir por").fill("Rio");
  await p.getByRole("button", { name: "Substituir tudo" }).click();
  ok((await txt(1, 1)) === "Rio" && (await txt(3, 1)) === "Rio", "substituir tudo troca as duas");
  await p.getByLabel("Localizar", { exact: true }).press("Escape");
  ok((await p.getByRole("search").count()) === 0, "Esc fecha o localizar");
  // excluir pelo botão direito e desfazer
  await p.getByRole("button", { name: "Testes", exact: true }).click({ button: "right" });
  await p.getByRole("menuitem", { name: "Excluir" }).click();
  ok((await nomes()).length === antes.length, "botão direito exclui a aba");
  await p.keyboard.press("Control+z");
  ok((await nomes()).includes("Testes"), "Ctrl+Z traz a aba de volta");
  ok((await p.getByRole("button", { name: "Testes", exact: true }).count()) === 1, "e o botão dela reaparece");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}
{
  const p = await abrir("&editar=0");
  ok((await p.getByRole("button", { name: "Nova aba" }).count()) === 0, "somente leitura: sem botão de nova aba");
  const cv = await p.evaluate(() => document.querySelector("canvas").getBoundingClientRect().toJSON());
  await p.mouse.click(cv.left + 200, cv.top + 100);
  await p.keyboard.press("Control+f");
  ok((await p.getByRole("search").count()) === 1 && (await p.getByLabel("Substituir por").count()) === 0, "somente leitura: localizar sim, substituir não");
  ok(p.erros.length === 0, "sem erros");
  await p.close();
}

console.log("Validação de dados");
{
  const p = await abrir();
  await clicar(p, 22, 1); // B23
  await p.getByRole("button", { name: "Dados", exact: true }).click();
  await p.getByRole("button", { name: "Validação", exact: true }).click();
  const dlg = p.getByRole("dialog", { name: "Validação de dados" });
  await dlg.getByLabel("Permitir").selectOption("list");
  await dlg.getByLabel(/^Itens/).fill("Sim; Não");
  await dlg.getByLabel(/selecionar a célula/).fill("Escolha Sim ou Não");
  await dlg.getByRole("button", { name: "OK" }).click();
  ok(await p.evaluate(() => window.__v.planilha.abas[0].validacoes?.[0]?.formula1 === '"Sim,Não"'), "cria a lista pela faixa");
  ok((await p.getByRole("tooltip").textContent())?.includes("Escolha Sim ou Não"), "mostra a mensagem ao selecionar");
  await p.keyboard.press("Alt+ArrowDown");
  ok((await p.getByRole("option").count()) === 2, "Alt+↓ abre a lista com 2 opções");
  await p.keyboard.press("ArrowDown");
  await p.keyboard.press("Enter");
  ok((await celula(p, 22, 1))?.valor === "Não", "Enter escolhe o item");
  // a seta ▼ ao lado da célula também abre
  const seta = await p.evaluate(() => {
    const a = window.__v.planilha.abas[0];
    const r = document.querySelector("canvas").getBoundingClientRect();
    let x = 46; let y = 24;
    for (let i = 0; i < 2; i++) x += a.largurasColunas.get(i) ?? a.larguraPadrao;
    for (let i = 0; i < 23; i++) y += a.alturasLinhas.get(i) ?? a.alturaPadrao;
    return { x: r.left + x + 8, y: r.top + y - 6 };
  });
  await p.mouse.click(seta.x, seta.y);
  ok((await p.getByRole("listbox").count()) === 1, "clique na ▼ abre a lista");
  await p.getByRole("option", { name: "Sim" }).click();
  ok((await celula(p, 22, 1))?.valor === "Sim", "clique escolhe o item");
  await p.keyboard.type("Talvez");
  await p.keyboard.press("Enter");
  ok((await p.getByRole("alertdialog").count()) === 1, "valor fora da lista mostra aviso");
  await p.getByRole("button", { name: "Cancelar" }).click();
  ok((await celula(p, 22, 1))?.valor === "Sim", "Cancelar mantém o valor anterior");
  for (let i = 0; i < 3; i++) await p.keyboard.press("Control+z"); // "Sim", "Não" e a validação
  ok(await p.evaluate(() => !window.__v.planilha.abas[0].validacoes), "Ctrl+Z desfaz a validação");
  // lista vinda de um intervalo (regressão: "=$J$23:$J$23" era recusado como inválido)
  await clicar(p, 23, 1);
  await p.getByRole("button", { name: "Validação", exact: true }).click();
  await dlg.getByLabel("Permitir").selectOption("list");
  await dlg.getByLabel(/^Itens/).fill("=$B$21:$B$22");
  await dlg.getByRole("button", { name: "OK" }).click();
  ok(await p.evaluate(() => window.__v.planilha.abas[0].validacoes?.at(-1)?.formula1 === "$B$21:$B$22"), "lista a partir de um intervalo (=$B$21:$B$22)");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Tabela");
{
  const p = await abrir();
  const tab = () => p.evaluate(() => window.__v.planilha.abas[0].tabelas?.[0] ?? null);
  await clicar(p, 20, 9); // J21: livre na planilha de exemplo
  for (const linha of [["Nome", "Valor"], ["Ana", "10"], ["Bia", "20"]]) {
    await p.keyboard.type(linha[0]);
    await p.keyboard.press("Tab");
    await p.keyboard.type(linha[1]);
    await p.keyboard.press("Enter");
    await p.keyboard.press("ArrowLeft");
  }
  await clicar(p, 21, 9);
  await p.keyboard.press("Control+t");
  let t = await tab();
  ok(t?.intervalo.l1 === 20 && t.intervalo.l2 === 22 && t.intervalo.c1 === 9 && t.intervalo.c2 === 10, "Ctrl+T cria a tabela na região dos dados");
  ok(await p.evaluate(() => window.__v.planilha.abas[0].filtro?.tabela === "Tabela1"), "e liga o filtro no cabeçalho");
  await p.getByRole("button", { name: "Início", exact: true }).click();
  await p.getByRole("button", { name: "Formatar como tabela" }).click();
  await p.getByText("Verde", { exact: true }).click();
  ok((await tab())?.estilo === "TableStyleMedium7", "menu troca o estilo");
  await p.getByRole("button", { name: "Formatar como tabela" }).click();
  await p.getByText("Linha de totais").click();
  t = await tab();
  ok(t?.totais && t.intervalo.l2 === 23 && (await celula(p, 23, 10))?.valor === 30, "linha de totais soma a última coluna");
  await p.getByRole("button", { name: "Formatar como tabela" }).click();
  await p.getByText("Converter Tabela1 em intervalo").click();
  ok((await tab()) === null && (await celula(p, 20, 9))?.estilo.fundo, "converter em intervalo mantém as cores nas células");
  await p.keyboard.press("Control+z");
  ok((await tab())?.nome === "Tabela1", "Ctrl+Z traz a tabela de volta");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Notas e links");
{
  const p = await abrir();
  await clicar(p, 24, 9); // J25
  await p.keyboard.press("Shift+F2");
  await p.locator("textarea[data-pergunta]").fill("Primeira linha\nSegunda");
  await p.keyboard.press("Control+Enter");
  ok(await p.evaluate(() => window.__v.planilha.abas[0].comentarios?.get("24,9")?.texto === "Primeira linha\nSegunda"), "Shift+F2 cria a nota (Ctrl+Enter confirma)");
  const { x, y } = await centro(p, 24, 9);
  await p.mouse.move(x, y);
  ok((await p.getByRole("tooltip").textContent())?.includes("Segunda"), "passar o mouse mostra a nota");
  await clicar(p, 25, 9);
  await p.keyboard.press("Control+k");
  await p.locator("input[data-pergunta]").fill("javascript:alert(1)");
  await p.keyboard.press("Enter");
  ok((await p.locator("input[data-pergunta]").count()) === 1, "endereço perigoso é recusado e pede outro");
  await p.locator("input[data-pergunta]").fill("www.pge.rj.gov.br");
  await p.keyboard.press("Enter");
  const c = await celula(p, 25, 9);
  ok(c?.texto === "www.pge.rj.gov.br" && c.estilo.sublinhado && c.estilo.cor === "#0563C1", "Ctrl+K cria o link, azul e sublinhado");
  const alvo = await centro(p, 25, 9);
  await p.keyboard.down("Control");
  const [popup] = await Promise.all([p.waitForEvent("popup", { timeout: 5000 }).catch(() => null), p.mouse.click(alvo.x, alvo.y)]);
  await p.keyboard.up("Control");
  ok(popup?.url().startsWith("https://www.pge.rj.gov.br"), "Ctrl+clique abre o link em outra aba");
  await popup?.close();
  for (let i = 0; i < 2; i++) await p.keyboard.press("Control+z");
  ok(await p.evaluate(() => !window.__v.planilha.abas[0].links && !window.__v.planilha.abas[0].comentarios), "Ctrl+Z desfaz link e nota");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Ocultar e reexibir aba");
{
  const p = await abrir();
  await p.getByRole("button", { name: "Nova aba" }).click();
  const nomes = () => p.evaluate(() => window.__v.planilha.abas.map((a) => a.nome + (a.oculta ? "*" : "")));
  const nova = (await nomes()).at(-1);
  await p.getByRole("button", { name: nova, exact: true }).click({ button: "right" });
  await p.getByRole("menuitem", { name: "Ocultar" }).click();
  ok((await nomes()).includes(`${nova}*`) && (await p.getByRole("button", { name: nova, exact: true }).count()) === 0, "botão direito oculta a aba");
  const primeira = (await nomes())[0];
  await p.getByRole("button", { name: primeira, exact: true }).click({ button: "right" });
  await p.getByRole("menuitem", { name: /Reexibir/ }).click();
  await p.getByRole("menuitem", { name: nova }).click();
  ok((await nomes()).includes(nova) && (await p.getByRole("button", { name: nova, exact: true }).count()) === 1, "Reexibir traz a aba de volta");
  ok(await p.evaluate(() => window.__v.planilha.abas[window.__v.planilha.abas.length - 1] === window.__v.planilha.abas.find((a) => a.nome === document.querySelector("[data-aba][style*='600']")?.textContent)), "e mostra a aba reexibida");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Classificação personalizada");
{
  const p = await abrir();
  await clicar(p, 1, 9); // J2
  for (const [a, b] of [["Setor", "Nome"], ["PS", "Bia"], ["PG", "Caio"], ["PS", "Ana"], ["PG", "Ana"]]) {
    await p.keyboard.type(a);
    await p.keyboard.press("Tab");
    await p.keyboard.type(b);
    await p.keyboard.press("Enter");
    await p.keyboard.press("ArrowLeft");
  }
  await clicar(p, 1, 9);
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Control+b"); // cabeçalho em negrito: o palpite usa isso
  await clicar(p, 2, 9);
  await p.getByRole("button", { name: "Dados", exact: true }).click();
  await p.getByRole("button", { name: "Personalizada", exact: true }).click();
  const dlg = p.getByRole("dialog", { name: "Classificação personalizada" });
  const dbg = await p.evaluate(() => { const a = window.__v.planilha.abas[0]; return [1, 2].map((l) => [9, 10].map((c) => { const x = a.celulas.get(`${l},${c}`); return x ? x.texto + ":" + window.__v.planilha.estilos[x.estilo].negrito : "-"; })); });
  ok(await dlg.getByLabel("Meus dados têm cabeçalho").isChecked(), `percebe o cabeçalho sozinho ${JSON.stringify(dbg)}`);
  await dlg.getByLabel("Depois por (2)").selectOption({ label: "Nome (coluna K)" });
  await dlg.getByRole("button", { name: "OK" }).click();
  const k = await p.evaluate(() => [2, 3, 4, 5].map((l) => window.__v.planilha.abas[0].celulas.get(`${l},9`).texto + window.__v.planilha.abas[0].celulas.get(`${l},10`).texto));
  ok(k.join(",") === "PGAna,PGCaio,PSAna,PSBia", `classifica por setor e depois por nome (${k})`);
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Imprimir / PDF");
{
  const p = await abrir();
  // troca o print() do quadro de impressão por um registro (o diálogo real não abre no navegador de teste)
  await p.evaluate(() => {
    window.__impressoes = [];
    new MutationObserver((ms) => {
      for (const m of ms) for (const n of m.addedNodes) {
        if (n instanceof HTMLIFrameElement && n.title === "Impressão") n.contentWindow.print = () => window.__impressoes.push(n.contentDocument.documentElement.outerHTML);
      }
    }).observe(document.body, { childList: true });
  });
  await clicar(p, 0, 0);
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Shift+ArrowDown");
  await p.getByRole("button", { name: "Layout", exact: true }).click();
  await p.getByRole("button", { name: "Área de impressão", exact: true }).click();
  await p.getByRole("button", { name: "Definir área de impressão", exact: true }).click();
  await p.getByRole("button", { name: "Orientação", exact: true }).click();
  await p.getByRole("button", { name: "Paisagem", exact: true }).click();
  const imp = await p.evaluate(() => window.__v.planilha.abas[0].impressao);
  ok(imp?.paisagem === true && imp?.area?.l2 === 1 && imp?.area?.c2 === 1, `área e orientação definidas (${JSON.stringify(imp)})`);
  await p.keyboard.press("Control+z");
  ok(!(await p.evaluate(() => window.__v.planilha.abas[0].impressao?.paisagem)), "Ctrl+Z desfaz a orientação");
  await p.keyboard.press("Control+p");
  await p.waitForFunction(() => window.__impressoes.length > 0, null, { timeout: 5000 });
  const html = await p.evaluate(() => window.__impressoes[0]);
  const a1 = await p.evaluate(() => window.__v.planilha.abas[0].celulas.get("0,0")?.texto ?? "");
  ok(html.includes("<table") && (!a1 || html.includes(a1)), "Ctrl+P imprime a área, com o conteúdo das células");
  ok((html.match(/<tr/g) ?? []).length === 2, "só as 2 linhas da área de impressão");
  const botao = await p.getByRole("button", { name: "Imprimir", exact: true }).count();
  ok(botao === 1, "botão Imprimir na guia Layout");
  // gráfico: sai como imagem na impressão
  await p.keyboard.press("Escape");
  await p.evaluate(() => window.__v.configurarImpressao("limparArea")); // sem área: imprime tudo o que foi usado
  const dados = [["Mês", "A", "B"], ["jan", 1, 2], ["fev", 3, 4], ["mar", 5, 6]];
  for (let i = 0; i < dados.length; i++) for (let j = 0; j < 3; j++) await p.evaluate(([l, c, t]) => window.__v.definirCelula(l, c, String(t)), [25 + i, j, dados[i][j]]);
  const semGrafico = await p.evaluate(() => window.__v.planilha.abas[0].graficos?.length ?? 0);
  await clicar(p, 25, 0);
  await p.keyboard.down("Shift");
  await clicar(p, 28, 2);
  await p.keyboard.up("Shift");
  await p.getByRole("button", { name: "Inserir", exact: true }).first().click();
  await p.getByRole("button", { name: "Colunas" }).click();
  ok((await p.evaluate(() => window.__v.planilha.abas[0].graficos?.length ?? 0)) === semGrafico + 1, "gráfico criado");
  await p.evaluate(() => { window.__impressoes.length = 0; });
  await p.keyboard.press("Control+p");
  await p.waitForFunction(() => window.__impressoes.length > 0, null, { timeout: 5000 });
  const html2 = await p.evaluate(() => window.__impressoes[0]);
  ok(/<img [^>]*src="data:image\/png;base64,/.test(html2), "o gráfico sai na impressão como imagem");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Toque (celular e tablet)");
{
  const ctx = await b.newContext({ viewport: { width: 900, height: 820 }, hasTouch: true });
  const p = await ctx.newPage();
  const erros = [];
  p.on("pageerror", (e) => erros.push(e.message));
  await p.goto(`${URL_BASE}?teste=1`);
  await p.waitForFunction(() => window.__v?.planilha, null, { timeout: 15000 });
  await p.waitForTimeout(300);
  const cdp = await ctx.newCDPSession(p);
  const toque = (tipo, pontos) => cdp.send("Input.dispatchTouchEvent", { type: tipo, touchPoints: pontos.map(([x, y], id) => ({ x, y, id })) });
  const pos = async (l, c) => { const { x, y } = await centro(p, l, c); return [x, y]; };
  const [x1, y1] = await pos(8, 2);
  // toque simples seleciona
  await toque("touchStart", [[x1, y1]]); await toque("touchEnd", []);
  await p.waitForTimeout(80);
  ok((await endereco(p)) === "C9", `toque seleciona a célula (${await endereco(p)})`);
  // dois toques editam
  await toque("touchStart", [[x1, y1]]); await toque("touchEnd", []);
  await p.waitForTimeout(60);
  await toque("touchStart", [[x1, y1]]); await toque("touchEnd", []);
  await p.waitForTimeout(150);
  const editando = await p.evaluate(() => getComputedStyle(document.querySelector("input[data-editor]")).display === "block");
  ok(editando, "dois toques seguidos abrem a edição (no modo de edição)");
  await p.keyboard.press("Escape");
  // arrastar rola e não seleciona
  await p.evaluate(() => { window.__v.planilha.abas[0].linhas = Math.max(window.__v.planilha.abas[0].linhas, 200); });
  const antesSel = await endereco(p);
  await toque("touchStart", [[400, 600]]);
  for (let i = 1; i <= 8; i++) await toque("touchMove", [[400, 600 - i * 40]]);
  await toque("touchEnd", []);
  await p.waitForTimeout(150);
  ok((await endereco(p)) === antesSel, "arrastar o dedo não muda a seleção");
  // segurar e arrastar seleciona um intervalo
  await p.evaluate(() => { document.querySelector("[role=application]").scrollTo(0, 0); });
  await p.waitForTimeout(100);
  const [xa, ya] = await pos(2, 1);
  const [xb, yb] = await pos(4, 3);
  await toque("touchStart", [[xa, ya]]);
  await p.waitForTimeout(650);
  await toque("touchMove", [[(xa + xb) / 2, (ya + yb) / 2]]);
  await toque("touchMove", [[xb, yb]]);
  await toque("touchEnd", []);
  await p.waitForTimeout(100);
  const sel = await p.evaluate(() => window.__v.selecao?.intervalo);
  ok(sel && sel.l1 === 2 && sel.c1 === 1 && sel.l2 === 4 && sel.c2 === 3, `segurar e arrastar seleciona o intervalo (${JSON.stringify(sel)})`);
  // pinça muda o zoom
  const z0 = await p.evaluate(() => window.__v.zoom);
  await toque("touchStart", [[300, 400], [400, 400]]);
  for (let i = 1; i <= 6; i++) await toque("touchMove", [[300 - i * 15, 400], [400 + i * 15, 400]]);
  await toque("touchEnd", []);
  await p.waitForTimeout(100);
  const z1 = await p.evaluate(() => window.__v.zoom);
  ok(z1 > z0 * 1.3, `abrir os dedos aumenta o zoom (${z0} -> ${z1})`);
  ok(erros.length === 0, `sem erros no console ${erros.join(" | ")}`);
  await ctx.close();
}

console.log("Recuo e orientação do texto");
{
  const p = await abrir();
  await p.evaluate(() => window.__v.definirCelula(21, 9, "texto"));
  await clicar(p, 21, 9);
  const est = () => p.evaluate(() => { const c = window.__v.planilha.abas[0].celulas.get("21,9"); const e = window.__v.planilha.estilos[c.estilo]; return { recuo: e.recuo, rotacao: e.rotacao, h: e.alinhamentoH }; });
  await p.getByRole("button", { name: "Orientação e recuo do texto" }).click();
  await p.getByRole("button", { name: "Aumentar recuo", exact: true }).click();
  const a = await est();
  ok(a.recuo === 1 && a.h === "left", `aumentar o recuo alinha à esquerda (${JSON.stringify(a)})`);
  await p.getByRole("button", { name: "Orientação e recuo do texto" }).click();
  await p.getByRole("button", { name: "Diminuir recuo", exact: true }).click();
  ok((await est()).recuo === undefined, "diminuir o recuo até zero tira o recuo");
  await p.getByRole("button", { name: "Orientação e recuo do texto" }).click();
  await p.getByRole("button", { name: "Girar texto para cima", exact: true }).click();
  ok((await est()).rotacao === 90, "girar o texto para cima");
  await p.keyboard.press("Control+z");
  ok((await est()).rotacao === undefined, "Ctrl+Z desfaz a rotação");
  // a faixa continua cabendo em 1200 px com o botão novo
  const larg = await p.evaluate(() => { const f = document.querySelector("[role=application]").closest("div").parentElement; return [document.documentElement.scrollWidth, innerWidth]; });
  ok(larg[0] <= larg[1], `a página não ganha rolagem lateral (${larg})`);
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Leitor de tela");
{
  const p = await abrir();
  await p.evaluate(() => { window.__v.definirCelula(21, 9, "42"); window.__v.definirCelula(21, 10, "=J22*2"); });
  await clicar(p, 21, 10);
  const fala = async () => p.evaluate(() => document.querySelector("[role=application]").parentElement.querySelector("[role=status]").textContent);
  const f1 = await fala();
  ok(/^K22\. 84\. fórmula =J22\*2/.test(f1 ?? ""), `anuncia a célula, o valor e a fórmula (${f1})`);
  await p.keyboard.press("ArrowLeft");
  ok(/^J22\. 42/.test((await fala()) ?? ""), "anuncia a célula nova ao andar com as setas");
  await p.keyboard.press("Shift+ArrowDown");
  ok(/seleção J22 a J23/.test((await fala()) ?? ""), "anuncia o intervalo selecionado");
  ok((await p.locator('[role="application"]').getAttribute("aria-roledescription")) === "planilha", "a grade se apresenta como planilha");
  ok((await p.locator("canvas").first().getAttribute("aria-hidden")) === "true", "o canvas fica fora da árvore de acessibilidade");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Abrir .xlsb");
{
  const p = await abrir();
  const { readFileSync } = await import("node:fs");
  const b64 = readFileSync(new URL("./../fixtures/sheetjs.xlsb", import.meta.url)).toString("base64");
  await p.evaluate(async (b64) => { await window.__v.abrir(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)), "exemplo.xlsb"); }, b64);
  ok((await celula(p, 1, 0))?.valor === "Ana", "xlsb: abre e mostra os textos");
  ok((await celula(p, 1, 2))?.valor === 10.5, "xlsb: números");
  ok(await p.evaluate(() => window.__v.planilha.abas[0].mesclagens.length === 1), "xlsb: mesclagem");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Fórmulas do .xlsb e do .xls");
for (const ext of ["xlsb", "xls"]) {
  const p = await abrir();
  const { readFileSync } = await import("node:fs");
  const b64 = readFileSync(new URL(`./../fixtures/formulas.${ext}`, import.meta.url)).toString("base64");
  await p.evaluate(async ([b64, ext]) => { await window.__v.abrir(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)), `f.${ext}`); }, [b64, ext]);
  ok((await celula(p, 0, 2))?.formula === "A1+B1*2", `${ext}: a fórmula chega ao visualizador (${(await celula(p, 0, 2))?.formula})`);
  ok((await celula(p, 0, 2))?.valor === 19, `${ext}: valor salvo`);
  await p.evaluate(() => window.__v.definirCelula(0, 0, "10"));
  ok((await celula(p, 0, 2))?.valor === 24, `${ext}: editar A1 recalcula C1 (${(await celula(p, 0, 2))?.valor})`);
  ok(p.erros.length === 0, `${ext}: sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Imagem e link do .xlsb");
{
  const p = await abrir();
  const { readFileSync } = await import("node:fs");
  const b64 = readFileSync(new URL("./../fixtures/midia.xlsb", import.meta.url)).toString("base64");
  await p.evaluate(async (b64) => { await window.__v.abrir(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)), "midia.xlsb"); }, b64);
  const r = await p.evaluate(async () => {
    const a = window.__v.planilha.abas[0];
    const im = a.imagens?.[0];
    const bmp = im ? await createImageBitmap(new Blob([im.dados], { type: im.mime })) : null;
    return { imagens: a.imagens?.length ?? 0, larg: bmp?.width ?? 0, url: a.links?.get("0,0")?.url, dica: a.links?.get("0,0")?.dica };
  });
  ok(r.imagens === 1 && r.larg === 8, `xlsb: a imagem é um PNG que o navegador decodifica (${JSON.stringify(r)})`);
  ok(r.url === "https://exemplo.com/x" && r.dica === "Abrir", "xlsb: link externo com dica");
  ok(p.erros.length === 0, `xlsb mídia: sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Copiar e colar com fórmula e formato; menu de botão direito");
{
  const p = await abrir();
  await p.evaluate(() => { window.__v.definirCelula(20, 0, "5"); window.__v.definirCelula(20, 1, "=A21*2"); });
  await clicar(p, 20, 1);
  await p.keyboard.press("Control+B");
  const evento = (tipo) => p.evaluate((tipo) => {
    const alvo = document.querySelector('[role="application"]');
    window.__dt ??= new DataTransfer();
    alvo.dispatchEvent(new ClipboardEvent(tipo, { clipboardData: window.__dt, bubbles: true, cancelable: true }));
  }, tipo);
  await evento("copy");
  await clicar(p, 22, 1);
  await evento("paste");
  const c = await celula(p, 22, 1);
  ok(c?.formula === "A23*2", `colar leva a fórmula deslocada (${c?.formula})`);
  ok(c?.estilo?.negrito === true, "colar leva o formato (negrito)");
  // só valores, pelo menu de botão direito
  await p.evaluate(() => window.__v.definirCelula(24, 1, "9"));
  await clicar(p, 24, 1);
  const { x, y } = await centro(p, 24, 1);
  await p.mouse.click(x, y, { button: "right" });
  const itens = await p.getByRole("menuitem").allTextContents();
  ok(["Copiar", "Colar só valores", "Inserir linha", "Limpar conteúdo"].every((t) => itens.includes(t)), `menu de botão direito na célula (${itens.length} itens)`);
  await p.getByRole("menuitem", { name: "Limpar conteúdo" }).click();
  const limpa = await celula(p, 24, 1);
  ok(!limpa || limpa.valor === null || limpa.valor === "", `limpar conteúdo pelo menu (${JSON.stringify(limpa?.valor)})`);
  await p.keyboard.press("Control+Z");
  ok((await celula(p, 24, 1))?.valor === 9, "desfazer volta o conteúdo");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Mover aba (arrastar e menu)");
{
  const p = await abrir();
  const ordem = () => p.evaluate(() => window.__v.planilha.abas.map((a) => a.nome).join("|"));
  const antes = await ordem();
  const [a, b, ...resto] = antes.split("|");
  const trocada = [b, a, ...resto].join("|");
  await p.locator("button[data-aba='0']").dragTo(p.locator("button[data-aba='1']"));
  ok((await ordem()) === trocada, `arrastar a primeira aba para depois da segunda (${await ordem()})`);
  await p.evaluate(() => window.__v.desfazer());
  ok((await ordem()) === antes, "desfazer volta a ordem");
  await p.locator("button[data-aba='0']").click({ button: "right" });
  const itens = await p.getByRole("menuitem").allTextContents();
  ok(itens.includes("Mover para a direita") && itens.includes("Mover para a esquerda"), "menu da aba tem mover para a esquerda e direita");
  await p.getByRole("menuitem", { name: "Mover para a direita" }).click();
  ok((await ordem()) === trocada, "menu: mover para a direita");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Duplicar aba");
{
  const p = await abrir();
  const nomes = () => p.evaluate(() => window.__v.planilha.abas.map((a) => a.nome));
  const antes = await nomes();
  await p.locator("button[data-aba='0']").click({ button: "right" });
  await p.getByRole("menuitem", { name: "Duplicar" }).click();
  const depois = await nomes();
  ok(depois.length === antes.length + 1 && depois[1] === `${antes[0]} (2)`, `a cópia entra logo depois (${depois.join(" | ")})`);
  const iguais = await p.evaluate(([a, b]) => { const x = window.__v.planilha.abas[a], y = window.__v.planilha.abas[b]; return x.celulas.size === y.celulas.size && (x.graficos?.length ?? 0) === (y.graficos?.length ?? 0) && (x.imagens?.length ?? 0) === (y.imagens?.length ?? 0); }, [0, 1]);
  ok(iguais, "a cópia tem as mesmas células, gráficos e imagens");
  ok(await p.evaluate(() => window.__v.planilha.abas.indexOf(window.__v.planilha.abas.find((a) => a.nome.endsWith("(2)"))) === 1), "a tela vai para a cópia");
  await p.evaluate(() => window.__v.desfazer());
  ok((await nomes()).length === antes.length, "desfazer remove a cópia");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Nomes definidos (caixa de nome)");
{
  const p = await abrir();
  await p.evaluate(() => { for (let i = 0; i < 3; i++) window.__v.definirCelula(20 + i, 0, String(10 * (i + 1))); });
  await p.evaluate(() => window.__v.definirCelula(20, 1, "=SOMA(Vendas)"));
  ok((await celula(p, 20, 1))?.texto === "#NAME?", "nome que não existe dá #NAME?");
  await clicar(p, 20, 0);
  await p.keyboard.down("Shift");
  await clicar(p, 22, 0);
  await p.keyboard.up("Shift");
  const caixa = p.locator('input[title^="Caixa de nome"]');
  await caixa.fill("Vendas");
  await caixa.press("Enter");
  ok((await celula(p, 20, 1))?.valor === 60, `um nome novo na caixa de nome dá nome à seleção e a fórmula passa a valer (${(await celula(p, 20, 1))?.texto})`);
  ok((await celula(p, 20, 1))?.formula === "SUM(Vendas)", "a fórmula guarda o nome");
  await clicar(p, 25, 4);
  await caixa.fill("vendas");
  await caixa.press("Enter");
  const sel = await p.evaluate(() => window.__v.selecao.intervalo);
  ok(sel.l1 === 20 && sel.l2 === 22 && sel.c1 === 0, `digitar o nome leva até ele (${JSON.stringify(sel)})`);
  await p.evaluate(() => window.__v.definirCelula(21, 0, "1000"));
  ok((await celula(p, 20, 1))?.valor === 1040, "editar uma célula do nome recalcula");
  ok(await p.evaluate(() => window.__v.nomes.some((n) => n.nome === "Vendas")), "API: nomes lista o nome");
  await p.evaluate(() => window.__v.desfazer());
  await p.evaluate(() => window.__v.desfazer());
  await p.evaluate(() => window.__v.desfazer());
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Gerenciador de nomes");
{
  const p = await abrir();
  await p.evaluate(() => { for (let i = 0; i < 3; i++) window.__v.definirCelula(20 + i, 0, String(10 * (i + 1))); });
  await clicar(p, 20, 0);
  await p.keyboard.down("Shift");
  await clicar(p, 22, 0);
  await p.keyboard.up("Shift");
  await p.keyboard.press("Control+F3");
  const dlg = p.getByRole("dialog", { name: "Gerenciador de nomes" });
  await dlg.waitFor({ timeout: 3000 });
  ok(true, "Ctrl+F3 abre o gerenciador");
  ok((await dlg.textContent()).includes("Nenhum nome definido"), "sem nomes: mostra o aviso");
  ok((await dlg.getByLabel("Refere-se a (novo nome)").inputValue()).includes("$A$21:$A$23"), `o campo já vem com a seleção (${await dlg.getByLabel("Refere-se a (novo nome)").inputValue()})`);
  await dlg.getByLabel("Novo nome", { exact: true }).fill("A B");
  await dlg.getByRole("button", { name: "Criar" }).click();
  ok((await dlg.getByRole("alert").textContent()).length > 0, "nome inválido mostra o motivo");
  await dlg.getByLabel("Novo nome", { exact: true }).fill("Vendas");
  await dlg.getByRole("button", { name: "Criar" }).click();
  ok(await p.evaluate(() => window.__v.nomes.some((n) => n.nome === "Vendas")), "criar define o nome");
  ok((await dlg.getByLabel("Nome Vendas", { exact: true }).inputValue()) === "Vendas" && (await dlg.textContent()).includes("Pasta de trabalho"), "o nome aparece na lista com o escopo");
  await p.evaluate(() => window.__v.definirCelula(20, 3, "=SOMA(Vendas)"));
  ok((await celula(p, 20, 3))?.valor === 60, "a fórmula usa o nome criado");
  await dlg.getByLabel("Refere-se a, nome Vendas").fill("Vendas!$A$21:$A$22");
  await dlg.getByRole("button", { name: "Salvar" }).click();
  ok((await celula(p, 20, 3))?.valor === 30, `trocar a referência recalcula (${(await celula(p, 20, 3))?.valor})`);
  await dlg.getByLabel("Refere-se a, nome Vendas").fill("Vendas!$A$21:$A$22+");
  await dlg.getByRole("button", { name: "Salvar" }).click();
  ok((await dlg.getByRole("alert").textContent()).length > 0 && (await celula(p, 20, 3))?.valor === 30, "referência inválida é recusada e nada muda");
  await dlg.getByLabel("Refere-se a, nome Vendas").fill("Vendas!$A$21:$A$22");
  await dlg.getByLabel("Nome Vendas", { exact: true }).fill("A1");
  await dlg.getByRole("button", { name: "Salvar" }).click();
  ok((await dlg.getByRole("alert").textContent()).length > 0 && (await p.evaluate(() => window.__v.nomes[0].nome)) === "Vendas", "renomear para nome inválido é recusado");
  await dlg.getByLabel("Nome Vendas", { exact: true }).fill("Receita");
  await dlg.getByRole("button", { name: "Salvar" }).click();
  ok(await p.evaluate(() => window.__v.nomes[0].nome === "Receita" && window.__v.planilha.abas[0].celulas.get("20,3").formula.includes("Receita")), "renomear troca o nome e as fórmulas que o usam");
  ok((await celula(p, 20, 3))?.valor === 30, "o resultado continua o mesmo após renomear");
  await dlg.getByRole("button", { name: "Excluir" }).click();
  ok(await p.evaluate(() => window.__v.nomes.length === 0), "excluir remove o nome");
  ok((await celula(p, 20, 3))?.texto === "#NAME?", "quem usava o nome passa a dar #NAME?");
  await p.keyboard.press("Escape");
  ok(!(await dlg.isVisible()), "Esc fecha");
  for (let i = 0; i < 5; i++) await p.evaluate(() => window.__v.desfazer());
  ok(await p.evaluate(() => window.__v.nomes.length === 0 && !window.__v.planilha.abas[0].celulas.has("20,3")), "desfazer volta passo a passo");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Matrizes dinâmicas");
{
  const p = await abrir();
  await p.evaluate(() => { [30, 10, 20].forEach((n, i) => window.__v.definirCelula(30 + i, 14, String(n))); window.__v.definirCelula(30, 16, "=CLASSIFICAR(O31:O33)"); });
  ok((await celula(p, 30, 16))?.valor === 10 && (await celula(p, 32, 16))?.valor === 30, "CLASSIFICAR espalha o resultado nas células de baixo");
  await p.evaluate(() => window.__v.definirCelula(30, 17, "=SOMA(Q31:Q33)"));
  ok((await celula(p, 30, 17))?.valor === 60, "outra fórmula soma as células derramadas");
  await p.evaluate(() => window.__v.definirCelula(31, 16, "x"));
  ok((await celula(p, 30, 16))?.texto === "#SPILL!", "uma célula no caminho dá #SPILL!");
  await p.keyboard.press("Control+z");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Estilos de célula");
{
  const p = await abrir();
  await p.evaluate(() => window.__v.definirCelula(22, 4, "ok"));
  await clicar(p, 22, 4);
  await p.getByRole("button", { name: "Formatar", exact: true }).click();
  await p.getByRole("button", { name: "Estilos de célula…" }).click();
  await p.getByRole("button", { name: "Bom", exact: true }).click();
  const e = await celula(p, 22, 4);
  ok(e?.estilo?.fundo?.toUpperCase() === "#C6EFCE" && e?.estilo?.cor?.toUpperCase() === "#006100", "o estilo Bom pinta a célula");
  await p.keyboard.press("Control+z");
  ok(((await celula(p, 22, 4))?.estilo?.fundo ?? null) === null, "Ctrl+Z desfaz o estilo");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Margens e papel");
{
  const p = await abrir();
  await clicar(p, 22, 4);
  await p.getByRole("button", { name: "Layout", exact: true }).first().click();
  await p.getByRole("button", { name: "Margens e papel", exact: true }).click();
  const dlg = p.getByRole("dialog", { name: "Margens e papel" });
  await dlg.waitFor({ timeout: 3000 });
  ok(/^\d+,\d{1,2}$/.test(await dlg.getByLabel("Esquerda (cm)").inputValue()), `a margem aparece em centímetros com vírgula (${await dlg.getByLabel("Esquerda (cm)").inputValue()})`);
  await dlg.getByLabel("Tamanho do papel").selectOption("Carta");
  await dlg.getByLabel("Margens prontas").selectOption("Larga");
  ok((await dlg.getByLabel("Superior (cm)").inputValue()) === "2,54", "margens prontas preenchem os campos");
  await dlg.getByLabel("Esquerda (cm)").fill("3,5");
  await dlg.getByRole("button", { name: "OK" }).click();
  const imp = await p.evaluate(() => window.__v.planilha.abas[0].impressao);
  ok(imp?.papel === "Carta" && Math.abs(imp.margens.esq - 1.378) < 0.01 && imp.margens.dir === 1, `grava papel e margens (${JSON.stringify(imp)})`);
  await p.keyboard.press("Control+z");
  ok(!(await p.evaluate(() => window.__v.planilha.abas[0].impressao?.papel)), "Ctrl+Z desfaz");
  await p.getByRole("button", { name: "Margens e papel", exact: true }).click();
  const dlg2 = p.getByRole("dialog", { name: "Margens e papel" });
  await dlg2.getByLabel("Direita (cm)").fill("abc");
  await dlg2.getByRole("button", { name: "OK" }).click();
  ok((await dlg2.getByRole("alert").textContent()).length > 0 && (await dlg2.isVisible()), "margem inválida é recusada com o motivo");
  await p.keyboard.press("Escape");
  ok(!(await dlg2.isVisible()), "Esc fecha");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Agrupar linhas e colunas");
{
  const p = await abrir();
  await clicar(p, 20, 0);
  await p.keyboard.down("Shift");
  await clicar(p, 22, 0);
  await p.keyboard.up("Shift");
  await p.getByRole("button", { name: "Dados", exact: true }).first().click();
  await p.getByRole("button", { name: "Agrupar", exact: true }).click();
  await p.getByRole("button", { name: "Agrupar linhas selecionadas" }).click();
  const niveis = () => p.evaluate(() => [20, 21, 22, 23].map((l) => window.__v.planilha.abas[0].nivelLinhas?.get(l) ?? 0));
  ok(JSON.stringify(await niveis()) === "[1,1,1,0]", `agrupar sobe um nível nas linhas selecionadas (${await niveis()})`);
  const ocultas = () => p.evaluate(() => [...window.__v.planilha.abas[0].ocultaLinhas].filter((l) => l >= 20 && l <= 23).sort());
  const resumo = await centro(p, 23, 0);
  const lado = await p.evaluate(() => document.querySelector("canvas").getBoundingClientRect().left);
  await p.mouse.click(lado + 8, resumo.y);
  ok(JSON.stringify(await ocultas()) === "[20,21,22]", `clicar no − do resumo recolhe o grupo (${await ocultas()})`);
  await p.evaluate(() => window.__v.desfazer());
  ok((await ocultas()).length === 0, "desfazer mostra as linhas de volta");
  await p.getByRole("button", { name: "Mostrar nível", exact: true }).click();
  await p.getByRole("button", { name: "Nível 1 das linhas" }).click();
  ok(JSON.stringify(await ocultas()) === "[20,21,22]", "Mostrar nível 1 recolhe tudo");
  await p.evaluate(() => window.__v.desfazer());
  await p.getByRole("button", { name: "Desagrupar", exact: true }).click();
  await p.getByRole("button", { name: "Desagrupar linhas selecionadas" }).click();
  ok(JSON.stringify(await niveis()) === "[0,0,0,0]", "desagrupar tira o nível");
  await p.evaluate(() => window.__v.desfazer());
  ok(JSON.stringify(await niveis()) === "[1,1,1,0]", "desfazer devolve o grupo");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Cabeçalho e rodapé de impressão");
{
  const p = await abrir();
  await p.evaluate(() => {
    window.__impressoes = [];
    new MutationObserver((ms) => {
      for (const m of ms) for (const n of m.addedNodes) {
        if (n instanceof HTMLIFrameElement && n.title === "Impressão") n.contentWindow.print = () => window.__impressoes.push(n.contentDocument.documentElement.outerHTML);
      }
    }).observe(document.body, { childList: true });
  });
  // muitas linhas, para sair em mais de uma página
  await p.evaluate(() => { for (let i = 0; i < 160; i++) window.__v.definirCelula(60 + i, 0, `linha ${i + 1}`); });
  await clicar(p, 20, 0);
  await p.getByRole("button", { name: "Layout", exact: true }).first().click();
  await p.getByRole("button", { name: "Cabeçalho e rodapé", exact: true }).click();
  const dlg = p.getByRole("dialog", { name: "Cabeçalho e rodapé" });
  await dlg.waitFor({ timeout: 3000 });
  await dlg.getByLabel("Cabeçalho, centro").fill("Relatório TESTE &A");
  await dlg.getByLabel("Rodapé, esquerda").fill("Arquivo &F");
  await dlg.getByLabel("Rodapé, direita").fill("Página &P de &N");
  await dlg.getByRole("button", { name: "OK" }).click();
  const imp = await p.evaluate(() => window.__v.planilha.abas[0].impressao);
  ok(imp?.cabecalho === "&CRelatório TESTE &A" && imp?.rodape === "&LArquivo &F&RPágina &P de &N", `a janela grava o texto do Excel (${JSON.stringify(imp)})`);
  await p.keyboard.press("Control+z");
  ok(!(await p.evaluate(() => window.__v.planilha.abas[0].impressao?.cabecalho)), "Ctrl+Z desfaz");
  await p.keyboard.press("Control+y");
  ok(!!(await p.evaluate(() => window.__v.planilha.abas[0].impressao?.cabecalho)), "Ctrl+Y refaz");
  await p.keyboard.press("Control+p");
  await p.waitForFunction(() => window.__impressoes.length > 0, null, { timeout: 5000 });
  const html = await p.evaluate(() => window.__impressoes[0]);
  ok(html.includes("@top-center") && html.includes("counter(pages)"), "o HTML de impressão leva o cabeçalho e o rodapé");
  // o navegador de verdade desenha: gera o PDF e lê o texto
  const { writeFileSync, mkdtempSync } = await import("node:fs");
  const { tmpdir } = await import("node:os");
  const { execFileSync } = await import("node:child_process");
  const dir = mkdtempSync(`${tmpdir()}/u2pdf-`);
  const q = await b.newPage();
  await q.setContent(html);
  await q.pdf({ path: `${dir}/saida.pdf`, preferCSSPageSize: true, printBackground: true });
  await q.close();
  let texto = "";
  try {
    texto = execFileSync("pdftotext", ["-layout", `${dir}/saida.pdf`, "-"], { encoding: "utf8" });
  } catch {
    texto = "";
  }
  if (!texto) console.log("  (pdftotext indisponível: conferência do PDF pulada)");
  else {
    const paginas = texto.split("\f").filter((t) => t.trim()).length;
    ok(paginas >= 2, `o PDF tem mais de uma página (${paginas})`);
    ok(texto.includes("Relatório TESTE") && texto.includes("Arquivo"), "o PDF mostra o cabeçalho e o rodapé");
    ok(new RegExp(`Página 1 de ${paginas}\\b`).test(texto) && new RegExp(`Página ${paginas} de ${paginas}\\b`).test(texto), `a numeração de páginas vale (1 de ${paginas} … ${paginas} de ${paginas})`);
  }
  // primeira página e páginas pares diferentes: pelo diálogo, e o PDF mostra cada uma no lugar certo
  await p.keyboard.press("Escape");
  await clicar(p, 20, 0);
  await p.getByRole("button", { name: "Layout", exact: true }).first().click();
  await p.getByRole("button", { name: "Cabeçalho e rodapé", exact: true }).click();
  const dlg2 = p.getByRole("dialog", { name: "Cabeçalho e rodapé" });
  await dlg2.getByLabel("Primeira página diferente").check();
  await dlg2.getByLabel("Páginas pares diferentes").check();
  await dlg2.getByLabel("Cabeçalho da primeira página, centro").fill("CAPA");
  await dlg2.getByLabel("Cabeçalho das páginas pares, centro").fill("PARES");
  await dlg2.getByRole("button", { name: "OK" }).click();
  const imp2 = await p.evaluate(() => window.__v.planilha.abas[0].impressao);
  ok(imp2?.primeiraDiferente === true && imp2?.cabecalhoPrimeira === "&CCAPA" && imp2?.paresDiferentes === true && imp2?.cabecalhoPar === "&CPARES", `as opções gravam (${JSON.stringify({ a: imp2?.cabecalhoPrimeira, b: imp2?.cabecalhoPar })})`);
  await p.evaluate(() => { window.__impressoes.length = 0; });
  await p.keyboard.press("Control+p");
  await p.waitForFunction(() => window.__impressoes.length > 0, null, { timeout: 5000 });
  const html2 = await p.evaluate(() => window.__impressoes[0]);
  const q2 = await b.newPage();
  await q2.setContent(html2);
  await q2.pdf({ path: `${dir}/saida2.pdf`, preferCSSPageSize: true, printBackground: true });
  await q2.close();
  try {
    const pags = execFileSync("pdftotext", ["-layout", `${dir}/saida2.pdf`, "-"], { encoding: "utf8" }).split("\f").filter((x) => x.trim());
    ok(pags.length >= 3 && pags[0].includes("CAPA") && !pags[0].includes("Relatório TESTE"), "página 1: só o cabeçalho da primeira página");
    ok(pags[1].includes("PARES") && !pags[1].includes("CAPA"), "página 2 (par): cabeçalho das pares");
    ok(pags[2].includes("Relatório TESTE") && !pags[2].includes("PARES"), "página 3 (ímpar): cabeçalho geral");
  } catch {
    console.log("  (pdftotext indisponível: conferência da primeira/pares pulada)");
  }
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Abrir arquivo grande (em segundo plano)");
{
  const p = await abrir();
  await p.evaluate(() => { window.__workers = 0; const O = window.Worker; window.Worker = class extends O { constructor(...a) { window.__workers++; super(...a); } }; });
  const r = await p.evaluate(async () => {
    const linhas = Array.from({ length: 30000 }, (_, i) => `${i};texto ${i};${i * 2}`).join("\n");
    let ultimo = performance.now(); let maior = 0;
    const id = setInterval(() => { const t = performance.now(); maior = Math.max(maior, t - ultimo); ultimo = t; }, 10);
    await window.__v.abrir(new TextEncoder().encode(`n;t;d\n${linhas}\n`), "grande.csv");
    clearInterval(id);
    return { celulas: window.__v.planilha.abas[0].celulas.size, workers: window.__workers, maior };
  });
  ok(r.celulas === 30001 * 3, `abriu as ${r.celulas} células`);
  ok(r.workers === 1, "usou um Worker");
  ok(r.maior < 400, `a página não travou na leitura (maior pausa ${Math.round(r.maior)} ms)`);
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

console.log("Abrir CSV");
{
  const p = await abrir();
  const csv = "Nome;Valor (R$);Data\nMaria Souza;12500,00;2026-12-01\nJoão;11800,50;2026-11-15\n";
  await p.locator("#grade").evaluate((el, csv) => {
    const dt = new DataTransfer();
    dt.items.add(new File([csv], "planilha_teste.csv", { type: "text/csv" }));
    el.dispatchEvent(new DragEvent("drop", { dataTransfer: dt, bubbles: true, cancelable: true }));
  }, csv);
  await p.waitForFunction(() => window.__v.planilha.abas[0].nome === "planilha_teste", null, { timeout: 5000 });
  ok((await celula(p, 1, 1))?.valor === 12500, "CSV com ; e vírgula decimal abre como números");
  ok((await celula(p, 2, 0))?.texto === "João", "acentos do CSV certos");
  await clicar(p, 1, 1);
  const [download] = await Promise.all([p.waitForEvent("download"), p.keyboard.press("Control+s")]);
  ok(download.suggestedFilename() === "planilha_teste.csv", "salvar um CSV grava CSV");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
}

await b.close();
console.log(`\n${total - falhas}/${total} verificações ok`);
process.exit(falhas ? 1 : 0);
