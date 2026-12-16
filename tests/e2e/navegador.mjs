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
  ok(await p.evaluate(() => document.querySelector("input:not([type=color])")?.style.display === "block"), "F2 abre o editor");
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
  await p.getByRole("button", { name: "Inserir linha" }).click();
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

await b.close();
console.log(`\n${total - falhas}/${total} verificações ok`);
process.exit(falhas ? 1 : 0);
