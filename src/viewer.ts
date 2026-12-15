import { chave, type Aba, type Celula, type Estilo, type Planilha } from "./model";
import { criarCarregando, type Carregando, type OpcoesCarregando } from "./carregando";
import { copiarTexto } from "./clipboard";
import { criarFaixa, type Faixa } from "./faixa";
import { aplicarVariaveis, corContraste, legivelNoFundo, resolverTema, TEMAS, v, type NomeTema, type OpcaoTema, type Tema } from "./tema";
import { quebrarTexto, textoDeNumero } from "./texto";
import { limitarZoom, proximoZoom } from "./zoom";
import { divisaProxima, larguraIdeal, tamanhoArrastado } from "./redimensionar";
import { indiceParaColuna, lerXlsx, type OpcoesLeitura } from "./xlsx";

export interface OpcoesVisualizador extends OpcoesLeitura {
  /** Mostra a barra com o endereço e o conteúdo da célula selecionada. Padrão: sim. */
  barraDeFormula?: boolean;
  /** Mostra as abas embaixo. Padrão: sim. */
  abas?: boolean;
  /** Mostra a faixa de ferramentas (Início e Exibir) no alto. Padrão: não. */
  faixa?: boolean;
  /** "claro", "escuro" ou "auto" (segue o sistema). Padrão: "claro". */
  tema?: OpcaoTema;
  /** Tela de carregamento ao abrir arquivo: ligada por padrão; `false` desliga; objeto personaliza. */
  carregando?: boolean | OpcoesCarregando;
}

const LARG_CAB_PADRAO = 46;
const ALT_CAB_PADRAO = 24;
const PX = 96 / 72;

interface Geometria {
  x: number[]; // início de cada coluna (px, sem cabeçalho); x[n] = total
  y: number[];
}

function acumular(n: number, tam: (i: number) => number): number[] {
  const out = new Array<number>(n + 1);
  out[0] = 0;
  for (let i = 0; i < n; i++) out[i + 1] = out[i]! + tam(i);
  return out;
}

/** Primeiro índice i com pos[i+1] > valor. */
function buscar(pos: number[], valor: number): number {
  let lo = 0;
  let hi = pos.length - 2;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (pos[mid + 1]! > valor) hi = mid;
    else lo = mid + 1;
  }
  return lo;
}

function fonteCss(est: Estilo): string {
  return `${est.italico ? "italic " : ""}${est.negrito ? "bold " : ""}${est.tamanho * PX}px "${est.fonte}", Calibri, Arial, sans-serif`;
}

export class VisualizadorPlanilha {
  readonly #raiz: HTMLElement;
  readonly #opcoes: OpcoesVisualizador;
  readonly #canvas: HTMLCanvasElement;
  readonly #rolagem: HTMLDivElement;
  readonly #espaco: HTMLDivElement;
  readonly #endereco: HTMLSpanElement;
  readonly #conteudo: HTMLSpanElement;
  readonly #barraAbas: HTMLDivElement;
  readonly #observador: ResizeObserver;
  #planilha: Planilha | null = null;
  #abaAtual = 0;
  #geo: Geometria = { x: [0], y: [0] };
  #sel: { l: number; c: number } | null = null;
  #quadro = 0;
  #lc = LARG_CAB_PADRAO;
  #ac = ALT_CAB_PADRAO;
  #zoom = 1;
  #t: Tema = TEMAS.claro;
  #nomeTema: NomeTema = "claro";
  readonly #carregando: Carregando | null;
  /** Colunas que a pessoa redimensionou à mão: o texto delas fica na célula, sem se espalhar pelas vizinhas. */
  readonly #colunasRecolhidas = new WeakMap<Aba, Set<number>>();
  #grade: boolean | null = null;
  #cabecalhos = true;
  #barraVisivel = true;
  readonly #barra: HTMLDivElement;
  readonly #faixa: Faixa | null;
  #arraste: { tipo: "col" | "lin"; indice: number; inicio: number; tamanho: number } | null = null;

  constructor(container: HTMLElement, opcoes: OpcoesVisualizador = {}) {
    this.#opcoes = opcoes;
    this.#raiz = container;
    this.#nomeTema = resolverTema(opcoes.tema, typeof matchMedia === "function" && matchMedia("(prefers-color-scheme: dark)").matches);
    this.#t = TEMAS[this.#nomeTema];
    aplicarVariaveis(container, this.#t);
    this.#carregando = opcoes.carregando === false ? null : criarCarregando(typeof opcoes.carregando === "object" ? opcoes.carregando : {});
    container.replaceChildren();
    Object.assign(container.style, { display: "flex", flexDirection: "column", overflow: "hidden", position: "relative", background: v("fundo"), color: v("barraTexto"), font: "12px system-ui, sans-serif" });

    const barra = document.createElement("div");
    this.#barra = barra;
    Object.assign(barra.style, { display: opcoes.barraDeFormula === false ? "none" : "flex", gap: "8px", alignItems: "center", padding: "4px 8px", borderBottom: `1px solid ${v("borda")}`, background: v("barraBg"), color: v("barraTexto"), minHeight: "24px" });
    this.#endereco = document.createElement("span");
    Object.assign(this.#endereco.style, { minWidth: "56px", fontWeight: "600", borderRight: `1px solid ${v("borda")}`, paddingRight: "8px" });
    this.#conteudo = document.createElement("span");
    Object.assign(this.#conteudo.style, { overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", flex: "1" });
    barra.append(this.#endereco, this.#conteudo);

    const area = document.createElement("div");
    Object.assign(area.style, { position: "relative", flex: "1", minHeight: "0" });
    this.#canvas = document.createElement("canvas");
    Object.assign(this.#canvas.style, { position: "absolute", inset: "0", width: "100%", height: "100%" });
    this.#rolagem = document.createElement("div");
    Object.assign(this.#rolagem.style, { position: "absolute", inset: "0", overflow: "auto" });
    this.#espaco = document.createElement("div");
    this.#rolagem.append(this.#espaco);
    area.append(this.#canvas, this.#rolagem);

    this.#barraAbas = document.createElement("div");
    Object.assign(this.#barraAbas.style, { display: opcoes.abas === false ? "none" : "flex", gap: "2px", padding: "0 6px", borderTop: `1px solid ${v("borda")}`, background: v("abasBg"), overflowX: "auto" });

    this.#faixa = opcoes.faixa
      ? criarFaixa({
          copiar: () => void this.copiarSelecao(),
          ajustarColunas: () => this.ajustarColunas(),
          ajustarLinhas: () => this.ajustarLinhas(),
          zoomMais: () => this.definirZoom(proximoZoom(this.#zoom, 1)),
          zoomMenos: () => this.definirZoom(proximoZoom(this.#zoom, -1)),
          zoom100: () => this.definirZoom(1),
          alternarGrade: () => this.alternarGrade(),
          alternarCabecalhos: () => this.alternarCabecalhos(),
          alternarBarraDeFormula: () => this.alternarBarraDeFormula(),
          alternarCongelar: () => this.alternarCongelar(),
          alternarTema: () => this.definirTema(this.#nomeTema === "escuro" ? "claro" : "escuro"),
        })
      : null;
    if (this.#faixa) container.append(this.#faixa.el);
    container.append(barra, area, this.#barraAbas);
    if (this.#carregando) container.append(this.#carregando.el);
    this.#rolagem.addEventListener("scroll", () => this.#agendar());
    this.#rolagem.addEventListener("pointerdown", (e) => this.#apertar(e));
    this.#rolagem.addEventListener("pointermove", (e) => this.#mover(e));
    this.#rolagem.addEventListener("pointerup", (e) => this.#soltar(e));
    this.#rolagem.addEventListener("dblclick", (e) => this.#duploClique(e));
    this.#observador = new ResizeObserver(() => this.#agendar());
    this.#observador.observe(area);
    this.#atualizarFaixa();
  }

  /** Abre a partir dos bytes de um .xlsx. Mostra a tela de carregamento enquanto lê. */
  async abrir(bytes: Uint8Array | ArrayBuffer): Promise<void> {
    const b = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    this.mostrarCarregando();
    try {
      // cede o quadro para a tela de carregamento aparecer antes da leitura (que trava a página)
      await new Promise<void>((ok) => setTimeout(ok, 30));
      this.definirPlanilha(lerXlsx(b, this.#opcoes));
    } finally {
      this.ocultarCarregando();
    }
  }

  /** Mostra a tela de carregamento. `progresso`: 0 a 1, ou omitido para barra sem fim. */
  mostrarCarregando(rotulo?: string, progresso?: number | null): void {
    this.#carregando?.mostrar(rotulo, progresso);
  }

  ocultarCarregando(): void {
    this.#carregando?.ocultar();
  }

  get tema(): NomeTema {
    return this.#nomeTema;
  }

  definirTema(nome: NomeTema): void {
    if (nome === this.#nomeTema) return;
    this.#nomeTema = nome;
    this.#t = TEMAS[nome];
    aplicarVariaveis(this.#raiz, this.#t);
    this.#atualizarFaixa();
    this.#agendar();
  }

  definirPlanilha(p: Planilha): void {
    this.#planilha = p;
    this.#abaAtual = 0;
    this.#montarAbas();
    this.#trocarAba(0);
  }

  destruir(): void {
    this.#observador.disconnect();
    cancelAnimationFrame(this.#quadro);
    this.#raiz.replaceChildren();
  }

  get #aba(): Aba | null {
    return this.#planilha?.abas[this.#abaAtual] ?? null;
  }

  #montarAbas(): void {
    this.#barraAbas.replaceChildren();
    (this.#planilha?.abas ?? []).forEach((a, i) => {
      const b = document.createElement("button");
      b.textContent = a.nome;
      b.dataset.aba = String(i);
      Object.assign(b.style, { border: "none", padding: "5px 14px", cursor: "pointer", background: "transparent", color: v("abaTexto"), font: "inherit" });
      b.addEventListener("click", () => this.#trocarAba(i));
      this.#barraAbas.append(b);
    });
  }

  #trocarAba(i: number): void {
    this.#abaAtual = i;
    const aba = this.#aba;
    for (const b of Array.from(this.#barraAbas.children) as HTMLElement[]) {
      const ativa = b.dataset.aba === String(i);
      b.style.background = ativa ? v("abaAtivaBg") : "transparent";
      b.style.fontWeight = ativa ? "600" : "400";
      b.style.color = ativa ? v("selecao") : v("abaTexto");
      b.style.borderBottom = ativa ? `2px solid ${v("selecao")}` : "2px solid transparent";
    }
    this.#sel = null;
    this.#atualizarBarra();
    if (aba) this.#montarGeometria(aba);
    this.#rolagem.scrollTo(0, 0);
    this.#agendar();
  }

  get #cw(): number {
    return this.#rolagem.clientWidth / this.#zoom;
  }

  get #ch(): number {
    return this.#rolagem.clientHeight / this.#zoom;
  }

  #montarGeometria(aba: Aba): void {
    const nl = Math.max(aba.linhas + 20, 60);
    const nc = Math.max(aba.colunas + 5, 26);
    this.#geo = {
      x: acumular(nc, (c) => (aba.ocultaColunas.has(c) ? 0 : (aba.largurasColunas.get(c) ?? aba.larguraPadrao))),
      y: acumular(nl, (l) => (aba.ocultaLinhas.has(l) ? 0 : (aba.alturasLinhas.get(l) ?? aba.alturaPadrao))),
    };
    this.#espaco.style.width = `${(this.#lc + this.#geo.x[nc]!) * this.#zoom}px`;
    this.#espaco.style.height = `${(this.#ac + this.#geo.y[nl]!) * this.#zoom}px`;
  }

  /** Divisas visíveis nos cabeçalhos, em px na tela, para achar onde o mouse pode arrastar. */
  #divisaSob(e: PointerEvent): { tipo: "col" | "lin"; indice: number } | null {
    const aba = this.#aba;
    if (!aba) return null;
    const r = this.#rolagem.getBoundingClientRect();
    const px = (e.clientX - r.left) / this.#zoom;
    const py = (e.clientY - r.top) / this.#zoom;
    if (px < 0 || py < 0 || px > this.#cw || py > this.#ch) return null;
    const { x, y } = this.#geo;
    const sx = this.#rolagem.scrollLeft / this.#zoom;
    const sy = this.#rolagem.scrollTop / this.#zoom;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    if (py < this.#ac && px >= this.#lc) {
      const bordas: Array<{ indice: number; pos: number; tamanho: number }> = [];
      for (let c = 0; c < x.length - 1; c++) {
        const pos = this.#lc + x[c + 1]! - (c < fc ? 0 : sx);
        if (c >= fc && pos < this.#lc + x[fc]!) continue;
        if (pos > px + 20) break;
        bordas.push({ indice: c, pos, tamanho: x[c + 1]! - x[c]! });
      }
      const d = divisaProxima(bordas, px);
      return d ? { tipo: "col", indice: d.indice } : null;
    }
    if (px < this.#lc && py >= this.#ac) {
      const bordas: Array<{ indice: number; pos: number; tamanho: number }> = [];
      for (let l = 0; l < y.length - 1; l++) {
        const pos = this.#ac + y[l + 1]! - (l < fr ? 0 : sy);
        if (l >= fr && pos < this.#ac + y[fr]!) continue;
        if (pos > py + 20) break;
        bordas.push({ indice: l, pos, tamanho: y[l + 1]! - y[l]! });
      }
      const d = divisaProxima(bordas, py);
      return d ? { tipo: "lin", indice: d.indice } : null;
    }
    return null;
  }

  #mover(e: PointerEvent): void {
    const aba = this.#aba;
    if (this.#arraste && aba) {
      const a = this.#arraste;
      const atual = a.tipo === "col" ? e.clientX : e.clientY;
      const novo = tamanhoArrastado(a.tamanho, (atual - a.inicio) / this.#zoom);
      (a.tipo === "col" ? aba.largurasColunas : aba.alturasLinhas).set(a.indice, novo);
      if (a.tipo === "col") {
        const marcadas = this.#colunasRecolhidas.get(aba) ?? new Set<number>();
        marcadas.add(a.indice);
        this.#colunasRecolhidas.set(aba, marcadas);
      }
      this.#montarGeometria(aba);
      this.#agendar();
      return;
    }
    const d = this.#divisaSob(e);
    this.#rolagem.style.cursor = d ? (d.tipo === "col" ? "col-resize" : "row-resize") : "default";
  }

  #soltar(e: PointerEvent): void {
    if (!this.#arraste) return;
    this.#arraste = null;
    if (this.#rolagem.hasPointerCapture(e.pointerId)) this.#rolagem.releasePointerCapture(e.pointerId);
  }

  #apertar(e: PointerEvent): void {
    const aba = this.#aba;
    const d = this.#divisaSob(e);
    if (d && aba && e.button === 0) {
      const { x, y } = this.#geo;
      this.#arraste = {
        tipo: d.tipo,
        indice: d.indice,
        inicio: d.tipo === "col" ? e.clientX : e.clientY,
        tamanho: d.tipo === "col" ? x[d.indice + 1]! - x[d.indice]! : y[d.indice + 1]! - y[d.indice]!,
      };
      this.#rolagem.setPointerCapture(e.pointerId);
      e.preventDefault();
      return;
    }
    this.#clicar(e);
  }

  #ajustarColuna(aba: Aba, planilha: Planilha, ctx: CanvasRenderingContext2D, coluna: number): void {
    const ancoras = new Set(aba.mesclagens.map((m) => chave(m.l1, m.c1)));
    this.#colunasRecolhidas.get(aba)?.delete(coluna);
    const medidas: number[] = [];
    for (const [k, cel] of aba.celulas) {
      const [l, c] = k.split(",").map(Number) as [number, number];
      if (c !== coluna || cel.texto === "" || ancoras.has(chave(l, c))) continue;
      const est = planilha.estilos[cel.estilo];
      if (!est) continue;
      ctx.font = fonteCss(est);
      medidas.push(Math.max(...cel.texto.split("\n").map((t) => ctx.measureText(t).width)));
    }
    if (medidas.length) aba.largurasColunas.set(coluna, larguraIdeal(medidas));
    else aba.largurasColunas.delete(coluna);
  }

  #ajustarLinha(aba: Aba, planilha: Planilha, ctx: CanvasRenderingContext2D, linha: number): void {
    const ancoras = new Set(aba.mesclagens.map((m) => chave(m.l1, m.c1)));
    const largCol = (c: number): number => aba.largurasColunas.get(c) ?? aba.larguraPadrao;
    let maior = aba.alturaPadrao;
    for (const [k, cel] of aba.celulas) {
      const [l, c] = k.split(",").map(Number) as [number, number];
      if (l !== linha || cel.texto === "" || ancoras.has(chave(l, c))) continue;
      const est = planilha.estilos[cel.estilo];
      if (!est) continue;
      ctx.font = fonteCss(est);
      const n = est.quebra ? quebrarTexto((t) => ctx.measureText(t).width, cel.texto, largCol(c) - 6).length : cel.texto.split("\n").length;
      maior = Math.max(maior, Math.ceil(est.tamanho * PX * 1.2 * n + 4));
    }
    if (maior === aba.alturaPadrao) aba.alturasLinhas.delete(linha);
    else aba.alturasLinhas.set(linha, maior);
  }

  /** Ajusta a largura de todas as colunas que têm conteúdo. */
  ajustarColunas(): void {
    const aba = this.#aba;
    const ctx = this.#canvas.getContext("2d");
    if (!aba || !this.#planilha || !ctx) return;
    for (let c = 0; c < aba.colunas; c++) this.#ajustarColuna(aba, this.#planilha, ctx, c);
    this.#montarGeometria(aba);
    this.#agendar();
  }

  /** Ajusta a altura de todas as linhas que têm conteúdo. */
  ajustarLinhas(): void {
    const aba = this.#aba;
    const ctx = this.#canvas.getContext("2d");
    if (!aba || !this.#planilha || !ctx) return;
    for (let l = 0; l < aba.linhas; l++) this.#ajustarLinha(aba, this.#planilha, ctx, l);
    this.#montarGeometria(aba);
    this.#agendar();
  }

  get zoom(): number {
    return this.#zoom;
  }

  /** Zoom em fração (1 = 100%), de 25% a 400%. */
  definirZoom(z: number): void {
    const novo = limitarZoom(z);
    if (novo === this.#zoom) return;
    const razao = novo / this.#zoom;
    this.#zoom = novo;
    const aba = this.#aba;
    if (aba) this.#montarGeometria(aba);
    this.#rolagem.scrollLeft *= razao;
    this.#rolagem.scrollTop *= razao;
    this.#atualizarFaixa();
    this.#agendar();
  }

  alternarGrade(): void {
    const atual = this.#grade ?? this.#aba?.mostrarGrade ?? true;
    this.#grade = !atual;
    this.#atualizarFaixa();
    this.#agendar();
  }

  alternarCabecalhos(): void {
    this.#cabecalhos = !this.#cabecalhos;
    this.#lc = this.#cabecalhos ? LARG_CAB_PADRAO : 0;
    this.#ac = this.#cabecalhos ? ALT_CAB_PADRAO : 0;
    const aba = this.#aba;
    if (aba) this.#montarGeometria(aba);
    this.#atualizarFaixa();
    this.#agendar();
  }

  alternarBarraDeFormula(): void {
    this.#barraVisivel = !this.#barraVisivel;
    this.#barra.style.display = this.#barraVisivel ? "flex" : "none";
    this.#atualizarFaixa();
    this.#agendar();
  }

  /** Congela as linhas acima e as colunas à esquerda da célula selecionada; se já houver painéis congelados, descongela. */
  alternarCongelar(): void {
    const aba = this.#aba;
    if (!aba) return;
    if (aba.congelarLinhas > 0 || aba.congelarColunas > 0) {
      aba.congelarLinhas = 0;
      aba.congelarColunas = 0;
    } else if (this.#sel) {
      aba.congelarLinhas = this.#sel.l;
      aba.congelarColunas = this.#sel.c;
    }
    this.#atualizarFaixa();
    this.#agendar();
  }

  /** Copia o conteúdo mostrado na célula selecionada. */
  async copiarSelecao(): Promise<void> {
    const aba = this.#aba;
    if (!aba || !this.#sel) return;
    const cel = aba.celulas.get(chave(this.#sel.l, this.#sel.c));
    try {
      await copiarTexto(cel?.texto ?? "");
    } catch {
      /* sem permissão para copiar: nada a fazer */
    }
  }

  #atualizarFaixa(): void {
    const aba = this.#aba;
    this.#faixa?.atualizar({
      zoom: this.#zoom,
      grade: this.#grade ?? aba?.mostrarGrade ?? true,
      cabecalhos: this.#cabecalhos,
      barraDeFormula: this.#barraVisivel,
      congelado: !!aba && (aba.congelarLinhas > 0 || aba.congelarColunas > 0),
      temSelecao: this.#sel !== null,
      escuro: this.#nomeTema === "escuro",
    });
  }

  /** Duplo clique na divisa: ajusta ao conteúdo (como no Excel). */
  #duploClique(e: MouseEvent): void {
    const aba = this.#aba;
    const planilha = this.#planilha;
    const ctx = this.#canvas.getContext("2d");
    const d = this.#divisaSob(e as PointerEvent);
    if (!d || !aba || !planilha || !ctx) return;
    this.#arraste = null;
    if (d.tipo === "col") this.#ajustarColuna(aba, planilha, ctx, d.indice);
    else this.#ajustarLinha(aba, planilha, ctx, d.indice);
    this.#montarGeometria(aba);
    this.#agendar();
  }

  #clicar(e: PointerEvent): void {
    const aba = this.#aba;
    if (!aba) return;
    const r = this.#rolagem.getBoundingClientRect();
    const px = (e.clientX - r.left) / this.#zoom;
    const py = (e.clientY - r.top) / this.#zoom;
    if (px < this.#lc || py < this.#ac || px > this.#cw || py > this.#ch) return;
    const { x, y } = this.#geo;
    const sx = this.#rolagem.scrollLeft / this.#zoom;
    const sy = this.#rolagem.scrollTop / this.#zoom;
    const fc = aba.congelarColunas;
    const fr = aba.congelarLinhas;
    const gx = px - this.#lc;
    const gy = py - this.#ac;
    const c = gx < x[fc]! ? buscar(x, gx) : buscar(x, gx + sx);
    const l = gy < y[fr]! ? buscar(y, gy) : buscar(y, gy + sy);
    // Dentro de uma mesclagem, a seleção vai para a célula de origem.
    const m = aba.mesclagens.find((mm) => l >= mm.l1 && l <= mm.l2 && c >= mm.c1 && c <= mm.c2);
    this.#sel = m ? { l: m.l1, c: m.c1 } : { l, c };
    this.#atualizarBarra();
    this.#agendar();
  }

  #atualizarBarra(): void {
    this.#atualizarFaixa();
    const aba = this.#aba;
    if (!this.#sel || !aba) {
      this.#endereco.textContent = "";
      this.#conteudo.textContent = "";
      return;
    }
    const cel = aba.celulas.get(chave(this.#sel.l, this.#sel.c));
    this.#endereco.textContent = `${indiceParaColuna(this.#sel.c)}${this.#sel.l + 1}`;
    this.#conteudo.textContent = cel ? (cel.valor === null ? "" : String(cel.valor)) : "";
  }

  #agendar(): void {
    cancelAnimationFrame(this.#quadro);
    this.#quadro = requestAnimationFrame(() => this.#desenhar());
  }

  #desenhar(): void {
    const aba = this.#aba;
    const planilha = this.#planilha;
    const area = this.#canvas.parentElement!;
    const dpr = window.devicePixelRatio || 1;
    const z = this.#zoom;
    const w = area.clientWidth / z;
    const h = area.clientHeight / z;
    if (this.#canvas.width !== Math.round(area.clientWidth * dpr) || this.#canvas.height !== Math.round(area.clientHeight * dpr)) {
      this.#canvas.width = Math.round(area.clientWidth * dpr);
      this.#canvas.height = Math.round(area.clientHeight * dpr);
    }
    const ctx = this.#canvas.getContext("2d");
    if (!ctx) return;
    ctx.setTransform(dpr * z, 0, 0, dpr * z, 0, 0);
    ctx.fillStyle = this.#t.fundo;
    ctx.fillRect(0, 0, w, h);
    if (!aba || !planilha) return;

    const larguraVisivel = this.#cw;
    const alturaVisivel = this.#ch;
    const sx = this.#rolagem.scrollLeft / z;
    const sy = this.#rolagem.scrollTop / z;
    const { x, y } = this.#geo;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const nCol = x.length - 1;
    const nLin = y.length - 1;
    const fx = (c: number): number => this.#lc + x[c]! - (c < fc ? 0 : sx);
    const fy = (l: number): number => this.#ac + y[l]! - (l < fr ? 0 : sy);

    const colIni = buscar(x, x[fc]! + sx);
    const colFim = Math.min(nCol - 1, buscar(x, sx + larguraVisivel));
    const linIni = buscar(y, y[fr]! + sy);
    const linFim = Math.min(nLin - 1, buscar(y, sy + alturaVisivel));

    const quadrantes: Array<{ l1: number; l2: number; c1: number; c2: number; clip: [number, number, number, number] }> = [
      { l1: linIni, l2: linFim, c1: colIni, c2: colFim, clip: [this.#lc + x[fc]!, this.#ac + y[fr]!, w, h] },
    ];
    if (fc > 0) quadrantes.push({ l1: linIni, l2: linFim, c1: 0, c2: fc - 1, clip: [this.#lc, this.#ac + y[fr]!, x[fc]!, h] });
    if (fr > 0) quadrantes.push({ l1: 0, l2: fr - 1, c1: colIni, c2: colFim, clip: [this.#lc + x[fc]!, this.#ac, w, y[fr]!] });
    if (fr > 0 && fc > 0) quadrantes.push({ l1: 0, l2: fr - 1, c1: 0, c2: fc - 1, clip: [this.#lc, this.#ac, x[fc]!, y[fr]!] });

    for (const q of quadrantes) {
      ctx.save();
      ctx.beginPath();
      ctx.rect(q.clip[0], q.clip[1], q.clip[2] - (q.clip[0] === this.#lc && q.clip[2] !== w ? 0 : 0), q.clip[3]);
      ctx.clip();
      this.#desenharRegiao(ctx, aba, planilha.estilos, q.l1, q.l2, q.c1, q.c2, fx, fy, larguraVisivel, alturaVisivel);
      ctx.restore();
    }

    // linhas de separação dos painéis congelados
    ctx.strokeStyle = this.#t.separador;
    ctx.lineWidth = 1;
    if (fc > 0) this.#linha(ctx, this.#lc + x[fc]!, this.#ac, this.#lc + x[fc]!, h);
    if (fr > 0) this.#linha(ctx, this.#lc, this.#ac + y[fr]!, w, this.#ac + y[fr]!);

    if (this.#cabecalhos) this.#desenharCabecalhos(ctx, aba, w, h, fx, fy, colIni, colFim, linIni, linFim, fc, fr);
    this.#desenharSelecao(ctx, aba, fx, fy);
  }

  #linha(ctx: CanvasRenderingContext2D, x1: number, y1: number, x2: number, y2: number): void {
    ctx.beginPath();
    ctx.moveTo(Math.round(x1) + 0.5, Math.round(y1) + 0.5);
    ctx.lineTo(Math.round(x2) + 0.5, Math.round(y2) + 0.5);
    ctx.stroke();
  }

  #desenharRegiao(
    ctx: CanvasRenderingContext2D, aba: Aba, estilos: Estilo[], l1: number, l2: number, c1: number, c2: number,
    fx: (c: number) => number, fy: (l: number) => number, larguraVisivel: number, alturaVisivel: number,
  ): void {
    const { x, y } = this.#geo;
    const larg = (c: number): number => x[c + 1]! - x[c]!;
    const alt = (l: number): number => y[l + 1]! - y[l]!;

    // 1) fundos
    const cobertas = new Set<string>();
    const ancoras = new Map<string, (typeof aba.mesclagens)[number]>();
    for (const m of aba.mesclagens) {
      ancoras.set(chave(m.l1, m.c1), m);
      for (let l = m.l1; l <= m.l2; l++) for (let c = m.c1; c <= m.c2; c++) if (l !== m.l1 || c !== m.c1) cobertas.add(chave(l, c));
    }
    const retangulo = (l: number, c: number): { x: number; y: number; w: number; h: number } => {
      const m = ancoras.get(chave(l, c));
      const lf = m ? m.l2 : l;
      const cf = m ? m.c2 : c;
      return { x: fx(c), y: fy(l), w: x[cf + 1]! - x[c]!, h: y[lf + 1]! - y[l]! };
    };

    // mesclagens que começam fora da região mas entram nela também precisam ser desenhadas
    const lista: Array<{ l: number; c: number }> = [];
    for (let l = l1; l <= l2; l++) for (let c = c1; c <= c2; c++) lista.push({ l, c });
    for (const m of aba.mesclagens) {
      const dentro = m.l1 >= l1 && m.l1 <= l2 && m.c1 >= c1 && m.c1 <= c2;
      if (!dentro && m.l2 >= l1 && m.l1 <= l2 && m.c2 >= c1 && m.c1 <= c2) lista.push({ l: m.l1, c: m.c1 });
    }

    for (const { l, c } of lista) {
      if (cobertas.has(chave(l, c))) continue;
      const cel = aba.celulas.get(chave(l, c));
      const est = cel ? estilos[cel.estilo] : undefined;
      if (est?.fundo) {
        const r = retangulo(l, c);
        ctx.fillStyle = est.fundo;
        ctx.fillRect(r.x, r.y, r.w, r.h);
      }
    }

    // 2) grade (só onde não há fundo próprio)
    if (this.#grade ?? aba.mostrarGrade) {
      ctx.strokeStyle = this.#t.grade;
      ctx.lineWidth = 1;
      ctx.beginPath();
      for (let c = c1; c <= c2 + 1; c++) {
        const px = Math.round(fx(c)) + 0.5;
        ctx.moveTo(px, fy(l1));
        ctx.lineTo(px, fy(l2 + 1));
      }
      for (let l = l1; l <= l2 + 1; l++) {
        const py = Math.round(fy(l)) + 0.5;
        ctx.moveTo(fx(c1), py);
        ctx.lineTo(fx(c2 + 1), py);
      }
      ctx.stroke();
      // apaga a grade dentro de mesclagens
      for (const m of aba.mesclagens) {
        const r = retangulo(m.l1, m.c1);
        const cel = aba.celulas.get(chave(m.l1, m.c1));
        ctx.fillStyle = (cel && estilos[cel.estilo]?.fundo) || this.#t.fundo;
        ctx.fillRect(r.x + 1, r.y + 1, r.w - 1, r.h - 1);
      }
    }

    // 3) texto
    for (const { l, c } of lista) {
      if (cobertas.has(chave(l, c))) continue;
      const cel = aba.celulas.get(chave(l, c));
      if (!cel || cel.texto === "") continue;
      const est = estilos[cel.estilo];
      if (!est) continue;
      const r = retangulo(l, c);
      this.#texto(ctx, aba, cel, est, r, l, c, !ancoras.has(chave(l, c)), larg, larguraVisivel, fx, c2);
    }

    // 4) bordas
    for (const { l, c } of lista) {
      if (cobertas.has(chave(l, c))) continue;
      const cel = aba.celulas.get(chave(l, c));
      const est = cel ? estilos[cel.estilo] : undefined;
      if (!est) continue;
      const b = est.bordas;
      if (!b.esq && !b.dir && !b.cima && !b.baixo) continue;
      const r = retangulo(l, c);
      if (b.esq) this.#borda(ctx, b.esq, r.x, r.y, r.x, r.y + r.h);
      if (b.dir) this.#borda(ctx, b.dir, r.x + r.w, r.y, r.x + r.w, r.y + r.h);
      if (b.cima) this.#borda(ctx, b.cima, r.x, r.y, r.x + r.w, r.y);
      if (b.baixo) this.#borda(ctx, b.baixo, r.x, r.y + r.h, r.x + r.w, r.y + r.h);
    }
    void alt;
    void alturaVisivel;
  }

  /** Cor do texto: a do arquivo; se for "automática", preta no claro e clara no escuro (ou a que contrasta com o fundo da célula). */
  #corDoTexto(est: Estilo): string {
    if (!est.corAutomatica) return est.fundo ? est.cor : legivelNoFundo(est.cor, this.#t.fundo);
    if (est.fundo) return corContraste(est.fundo);
    return this.#t.textoAuto;
  }

  #borda(ctx: CanvasRenderingContext2D, b: { estilo: string; cor: string }, x1: number, y1: number, x2: number, y2: number): void {
    ctx.save();
    ctx.strokeStyle = b.cor;
    ctx.lineWidth = b.estilo === "medium" || b.estilo === "mediumDashed" ? 2 : b.estilo === "thick" ? 3 : 1;
    if (/dash/i.test(b.estilo)) ctx.setLineDash([4, 2]);
    else if (/dot|hair/i.test(b.estilo)) ctx.setLineDash([1, 2]);
    const off = ctx.lineWidth % 2 ? 0.5 : 0;
    if (b.estilo === "double") {
      const horizontal = y1 === y2;
      ctx.lineWidth = 1;
      ctx.beginPath();
      if (horizontal) {
        ctx.moveTo(x1, Math.round(y1) - 1 + off); ctx.lineTo(x2, Math.round(y1) - 1 + off);
        ctx.moveTo(x1, Math.round(y1) + 1 + off); ctx.lineTo(x2, Math.round(y1) + 1 + off);
      } else {
        ctx.moveTo(Math.round(x1) - 1 + off, y1); ctx.lineTo(Math.round(x1) - 1 + off, y2);
        ctx.moveTo(Math.round(x1) + 1 + off, y1); ctx.lineTo(Math.round(x1) + 1 + off, y2);
      }
      ctx.stroke();
    } else {
      ctx.beginPath();
      ctx.moveTo(Math.round(x1) + off, Math.round(y1) + off);
      ctx.lineTo(Math.round(x2) + off, Math.round(y2) + off);
      ctx.stroke();
    }
    ctx.restore();
  }

  #texto(
    ctx: CanvasRenderingContext2D, aba: Aba, cel: Celula, est: Estilo, r: { x: number; y: number; w: number; h: number },
    l: number, c: number, podeEspalhar: boolean, larg: (c: number) => number, larguraVisivel: number,
    fx: (c: number) => number, ultimaColuna: number,
  ): void {
    const tam = est.tamanho * PX;
    ctx.font = fonteCss(est);
    ctx.fillStyle = cel.erro ? (this.#nomeTema === "escuro" ? "#ff6b6b" : "#c00") : this.#corDoTexto(est);
    ctx.textBaseline = "alphabetic";
    const ehNumero = typeof cel.valor === "number";
    const h = est.alinhamentoH === "general" ? (ehNumero ? "right" : typeof cel.valor === "boolean" || cel.erro ? "center" : "left") : est.alinhamentoH;
    const pad = 3;
    const medir = (t: string): number => ctx.measureText(t).width;
    const texto = ehNumero && !est.quebra ? textoDeNumero(medir, cel.texto, r.w - 2 * pad) : cel.texto;
    let largTexto = ctx.measureText(texto).width;
    let areaX = r.x;
    let areaW = r.w;

    // Texto que não cabe se espalha pelas células vazias ao lado (como no Excel), se não for número.
    if (!est.quebra && podeEspalhar && !this.#colunasRecolhidas.get(aba)?.has(c) && !ehNumero && largTexto + 2 * pad > r.w && (h === "left" || h === "center" || h === "right")) {
      let extra = 0;
      let cc = c + 1;
      while (h === "left" && cc <= ultimaColuna + 60 && fx(cc) < larguraVisivel + this.#lc && !aba.celulas.get(chave(l, cc))?.texto && extra + r.w < largTexto + 2 * pad) {
        extra += larg(cc);
        cc++;
      }
      areaW = r.w + extra;
    }

    ctx.save();
    ctx.beginPath();
    ctx.rect(areaX, r.y, areaW, r.h);
    ctx.clip();

    const linhas: string[] = est.quebra ? quebrarTexto((t) => ctx.measureText(t).width, texto, r.w - 2 * pad) : [texto.replace(/\n/g, " ")];

    const alturaLinha = tam * 1.2;
    const blocoH = alturaLinha * linhas.length;
    let yy = est.alinhamentoV === "top" ? r.y + alturaLinha - 3 : est.alinhamentoV === "center" ? r.y + (r.h - blocoH) / 2 + alturaLinha - 3 : r.y + r.h - blocoH + alturaLinha - 3;
    for (const linha of linhas) {
      largTexto = ctx.measureText(linha).width;
      let xx = areaX + pad;
      if (h === "center") xx = r.x + (r.w - largTexto) / 2;
      else if (h === "right") xx = r.x + r.w - pad - largTexto;
      ctx.fillText(linha, xx, yy);
      if (est.sublinhado) ctx.fillRect(xx, yy + 1.5, largTexto, 1);
      if (est.tachado) ctx.fillRect(xx, yy - tam * 0.3, largTexto, 1);
      yy += alturaLinha;
    }
    ctx.restore();
  }

  #desenharCabecalhos(
    ctx: CanvasRenderingContext2D, aba: Aba, w: number, h: number, fx: (c: number) => number, fy: (l: number) => number,
    colIni: number, colFim: number, linIni: number, linFim: number, fc: number, fr: number,
  ): void {
    const { x, y } = this.#geo;
    const sel = this.#sel;
    ctx.save();
    ctx.font = `11px system-ui, sans-serif`;
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";

    // faixa de cima (colunas)
    ctx.fillStyle = this.#t.cab;
    ctx.fillRect(0, 0, w, this.#ac);
    ctx.strokeStyle = this.#t.cabLinha;
    const colunas = [...Array.from({ length: fc }, (_, i) => i), ...Array.from({ length: Math.max(0, colFim - colIni + 1) }, (_, i) => colIni + i)];
    for (const c of colunas) {
      const cx = fx(c);
      const cw = x[c + 1]! - x[c]!;
      if (cw === 0 || (c >= fc && cx < this.#lc + x[fc]!)) continue;
      const ativo = sel?.c === c;
      if (ativo) {
        ctx.fillStyle = this.#t.cabAtivo;
        ctx.fillRect(cx, 0, cw, this.#ac);
      }
      ctx.fillStyle = ativo ? this.#t.selecao : this.#t.cabTexto;
      ctx.fillText(indiceParaColuna(c), cx + cw / 2, this.#ac / 2 + 1);
      this.#linha(ctx, cx + cw, 0, cx + cw, this.#ac);
    }
    // faixa da esquerda (linhas)
    ctx.fillStyle = this.#t.cab;
    ctx.fillRect(0, this.#ac, this.#lc, h);
    const linhas = [...Array.from({ length: fr }, (_, i) => i), ...Array.from({ length: Math.max(0, linFim - linIni + 1) }, (_, i) => linIni + i)];
    for (const l of linhas) {
      const ly = fy(l);
      const lh = y[l + 1]! - y[l]!;
      if (lh === 0 || (l >= fr && ly < this.#ac + y[fr]!)) continue;
      const ativo = sel?.l === l;
      if (ativo) {
        ctx.fillStyle = this.#t.cabAtivo;
        ctx.fillRect(0, ly, this.#lc, lh);
      }
      ctx.fillStyle = ativo ? this.#t.selecao : this.#t.cabTexto;
      ctx.fillText(String(l + 1), this.#lc / 2, ly + lh / 2 + 1);
      this.#linha(ctx, 0, ly + lh, this.#lc, ly + lh);
    }
    // canto
    ctx.fillStyle = this.#t.cab;
    ctx.fillRect(0, 0, this.#lc, this.#ac);
    this.#linha(ctx, 0, this.#ac, w, this.#ac);
    this.#linha(ctx, this.#lc, 0, this.#lc, h);
    ctx.restore();
    void aba;
  }

  #desenharSelecao(ctx: CanvasRenderingContext2D, aba: Aba, fx: (c: number) => number, fy: (l: number) => number): void {
    if (!this.#sel) return;
    const { l, c } = this.#sel;
    const { x, y } = this.#geo;
    const m = aba.mesclagens.find((mm) => mm.l1 === l && mm.c1 === c);
    const cf = m ? m.c2 : c;
    const lf = m ? m.l2 : l;
    ctx.save();
    ctx.beginPath();
    ctx.rect(this.#lc, this.#ac, this.#cw, this.#ch);
    ctx.clip();
    ctx.strokeStyle = this.#t.selecao;
    ctx.lineWidth = 2;
    ctx.strokeRect(fx(c) + 0.5, fy(l) + 0.5, x[cf + 1]! - x[c]!, y[lf + 1]! - y[l]!);
    ctx.restore();
  }
}
